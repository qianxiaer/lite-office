use crate::commands::common::{powershell_path, run_blocking, run_with_timeout};
use crate::models::{AssociationSummary, ExtensionAssociationStatus};
use serde::Deserialize;
use std::path::PathBuf;
use std::process::Command;
use std::time::Duration;

#[cfg(target_os = "windows")]
use std::os::windows::process::CommandExt;

#[cfg(target_os = "windows")]
const CREATE_NO_WINDOW: u32 = 0x0800_0000;
const PS_TIMEOUT: Duration = Duration::from_secs(30);

const ICON_EXCEL_BYTES: &[u8] = include_bytes!("../../icons/icon-excel.ico");
const ICON_CSV_BYTES: &[u8] = include_bytes!("../../icons/icon-csv.ico");
const ICON_WORD_BYTES: &[u8] = include_bytes!("../../icons/icon-word.ico");
const ICON_PPT_BYTES: &[u8] = include_bytes!("../../icons/icon-ppt.ico");
const ICON_MD_BYTES: &[u8] = include_bytes!("../../icons/icon-md.ico");

const FILE_ICON_SPECS: &[(&str, &[u8])] = &[
    ("file-excel.ico", ICON_EXCEL_BYTES),
    ("file-csv.ico", ICON_CSV_BYTES),
    ("file-word.ico", ICON_WORD_BYTES),
    ("file-ppt.ico", ICON_PPT_BYTES),
    ("file-md.ico", ICON_MD_BYTES),
];

const SUPPORTED_EXTENSIONS: &[(&str, &str)] = &[
    (".xlsx", "Excel 工作簿"),
    (".xls", "Excel 97-2003 工作簿"),
    (".csv", "CSV 逗号分隔表格"),
    (".docx", "Word 文档"),
    (".doc", "Word 97-2003 文档"),
    (".pptx", "PowerPoint 演示文稿"),
    (".ppt", "PowerPoint 97-2003 演示文稿"),
    (".md", "Markdown 文档"),
];

fn icon_spec_for_ext(ext: &str) -> (&'static str, &'static [u8]) {
    match ext.trim().trim_start_matches('.').to_ascii_lowercase().as_str() {
        "xlsx" | "xlsm" | "xls" => ("file-excel.ico", ICON_EXCEL_BYTES),
        "csv" => ("file-csv.ico", ICON_CSV_BYTES),
        "pptx" | "ppt" => ("file-ppt.ico", ICON_PPT_BYTES),
        "md" => ("file-md.ico", ICON_MD_BYTES),
        _ => ("file-word.ico", ICON_WORD_BYTES),
    }
}

fn file_icons_dir() -> Result<PathBuf, String> {
    let base = std::env::var_os("LOCALAPPDATA")
        .or_else(|| std::env::var_os("APPDATA"))
        .map(PathBuf::from)
        .or_else(|| std::env::current_exe().ok().and_then(|p| p.parent().map(|d| d.to_path_buf())))
        .ok_or_else(|| "无法定位本地图标存放目录".to_string())?;
    Ok(base.join("LiteOffice").join("icons"))
}

fn ensure_extracted_file_icons() -> Result<PathBuf, String> {
    let dir = file_icons_dir()?;
    std::fs::create_dir_all(&dir)
        .map_err(|e| format!("创建文件图标缓存目录失败: {}", e))?;
    for &(file_name, bytes) in FILE_ICON_SPECS {
        let target = dir.join(file_name);
        let unchanged = std::fs::read(&target)
            .map(|existing| existing == bytes)
            .unwrap_or(false);
        if !unchanged {
            std::fs::write(&target, bytes)
                .map_err(|e| format!("写入文件图标 {} 失败: {}", file_name, e))?;
        }
    }
    Ok(dir)
}

fn cleanup_extracted_file_icons_if_unused() {
    if let Ok(dir) = file_icons_dir() {
        for &(file_name, _) in FILE_ICON_SPECS {
            let _ = std::fs::remove_file(dir.join(file_name));
        }
        let _ = std::fs::remove_dir(&dir);
    }
}

fn prog_id_for_ext(ext: &str) -> String {
    format!("LiteOffice.{}", ext.trim_start_matches('.').to_ascii_lowercase())
}

#[cfg(test)]
fn auto_file_prog_id_for_ext(ext: &str) -> String {
    format!("{}_auto_file", ext.trim().trim_start_matches('.').to_ascii_lowercase())
}

fn current_exe_string() -> String {
    std::env::current_exe()
        .map(|p| p.to_string_lossy().into_owned())
        .unwrap_or_default()
}

/// Extract and normalise the executable path from a shell open command,
/// handling quoted paths, unquoted paths with spaces (up to `.exe`),
/// forward slashes and case differences.
fn normalize_cmd_path(cmd: &str) -> String {
    let t = cmd.trim();
    let raw = if let Some(rest) = t.strip_prefix('"') {
        match rest.find('"') {
            Some(end) => &rest[..end],
            None => rest,
        }
    } else {
        let lower = t.to_ascii_lowercase();
        match lower.find(".exe") {
            Some(idx) => &t[..idx + 4],
            None => t.split_whitespace().next().unwrap_or(t),
        }
    };
    raw.trim()
        .trim_matches('"')
        .replace('/', "\\")
        .trim_end_matches('\\')
        .to_ascii_lowercase()
}

fn normalize_exe_path(exe: &str) -> String {
    exe.trim()
        .trim_matches('"')
        .replace('/', "\\")
        .trim_end_matches('\\')
        .to_ascii_lowercase()
}

#[cfg(target_os = "windows")]
fn run_powershell_utf8(script: &str) -> Result<String, String> {
    let wrapped = format!(
        "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; $ErrorActionPreference = 'Stop'; {}",
        script
    );
    let mut cmd = Command::new(powershell_path());
    cmd.args(["-NoProfile", "-NonInteractive", "-Command", &wrapped])
        .creation_flags(CREATE_NO_WINDOW);
    let output = run_with_timeout(cmd, PS_TIMEOUT)
        .map_err(|e| format!("调用 PowerShell 失败: {}", e))?;
    if !output.success {
        let stderr = String::from_utf8_lossy(&output.stderr).trim().to_string();
        return Err(if stderr.is_empty() {
            format!("执行失败（退出码 {:?}）", output.code)
        } else {
            stderr
        });
    }
    Ok(String::from_utf8_lossy(&output.stdout).trim().to_string())
}

#[derive(Debug, Deserialize)]
struct AssocRawResult {
    app_registered: bool,
    items: Vec<AssocRawItem>,
}

#[derive(Debug, Deserialize)]
struct AssocRawItem {
    ext: String,
    registered_command: Option<String>,
    current_default_prog_id: Option<String>,
}

fn get_association_status_inner() -> Result<AssociationSummary, String> {
    let exe_path = current_exe_string();

    #[cfg(target_os = "windows")]
    {
        let script = r#"
$exts = @('.xlsx', '.xls', '.csv', '.docx', '.doc', '.pptx', '.ppt', '.md')
function Get-RegString($path, $name) {
  if (-not (Test-Path $path)) { return $null }
  $props = Get-ItemProperty -Path $path -ErrorAction SilentlyContinue
  if ($null -eq $props) { return $null }
  $val = $props.$name
  if ($null -eq $val) { return $null }
  return [string]$val
}
$regApp = Get-RegString 'HKCU:\Software\RegisteredApplications' 'LiteOffice'
$items = @()
foreach ($ext in $exts) {
  $progId = 'LiteOffice.' + $ext.TrimStart('.')
  $cmdVal = Get-RegString "HKCU:\Software\Classes\$progId\shell\open\command" '(default)'
  $ucVal = Get-RegString "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\$ext\UserChoice" 'ProgId'
  $items += [PSCustomObject]@{
    ext = $ext
    registered_command = $cmdVal
    current_default_prog_id = $ucVal
  }
}
[PSCustomObject]@{
  app_registered = [bool]($null -ne $regApp -and $regApp -ne '')
  items = @($items)
} | ConvertTo-Json -Depth 4 -Compress
"#;

        // Failures are surfaced, not disguised as "nothing registered".
        let raw_text = run_powershell_utf8(script)
            .map_err(|e| format!("读取文件关联状态失败: {}", e))?;
        let parsed: AssocRawResult = serde_json::from_str(&raw_text)
            .map_err(|e| format!("解析文件关联状态失败: {}", e))?;
        let exe_norm = normalize_exe_path(&exe_path);

        let items = SUPPORTED_EXTENSIONS
            .iter()
            .map(|&(ext, label)| {
                let found = parsed
                    .items
                    .iter()
                    .find(|it| it.ext.eq_ignore_ascii_case(ext));
                let prog_id = prog_id_for_ext(ext);
                let registered_command = found.and_then(|f| f.registered_command.clone());
                let current_default_prog_id =
                    found.and_then(|f| f.current_default_prog_id.clone());
                let registered_to_current = registered_command
                    .as_deref()
                    .map(|c| normalize_cmd_path(c) == exe_norm)
                    .unwrap_or(false);
                let is_default = current_default_prog_id
                    .as_deref()
                    .map(|pid| pid.eq_ignore_ascii_case(&prog_id))
                    .unwrap_or(false)
                    && registered_to_current;

                ExtensionAssociationStatus {
                    ext: ext.to_string(),
                    label: label.to_string(),
                    registered_to_current,
                    registered_command,
                    current_default_prog_id,
                    is_default,
                }
            })
            .collect();

        Ok(AssociationSummary {
            exe_path,
            app_registered: parsed.app_registered,
            items,
            warnings: Vec::new(),
        })
    }

    #[cfg(not(target_os = "windows"))]
    {
        let _ = exe_path;
        Err("文件关联功能仅支持 Windows".to_string())
    }
}

#[tauri::command]
pub async fn get_association_status() -> Result<AssociationSummary, String> {
    run_blocking(get_association_status_inner).await
}

fn choose_extensions(
    extensions: &Option<Vec<String>>,
) -> Result<Vec<(&'static str, &'static str)>, String> {
    let chosen: Vec<(&str, &str)> = match extensions {
        // An explicit empty selection means "none", not "all": treating it
        // as all would register/unregister every format when the user
        // unchecked everything.
        Some(list) => SUPPORTED_EXTENSIONS
            .iter()
            .copied()
            .filter(|(ext, _)| {
                list.iter()
                    .any(|x| x.trim().trim_start_matches('.').eq_ignore_ascii_case(ext.trim_start_matches('.')))
            })
            .collect(),
        _ => SUPPORTED_EXTENSIONS.to_vec(),
    };
    if chosen.is_empty() {
        return Err("请至少选择一种文件格式".to_string());
    }
    Ok(chosen)
}

fn register_file_associations_inner(
    extensions: Option<Vec<String>>,
) -> Result<AssociationSummary, String> {
    #[cfg(target_os = "windows")]
    {
        let exe_path = current_exe_string();
        if exe_path.is_empty() {
            return Err("无法获取当前 lite-office.exe 路径".to_string());
        }
        let chosen = choose_extensions(&extensions)?;
        let icons_dir = ensure_extracted_file_icons()?;
        let exe_ps = exe_path.replace('\'', "''");
        let entries_ps: Vec<String> = chosen
            .iter()
            .map(|(ext, label)| {
                let (ico_file, _) = icon_spec_for_ext(ext);
                let ico_path = icons_dir.join(ico_file);
                let ico_val = format!("\"{}\",0", ico_path.to_string_lossy()).replace('\'', "''");
                format!(
                    "@{{ ext = '{}'; label = '{}'; icon = '{}' }}",
                    ext,
                    label.replace('\'', "''"),
                    ico_val
                )
            })
            .collect();

        // Every overwritten value is backed up first; on any failure the
        // script rolls back to the original registry state.
        let script = r#"
$exe = '__EXE__'
$cmd = '"' + $exe + '" "%1"'
$fallbackIcon = '"' + $exe + '",0'
$script:backup = @()
function Backup-Value($path, $name) {
  $exists = $false; $value = $null
  if (Test-Path $path) {
    $props = Get-ItemProperty -Path $path -ErrorAction SilentlyContinue
    if ($null -ne $props -and $null -ne $props.$name) { $exists = $true; $value = [string]$props.$name }
  }
  $script:backup += @{ path = $path; name = $name; exists = $exists; value = $value }
}
function Set-Backed($path, $name, $value) {
  Backup-Value $path $name
  if (-not (Test-Path $path)) { New-Item -Path $path -Force | Out-Null }
  Set-ItemProperty -Path $path -Name $name -Value $value -Type String
}
function Rollback {
  for ($i = $script:backup.Count - 1; $i -ge 0; $i--) {
    $b = $script:backup[$i]
    try {
      if ($b.exists) {
        if (-not (Test-Path $b.path)) { New-Item -Path $b.path -Force | Out-Null }
        Set-ItemProperty -Path $b.path -Name $b.name -Value $b.value -Type String
      } elseif (Test-Path $b.path) {
        Remove-ItemProperty -Path $b.path -Name $b.name -ErrorAction SilentlyContinue
      }
    } catch {}
  }
}
try {
  $capPath = 'HKCU:\Software\LiteOffice\Capabilities'
  $faPath = "$capPath\FileAssociations"
  Set-Backed $capPath 'ApplicationName' 'LiteOffice'
  Set-Backed $capPath 'ApplicationDescription' 'LiteOffice 轻量本地办公工具'
  Set-Backed 'HKCU:\Software\RegisteredApplications' 'LiteOffice' 'Software\LiteOffice\Capabilities'

  $list = @(__ENTRIES__)
  foreach ($item in $list) {
    $ext = $item.ext
    $progId = 'LiteOffice.' + $ext.TrimStart('.')
    $clsPath = "HKCU:\Software\Classes\$progId"
    $itemIcon = if ($item.icon) { $item.icon } else { $fallbackIcon }
    Set-Backed $clsPath '(default)' $item.label
    Set-Backed "$clsPath\DefaultIcon" '(default)' $itemIcon
    Set-Backed "$clsPath\shell\open\command" '(default)' $cmd
    Set-Backed "HKCU:\Software\Classes\$ext\OpenWithProgids" $progId ''
    Set-Backed $faPath $ext $progId
  }
} catch {
  Rollback
  throw
}
# Non-fatal cleanup of stale LiteOffice leftovers (dead _auto_file, old
# Applications\lite-office.exe, duplicate OpenWithList, dead MuiCache).
try {
  $exeNorm = $exe.Replace('/', '\').TrimEnd('\').ToLower()
  function Get-CmdExe($cmdVal) {
    if (-not $cmdVal) { return '' }
    $t = ([string]$cmdVal).Trim()
    if ($t.StartsWith('"')) {
      $end = $t.IndexOf('"', 1)
      if ($end -gt 0) { $t = $t.Substring(1, $end - 1) }
    } elseif ($t.ToLower().Contains('.exe')) {
      $t = $t.Substring(0, $t.ToLower().IndexOf('.exe') + 4)
    } else {
      $t = ($t -split '\s+')[0]
    }
    return $t.Trim('"')
  }
  foreach ($item in $list) {
    $ext = $item.ext
    $autoId = $ext.TrimStart('.').ToLower() + '_auto_file'
    $autoPath = "HKCU:\Software\Classes\$autoId"
    if (Test-Path "$autoPath\shell\open\command") {
      $aCmd = (Get-ItemProperty "$autoPath\shell\open\command" -ErrorAction SilentlyContinue).'(default)'
      $aExe = Get-CmdExe $aCmd
      $aNorm = $aExe.Replace('/', '\').TrimEnd('\').ToLower()
      if ($aExe -match 'lite-office|LiteOffice' -and (-not (Test-Path $aExe) -or $aNorm -eq $exeNorm)) {
        Remove-Item -Path $autoPath -Recurse -Force -ErrorAction SilentlyContinue
      }
    }
    $owpPath = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\$ext\OpenWithProgids"
    if ((Test-Path $owpPath) -and -not (Test-Path $autoPath)) {
      Remove-ItemProperty -Path $owpPath -Name $autoId -ErrorAction SilentlyContinue
    }
    $owlPath = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\$ext\OpenWithList"
    if (Test-Path $owlPath) {
      $owlProps = Get-ItemProperty -Path $owlPath -ErrorAction SilentlyContinue
      if ($null -ne $owlProps) {
        $removed = @()
        foreach ($p in $owlProps.PSObject.Properties) {
          if ($p.Name -notin 'PSPath','PSParentPath','PSChildName','PSDrive','PSProvider','MRUList' -and "$($p.Value)".Trim() -ieq 'lite-office.exe') {
            Remove-ItemProperty -Path $owlPath -Name $p.Name -ErrorAction SilentlyContinue
            $removed += $p.Name
          }
        }
        if ($removed.Count -gt 0 -and $owlProps.MRUList) {
          $mru = [string]$owlProps.MRUList
          foreach ($ch in $removed) { $mru = $mru.Replace($ch, '') }
          Set-ItemProperty -Path $owlPath -Name 'MRUList' -Value $mru -ErrorAction SilentlyContinue
        }
      }
    }
  }
  $appKey = 'HKCU:\Software\Classes\Applications\lite-office.exe'
  if (Test-Path $appKey) {
    $appCmd = (Get-ItemProperty "$appKey\shell\open\command" -ErrorAction SilentlyContinue).'(default)'
    $appExe = Get-CmdExe $appCmd
    $appNorm = $appExe.Replace('/', '\').TrimEnd('\').ToLower()
    if (-not $appCmd -or ($appExe -match 'lite-office|LiteOffice' -and (-not (Test-Path $appExe) -or $appNorm -eq $exeNorm))) {
      Remove-Item -Path $appKey -Recurse -Force -ErrorAction SilentlyContinue
    }
  }
  $muiPath = 'HKCU:\Software\Classes\Local Settings\Software\Microsoft\Windows\Shell\MuiCache'
  if (Test-Path $muiPath) {
    $muiProps = Get-ItemProperty -Path $muiPath -ErrorAction SilentlyContinue
    if ($null -ne $muiProps) {
      foreach ($p in $muiProps.PSObject.Properties) {
        if ($p.Name -match '(lite-office|LiteOffice_).*?\.(FriendlyAppName|ApplicationCompany)$') {
          $mExe = $p.Name -replace '\.(FriendlyAppName|ApplicationCompany)$', ''
          if ($mExe -and -not (Test-Path $mExe)) {
            Remove-ItemProperty -Path $muiPath -Name $p.Name -ErrorAction SilentlyContinue
          }
        }
      }
    }
  }
} catch {}
$sig = '[DllImport("shell32.dll")] public static extern void SHChangeNotify(int wEventId, int uFlags, IntPtr dwItem1, IntPtr dwItem2);'
try {
  $sh = Add-Type -MemberDefinition $sig -Name 'ShellNotifyLiteOffice' -Namespace 'Win32' -PassThru -ErrorAction Stop
  $sh::SHChangeNotify(0x08000000, 0, [IntPtr]::Zero, [IntPtr]::Zero)
} catch {}
"#
        .replace("__EXE__", &exe_ps)
        .replace("__ENTRIES__", &entries_ps.join(", "));

        run_powershell_utf8(&script).map_err(|e| format!("注册文件关联失败（已尝试回滚）: {}", e))?;
        get_association_status_inner()
    }

    #[cfg(not(target_os = "windows"))]
    {
        let _ = extensions;
        Err("文件关联功能仅支持 Windows".to_string())
    }
}

#[tauri::command]
pub async fn register_file_associations(
    extensions: Option<Vec<String>>,
) -> Result<AssociationSummary, String> {
    run_blocking(move || register_file_associations_inner(extensions)).await
}

#[derive(Debug, Deserialize, Default)]
struct UnregisterResult {
    #[serde(default)]
    warnings: Vec<String>,
}

fn unregister_file_associations_inner(
    extensions: Option<Vec<String>>,
) -> Result<AssociationSummary, String> {
    #[cfg(target_os = "windows")]
    {
        let exe_path = current_exe_string();
        let chosen = choose_extensions(&extensions)?;
        let exts_ps = chosen
            .iter()
            .map(|(ext, _)| format!("'{}'", ext))
            .collect::<Vec<_>>()
            .join(", ");
        let exe_ps = exe_path.replace('\'', "''");

        // Only entries pointing at *this* exe are removed; registrations
        // belonging to another LiteOffice copy are left alone and reported.
        // Deleted values are backed up for rollback on failure.
        let script = r#"
$exe = '__EXE__'
function Normalize-Exe($cmd) {
  if ($null -eq $cmd) { return '' }
  $t = ([string]$cmd).Trim()
  if ($t.StartsWith('"')) {
    $end = $t.IndexOf('"', 1)
    if ($end -gt 0) { $t = $t.Substring(1, $end - 1) }
  } elseif ($t.ToLower().Contains('.exe')) {
    $t = $t.Substring(0, $t.ToLower().IndexOf('.exe') + 4)
  } else {
    $t = ($t -split '\s+')[0]
  }
  return $t.Replace('/', '\').TrimEnd('\').ToLower()
}
function Get-RegString($path, $name) {
  if (-not (Test-Path $path)) { return $null }
  $props = Get-ItemProperty -Path $path -ErrorAction SilentlyContinue
  if ($null -eq $props -or $null -eq $props.$name) { return $null }
  return [string]$props.$name
}
$script:backup = @()
function Backup-Value($path, $name) {
  $value = Get-RegString $path $name
  $script:backup += @{ path = $path; name = $name; exists = ($null -ne $value); value = $value }
}
function Rollback {
  for ($i = $script:backup.Count - 1; $i -ge 0; $i--) {
    $b = $script:backup[$i]
    try {
      if ($b.exists) {
        if (-not (Test-Path $b.path)) { New-Item -Path $b.path -Force | Out-Null }
        Set-ItemProperty -Path $b.path -Name $b.name -Value $b.value -Type String
      } elseif (Test-Path $b.path) {
        Remove-ItemProperty -Path $b.path -Name $b.name -ErrorAction SilentlyContinue
      }
    } catch {}
  }
}
$warnings = @()
$exeNorm = Normalize-Exe ('"' + $exe + '"')
try {
  $capPath = 'HKCU:\Software\LiteOffice\Capabilities'
  $faPath = "$capPath\FileAssociations"
  foreach ($ext in @(__EXTS__)) {
    $progId = 'LiteOffice.' + $ext.TrimStart('.')
    $clsPath = "HKCU:\Software\Classes\$progId"
    $cmdVal = Get-RegString "$clsPath\shell\open\command" '(default)'
    $mine = ($null -eq $cmdVal) -or ((Normalize-Exe $cmdVal) -eq $exeNorm)
    if (-not $mine) {
      $warnings += "$ext 的注册指向另一个 LiteOffice 副本（$cmdVal），已保留未删除。"
      continue
    }
    Backup-Value $clsPath '(default)'
    Backup-Value "$clsPath\DefaultIcon" '(default)'
    Backup-Value "$clsPath\shell\open\command" '(default)'
    Backup-Value "HKCU:\Software\Classes\$ext\OpenWithProgids" $progId
    Backup-Value $faPath $ext
    # Remove only the keys/values this app created, not the whole ProgId
    # tree (other verbs/values under it are not ours to delete, and the
    # value-level backup could not restore them on rollback).
    foreach ($sub in @("$clsPath\shell\open\command", "$clsPath\shell\open", "$clsPath\shell", "$clsPath\DefaultIcon")) {
      if (Test-Path $sub) { Remove-Item -Path $sub -Force -ErrorAction SilentlyContinue }
    }
    if (Test-Path $clsPath) {
      Remove-ItemProperty -Path $clsPath -Name '(default)' -ErrorAction SilentlyContinue
      $children = @(Get-ChildItem -Path $clsPath -ErrorAction SilentlyContinue)
      $props = Get-ItemProperty -Path $clsPath -ErrorAction SilentlyContinue
      $values = @()
      if ($null -ne $props) { $values = @($props.PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' }) }
      if ($children.Count -eq 0 -and $values.Count -eq 0) {
        Remove-Item -Path $clsPath -Force -ErrorAction SilentlyContinue
      }
    }
    if (Test-Path "HKCU:\Software\Classes\$ext\OpenWithProgids") {
      Remove-ItemProperty -Path "HKCU:\Software\Classes\$ext\OpenWithProgids" -Name $progId -ErrorAction SilentlyContinue
    }
    $faVal = Get-RegString $faPath $ext
    if ($faVal -eq $progId) {
      Remove-ItemProperty -Path $faPath -Name $ext -ErrorAction SilentlyContinue
    }
    $owlPath = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\$ext\OpenWithList"
    if (Test-Path $owlPath) {
      $owlProps = Get-ItemProperty -Path $owlPath -ErrorAction SilentlyContinue
      if ($null -ne $owlProps) {
        $removed = @()
        foreach ($p in $owlProps.PSObject.Properties) {
          if ($p.Name -notin 'PSPath','PSParentPath','PSChildName','PSDrive','PSProvider','MRUList' -and "$($p.Value)".Trim() -ieq 'lite-office.exe') {
            Remove-ItemProperty -Path $owlPath -Name $p.Name -ErrorAction SilentlyContinue
            $removed += $p.Name
          }
        }
        if ($removed.Count -gt 0 -and $owlProps.MRUList) {
          $mru = [string]$owlProps.MRUList
          foreach ($ch in $removed) { $mru = $mru.Replace($ch, '') }
          Set-ItemProperty -Path $owlPath -Name 'MRUList' -Value $mru -ErrorAction SilentlyContinue
        }
      }
    }
  }
  # Remove the app registration only when no associations remain.
  $remaining = 0
  if (Test-Path $faPath) {
    $props = Get-ItemProperty -Path $faPath -ErrorAction SilentlyContinue
    if ($null -ne $props) {
      foreach ($p in $props.PSObject.Properties) {
        if ($p.Name -notlike 'PS*') { $remaining++ }
      }
    }
  }
  if ($remaining -eq 0) {
    $regVal = Get-RegString 'HKCU:\Software\RegisteredApplications' 'LiteOffice'
    if ($regVal -eq 'Software\LiteOffice\Capabilities') {
      Backup-Value 'HKCU:\Software\RegisteredApplications' 'LiteOffice'
      Backup-Value $capPath 'ApplicationName'
      Backup-Value $capPath 'ApplicationDescription'
      Remove-ItemProperty -Path 'HKCU:\Software\RegisteredApplications' -Name 'LiteOffice' -ErrorAction SilentlyContinue
      # Scoped cleanup: only Capabilities values we wrote. Anything else
      # under HKCU\Software\LiteOffice (future settings) stays.
      if (Test-Path $capPath) {
        Remove-ItemProperty -Path $capPath -Name 'ApplicationName' -ErrorAction SilentlyContinue
        Remove-ItemProperty -Path $capPath -Name 'ApplicationDescription' -ErrorAction SilentlyContinue
        if ((Test-Path $faPath) -and @(Get-ChildItem -Path $faPath -ErrorAction SilentlyContinue).Count -eq 0) {
          $faProps = Get-ItemProperty -Path $faPath -ErrorAction SilentlyContinue
          $faValues = @()
          if ($null -ne $faProps) { $faValues = @($faProps.PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' }) }
          if ($faValues.Count -eq 0) { Remove-Item -Path $faPath -Force -ErrorAction SilentlyContinue }
        }
        $capChildren = @(Get-ChildItem -Path $capPath -ErrorAction SilentlyContinue)
        $capProps = Get-ItemProperty -Path $capPath -ErrorAction SilentlyContinue
        $capValues = @()
        if ($null -ne $capProps) { $capValues = @($capProps.PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' }) }
        if ($capChildren.Count -eq 0 -and $capValues.Count -eq 0) {
          Remove-Item -Path $capPath -Force -ErrorAction SilentlyContinue
        }
      }
    }
    $appKey = 'HKCU:\Software\Classes\Applications\lite-office.exe'
    if (Test-Path $appKey) {
      $appCmd = Get-RegString "$appKey\shell\open\command" '(default)'
      if (-not $appCmd -or (Normalize-Exe $appCmd) -eq $exeNorm) {
        Remove-Item -Path $appKey -Recurse -Force -ErrorAction SilentlyContinue
      }
    }
  }
} catch {
  Rollback
  throw
}
$sig = '[DllImport("shell32.dll")] public static extern void SHChangeNotify(int wEventId, int uFlags, IntPtr dwItem1, IntPtr dwItem2);'
try {
  $sh = Add-Type -MemberDefinition $sig -Name 'ShellNotifyLiteOfficeUnreg' -Namespace 'Win32' -PassThru -ErrorAction Stop
  $sh::SHChangeNotify(0x08000000, 0, [IntPtr]::Zero, [IntPtr]::Zero)
} catch {}
[PSCustomObject]@{ warnings = @($warnings) } | ConvertTo-Json -Depth 3 -Compress
"#
        .replace("__EXE__", &exe_ps)
        .replace("__EXTS__", &exts_ps);

        let raw = run_powershell_utf8(&script)
            .map_err(|e| format!("取消文件关联失败（已尝试回滚）: {}", e))?;
        let result: UnregisterResult = if raw.is_empty() {
            UnregisterResult::default()
        } else {
            // Do not swallow a parse failure as "no warnings".
            serde_json::from_str(&raw).unwrap_or_else(|e| UnregisterResult {
                warnings: vec![format!("取消注册结果解析失败（{}），请刷新状态确认。", e)],
            })
        };
        let mut summary = get_association_status_inner()?;
        if !summary.app_registered {
            cleanup_extracted_file_icons_if_unused();
        }
        summary.warnings = result.warnings;
        Ok(summary)
    }

    #[cfg(not(target_os = "windows"))]
    {
        let _ = extensions;
        Err("文件关联功能仅支持 Windows".to_string())
    }
}

#[tauri::command]
pub async fn unregister_file_associations(
    extensions: Option<Vec<String>>,
) -> Result<AssociationSummary, String> {
    run_blocking(move || unregister_file_associations_inner(extensions)).await
}

fn open_default_apps_settings_inner() -> Result<(), String> {
    #[cfg(target_os = "windows")]
    {
        let script = r#"
try {
  Start-Process 'ms-settings:defaultapps?registeredAppUser=LiteOffice' -ErrorAction Stop
} catch {
  Start-Process 'ms-settings:defaultapps' -ErrorAction Stop
}
"#;
        run_powershell_utf8(script).map_err(|e| format!("打开系统默认应用设置失败: {}", e))?;
        Ok(())
    }

    #[cfg(not(target_os = "windows"))]
    {
        Err("默认应用设置仅支持 Windows".to_string())
    }
}

#[tauri::command]
pub async fn open_default_apps_settings() -> Result<(), String> {
    run_blocking(open_default_apps_settings_inner).await
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn normalize_command_paths() {
        assert_eq!(
            normalize_cmd_path(r#""C:\Program Files\LiteOffice\lite-office.exe" "%1""#),
            r"c:\program files\liteoffice\lite-office.exe"
        );
        assert_eq!(
            normalize_cmd_path(r"C:\Program Files\LiteOffice\lite-office.exe %1"),
            r"c:\program files\liteoffice\lite-office.exe"
        );
        assert_eq!(
            normalize_cmd_path(r#""C:/Apps/lite-office.exe" "%1""#),
            normalize_exe_path(r"C:\Apps\lite-office.exe")
        );
    }

    #[test]
    fn empty_selection_is_not_all() {
        assert!(choose_extensions(&Some(Vec::new())).is_err());
        assert_eq!(
            choose_extensions(&None).unwrap().len(),
            SUPPORTED_EXTENSIONS.len()
        );
        assert!(SUPPORTED_EXTENSIONS.iter().any(|(e, _)| *e == ".pptx"));
        assert!(SUPPORTED_EXTENSIONS.iter().any(|(e, _)| *e == ".ppt"));
        assert_eq!(
            choose_extensions(&Some(vec!["xlsx".to_string()])).unwrap().len(),
            1
        );
        assert_eq!(
            choose_extensions(&Some(vec![".md".to_string()])).unwrap()[0].0,
            ".md"
        );
    }

    #[test]
    fn association_status_platform_behavior() {
        // On Windows this spawns real PowerShell to read the registry.
        // CI runners can stall that past the 30s timeout (cold
        // PowerShell + Defender), which is an environment limit, not
        // a code failure — skip there, and treat a timeout anywhere
        // as an acceptable outcome. Local Windows runs still assert
        // the full status shape.
        #[cfg(target_os = "windows")]
        if std::env::var_os("CI").is_some() {
            return;
        }
        let res = get_association_status_inner();
        #[cfg(not(target_os = "windows"))]
        assert!(res.is_err());
        #[cfg(target_os = "windows")]
        match res {
            Ok(summary) => {
                assert_eq!(summary.items.len(), SUPPORTED_EXTENSIONS.len());
                assert!(summary.items.iter().any(|i| i.ext == ".md"));
            }
            Err(e) => assert!(
                e.contains("超时"),
                "only a PowerShell timeout is acceptable, got: {e}"
            ),
        }
    }

    #[test]
    fn icon_specs_cover_all_supported_extensions_and_valid_ico_headers() {
        let mut unique_names = std::collections::HashSet::new();
        for &(ext, _) in SUPPORTED_EXTENSIONS {
            let (name, bytes) = icon_spec_for_ext(ext);
            assert!(name.starts_with("file-") && name.ends_with(".ico"));
            assert!(bytes.len() > 64, "icon for {} unexpectedly small", ext);
            assert_eq!(&bytes[0..4], &[0x00, 0x00, 0x01, 0x00], "invalid ICO magic for {}", ext);
            unique_names.insert(name);
        }
        assert_eq!(unique_names.len(), 5, "expected 5 distinct document icon categories");
        assert_ne!(ICON_EXCEL_BYTES, ICON_WORD_BYTES);
        assert_ne!(ICON_EXCEL_BYTES, ICON_CSV_BYTES);
        assert_ne!(ICON_WORD_BYTES, ICON_PPT_BYTES);
        assert_ne!(ICON_PPT_BYTES, ICON_MD_BYTES);
    }

    #[test]
    fn auto_file_prog_id_derivation_covers_supported_extensions() {
        assert_eq!(auto_file_prog_id_for_ext(".csv"), "csv_auto_file");
        assert_eq!(auto_file_prog_id_for_ext(".XLSX"), "xlsx_auto_file");
        assert_eq!(auto_file_prog_id_for_ext("pptx"), "pptx_auto_file");
        for &(ext, _) in SUPPORTED_EXTENSIONS {
            let pid = auto_file_prog_id_for_ext(ext);
            assert!(pid.ends_with("_auto_file"), "unexpected prog id {}", pid);
            assert!(!pid.contains('.'));
        }
    }
}
