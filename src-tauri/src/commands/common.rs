//! Shared safety helpers for all commands: path validation, size limits,
//! atomic file replacement, subprocess timeouts and text sanitising.
//! Everything here is pure std so it can be unit-tested on any platform.

use crate::models::SystemFontItem;
use serde::Deserialize;
use std::collections::HashSet;
use std::fs::{self, File, OpenOptions};
use std::io::{self, Read};
use std::path::{Component, Path, PathBuf};
use std::process::{Child, Command, Stdio};
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::OnceLock;
use std::time::{Duration, Instant, SystemTime, UNIX_EPOCH};

/// Hard caps so a hostile / corrupt file cannot exhaust memory.
pub const MAX_FILE_BYTES: u64 = 100 * 1024 * 1024; // any single office file
pub const MAX_ZIP_ENTRIES: usize = 4096;
pub const MAX_ZIP_TOTAL_UNCOMPRESSED: u64 = 256 * 1024 * 1024;
pub const MAX_ZIP_ENTRY_BYTES: u64 = 64 * 1024 * 1024;
pub const MAX_XML_BYTES: u64 = 32 * 1024 * 1024;
pub const MAX_CSV_BYTES: u64 = 64 * 1024 * 1024;
pub const MAX_SHEETS: usize = 64;
pub const MAX_CELLS_TOTAL: usize = 1_000_000;
pub const MAX_BLOCKS: usize = 20_000;
pub const MAX_BLOCK_TEXT_CHARS: usize = 100_000;
pub const MAX_CELL_TEXT_CHARS: usize = 32_767; // Excel's own limit
pub const MAX_MERGES_PER_SHEET: usize = 10_000;

static TEMP_COUNTER: AtomicU64 = AtomicU64::new(0);

fn random_token() -> String {
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_nanos() as u64)
        .unwrap_or(0);
    let counter = TEMP_COUNTER.fetch_add(1, Ordering::Relaxed);
    // xorshift mix of time, pid and counter; uniqueness is what matters,
    // and create_new (O_EXCL) below turns any collision into a retry.
    let mut x = nanos ^ ((std::process::id() as u64) << 32) ^ counter.wrapping_mul(0x9E37_79B9_7F4A_7C15);
    x ^= x >> 33;
    x = x.wrapping_mul(0xFF51_AFD7_ED55_8CCD);
    x ^= x >> 33;
    format!("{:016x}{:08x}", x, counter as u32)
}

/// Lower-cased extension without the dot, e.g. "xlsx".
pub fn extension_of(path: &Path) -> String {
    path.extension()
        .and_then(|e| e.to_str())
        .map(|e| e.to_ascii_lowercase())
        .unwrap_or_default()
}

const WINDOWS_RESERVED: &[&str] = &[
    "con", "prn", "aux", "nul", "com1", "com2", "com3", "com4", "com5", "com6", "com7", "com8",
    "com9", "lpt1", "lpt2", "lpt3", "lpt4", "lpt5", "lpt6", "lpt7", "lpt8", "lpt9", "conin$",
    "conout$",
];

/// Lexically normalise and validate a user-supplied path.
///
/// Rejects: empty / NUL, UNC (`\\server\share`, `//server/share`) and Windows
/// device paths (`\\.\`, `\\?\`), relative paths, alternate
/// data streams (`file.xlsx:hidden`), trailing dots/spaces and reserved
/// device names in any component. The returned path is absolute with `.` /
/// `..` resolved lexically (symlinks are handled by the callers).
pub fn validate_path(raw: &str) -> Result<PathBuf, String> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return Err("文件路径为空".to_string());
    }
    if trimmed.contains('\0') {
        return Err("文件路径包含非法字符".to_string());
    }
    let unified = trimmed.replace('\\', "/");
    if unified.starts_with("//") {
        return Err("不支持 UNC / 网络共享路径，请先把文件复制到本机再打开".to_string());
    }
    let lower = unified.to_ascii_lowercase();
    if lower.starts_with("//./") || lower.starts_with("//?/") {
        return Err("不支持 Windows 设备路径".to_string());
    }
    // Drive-relative paths like "C:foo" are ambiguous; require "C:/foo".
    let bytes = unified.as_bytes();
    let has_drive = bytes.len() >= 2 && bytes[0].is_ascii_alphabetic() && bytes[1] == b':';
    if has_drive && (bytes.len() < 3 || bytes[2] != b'/') {
        return Err("文件路径必须是绝对路径".to_string());
    }
    if !has_drive && !unified.starts_with('/') {
        return Err("文件路径必须是绝对路径".to_string());
    }
    // On Windows "\foo.xlsx" is rooted on the *current* drive, which the
    // caller did not specify; require an explicit drive letter there.
    #[cfg(target_os = "windows")]
    if !has_drive {
        return Err("文件路径必须是带盘符的绝对路径".to_string());
    }

    let path = Path::new(trimmed);
    let mut out = PathBuf::new();
    // Track normal-component depth ourselves: PathBuf::pop() on a Windows
    // root ("C:\\") would strip the root and silently turn the result into
    // a drive-relative path ("C:foo"), and on Unix it reports failure at
    // "/". The OS clamps ".." at the root, so do the same.
    let mut depth = 0usize;
    for component in path.components() {
        match component {
            Component::Prefix(p) => out.push(p.as_os_str()),
            Component::RootDir => out.push(Path::new("/")),
            Component::CurDir => {}
            Component::ParentDir => {
                if depth > 0 {
                    out.pop();
                    depth -= 1;
                }
            }
            Component::Normal(part) => {
                let name = part.to_string_lossy();
                if name.ends_with('.') || name.ends_with(' ') {
                    return Err(format!("文件名不合法（结尾不能是点或空格）: {}", name));
                }
                if name.contains(':') {
                    return Err(format!("文件名包含非法字符: {}", name));
                }
                let stem = name.split('.').next().unwrap_or("").to_ascii_lowercase();
                if WINDOWS_RESERVED.contains(&stem.as_str()) {
                    return Err(format!("文件名是 Windows 保留设备名: {}", name));
                }
                out.push(part);
                depth += 1;
            }
        }
    }
    if out.as_os_str().is_empty() {
        return Err("文件路径不合法".to_string());
    }
    Ok(out)
}

/// Validate path + extension whitelist. Returns the normalised path.
pub fn validate_path_with_ext(raw: &str, allowed: &[&str]) -> Result<PathBuf, String> {
    let path = validate_path(raw)?;
    let ext = extension_of(&path);
    if !allowed.contains(&ext.as_str()) {
        return Err(format!(
            "不支持的文件格式: .{}（仅支持 {}）",
            if ext.is_empty() { "(无扩展名)".to_string() } else { ext },
            allowed
                .iter()
                .map(|e| format!(".{}", e))
                .collect::<Vec<_>>()
                .join(" / ")
        ));
    }
    Ok(path)
}

/// Existing regular file within the size cap. Returns its byte length.
pub fn check_existing_file(path: &Path, max_bytes: u64) -> Result<u64, String> {
    let meta = fs::metadata(path).map_err(|e| format!("无法访问文件 {}: {}", path.display(), e))?;
    if !meta.is_file() {
        return Err(format!("不是普通文件: {}", path.display()));
    }
    if meta.len() > max_bytes {
        return Err(format!(
            "文件过大（{:.1} MB），超过上限 {:.0} MB，已拒绝打开以避免卡死",
            meta.len() as f64 / 1_048_576.0,
            max_bytes as f64 / 1_048_576.0
        ));
    }
    Ok(meta.len())
}

pub fn file_modified_ms(path: &Path) -> Option<u64> {
    let modified = fs::metadata(path).ok()?.modified().ok()?;
    let dur = modified.duration_since(UNIX_EPOCH).ok()?;
    Some(dur.as_millis() as u64)
}

/// Optimistic-concurrency guard: if the caller remembers the mtime it loaded
/// and the file on disk has since changed, refuse (unless forced) with a
/// machine-readable prefix the frontend turns into a confirm dialog.
pub fn check_not_externally_modified(
    target: &Path,
    expected_modified_ms: Option<u64>,
    force: bool,
) -> Result<(), String> {
    if force {
        return Ok(());
    }
    if let Some(expected) = expected_modified_ms {
        match file_modified_ms(target) {
            // The file we loaded has been deleted/moved since; recreating
            // it silently would undo that, so ask first.
            None => {
                return Err(
                    "EXTERNAL_MODIFIED: 该文件在打开后已被删除或移动，继续保存会重新创建它。"
                        .to_string(),
                );
            }
            // 2s tolerance for filesystems with coarse timestamps.
            Some(actual) if actual.abs_diff(expected) > 2000 => {
                return Err(
                    "EXTERNAL_MODIFIED: 该文件在打开后已被其他程序修改，继续保存会覆盖那些修改。"
                        .to_string(),
                );
            }
            _ => {}
        }
    }
    Ok(())
}

/// A temp file created with O_EXCL next to its final target; removed on drop
/// unless disarmed after a successful atomic replace.
pub struct TempFileGuard {
    pub path: PathBuf,
    armed: bool,
}

impl TempFileGuard {
    pub fn create_next_to(target: &Path, ext: &str) -> Result<(Self, File), String> {
        let dir = target
            .parent()
            .ok_or_else(|| "目标路径缺少父目录".to_string())?;
        if !dir.is_dir() {
            return Err(format!("目标文件夹不存在: {}", dir.display()));
        }
        for _ in 0..64 {
            let candidate = dir.join(format!(".liteoffice-{}-tmp.{}", random_token(), ext));
            match OpenOptions::new().write(true).create_new(true).open(&candidate) {
                Ok(file) => {
                    return Ok((
                        TempFileGuard {
                            path: candidate,
                            armed: true,
                        },
                        file,
                    ));
                }
                Err(e) if e.kind() == io::ErrorKind::AlreadyExists => continue,
                Err(e) => return Err(format!("创建临时文件失败: {}", e)),
            }
        }
        Err("创建临时文件失败：多次重名".to_string())
    }

    pub fn disarm(&mut self) {
        self.armed = false;
    }
}

impl Drop for TempFileGuard {
    fn drop(&mut self) {
        if self.armed {
            let _ = fs::remove_file(&self.path);
        }
    }
}

/// Create a fresh private directory under the system temp dir (O_EXCL style:
/// fails and retries on collision instead of reusing someone else's dir).
pub fn create_private_temp_dir(prefix: &str) -> Result<PathBuf, String> {
    let base = std::env::temp_dir();
    for _ in 0..64 {
        let candidate = base.join(format!("{}-{}-{}", prefix, std::process::id(), random_token()));
        match fs::create_dir(&candidate) {
            Ok(()) => {
                #[cfg(unix)]
                {
                    use std::os::unix::fs::PermissionsExt;
                    let _ = fs::set_permissions(&candidate, fs::Permissions::from_mode(0o700));
                }
                return Ok(candidate);
            }
            Err(e) if e.kind() == io::ErrorKind::AlreadyExists => continue,
            Err(e) => return Err(format!("创建临时目录失败: {}", e)),
        }
    }
    Err("创建临时目录失败：多次重名".to_string())
}

/// Best-effort removal of our stale conversion cache dirs (> 24h old).
pub fn cleanup_stale_temp_dirs(prefix: &str) {
    let base = std::env::temp_dir();
    let Ok(entries) = fs::read_dir(&base) else {
        return;
    };
    let cutoff = SystemTime::now() - Duration::from_secs(24 * 3600);
    for entry in entries.flatten() {
        let name = entry.file_name().to_string_lossy().into_owned();
        if !name.starts_with(prefix) {
            continue;
        }
        let stale = entry
            .metadata()
            .and_then(|m| m.modified())
            .map(|t| t < cutoff)
            .unwrap_or(false);
        if stale {
            let _ = fs::remove_dir_all(entry.path());
        }
    }
}

fn fsync_file(path: &Path) -> Result<(), String> {
    let file = OpenOptions::new()
        .write(true)
        .open(path)
        .map_err(|e| format!("打开临时文件失败: {}", e))?;
    file.sync_all()
        .map_err(|e| format!("同步临时文件到磁盘失败: {}", e))
}

fn fsync_parent_dir(path: &Path) {
    #[cfg(unix)]
    {
        if let Some(dir) = path.parent() {
            if let Ok(d) = File::open(dir) {
                let _ = d.sync_all();
            }
        }
    }
    #[cfg(not(unix))]
    let _ = path;
}

/// Atomically replace `target` with the fully-written temp file `tmp`.
/// Refuses symlink / directory targets, fsyncs before renaming, and keeps
/// the original as a randomly-named backup until the new file is in place;
/// on failure the backup path is reported instead of silently losing data.
pub fn atomic_replace(tmp: &Path, target: &Path) -> Result<Option<String>, String> {
    if let Ok(meta) = fs::symlink_metadata(target) {
        if meta.file_type().is_symlink() {
            return Err(format!(
                "目标是符号链接，已拒绝覆盖以免破坏链接指向: {}（请另存为普通文件）",
                target.display()
            ));
        }
        if meta.is_dir() {
            return Err(format!("目标是文件夹，不能保存为文件: {}", target.display()));
        }
    }
    fsync_file(tmp)?;

    if target.exists() {
        let dir = target.parent().ok_or_else(|| "目标路径缺少父目录".to_string())?;
        let mut backup = dir.join(format!(".liteoffice-{}-bak", random_token()));
        while backup.exists() {
            backup = dir.join(format!(".liteoffice-{}-bak", random_token()));
        }
        fs::rename(target, &backup).map_err(|e| {
            format!(
                "无法替换目标文件（可能正被其他程序占用）: {}（{}）",
                target.display(),
                e
            )
        })?;
        if let Err(e) = fs::rename(tmp, target) {
            return match fs::rename(&backup, target) {
                Ok(()) => Err(format!("写入目标文件失败，已恢复原文件: {}", e)),
                Err(restore_err) => Err(format!(
                    "写入目标文件失败（{}），且恢复原文件也失败（{}）。原文件备份保留在: {}",
                    e,
                    restore_err,
                    backup.display()
                )),
            };
        }
        fsync_parent_dir(target);
        if let Err(e) = fs::remove_file(&backup) {
            // The save itself succeeded; surface the leftover backup instead
            // of silently littering the user's folder.
            return Ok(Some(format!(
                "文件已保存，但清理临时备份失败（{}），可手动删除: {}",
                e,
                backup.display()
            )));
        }
        return Ok(None);
    }
    fs::rename(tmp, target).map_err(|e| format!("保存文件失败: {}", e))?;
    fsync_parent_dir(target);
    Ok(None)
}

/// Read at most `limit` bytes; error (not silent truncation) if there is more.
pub fn read_limited<R: Read>(reader: R, limit: u64, what: &str) -> Result<Vec<u8>, String> {
    let mut buf = Vec::new();
    reader
        .take(limit.saturating_add(1))
        .read_to_end(&mut buf)
        .map_err(|e| format!("读取{}失败: {}", what, e))?;
    if buf.len() as u64 > limit {
        return Err(format!(
            "{}过大，超过上限 {:.0} MB，已拒绝处理",
            what,
            limit as f64 / 1_048_576.0
        ));
    }
    Ok(buf)
}

#[derive(Debug, Clone)]
pub struct ZipEntryInfo {
    pub name: String,
    #[allow(dead_code)] // kept for callers/diagnostics
    pub size: u64,
}

/// Validate an OOXML zip package before parsing it: entry-count / size caps,
/// duplicate names, encrypted entries and path-traversal names are rejected.
/// Returns the entry list so callers can inspect parts (macros etc.).
pub fn validate_zip_package(path: &Path) -> Result<Vec<ZipEntryInfo>, String> {
    let file = File::open(path).map_err(|e| format!("打开压缩包失败: {}", e))?;
    let mut archive =
        zip::ZipArchive::new(file).map_err(|e| format!("无效的压缩包结构: {}", e))?;
    if archive.len() > MAX_ZIP_ENTRIES {
        return Err(format!(
            "压缩包条目过多（{} 个），超过上限 {}，已拒绝打开",
            archive.len(),
            MAX_ZIP_ENTRIES
        ));
    }
    let mut seen: HashSet<String> = HashSet::new();
    let mut total: u64 = 0;
    let mut infos = Vec::with_capacity(archive.len());
    for i in 0..archive.len() {
        let entry = archive
            .by_index(i)
            .map_err(|e| format!("读取压缩条目失败: {}", e))?;
        let name = entry.name().to_string();
        if name.contains('\\') || name.starts_with('/') || name.split('/').any(|p| p == "..") {
            return Err(format!("压缩包包含不安全的条目路径: {}", name));
        }
        if !seen.insert(name.to_ascii_lowercase()) {
            return Err(format!("压缩包包含重复条目: {}", name));
        }
        if entry.encrypted() {
            return Err("该文件已加密，LiteOffice 无法打开加密文档".to_string());
        }
        if entry.size() > MAX_ZIP_ENTRY_BYTES {
            return Err(format!("压缩包条目 {} 解压后过大，已拒绝打开", name));
        }
        total = total
            .checked_add(entry.size())
            .ok_or_else(|| "压缩包大小溢出".to_string())?;
        if total > MAX_ZIP_TOTAL_UNCOMPRESSED {
            return Err("压缩包解压后总大小超过上限，已拒绝打开".to_string());
        }
        infos.push(ZipEntryInfo {
            name: name.clone(),
            size: entry.size(),
        });
        drop(entry);
        // Declared sizes can lie; actually decompress (discarding) so a
        // crafted header cannot smuggle a zip bomb past the caps into the
        // downstream parsers (umya / docx-preview), which trust the stream.
        let mut entry = archive
            .by_index(i)
            .map_err(|e| format!("读取压缩条目失败: {}", e))?;
        let actual = io::copy(
            &mut entry.by_ref().take(MAX_ZIP_ENTRY_BYTES + 1),
            &mut io::sink(),
        )
        .map_err(|e| format!("解压条目 {} 失败: {}", name, e))?;
        if actual > MAX_ZIP_ENTRY_BYTES {
            return Err(format!("压缩包条目 {} 解压后过大，已拒绝打开", name));
        }
        if actual != infos.last().map(|e| e.size).unwrap_or(0) {
            // Header/stream mismatch: recount the total with the real size.
            total = total
                .saturating_sub(infos.last().map(|e| e.size).unwrap_or(0))
                .saturating_add(actual);
            if total > MAX_ZIP_TOTAL_UNCOMPRESSED {
                return Err("压缩包解压后总大小超过上限，已拒绝打开".to_string());
            }
            if let Some(info) = infos.last_mut() {
                info.size = actual;
            }
        }
    }
    Ok(infos)
}

/// Strip characters that are illegal in XML 1.0 (keeps \t \n \r).
/// Returns (cleaned, removed_count).
pub fn sanitize_xml_text(input: &str) -> (String, usize) {
    let mut removed = 0usize;
    let cleaned: String = input
        .chars()
        .filter(|&c| {
            let ok = c == '\t'
                || c == '\n'
                || c == '\r'
                || ('\u{20}'..='\u{D7FF}').contains(&c)
                || ('\u{E000}'..='\u{FFFD}').contains(&c)
                || c > '\u{FFFF}';
            if !ok {
                removed += 1;
            }
            ok
        })
        .collect();
    (cleaned, removed)
}

/// CSV / spreadsheet formula-injection guard for exported text cells.
/// Prefixes a single quote when the value could be interpreted as a formula
/// by Excel/Sheets, while leaving plain numbers (e.g. "-5", "+3.14") alone.
pub fn escape_csv_cell(value: &str) -> String {
    let trimmed = value.trim_start_matches([' ', '\t', '\u{feff}', '\u{00a0}']);
    let dangerous = matches!(trimmed.chars().next(), Some('=' | '+' | '-' | '@' | '|' | '%'))
        || value.starts_with('\t')
        || value.starts_with('\r');
    if !dangerous {
        return value.to_string();
    }
    if trimmed.parse::<f64>().is_ok() {
        return value.to_string();
    }
    format!("'{}", value)
}

/// True when a text cell must be forced to string type so spreadsheet apps
/// do not reinterpret it as a formula.
pub fn looks_like_formula_text(value: &str) -> bool {
    let trimmed = value.trim_start_matches([' ', '\t', '\u{feff}', '\u{00a0}']);
    matches!(trimmed.chars().next(), Some('=' | '+' | '-' | '@'))
        && trimmed.parse::<f64>().is_err()
}

pub struct CommandOutput {
    pub success: bool,
    pub code: Option<i32>,
    pub stdout: Vec<u8>,
    pub stderr: Vec<u8>,
}

fn kill_process_tree(child: &mut Child) {
    #[cfg(target_os = "windows")]
    {
        use std::os::windows::process::CommandExt;
        const CREATE_NO_WINDOW: u32 = 0x0800_0000;
        let taskkill = windows_system32().join("taskkill.exe");
        let _ = Command::new(taskkill)
            .args(["/PID", &child.id().to_string(), "/T", "/F"])
            .creation_flags(CREATE_NO_WINDOW)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .status();
    }
    let _ = child.kill();
    let _ = child.wait();
}

/// Run a command capturing output, with a hard timeout that kills the whole
/// process tree. Reader threads prevent pipe-buffer deadlocks.
pub fn run_with_timeout(mut cmd: Command, timeout: Duration) -> Result<CommandOutput, String> {
    cmd.stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped());
    let mut child = cmd.spawn().map_err(|e| format!("启动外部程序失败: {}", e))?;

    // Reader results come back over channels so we can bound the wait: a
    // detached grandchild (e.g. a COM server) can inherit the pipes and
    // keep them open long after the direct child exits, and an unbounded
    // join would hang the command past its timeout.
    let (out_tx, out_rx) = std::sync::mpsc::channel::<Vec<u8>>();
    let mut out_pipe = child.stdout.take();
    std::thread::spawn(move || {
        let mut buf = Vec::new();
        if let Some(pipe) = out_pipe.as_mut() {
            let _ = pipe.take(8 * 1024 * 1024).read_to_end(&mut buf);
        }
        let _ = out_tx.send(buf);
    });
    let (err_tx, err_rx) = std::sync::mpsc::channel::<Vec<u8>>();
    let mut err_pipe = child.stderr.take();
    std::thread::spawn(move || {
        let mut buf = Vec::new();
        if let Some(pipe) = err_pipe.as_mut() {
            let _ = pipe.take(1024 * 1024).read_to_end(&mut buf);
        }
        let _ = err_tx.send(buf);
    });
    let collect = |rx: std::sync::mpsc::Receiver<Vec<u8>>| {
        rx.recv_timeout(Duration::from_secs(2)).unwrap_or_default()
    };

    let deadline = Instant::now() + timeout;
    let status = loop {
        match child.try_wait() {
            Ok(Some(status)) => break status,
            Ok(None) => {
                if Instant::now() >= deadline {
                    kill_process_tree(&mut child);
                    let _ = collect(out_rx);
                    let _ = collect(err_rx);
                    return Err(format!(
                        "外部程序运行超时（{} 秒），已终止",
                        timeout.as_secs()
                    ));
                }
                std::thread::sleep(Duration::from_millis(50));
            }
            Err(e) => {
                kill_process_tree(&mut child);
                return Err(format!("等待外部程序失败: {}", e));
            }
        }
    };
    let stdout = collect(out_rx);
    let stderr = collect(err_rx);
    Ok(CommandOutput {
        success: status.success(),
        code: status.code(),
        stdout,
        stderr,
    })
}

pub fn windows_system32() -> PathBuf {
    let root = std::env::var("SystemRoot").unwrap_or_else(|_| r"C:\Windows".to_string());
    PathBuf::from(root).join("System32")
}

/// Absolute PowerShell path — never resolved through PATH (DLL/EXE planting).
pub fn powershell_path() -> PathBuf {
    windows_system32()
        .join("WindowsPowerShell")
        .join("v1.0")
        .join("powershell.exe")
}

/// Absolute LibreOffice candidates — never resolved through PATH.
pub fn soffice_candidates() -> Vec<PathBuf> {
    let mut candidates = Vec::new();
    #[cfg(target_os = "windows")]
    {
        for var in ["ProgramFiles", "ProgramFiles(x86)"] {
            if let Ok(base) = std::env::var(var) {
                candidates.push(
                    PathBuf::from(base)
                        .join("LibreOffice")
                        .join("program")
                        .join("soffice.exe"),
                );
            }
        }
        candidates.push(PathBuf::from(r"C:\Program Files\LibreOffice\program\soffice.exe"));
        candidates.push(PathBuf::from(
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ));
    }
    #[cfg(not(target_os = "windows"))]
    {
        candidates.push(PathBuf::from("/usr/bin/soffice"));
        candidates.push(PathBuf::from("/usr/lib/libreoffice/program/soffice"));
        candidates.push(PathBuf::from("/opt/libreoffice/program/soffice"));
        candidates.push(PathBuf::from(
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        ));
    }
    candidates
}

/// Run a blocking closure on Tauri's blocking pool so heavy file work never
/// stalls the UI thread / async runtime.
pub async fn run_blocking<T, F>(work: F) -> Result<T, String>
where
    T: Send + 'static,
    F: FnOnce() -> Result<T, String> + Send + 'static,
{
    tauri::async_runtime::spawn_blocking(work)
        .await
        .map_err(|e| format!("后台任务执行失败: {}", e))?
}

static SYSTEM_FONTS_CACHE: OnceLock<Vec<SystemFontItem>> = OnceLock::new();

#[derive(Debug, Deserialize)]
struct PsFontRow {
    label: String,
    family: String,
}

fn fallback_system_fonts() -> Vec<SystemFontItem> {
    [
        ("宋体", "宋体", r#""宋体", "SimSun", serif"#),
        ("等线", "等线", r#""等线", "DengXian", "Microsoft YaHei", sans-serif"#),
        ("微软雅黑", "微软雅黑", r#""微软雅黑", "Microsoft YaHei", sans-serif"#),
        ("黑体", "黑体", r#""黑体", "SimHei", sans-serif"#),
        ("楷体", "楷体", r#""楷体", "KaiTi", serif"#),
        ("仿宋", "仿宋", r#""仿宋", "FangSong", "SimSun", serif"#),
        ("Calibri", "Calibri", r#""Calibri", "Segoe UI", sans-serif"#),
        ("Arial", "Arial", r#""Arial", sans-serif"#),
        ("Times New Roman", "Times New Roman", r#""Times New Roman", "SimSun", serif"#),
        ("Consolas", "Consolas", r#""Consolas", monospace"#),
        ("Georgia", "Georgia", r#""Georgia", serif"#),
    ]
    .iter()
    .map(|&(label, family, css)| SystemFontItem {
        label: label.to_string(),
        family: family.to_string(),
        css_family: css.to_string(),
    })
    .collect()
}

fn build_css_family(label: &str, english: &str) -> String {
    let l = label.replace('"', "");
    let e = english.replace('"', "");
    let is_serif = l.contains('宋') || l.contains('楷') || e.eq_ignore_ascii_case("Times New Roman") || e.eq_ignore_ascii_case("Georgia");
    let fb = if is_serif { "serif" } else { "sans-serif" };
    if l.eq_ignore_ascii_case(&e) || e.is_empty() {
        format!("\"{}\", {}", l, fb)
    } else {
        format!("\"{}\", \"{}\", {}", l, e, fb)
    }
}

pub fn list_system_fonts_inner() -> Vec<SystemFontItem> {
    SYSTEM_FONTS_CACHE
        .get_or_init(|| {
            #[cfg(target_os = "windows")]
            {
                use std::os::windows::process::CommandExt;
                const CREATE_NO_WINDOW: u32 = 0x0800_0000;
                let script = concat!(
                    "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; ",
                    "$ErrorActionPreference = 'Stop'; ",
                    "Add-Type -AssemblyName System.Drawing; ",
                    "$fc = New-Object System.Drawing.Text.InstalledFontCollection; ",
                    "$list = foreach ($f in $fc.Families) { ",
                    "$en = $f.Name; $zh = $f.GetName(2052); ",
                    "if ([string]::IsNullOrWhiteSpace($zh)) { $zh = $en }; ",
                    "[PSCustomObject]@{ label = $zh; family = $en } ",
                    "}; ",
                    "@($list) | Sort-Object label -Unique | ConvertTo-Json -Compress"
                );
                let mut cmd = Command::new(powershell_path());
                cmd.args(["-NoProfile", "-NonInteractive", "-Command", script])
                    .creation_flags(CREATE_NO_WINDOW);
                if let Ok(out) = run_with_timeout(cmd, Duration::from_secs(10)) {
                    if out.success {
                        let txt = String::from_utf8_lossy(&out.stdout)
                            .trim_start_matches('\u{feff}')
                            .trim()
                            .to_string();
                        if let Ok(rows) = serde_json::from_str::<Vec<PsFontRow>>(&txt) {
                            let mut seen = HashSet::new();
                            let mut items = Vec::with_capacity(rows.len());
                            for r in rows {
                                let label = r.label.trim().to_string();
                                if label.is_empty() || !seen.insert(label.to_ascii_lowercase()) {
                                    continue;
                                }
                                let en = r.family.trim().to_string();
                                let css = build_css_family(&label, &en);
                                items.push(SystemFontItem {
                                    label: label.clone(),
                                    family: label,
                                    css_family: css,
                                });
                            }
                            if !items.is_empty() {
                                return items;
                            }
                        }
                    }
                }
            }
            fallback_system_fonts()
        })
        .clone()
}

#[tauri::command]
pub async fn list_system_fonts() -> Result<Vec<SystemFontItem>, String> {
    run_blocking(|| Ok(list_system_fonts_inner())).await
}

const SUPPORTED_RECENT_EXTS: &[&str] = &[
    "xlsx", "xlsm", "xls", "csv", "docx", "doc", "pptx", "ppt", "md", "markdown",
];

pub fn filter_existing_paths_inner(paths: Vec<String>) -> Vec<String> {
    paths
        .into_iter()
        .take(64)
        .filter(|raw| {
            validate_path_with_ext(raw, SUPPORTED_RECENT_EXTS)
                .map(|p| p.is_file())
                .unwrap_or(false)
        })
        .collect()
}

#[tauri::command]
pub async fn filter_existing_paths(paths: Vec<String>) -> Result<Vec<String>, String> {
    run_blocking(move || Ok(filter_existing_paths_inner(paths))).await
}

/// Unique temp dir for tests (parallel-safe, unlike fixed names).
#[cfg(test)]
pub fn unique_test_dir(tag: &str) -> PathBuf {
    let dir = std::env::temp_dir().join(format!(
        "liteoffice-test-{}-{}-{}",
        tag,
        std::process::id(),
        random_token()
    ));
    fs::create_dir_all(&dir).expect("create test dir");
    dir
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rejects_unc_and_device_paths() {
        assert!(validate_path(r"\\server\share\a.xlsx").is_err());
        assert!(validate_path("//server/share/a.xlsx").is_err());
        assert!(validate_path(r"\\.\C:\a.xlsx").is_err());
        assert!(validate_path(r"\\?\C:\a.xlsx").is_err());
        assert!(validate_path("relative/a.xlsx").is_err());
        assert!(validate_path("C:relative.xlsx").is_err());
    }

    fn test_root(sub: &str) -> String {
        #[cfg(target_os = "windows")]
        {
            if sub.is_empty() {
                "C:/".to_string()
            } else {
                format!("C:/{}", sub.trim_start_matches('/'))
            }
        }
        #[cfg(not(target_os = "windows"))]
        {
            if sub.is_empty() {
                "/".to_string()
            } else {
                format!("/{}", sub.trim_start_matches('/'))
            }
        }
    }

    #[test]
    fn rejects_reserved_and_ads_names() {
        assert!(validate_path(&test_root("tmp/CON.xlsx")).is_err());
        assert!(validate_path(&test_root("tmp/a.xlsx:hidden")).is_err());
        assert!(validate_path(&test_root("tmp/name. /a.xlsx")).is_err());
        assert!(validate_path(&test_root("tmp/ok file.xlsx")).is_ok());
        #[cfg(target_os = "windows")]
        assert!(validate_path("/tmp/no-drive.xlsx").is_err());
    }

    #[test]
    fn extension_whitelist() {
        assert!(validate_path_with_ext(&test_root("tmp/a.XLSX"), &["xlsx"]).is_ok());
        assert!(validate_path_with_ext(&test_root("tmp/a.exe"), &["xlsx"]).is_err());
        assert!(validate_path_with_ext(&test_root("tmp/noext"), &["xlsx"]).is_err());
    }

    #[test]
    fn csv_escape_only_dangerous() {
        assert_eq!(escape_csv_cell("=SUM(A1)"), "'=SUM(A1)");
        assert_eq!(escape_csv_cell("@cmd"), "'@cmd");
        assert_eq!(escape_csv_cell("-5"), "-5");
        assert_eq!(escape_csv_cell("+3.14"), "+3.14");
        assert_eq!(escape_csv_cell("普通文本"), "普通文本");
        assert_eq!(escape_csv_cell("\t=1+1"), "'\t=1+1");
    }

    #[test]
    fn sanitize_removes_control_chars() {
        let (clean, removed) = sanitize_xml_text("a\u{0}b\u{8}c\td\ne");
        assert_eq!(clean, "abc\td\ne");
        assert_eq!(removed, 2);
    }

    #[test]
    fn atomic_replace_refuses_symlink_and_dir() {
        let dir = unique_test_dir("atomic");
        let tmp = dir.join("tmp.bin");
        fs::write(&tmp, b"new").unwrap();
        assert!(atomic_replace(&tmp, &dir).is_err());
        #[cfg(unix)]
        {
            let real = dir.join("real.bin");
            fs::write(&real, b"old").unwrap();
            let link = dir.join("link.bin");
            std::os::unix::fs::symlink(&real, &link).unwrap();
            assert!(atomic_replace(&tmp, &link).is_err());
            assert_eq!(fs::read(&real).unwrap(), b"old");
        }
        let target = dir.join("out.bin");
        fs::write(&target, b"old").unwrap();
        atomic_replace(&tmp, &target).unwrap();
        assert_eq!(fs::read(&target).unwrap(), b"new");
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn parent_dir_clamps_at_root() {
        // ".." at the root clamps like the OS instead of erroring (Unix) or
        // stripping the drive root into a drive-relative path (Windows).
        let expected_cn = PathBuf::from(test_root("tmp/中文 文件.xlsx"));
        let expected_a = PathBuf::from(test_root("tmp/a.xlsx"));
        assert_eq!(
            validate_path(&test_root("tmp/../tmp/中文 文件.xlsx")).unwrap(),
            expected_cn
        );
        assert_eq!(validate_path(&test_root("../tmp/a.xlsx")).unwrap(), expected_a);
        assert!(validate_path(&test_root("tmp/报表 2026.xlsx")).is_ok());
    }

    #[test]
    fn read_limited_errors_instead_of_truncating() {
        assert!(read_limited(&b"12345"[..], 4, "测试").is_err());
        assert_eq!(read_limited(&b"1234"[..], 4, "测试").unwrap().len(), 4);
    }

    #[test]
    fn list_system_fonts_returns_valid_entries() {
        let fonts = list_system_fonts_inner();
        assert!(!fonts.is_empty());
        assert!(fonts.iter().all(|f| !f.family.is_empty() && !f.css_family.is_empty()));
    }

    #[test]
    fn filter_existing_paths_keeps_only_existing_supported_files() {
        let dir = unique_test_dir("recent_filter");
        let existing_xlsx = dir.join("ok.xlsx");
        let existing_docx = dir.join("doc.docx");
        let existing_exe = dir.join("bad.exe");
        let missing_xlsx = dir.join("missing.xlsx");
        fs::write(&existing_xlsx, b"x").unwrap();
        fs::write(&existing_docx, b"d").unwrap();
        fs::write(&existing_exe, b"e").unwrap();

        let input = vec![
            existing_xlsx.to_string_lossy().into_owned(),
            missing_xlsx.to_string_lossy().into_owned(),
            existing_docx.to_string_lossy().into_owned(),
            existing_exe.to_string_lossy().into_owned(),
            r"\\server\share\net.xlsx".to_string(),
        ];
        let out = filter_existing_paths_inner(input);
        assert_eq!(
            out,
            vec![
                existing_xlsx.to_string_lossy().into_owned(),
                existing_docx.to_string_lossy().into_owned(),
            ]
        );
        let _ = fs::remove_dir_all(&dir);
    }
}
