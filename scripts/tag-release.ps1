param(
  [Parameter(Mandatory = $true)]
  [string]$Version,
  [switch]$DryRun,
  [switch]$NoPush
)

$ErrorActionPreference = "Stop"

# 1. 校验版本号格式（支持 3 段或 4 段纯数字，不含 v 前缀）
$CleanVersion = $Version.Trim().TrimStart('v')
if ($CleanVersion -notmatch '^[0-9]+\.[0-9]+\.[0-9]+(\.[0-9]+)?$') {
  throw "版本号格式无效: '$Version'（示例: 0.1.1 或 1.0.0）"
}
$Tag = "v$CleanVersion"

function Parse-VersionTuple([string]$v) {
  $parts = $v.Trim().TrimStart('v').Split('.')
  $nums = @(0L, 0L, 0L, 0L)
  for ($i = 0; $i -lt $parts.Length -and $i -lt 4; $i++) {
    $nums[$i] = [long]$parts[$i]
  }
  return ,$nums
}

function Compare-VersionTuple([long[]]$a, [long[]]$b) {
  for ($i = 0; $i -lt 4; $i++) {
    if ($a[$i] -lt $b[$i]) { return -1 }
    if ($a[$i] -gt $b[$i]) { return 1 }
  }
  return 0
}

function Write-Utf8NoBom([string]$Path, [string]$Content) {
  $enc = New-Object System.Text.UTF8Encoding($false)
  [System.IO.File]::WriteAllText($Path, $Content, $enc)
}

function Read-Utf8([string]$Path) {
  return [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
}

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
Set-Location $RepoRoot

# 2. 检查当前分支与工作区状态
$branch = (git rev-parse --abbrev-ref HEAD).Trim()
if ($LASTEXITCODE -ne 0) { throw "获取当前 Git 分支失败" }
if ($branch -ne "main") {
  throw "当前分支为 '$branch'，发版必须在 'main' 分支执行"
}

$dirty = git status --porcelain
if ($LASTEXITCODE -ne 0) { throw "检查工作区状态失败" }
if ($dirty) {
  throw "工作区存在未提交改动，请先提交或清理后再打标发版:`n$($dirty -join "`n")"
}

# 3. 检查本地/远端同名 Tag
$localTag = git tag -l $Tag
if ($localTag -eq $Tag) {
  throw "本地已存在 Tag '$Tag'"
}
$remoteTag = git ls-remote --tags origin "refs/tags/$Tag"
if ($LASTEXITCODE -ne 0) {
  throw "查询远端 Tag 失败，请检查网络连接或 Git 凭证"
}
if ($remoteTag) {
  throw "远端 origin 已存在 Tag '$Tag'"
}

# 4. 检查版本递增
$pkgPath = Join-Path $RepoRoot "package.json"
$pkgLockPath = Join-Path $RepoRoot "package-lock.json"
$cargoPath = Join-Path $RepoRoot "src-tauri\Cargo.toml"
$cargoLockPath = Join-Path $RepoRoot "src-tauri\Cargo.lock"
$tauriConfPath = Join-Path $RepoRoot "src-tauri\tauri.conf.json"
$changelogPath = Join-Path $RepoRoot "CHANGELOG.md"

$pkgRaw = Read-Utf8 $pkgPath
$pkgObj = $pkgRaw | ConvertFrom-Json
$currentVersion = [string]$pkgObj.version

if ((Compare-VersionTuple (Parse-VersionTuple $CleanVersion) (Parse-VersionTuple $currentVersion)) -le 0) {
  throw "新版本 '$CleanVersion' 必须严格高于当前版本 '$currentVersion'"
}

Write-Host "准备发布: $currentVersion -> $CleanVersion (Tag: $Tag)" -ForegroundColor Cyan

# 检查 CHANGELOG.md
if (Test-Path $changelogPath) {
  $changelog = Read-Utf8 $changelogPath
  if ($changelog -notmatch "(?m)^##\s+$([regex]::Escape($Tag))\b") {
    Write-Warning "CHANGELOG.md 中未找到 '## $Tag' 章节，服务器发版将使用默认更新说明。"
  }
} else {
  Write-Warning "未找到 CHANGELOG.md，服务器发版将使用默认更新说明。"
}

# 5. 计算各文件替换内容（保留原换行风格，UTF-8 无 BOM）
$newPkg = [regex]::Replace($pkgRaw, '("version"\s*:\s*")[^"]+(")', "`${1}$CleanVersion`${2}", 1)

$pkgLockRaw = if (Test-Path $pkgLockPath) { Read-Utf8 $pkgLockPath } else { $null }
$newPkgLock = $null
if ($null -ne $pkgLockRaw) {
  # 仅更新顶层 version 与 packages[""].version
  $tmp = [regex]::Replace($pkgLockRaw, '("name"\s*:\s*"lite-office"\s*,\s*"version"\s*:\s*")[^"]+(")', "`${1}$CleanVersion`${2}", 2)
  $newPkgLock = $tmp
}

$tauriRaw = Read-Utf8 $tauriConfPath
$newTauri = [regex]::Replace($tauriRaw, '("version"\s*:\s*")[^"]+(")', "`${1}$CleanVersion`${2}", 1)

$cargoRaw = Read-Utf8 $cargoPath
$newCargo = [regex]::Replace($cargoRaw, '(?ms)(^\[package\].*?^version\s*=\s*")[^"]+(")', "`${1}$CleanVersion`${2}", 1)

$cargoLockRaw = if (Test-Path $cargoLockPath) { Read-Utf8 $cargoLockPath } else { $null }
$newCargoLock = $null
if ($null -ne $cargoLockRaw) {
  $newCargoLock = [regex]::Replace(
    $cargoLockRaw,
    '(?ms)(^\[\[package\]\]\r?\nname\s*=\s*"lite-office"\r?\nversion\s*=\s*")[^"]+(")',
    "`${1}$CleanVersion`${2}",
    1
  )
}

if ($DryRun) {
  Write-Host "[DryRun] 校验全部通过，未修改任何文件或 Git 状态。" -ForegroundColor Green
  Write-Host "[DryRun] 待同步文件："
  Write-Host "  - package.json ($currentVersion -> $CleanVersion)"
  if ($null -ne $newPkgLock) { Write-Host "  - package-lock.json ($currentVersion -> $CleanVersion)" }
  Write-Host "  - src-tauri/tauri.conf.json ($currentVersion -> $CleanVersion)"
  Write-Host "  - src-tauri/Cargo.toml ($currentVersion -> $CleanVersion)"
  if ($null -ne $newCargoLock) { Write-Host "  - src-tauri/Cargo.lock ($currentVersion -> $CleanVersion)" }
  Write-Host "[DryRun] 待执行操作：git commit -m 'release: 发布 $Tag' + git tag -a $Tag"
  if (-not $NoPush) {
    Write-Host "[DryRun] 待推送：git push origin main; git push origin $Tag"
  }
  exit 0
}

# 6. 写入文件（UTF-8 无 BOM）
Write-Utf8NoBom $pkgPath $newPkg
$filesToStage = @("package.json", "src-tauri/tauri.conf.json", "src-tauri/Cargo.toml")
if ($null -ne $newPkgLock -and $newPkgLock -ne $pkgLockRaw) {
  Write-Utf8NoBom $pkgLockPath $newPkgLock
  $filesToStage += "package-lock.json"
}
Write-Utf8NoBom $tauriConfPath $newTauri
Write-Utf8NoBom $cargoPath $newCargo
if ($null -ne $newCargoLock -and $newCargoLock -ne $cargoLockRaw) {
  Write-Utf8NoBom $cargoLockPath $newCargoLock
  $filesToStage += "src-tauri/Cargo.lock"
}

# 7. 提交并创建 Annotated Tag
git add -- $filesToStage
if ($LASTEXITCODE -ne 0) { throw "git add 失败" }

git commit -m "release: 发布 $Tag"
if ($LASTEXITCODE -ne 0) { throw "git commit 失败" }

git tag -a $Tag -m "LiteOffice $Tag"
if ($LASTEXITCODE -ne 0) { throw "git tag 失败" }

if ($NoPush) {
  Write-Host "已本地提交并打标 $Tag（已指定 -NoPush，未推送远端）。" -ForegroundColor Green
  exit 0
}

git push origin main
if ($LASTEXITCODE -ne 0) { throw "推送 main 分支失败" }

git push origin $Tag
if ($LASTEXITCODE -ne 0) { throw "推送 Tag $Tag 失败" }

Write-Host "已推送 main 与 $Tag 到 origin，Gitea 服务器将自动编译打包并发布到 /dl/personal/lite-office/latest.json。" -ForegroundColor Green
