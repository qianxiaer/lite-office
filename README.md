# LiteOffice

基于 **Rust + Tauri v2 + Vue 3** 的轻量本地日常办公工具，专注快速打开、查看、轻量编辑与直接连接 Windows 打印机打印。

## 核心特性

- **无边框一体化标题栏**：隐藏系统原生标题栏，窗口拖拽、双击最大化与最小化/最大化/关闭按钮融入顶栏。
- **支持 9 种常用格式**：
  - `.xlsx` / `.xlsm`：原生读写与保留公式/基础样式，支持列宽拖拽、双击自适应列宽、基础格式设置、增删行列、撤销重做、查找定位与多 Sheet；`.xlsm` 不执行宏，保存时另存为 `.xlsx` 并移除宏。
  - `.xls`：原生读取多工作表，编辑保存时引导另存为 `.xlsx`。
  - `.csv`：自动识别 UTF-8 / UTF-16 / GBK 编码；无法识别的字节会给出提示；「另存为」支持与 `.xlsx` 互转（保存列宽建议转为 `.xlsx`）。
  - `.docx`：分页预览与打印（`docx-preview`，复杂排版可能与 Word 有差异；文件超过 32 MB 时跳过预览以节省内存，仍可改字保存），并提供「安全改字」模式原位替换文字节点（尽量保留原页眉页脚、样式与图片；宏、失效数字签名与危险外部引用会在保存时移除）。
  - `.doc`：优先通过本机 LibreOffice / Word / WPS 转换加载（转换时禁用宏与外部链接更新），未安装时自动降级为 Rust 内置 OLE2/CFB 纯文本提取。
  - `.pptx`：只读查看与打印演示文稿（幻灯片近似版式渲染：文本/字号/颜色/图片/表格、缩略图列表、翻页与备注显示，每页一张纸打印；母版、主题与动画不还原，暂不支持编辑保存）。
  - `.ppt`：优先通过本机 LibreOffice / PowerPoint / WPS 转换加载（转换时禁用宏），未安装转换引擎时明确提示无法打开。
  - `.md` / `.markdown`：支持阅读 & 打印、分栏编辑、源码编辑三种模式，内置目录大纲跳转、缩放、GFM 表格/代码块安全净化渲染（`marked` + `DOMPurify`）、UTF-8 / UTF-16 / GBK 自动识别与原换行符保留，并支持 Windows 默认打开软件接管。
- **打印机集成**：查询 Windows 本机已连接打印机与默认打印机状态，支持纸张尺寸（A4/A5/A3/Letter）、纵横方向、页边距、Excel 网格线/行列标/适应一页宽设置，调用系统打印对话框输出。
- **默认打开软件入口**：免管理员权限注册当前用户（`HKCU`）文件关联与右键「打开方式」，一键跳转 Windows「默认应用」设置页。
- **安全与数据保护**：严格 CSP、命令层路径/扩展名校验、文件与解压大小上限、原子保存（临时文件 + 备份回滚）、截断/多表导出/外部修改保存前确认。

## 本地开发与构建

前置环境：Node.js、Rust（MSVC 工具链）、WebView2。

```bash
# 安装依赖
npm install

# 开发模式启动
npx tauri dev

# 运行 Rust 单元测试
cd src-tauri && cargo test

# 前端构建与 Release 打包（图标由 gen-icons 生成，tauri build 前会自动执行）
npm run build
npx tauri build --no-bundle
```

打包产物位于 `src-tauri/target/release/lite-office.exe`。

## 检查更新与自动发版

- **客户端免令牌更新（GitHub 主源 + Gitea 过渡兜底）**：启动后延迟静默检查，优先拉 GitHub Releases 的 `https://github.com/qianxiaer/lite-office/releases/latest/download/latest.json`，同时拉 Gitea 静态分发 `https://git.askzhao.site/dl/personal/lite-office/latest.json` 兜底，取版本更高者（同版本优先 GitHub）。点击状态栏版本号即可查看更新日志并一键下载校验、原地热替换重启（若安装目录不可写，则自动引导改用 NSIS 安装包更新）。资产与 `SHA256SUMS.txt` 必须同源且 URL 精确绑定目标 Tag 与文件名，便携版与安装包都强制 SHA-256 + PE 版本校验、只升不降；下载由后端会话持有暂存路径与哈希，前端应用更新时只传会话 ID。
- **老客户端过渡（重要）**：≤v0.1.4 的老客户端只认 Gitea 更新源。因此 v0.1.5 过渡版发版时必须**同时**发布到 GitHub Release 与 Gitea 静态分发（`latest.json` 指向 v0.1.5），老客户端才能收到并升到 v0.1.5，升完即自动切到 GitHub 主源。此后 Gitea 侧可冻结在 v0.1.5 不再更新，但**不要删除**静态分发，至少保留到老客户端基本升完；直接删 Gitea 会让未升级的老客户端永远收不到更新。
- **GitHub 自动发版**：推送 `v*` Tag 后，`.github/workflows/release.yml` 在 `windows-latest` 上构建绿色单文件与 NSIS 安装包，精确匹配 `LiteOffice_<版本>_x64-setup.exe` 并校验两者 PE 版本，生成 `latest.json` + `SHA256SUMS.txt` 后发布 GitHub Release（资产：`lite-office.exe`、setup、`SHA256SUMS.txt`、`latest.json`）。禁止重跑旧 Tag 降级 `latest`：workflow 会拒绝发布低于现有最新 Release 的版本。`.github/workflows/ci.yml` 在 push/PR 时跑前端构建与 Rust 测试/检查。
- **Gitea 发版（过渡期）**：`.gitea/workflows/release.yml` 保留，用于把过渡版同步到 Gitea 静态分发；本机打标脚本 `npm run release:tag -- -Version <版本>` 的推送目标需按当次发版渠道确认（GitHub / Gitea 双推过渡版时两边 Tag 都要推）。

## 常用快捷键

- `Ctrl+O`：打开文件
- `Ctrl+S`：保存
- `Ctrl+Shift+S`：另存为
- `Ctrl+P`：打开打印设置
- `Ctrl+F`：表格内查找
- `Ctrl+Z` / `Ctrl+Y`：表格撤销 / 重做

## 迁移说明（2026-12-28）

本仓库由自建 Gitea 迁移至 GitHub，仅迁移了文本文件快照：

- **二进制文件待补**：`src-tauri/icons/` 下图标与 `samples/` 下示例文档（docx/xlsx）尚未迁移，补齐前 Tauri 打包会因缺图标失败（可用 `npm run gen-icons` 重新生成图标）。
- **CI / 发版切换 GitHub**：`.github/workflows/{ci,release}.yml` 为 GitHub 侧流水线；客户端更新源已切 GitHub Releases 为主、Gitea 静态分发过渡兜底（见上「老客户端过渡」），Gitea 侧链路在老客户端升完前请勿停用或删除。
- 原 git 历史保留在 Gitea 备份中。
