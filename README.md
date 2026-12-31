# LiteOffice

基于 **Rust + Tauri v2 + Vue 3** 的轻量本地日常办公工具，专注快速打开、查看、轻量编辑与直接连接 Windows 打印机打印。

## 核心特性

- **无边框一体化标题栏**：隐藏系统原生标题栏，窗口拖拽、双击最大化与最小化/最大化/关闭按钮融入顶栏。
- **支持 9 种常用格式**：
  - `.xlsx` / `.xlsm`：原生读写与保留公式/基础样式，支持列宽拖拽、双击自适应列宽、基础格式设置、增删行列、撤销重做、查找定位与多 Sheet；`.xlsm` 不执行宏，保存时另存为 `.xlsx` 并移除宏。
  - `.xls`：原生读取多工作表，编辑保存时引导另存为 `.xlsx`。
  - `.csv`：自动识别 UTF-8 / UTF-16 / GBK 编码；无法识别的字节会给出提示；「另存为」支持与 `.xlsx` 互转（保存列宽建议转为 `.xlsx`）。
  - `.docx`：一体化分页阅读与原位安全改字（`docx-preview`，复杂排版可能与 Word 有差异；文件超过 32 MB 时自动降级段落列表以节省内存），阅读中单击段落即可就地修改文字节点（尽量保留原页眉页脚、样式与图片；宏、失效数字签名与危险外部引用会在保存时移除），并内置左侧文档导航视图（多级目录大纲、全文查找与已修改定位）。
  - `.doc`：优先通过本机 LibreOffice / Word / WPS 转换加载（转换时禁用宏与外部链接更新），未安装时自动降级为 Rust 内置 OLE2/CFB 纯文本提取。
  - `.pptx`：支持新建空白演示文稿、查看、轻量编辑、标准 `.pptx` 原生保存与全屏幻灯片放映（`F5` / `Shift+F5`），包含多版式新增/拖拽排序页、文本框/几何形状/图片/表格/备注编辑、颜色边框与每页一纸打印；外部复杂 `.pptx` 保存时默认引导另存为以保护原稿母版与动画。
  - `.ppt`：优先通过本机 LibreOffice / PowerPoint / WPS 转换加载（转换时禁用宏），支持查看、全屏放映与编辑，保存时引导另存为 `.pptx`；未安装转换引擎时明确提示无法打开。
  - `.md` / `.markdown`：支持阅读 & 打印、分栏编辑、源码编辑三种模式，内置目录大纲跳转、缩放、GFM 表格/代码块安全净化渲染（`marked` + `DOMPurify`）、UTF-8 / UTF-16 / GBK 自动识别与原换行符保留，并支持 Windows 默认打开软件接管。
- **打印机集成与实时打印预览**：内置所见即所得打印预览（实时模拟 A4/A5/A3/Letter 纸张分页、纵横方向、页边距、页码范围筛选、PPT 备注打印与 Excel 横向溢出预警），查询 Windows 本机已连接打印机与默认打印机状态，调用系统打印对话框输出。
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

- **客户端免令牌更新**：启动后延迟静默检查 GitHub Releases 的 `https://github.com/qianxiaer/lite-office/releases/latest/download/latest.json`。点击状态栏版本号即可查看更新日志并一键下载校验、原地热替换重启（若安装目录不可写，则自动引导改用 NSIS 安装包更新）。资产与 `SHA256SUMS.txt` 必须同源且 URL 精确绑定目标 Tag 与文件名，便携版与安装包都强制 SHA-256 + PE 版本校验、只升不降；下载由后端会话持有暂存路径与哈希，前端应用更新时只传会话 ID。
- **GitHub 自动发版**：推送 `v*` Tag 后，`.github/workflows/release.yml` 在 `windows-latest` 上构建绿色单文件与 NSIS 安装包，精确匹配 `LiteOffice_<版本>_x64-setup.exe` 并校验两者 PE 版本，生成 `latest.json` + `SHA256SUMS.txt` 后发布 GitHub Release（资产：`lite-office.exe`、setup、`SHA256SUMS.txt`、`latest.json`）。禁止重跑旧 Tag 降级 `latest`：workflow 会拒绝发布低于现有最新 Release 的版本。`.github/workflows/ci.yml` 在 push/PR 时跑前端构建与 Rust 测试/检查；本机可通过 `npm run release:tag -- -Version <版本>` 同步版本号、打标并推送到 `origin` 触发发版。

## 常用快捷键

- `Ctrl+O`：打开文件
- `Ctrl+S`：保存
- `Ctrl+Shift+S`：另存为
- `Ctrl+P`：打开打印设置
- `Ctrl+F`：表格 / Word 文档内查找与导航定位
- `Ctrl+Z` / `Ctrl+Y`：表格 / 演示文稿撤销 / 重做
- `F5` / `Shift+F5`：演示文稿从头放映 / 从当前页放映（`B` 黑屏、`W` 白屏、`L` 激光笔、`Esc` 退出）
