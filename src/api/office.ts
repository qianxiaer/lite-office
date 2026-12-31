export type BorderLineStyle =
  | "thin"
  | "medium"
  | "thick"
  | "dashed"
  | "dotted"
  | "double";

export interface CellBorderSide {
  style: BorderLineStyle;
  color?: string | null;
}

export interface CellBorders {
  top?: CellBorderSide | null;
  right?: CellBorderSide | null;
  bottom?: CellBorderSide | null;
  left?: CellBorderSide | null;
}

export interface CellStyle {
  bold: boolean;
  italic: boolean;
  align?: "left" | "center" | "right" | null;
  v_align?: "top" | "middle" | "bottom" | null;
  wrap_text?: boolean;
  font_family?: string | null;
  font_size?: number | null;
  color?: string | null;
  bg_color?: string | null;
  borders?: CellBorders | null;
}

export interface CellEntry {
  row: number;
  col: number;
  value: string;
  formula?: string | null;
  style?: CellStyle | null;
  num_fmt?: string | null;
}

export interface MergeRange {
  start_row: number;
  start_col: number;
  end_row: number;
  end_col: number;
}

export interface SheetPageSetup {
  paper_size?: "A4" | "A5" | "A3" | "Letter" | null;
  orientation?: "portrait" | "landscape" | null;
  scale?: number | null;
  fit_to_page?: boolean;
  fit_to_width?: number | null;
  fit_to_height?: number | null;
  margin_left_mm?: number | null;
  margin_right_mm?: number | null;
  margin_top_mm?: number | null;
  margin_bottom_mm?: number | null;
  horizontal_centered?: boolean;
  vertical_centered?: boolean;
  grid_lines?: boolean | null;
  headings?: boolean | null;
  print_title_rows?: [number, number] | null;
}

export interface SheetData {
  name: string;
  rows: number;
  cols: number;
  col_widths: number[];
  row_heights?: number[];
  cells: CellEntry[];
  merges: MergeRange[];
  print_area?: MergeRange | null;
  page_setup?: SheetPageSetup | null;
  total_rows: number;
  truncated: boolean;
  total_cols?: number;
  truncated_cols?: boolean;
  cells_incomplete?: boolean;
  merges_incomplete?: boolean;
}

export interface SpreadsheetData {
  path: string | null;
  file_name: string;
  format: "xlsx" | "xls" | "csv";
  encoding?: string | null;
  sheets: SheetData[];
  read_only_original: boolean;
  notice?: string | null;
  file_modified_ms?: number | null;
  warnings?: string[];
  load_incomplete?: boolean;
  default_font_family?: string | null;
  default_font_size?: number | null;
  col_width_mdw?: number | null;
}

export interface SaveSpreadsheetRequest {
  target_path: string;
  source_path?: string | null;
  format: string;
  encoding?: string | null;
  sheets: SheetData[];
  preserve_original: boolean;
  allow_truncated?: boolean;
  allow_multi_sheet_csv?: boolean;
  expected_modified_ms?: number | null;
  force_overwrite?: boolean;
  load_incomplete?: boolean;
  default_font_family?: string | null;
  default_font_size?: number | null;
  col_width_mdw?: number | null;
}

export interface SaveResult {
  path: string;
  file_modified_ms?: number | null;
  warnings?: string[];
}

export interface DocxBlock {
  id: number;
  kind: "paragraph" | "table_cell";
  table_index?: number | null;
  row_index?: number | null;
  col_index?: number | null;
  text: string;
  style_hint?: string | null;
  outline_level?: number | null;
}

export interface WordDocumentData {
  path: string | null;
  file_name: string;
  source_format: "docx" | "doc";
  mode: "docx_native" | "doc_converted" | "doc_fallback" | "new_doc";
  notice?: string | null;
  docx_base64?: string | null;
  blocks: DocxBlock[];
  working_docx_path?: string | null;
  file_modified_ms?: number | null;
  warnings?: string[];
}

export interface InsertDocxBlock {
  text: string;
  heading_level?: number | null;
  font_family?: string | null;
  font_size?: number | null;
  bold?: boolean | null;
  italic?: boolean | null;
  underline?: boolean | null;
  color?: string | null;
  align?: "left" | "center" | "right" | "justify" | null;
}

export interface PatchBlockUpdate {
  id: number;
  text: string;
  font_family?: string | null;
  font_size?: number | null;
  bold?: boolean | null;
  italic?: boolean | null;
  underline?: boolean | null;
  color?: string | null;
  align?: "left" | "center" | "right" | "justify" | null;
  heading_level?: number | null;
  delete?: boolean;
  insert_after?: InsertDocxBlock[];
}

export interface CreateDocxBlock {
  text: string;
  is_heading: boolean;
  heading_level?: number | null;
  font_family?: string | null;
  font_size?: number | null;
  bold?: boolean | null;
  italic?: boolean | null;
  underline?: boolean | null;
  color?: string | null;
  align?: "left" | "center" | "right" | "justify" | null;
}

export interface SystemFontItem {
  label: string;
  family: string;
  css_family: string;
}

export interface PrinterInfo {
  name: string;
  is_default: boolean;
  status: string;
  driver_name?: string | null;
  port_name?: string | null;
}

export interface ExtensionAssociationStatus {
  ext: string;
  label: string;
  registered_to_current: boolean;
  registered_command?: string | null;
  current_default_prog_id?: string | null;
  is_default: boolean;
}

export interface AssociationSummary {
  exe_path: string;
  app_registered: boolean;
  items: ExtensionAssociationStatus[];
  warnings?: string[];
}

export interface PptRun {
  text: string;
  bold: boolean;
  italic: boolean;
  underline?: boolean;
  font_size?: number | null;
  color?: string | null;
  latin_font?: string | null;
  east_asian_font?: string | null;
}

export interface PptParagraph {
  runs: PptRun[];
  align?: string | null;
  level: number;
  line_spacing?: number | null;
  space_before_pt?: number | null;
  space_after_pt?: number | null;
}

export interface PptShape {
  kind: "text" | "image" | "table";
  x: number;
  y: number;
  w: number;
  h: number;
  paragraphs: PptParagraph[];
  image_data_uri?: string | null;
  table_rows: string[][];
  fill_color?: string | null;
  border_color?: string | null;
  border_width_pt?: number | null;
  shape_preset?: "rect" | "roundRect" | "ellipse" | null;
  wrap_none?: boolean;
  anchor?: string | null;
  inset_l?: number;
  inset_t?: number;
  inset_r?: number;
  inset_b?: number;
}

export interface PptSlide {
  shapes: PptShape[];
  notes?: string | null;
  background_color?: string | null;
}

export interface PptDocumentData {
  path: string | null;
  file_name: string;
  source_format: "pptx" | "ppt";
  mode: "pptx_native" | "ppt_converted" | "new_ppt";
  notice?: string | null;
  slide_width_emu: number;
  slide_height_emu: number;
  slides: PptSlide[];
  file_modified_ms?: number | null;
  warnings?: string[];
  is_liteoffice_native?: boolean;
  has_unsupported_features?: boolean;
  load_truncated?: boolean;
}

export interface SavePptxRequest {
  target_path: string;
  slide_width_emu: number;
  slide_height_emu: number;
  slides: PptSlide[];
  expected_modified_ms?: number | null;
  force_overwrite?: boolean;
}

export interface PptImageData {
  data_uri: string;
  width: number;
  height: number;
  mime: string;
}

export interface MarkdownDocumentData {
  path: string | null;
  file_name: string;
  content: string;
  encoding: string;
  line_ending: "CRLF" | "LF";
  file_modified_ms?: number | null;
  warnings?: string[];
}

export interface SaveMarkdownRequest {
  target_path: string;
  content: string;
  encoding?: string | null;
  line_ending?: "CRLF" | "LF" | null;
  expected_modified_ms?: number | null;
  force_overwrite?: boolean;
}

export type ExcelScaleMode = "fit-width" | "fit-page" | "fit-height" | "percent";

export interface PrintConfig {
  paperSize: "A4" | "A5" | "A3" | "Letter";
  orientation: "portrait" | "landscape";
  margin: "normal" | "narrow" | "wide" | "sheet";
  fitWidth: boolean;
  excelScaleMode?: ExcelScaleMode;
  excelScalePercent?: number;
  sheetMarginsMm?: {
    top: number;
    right: number;
    bottom: number;
    left: number;
  } | null;
  showGrid: boolean;
  showHeaders: boolean;
  horizontalCentered?: boolean;
  verticalCentered?: boolean;
  showPageNumbers?: boolean;
  pageRange?: string;
  pptIncludeNotes?: boolean;
  ignorePrintArea?: boolean;
  printerName?: string;
  copies?: number;
  colorMode?: "default" | "color" | "grayscale";
  duplex?: "default" | "one_sided" | "long_edge" | "short_edge";
}

export interface DirectPrintRequest {
  printer_name?: string | null;
  pdf_output_path?: string | null;
  paper_size?: string | null;
  orientation?: string | null;
  margin_top_mm?: number | null;
  margin_right_mm?: number | null;
  margin_bottom_mm?: number | null;
  margin_left_mm?: number | null;
  copies?: number | null;
  page_ranges?: string | null;
  color_mode?: string | null;
  duplex?: string | null;
}

export interface DirectPrintResult {
  mode: "printer" | "pdf";
  target: string;
  copies: number;
}

export const isTauriRuntime = (): boolean => {
  return (
    typeof window !== "undefined" &&
    ("__TAURI_INTERNALS__" in window || "__TAURI__" in window)
  );
};

async function callInvoke<T>(cmd: string, args?: Record<string, unknown>): Promise<T> {
  if (!isTauriRuntime()) {
    throw new Error("当前为浏览器预览模式，请在 LiteOffice 桌面窗口中操作本地文件。");
  }
  const { invoke } = await import("@tauri-apps/api/core");
  return invoke<T>(cmd, args);
}

export async function getLaunchFiles(): Promise<string[]> {
  if (!isTauriRuntime()) return [];
  return callInvoke<string[]>("get_launch_files");
}

export async function pickOpenFile(): Promise<string | null> {
  if (!isTauriRuntime()) return null;
  const { open } = await import("@tauri-apps/plugin-dialog");
  const selected = await open({
    multiple: false,
    title: "打开办公文件",
    filters: [
      {
        name: "所有支持的文件",
        extensions: ["xlsx", "xlsm", "xls", "csv", "docx", "doc", "pptx", "ppt", "md", "markdown"],
      },
      {
        name: "电子表格",
        extensions: ["xlsx", "xlsm", "xls", "csv"],
      },
      {
        name: "Word 文档",
        extensions: ["docx", "doc"],
      },
      {
        name: "PowerPoint 演示文稿",
        extensions: ["pptx", "ppt"],
      },
      {
        name: "Markdown 文档",
        extensions: ["md", "markdown"],
      },
    ],
  });
  return typeof selected === "string" ? selected : null;
}

export async function pickSaveFile(
  defaultName: string,
  kind: "xlsx" | "csv" | "docx" | "md" | "pptx" | "pdf"
): Promise<string | null> {
  if (!isTauriRuntime()) return null;
  const { save } = await import("@tauri-apps/plugin-dialog");
  const filters =
    kind === "docx"
      ? [{ name: "Word 文档 (*.docx)", extensions: ["docx"] }]
      : kind === "pptx"
        ? [{ name: "PowerPoint 演示文稿 (*.pptx)", extensions: ["pptx"] }]
        : kind === "md"
          ? [{ name: "Markdown 文档 (*.md)", extensions: ["md"] }]
          : kind === "pdf"
            ? [{ name: "PDF 文档 (*.pdf)", extensions: ["pdf"] }]
            : kind === "csv"
            ? [
                { name: "CSV 表格 (*.csv)", extensions: ["csv"] },
                { name: "Excel 工作簿 (*.xlsx)", extensions: ["xlsx"] },
              ]
            : [
                { name: "Excel 工作簿 (*.xlsx)", extensions: ["xlsx"] },
                { name: "CSV 表格 (*.csv)", extensions: ["csv"] },
              ];
  return save({
    defaultPath: defaultName,
    title: "保存文件",
    filters,
  });
}

export async function pickImageFile(): Promise<string | null> {
  if (!isTauriRuntime()) return null;
  const { open } = await import("@tauri-apps/plugin-dialog");
  const selected = await open({
    multiple: false,
    title: "插入图片",
    filters: [
      {
        name: "图片文件",
        extensions: ["png", "jpg", "jpeg", "gif", "bmp", "webp"],
      },
    ],
  });
  return typeof selected === "string" ? selected : null;
}

export async function openSpreadsheet(path: string): Promise<SpreadsheetData> {
  return callInvoke<SpreadsheetData>("open_spreadsheet", { path });
}

export async function saveSpreadsheet(req: SaveSpreadsheetRequest): Promise<SaveResult> {
  return callInvoke<SaveResult>("save_spreadsheet", { req });
}

export async function createBlankSpreadsheet(): Promise<SpreadsheetData> {
  if (!isTauriRuntime()) {
    return {
      path: null,
      file_name: "新建表格.xlsx",
      format: "xlsx",
      encoding: null,
      sheets: [
        {
          name: "Sheet1",
          rows: 30,
          cols: 12,
          col_widths: Array(12).fill(108),
          cells: [],
          merges: [],
          total_rows: 0,
          truncated: false,
          total_cols: 0,
          truncated_cols: false,
        },
      ],
      read_only_original: false,
      notice: null,
    };
  }
  return callInvoke<SpreadsheetData>("create_spreadsheet");
}

export async function openWord(path: string): Promise<WordDocumentData> {
  return callInvoke<WordDocumentData>("open_word", { path });
}

export async function patchDocxBlocks(params: {
  source_docx_path: string;
  target_path: string;
  updates: PatchBlockUpdate[];
  expected_modified_ms?: number | null;
  force_overwrite?: boolean;
}): Promise<WordDocumentData> {
  return callInvoke<WordDocumentData>("patch_docx_blocks", { req: params });
}

export async function createDocx(params: {
  target_path: string;
  title?: string;
  blocks: CreateDocxBlock[];
  expected_modified_ms?: number | null;
  force_overwrite?: boolean;
}): Promise<WordDocumentData> {
  return callInvoke<WordDocumentData>("create_docx", { req: params });
}

export async function openPpt(path: string): Promise<PptDocumentData> {
  return callInvoke<PptDocumentData>("open_ppt", { path });
}

export async function savePptx(req: SavePptxRequest): Promise<SaveResult> {
  return callInvoke<SaveResult>("save_pptx", { req });
}

export async function readPptImage(path: string): Promise<PptImageData> {
  return callInvoke<PptImageData>("read_ppt_image", { path });
}

export async function openMarkdown(path: string): Promise<MarkdownDocumentData> {
  return callInvoke<MarkdownDocumentData>("open_markdown", { path });
}

export async function saveMarkdown(req: SaveMarkdownRequest): Promise<SaveResult> {
  return callInvoke<SaveResult>("save_markdown", { req });
}

export async function listPrinters(): Promise<PrinterInfo[]> {
  if (!isTauriRuntime()) {
    return [
      {
        name: "Microsoft Print to PDF",
        is_default: true,
        status: "就绪",
        driver_name: "Microsoft Print To PDF",
        port_name: "PORTPROMPT:",
      },
    ];
  }
  return callInvoke<PrinterInfo[]>("list_printers");
}

export async function printCurrentWebview(
  req: DirectPrintRequest
): Promise<DirectPrintResult> {
  return callInvoke<DirectPrintResult>("print_current_webview", { req });
}

export async function listSystemFonts(): Promise<SystemFontItem[]> {
  if (!isTauriRuntime()) return [];
  return callInvoke<SystemFontItem[]>("list_system_fonts");
}

export async function subscribeFileDrop(
  onFiles: (paths: string[]) => void
): Promise<() => void> {
  if (!isTauriRuntime()) {
    return () => {};
  }
  const { getCurrentWebviewWindow } = await import("@tauri-apps/api/webviewWindow");
  const appWin = getCurrentWebviewWindow();
  const unlisten = await appWin.onDragDropEvent((event) => {
    if (event.payload.type === "drop" && Array.isArray(event.payload.paths)) {
      onFiles(event.payload.paths);
    }
  });
  return unlisten;
}

export async function getAssociationStatus(): Promise<AssociationSummary> {
  if (!isTauriRuntime()) {
    return {
      exe_path: "C:\\LiteOffice\\lite-office.exe（预览模式示例）",
      app_registered: false,
      items: [
        { ext: ".xlsx", label: "Excel 工作簿", registered_to_current: false, is_default: false, current_default_prog_id: "Excel.Sheet.12" },
        { ext: ".xls", label: "Excel 97-2003 工作簿", registered_to_current: false, is_default: false, current_default_prog_id: "Excel.Sheet.8" },
        { ext: ".csv", label: "CSV 逗号分隔表格", registered_to_current: false, is_default: false, current_default_prog_id: "Excel.CSV" },
        { ext: ".docx", label: "Word 文档", registered_to_current: false, is_default: false, current_default_prog_id: "Word.Document.12" },
        { ext: ".doc", label: "Word 97-2003 文档", registered_to_current: false, is_default: false, current_default_prog_id: "Word.Document.8" },
        { ext: ".pptx", label: "PowerPoint 演示文稿", registered_to_current: false, is_default: false, current_default_prog_id: "PowerPoint.Show.12" },
        { ext: ".ppt", label: "PowerPoint 97-2003 演示文稿", registered_to_current: false, is_default: false, current_default_prog_id: "PowerPoint.Show.8" },
        { ext: ".md", label: "Markdown 文档", registered_to_current: false, is_default: false, current_default_prog_id: null },
      ],
    };
  }
  return callInvoke<AssociationSummary>("get_association_status");
}

export async function registerFileAssociations(
  extensions?: string[]
): Promise<AssociationSummary> {
  return callInvoke<AssociationSummary>("register_file_associations", {
    extensions: extensions ?? null,
  });
}

export async function unregisterFileAssociations(
  extensions?: string[]
): Promise<AssociationSummary> {
  return callInvoke<AssociationSummary>("unregister_file_associations", {
    extensions: extensions ?? null,
  });
}

export async function openDefaultAppsSettings(): Promise<void> {
  return callInvoke<void>("open_default_apps_settings");
}

export async function windowMinimize(): Promise<void> {
  if (!isTauriRuntime()) return;
  const { getCurrentWindow } = await import("@tauri-apps/api/window");
  await getCurrentWindow().minimize();
}

export async function windowToggleMaximize(): Promise<void> {
  if (!isTauriRuntime()) return;
  const { getCurrentWindow } = await import("@tauri-apps/api/window");
  await getCurrentWindow().toggleMaximize();
}

export async function windowClose(): Promise<void> {
  if (!isTauriRuntime()) return;
  const { getCurrentWindow } = await import("@tauri-apps/api/window");
  await getCurrentWindow().close();
}

export async function windowIsMaximized(): Promise<boolean> {
  if (!isTauriRuntime()) return false;
  const { getCurrentWindow } = await import("@tauri-apps/api/window");
  return getCurrentWindow().isMaximized();
}

export async function windowSetFullscreen(fullscreen: boolean): Promise<void> {
  if (isTauriRuntime()) {
    const { getCurrentWindow } = await import("@tauri-apps/api/window");
    await getCurrentWindow().setFullscreen(fullscreen);
    return;
  }
  try {
    if (fullscreen) {
      if (!document.fullscreenElement && document.documentElement.requestFullscreen) {
        await document.documentElement.requestFullscreen();
      }
    } else if (document.fullscreenElement && document.exitFullscreen) {
      await document.exitFullscreen();
    }
  } catch {
    // Web Fullscreen API may reject without user gesture or in sandboxed preview
  }
}

export async function windowIsFullscreen(): Promise<boolean> {
  if (isTauriRuntime()) {
    const { getCurrentWindow } = await import("@tauri-apps/api/window");
    return getCurrentWindow().isFullscreen();
  }
  return Boolean(document.fullscreenElement);
}

export async function onWindowResized(cb: () => void): Promise<() => void> {
  if (!isTauriRuntime()) return () => {};
  const { getCurrentWindow } = await import("@tauri-apps/api/window");
  return getCurrentWindow().onResized(() => cb());
}

/**
 * Intercept OS window-close requests (titlebar X, Alt+F4, taskbar close).
 * The handler returns true to allow closing. When it returns false the
 * close is prevented. Returns an unlisten function.
 */
export async function subscribeCloseRequested(
  handler: () => Promise<boolean>
): Promise<() => void> {
  if (!isTauriRuntime()) return () => {};
  const { getCurrentWindow } = await import("@tauri-apps/api/window");
  return getCurrentWindow().onCloseRequested(async (event) => {
    let allow = false;
    try {
      allow = await handler();
    } catch {
      allow = false; // a broken confirm flow must not lose unsaved work
    }
    if (!allow) event.preventDefault();
  });
}

export async function windowDestroy(): Promise<void> {
  if (!isTauriRuntime()) return;
  const { getCurrentWindow } = await import("@tauri-apps/api/window");
  await getCurrentWindow().destroy();
}

export interface UpdateAssetInfo {
  name: string;
  size: number;
  sha256?: string | null;
  download_url: string;
  kind: "portable_exe" | "installer";
}

export interface UpdateCheckResult {
  current_version: string;
  latest_version: string;
  tag_name: string;
  release_name: string;
  notes: string;
  published_at?: string | null;
  html_url?: string | null;
  has_update: boolean;
  can_hot_swap: boolean;
  writable_reason?: string | null;
  preferred_asset?: UpdateAssetInfo | null;
  fallback_installer?: UpdateAssetInfo | null;
  sha256sums_url?: string | null;
  is_dev_build: boolean;
}

export interface DownloadUpdateRequest {
  target_version: string;
  asset_name: string;
  asset_kind: "portable_exe" | "installer";
  download_url: string;
  expected_sha256?: string | null;
  sha256sums_url: string;
  expected_size: number;
}

export interface UpdateProgressEvent {
  stage: "fetching_sums" | "downloading" | "verifying" | "ready";
  downloaded: number;
  total: number;
  percent: number;
  speed_bps: number;
}

export interface DownloadedUpdateInfo {
  session_id: string;
  target_version: string;
  asset_name: string;
  asset_kind: "portable_exe" | "installer";
  sha256: string;
  size: number;
}

export interface ApplyUpdateRequest {
  session_id: string;
  reopen_files: string[];
}

export async function getAppVersion(): Promise<string> {
  if (!isTauriRuntime()) return "0.1.0";
  return callInvoke<string>("get_app_version");
}

export async function filterExistingPaths(paths: string[]): Promise<string[]> {
  if (paths.length === 0 || !isTauriRuntime()) return paths;
  return callInvoke<string[]>("filter_existing_paths", { paths });
}

export async function checkForUpdates(): Promise<UpdateCheckResult> {
  return callInvoke<UpdateCheckResult>("check_for_updates");
}

export async function downloadUpdate(
  req: DownloadUpdateRequest
): Promise<DownloadedUpdateInfo> {
  return callInvoke<DownloadedUpdateInfo>("download_update", { req });
}

export async function cancelUpdateDownload(): Promise<void> {
  if (!isTauriRuntime()) return;
  return callInvoke<void>("cancel_update_download");
}

export async function applyUpdateAndRestart(
  req: ApplyUpdateRequest
): Promise<void> {
  return callInvoke<void>("apply_update_and_restart", { req });
}

export async function subscribeUpdateProgress(
  onProgress: (ev: UpdateProgressEvent) => void
): Promise<() => void> {
  if (!isTauriRuntime()) return () => {};
  const { listen } = await import("@tauri-apps/api/event");
  return listen<UpdateProgressEvent>("update://progress", (event) => {
    onProgress(event.payload);
  });
}
