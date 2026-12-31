use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
pub struct CellBorderSide {
    pub style: String, // "thin" | "medium" | "thick" | "dashed" | "dotted" | "double"
    #[serde(default)]
    pub color: Option<String>, // "#RRGGBB"
}

#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq, Eq)]
pub struct CellBorders {
    #[serde(default)]
    pub top: Option<CellBorderSide>,
    #[serde(default)]
    pub right: Option<CellBorderSide>,
    #[serde(default)]
    pub bottom: Option<CellBorderSide>,
    #[serde(default)]
    pub left: Option<CellBorderSide>,
}

impl CellBorders {
    pub fn is_empty(&self) -> bool {
        self.top.is_none()
            && self.right.is_none()
            && self.bottom.is_none()
            && self.left.is_none()
    }
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct CellStyle {
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default)]
    pub align: Option<String>, // "left" | "center" | "right"
    #[serde(default)]
    pub v_align: Option<String>, // "top" | "middle" | "bottom"
    #[serde(default)]
    pub wrap_text: bool,
    #[serde(default)]
    pub font_family: Option<String>,
    #[serde(default)]
    pub font_size: Option<f64>,
    #[serde(default)]
    pub color: Option<String>, // "#RRGGBB"
    #[serde(default)]
    pub bg_color: Option<String>, // "#RRGGBB"
    #[serde(default)]
    pub borders: Option<CellBorders>,
}

impl CellStyle {
    pub fn is_default(&self) -> bool {
        !self.bold
            && !self.italic
            && self.align.is_none()
            && self.v_align.is_none()
            && !self.wrap_text
            && self.font_family.is_none()
            && self.font_size.is_none()
            && self.color.is_none()
            && self.bg_color.is_none()
            && self.borders.as_ref().is_none_or(|b| b.is_empty())
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct CellEntry {
    pub row: usize, // 0-based
    pub col: usize, // 0-based
    pub value: String,
    #[serde(default)]
    pub formula: Option<String>,
    #[serde(default)]
    pub style: Option<CellStyle>,
    #[serde(default)]
    pub num_fmt: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct MergeRange {
    pub start_row: usize, // 0-based
    pub start_col: usize, // 0-based
    pub end_row: usize,   // 0-based inclusive
    pub end_col: usize,   // 0-based inclusive
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct SheetPageSetup {
    #[serde(default)]
    pub paper_size: Option<String>,
    #[serde(default)]
    pub orientation: Option<String>,
    #[serde(default)]
    pub scale: Option<u32>,
    #[serde(default)]
    pub fit_to_page: bool,
    #[serde(default)]
    pub fit_to_width: Option<u32>,
    #[serde(default)]
    pub fit_to_height: Option<u32>,
    #[serde(default)]
    pub margin_left_mm: Option<f64>,
    #[serde(default)]
    pub margin_right_mm: Option<f64>,
    #[serde(default)]
    pub margin_top_mm: Option<f64>,
    #[serde(default)]
    pub margin_bottom_mm: Option<f64>,
    #[serde(default)]
    pub horizontal_centered: bool,
    #[serde(default)]
    pub vertical_centered: bool,
    #[serde(default)]
    pub grid_lines: Option<bool>,
    #[serde(default)]
    pub headings: Option<bool>,
    #[serde(default)]
    pub print_title_rows: Option<(usize, usize)>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SheetData {
    pub name: String,
    pub rows: usize,
    pub cols: usize,
    #[serde(default)]
    pub col_widths: Vec<f64>,
    #[serde(default)]
    pub row_heights: Vec<f64>,
    #[serde(default)]
    pub cells: Vec<CellEntry>,
    #[serde(default)]
    pub merges: Vec<MergeRange>,
    #[serde(default)]
    pub print_area: Option<MergeRange>,
    #[serde(default)]
    pub page_setup: Option<SheetPageSetup>,
    #[serde(default)]
    pub total_rows: usize,
    #[serde(default)]
    pub truncated: bool,
    #[serde(default)]
    pub total_cols: usize,
    #[serde(default)]
    pub truncated_cols: bool,
    /// Cells inside the loaded view were omitted (cell-count cap), so a
    /// preserve save must not clear cells that are absent from `cells`.
    #[serde(default)]
    pub cells_incomplete: bool,
    /// Merge list was capped / de-overlapped on load; preserve save must
    /// leave the original merges untouched.
    #[serde(default)]
    pub merges_incomplete: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SpreadsheetData {
    pub path: Option<String>,
    pub file_name: String,
    pub format: String, // "xlsx" | "xls" | "csv"
    #[serde(default)]
    pub encoding: Option<String>, // "UTF-8" | "GBK"
    pub sheets: Vec<SheetData>,
    #[serde(default)]
    pub read_only_original: bool,
    #[serde(default)]
    pub notice: Option<String>,
    /// mtime (epoch ms) of the file as loaded; used to detect external edits.
    #[serde(default)]
    pub file_modified_ms: Option<u64>,
    #[serde(default)]
    pub warnings: Vec<String>,
    /// Part of the workbook was not loaded (extra sheets / skipped sheets);
    /// a non-preserve save would lose it and needs confirmation.
    #[serde(default)]
    pub load_incomplete: bool,
    #[serde(default)]
    pub default_font_family: Option<String>,
    #[serde(default)]
    pub default_font_size: Option<f64>,
    #[serde(default)]
    pub col_width_mdw: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SaveSpreadsheetRequest {
    pub target_path: String,
    pub source_path: Option<String>,
    pub format: String, // "xlsx" | "csv"
    #[serde(default)]
    pub encoding: Option<String>,
    pub sheets: Vec<SheetData>,
    #[serde(default)]
    pub preserve_original: bool,
    /// User confirmed saving even though the loaded view was truncated.
    #[serde(default)]
    pub allow_truncated: bool,
    /// User confirmed exporting only the first sheet to CSV.
    #[serde(default)]
    pub allow_multi_sheet_csv: bool,
    #[serde(default)]
    pub expected_modified_ms: Option<u64>,
    #[serde(default)]
    pub force_overwrite: bool,
    #[serde(default)]
    pub load_incomplete: bool,
    #[serde(default)]
    pub default_font_family: Option<String>,
    #[serde(default)]
    pub default_font_size: Option<f64>,
    #[serde(default)]
    pub col_width_mdw: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SaveResult {
    pub path: String,
    #[serde(default)]
    pub file_modified_ms: Option<u64>,
    #[serde(default)]
    pub warnings: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct DocxBlock {
    pub id: usize,
    pub kind: String, // "paragraph" | "table_cell"
    #[serde(default)]
    pub table_index: Option<usize>,
    #[serde(default)]
    pub row_index: Option<usize>,
    #[serde(default)]
    pub col_index: Option<usize>,
    pub text: String,
    #[serde(default)]
    pub style_hint: Option<String>,
    #[serde(default)]
    pub outline_level: Option<u8>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct WordDocumentData {
    pub path: Option<String>,
    pub file_name: String,
    pub source_format: String, // "docx" | "doc"
    pub mode: String,          // "docx_native" | "doc_converted" | "doc_fallback" | "new_doc"
    #[serde(default)]
    pub notice: Option<String>,
    #[serde(default)]
    pub docx_base64: Option<String>,
    #[serde(default)]
    pub blocks: Vec<DocxBlock>,
    #[serde(default)]
    pub working_docx_path: Option<String>,
    #[serde(default)]
    pub file_modified_ms: Option<u64>,
    #[serde(default)]
    pub warnings: Vec<String>,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct InsertDocxBlock {
    pub text: String,
    #[serde(default)]
    pub heading_level: Option<u8>,
    #[serde(default)]
    pub font_family: Option<String>,
    #[serde(default)]
    pub font_size: Option<f64>,
    #[serde(default)]
    pub bold: Option<bool>,
    #[serde(default)]
    pub italic: Option<bool>,
    #[serde(default)]
    pub underline: Option<bool>,
    #[serde(default)]
    pub color: Option<String>,
    #[serde(default)]
    pub align: Option<String>,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct PatchBlockUpdate {
    pub id: usize,
    pub text: String,
    #[serde(default)]
    pub font_family: Option<String>,
    #[serde(default)]
    pub font_size: Option<f64>,
    #[serde(default)]
    pub bold: Option<bool>,
    #[serde(default)]
    pub italic: Option<bool>,
    #[serde(default)]
    pub underline: Option<bool>,
    #[serde(default)]
    pub color: Option<String>,
    #[serde(default)]
    pub align: Option<String>,
    #[serde(default)]
    pub heading_level: Option<u8>,
    #[serde(default)]
    pub delete: bool,
    #[serde(default)]
    pub insert_after: Vec<InsertDocxBlock>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PatchDocxRequest {
    pub source_docx_path: String,
    pub target_path: String,
    pub updates: Vec<PatchBlockUpdate>,
    #[serde(default)]
    pub expected_modified_ms: Option<u64>,
    #[serde(default)]
    pub force_overwrite: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct CreateDocxBlock {
    pub text: String,
    #[serde(default)]
    pub is_heading: bool,
    #[serde(default)]
    pub heading_level: Option<u8>,
    #[serde(default)]
    pub font_family: Option<String>,
    #[serde(default)]
    pub font_size: Option<f64>,
    #[serde(default)]
    pub bold: Option<bool>,
    #[serde(default)]
    pub italic: Option<bool>,
    #[serde(default)]
    pub underline: Option<bool>,
    #[serde(default)]
    pub color: Option<String>,
    #[serde(default)]
    pub align: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct CreateDocxRequest {
    pub target_path: String,
    #[serde(default)]
    pub title: Option<String>,
    pub blocks: Vec<CreateDocxBlock>,
    #[serde(default)]
    pub expected_modified_ms: Option<u64>,
    #[serde(default)]
    pub force_overwrite: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PrinterInfo {
    pub name: String,
    pub is_default: bool,
    pub status: String,
    #[serde(default)]
    pub driver_name: Option<String>,
    #[serde(default)]
    pub port_name: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct DirectPrintRequest {
    #[serde(default)]
    pub printer_name: Option<String>,
    #[serde(default)]
    pub pdf_output_path: Option<String>,
    #[serde(default)]
    pub paper_size: Option<String>,
    #[serde(default)]
    pub orientation: Option<String>,
    #[serde(default)]
    pub margin_top_mm: Option<f64>,
    #[serde(default)]
    pub margin_right_mm: Option<f64>,
    #[serde(default)]
    pub margin_bottom_mm: Option<f64>,
    #[serde(default)]
    pub margin_left_mm: Option<f64>,
    #[serde(default)]
    pub copies: Option<u32>,
    #[serde(default)]
    pub page_ranges: Option<String>,
    #[serde(default)]
    pub color_mode: Option<String>,
    #[serde(default)]
    pub duplex: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct DirectPrintResult {
    pub mode: String,
    pub target: String,
    pub copies: u32,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ExtensionAssociationStatus {
    pub ext: String,
    pub label: String,
    pub registered_to_current: bool,
    #[serde(default)]
    pub registered_command: Option<String>,
    #[serde(default)]
    pub current_default_prog_id: Option<String>,
    pub is_default: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AssociationSummary {
    pub exe_path: String,
    pub app_registered: bool,
    pub items: Vec<ExtensionAssociationStatus>,
    #[serde(default)]
    pub warnings: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct MarkdownDocumentData {
    pub path: Option<String>,
    pub file_name: String,
    pub content: String,
    pub encoding: String, // "UTF-8" | "UTF-8 BOM" | "GBK" | "UTF-16LE" | "UTF-16BE"
    pub line_ending: String, // "CRLF" | "LF"
    #[serde(default)]
    pub file_modified_ms: Option<u64>,
    #[serde(default)]
    pub warnings: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SaveMarkdownRequest {
    pub target_path: String,
    pub content: String,
    #[serde(default)]
    pub encoding: Option<String>,
    #[serde(default)]
    pub line_ending: Option<String>,
    #[serde(default)]
    pub expected_modified_ms: Option<u64>,
    #[serde(default)]
    pub force_overwrite: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct UpdateAssetInfo {
    pub name: String,
    pub size: u64,
    #[serde(default)]
    pub sha256: Option<String>,
    pub download_url: String,
    /// "portable_exe" | "installer"
    pub kind: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct UpdateCheckResult {
    pub current_version: String,
    pub latest_version: String,
    pub tag_name: String,
    pub release_name: String,
    pub notes: String,
    #[serde(default)]
    pub published_at: Option<String>,
    #[serde(default)]
    pub html_url: Option<String>,
    pub has_update: bool,
    pub can_hot_swap: bool,
    #[serde(default)]
    pub writable_reason: Option<String>,
    #[serde(default)]
    pub preferred_asset: Option<UpdateAssetInfo>,
    #[serde(default)]
    pub fallback_installer: Option<UpdateAssetInfo>,
    #[serde(default)]
    pub sha256sums_url: Option<String>,
    pub is_dev_build: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct DownloadUpdateRequest {
    pub target_version: String,
    pub asset_name: String,
    pub asset_kind: String,
    pub download_url: String,
    #[serde(default)]
    pub expected_sha256: Option<String>,
    pub sha256sums_url: String,
    pub expected_size: u64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct UpdateProgressEvent {
    /// "fetching_sums" | "downloading" | "verifying" | "ready"
    pub stage: String,
    pub downloaded: u64,
    pub total: u64,
    pub percent: f64,
    pub speed_bps: u64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct DownloadedUpdateInfo {
    /// 后端下载会话 ID，apply 时只回传此 ID（路径/哈希由后端会话持有）
    pub session_id: String,
    pub target_version: String,
    pub asset_name: String,
    pub asset_kind: String,
    pub sha256: String,
    pub size: u64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ApplyUpdateRequest {
    /// 后端下载会话 ID；目标版本/资产类型/暂存路径/期望哈希全部取自后端会话
    pub session_id: String,
    #[serde(default)]
    pub reopen_files: Vec<String>,
}

/// One run of text inside a slide paragraph.
#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PptRun {
    pub text: String,
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default)]
    pub underline: bool,
    /// Font size in points, when the run declares one.
    #[serde(default)]
    pub font_size: Option<f64>,
    /// "#RRGGBB" when the run declares a solid color.
    #[serde(default)]
    pub color: Option<String>,
    /// Latin typeface (a:latin), theme tokens already resolved.
    #[serde(default)]
    pub latin_font: Option<String>,
    /// East Asian typeface (a:ea) — what Chinese text actually uses.
    #[serde(default)]
    pub east_asian_font: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PptParagraph {
    pub runs: Vec<PptRun>,
    /// "left" | "center" | "right" | "justify"
    #[serde(default)]
    pub align: Option<String>,
    #[serde(default)]
    pub level: u32,
    /// Line spacing multiple (a:lnSpc/spcPct, normAutofit reduction
    /// already applied); None = single spacing.
    #[serde(default)]
    pub line_spacing: Option<f64>,
    /// Space before/after in points (a:spcBef/a:spcAft).
    #[serde(default)]
    pub space_before_pt: Option<f64>,
    #[serde(default)]
    pub space_after_pt: Option<f64>,
}

/// One positioned element on a slide. Coordinates are fractions of the
/// slide size (0..=1) so the frontend can scale to any viewport/print page.
#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PptShape {
    /// "text" | "image" | "table"
    pub kind: String,
    pub x: f64,
    pub y: f64,
    pub w: f64,
    pub h: f64,
    #[serde(default)]
    pub paragraphs: Vec<PptParagraph>,
    /// data: URI for image shapes (None when skipped for size).
    #[serde(default)]
    pub image_data_uri: Option<String>,
    /// Table cell texts, row-major, for kind == "table".
    #[serde(default)]
    pub table_rows: Vec<Vec<String>>,
    /// Solid fill "#RRGGBB" when declared on the shape.
    #[serde(default)]
    pub fill_color: Option<String>,
    /// Solid border "#RRGGBB" when declared on spPr/ln.
    #[serde(default)]
    pub border_color: Option<String>,
    /// Border width in points when declared on spPr/ln.
    #[serde(default)]
    pub border_width_pt: Option<f64>,
    /// Basic geometry preset ("rect" | "roundRect" | "ellipse").
    #[serde(default)]
    pub shape_preset: Option<String>,
    /// a:bodyPr wrap="none": text does not wrap inside the box.
    #[serde(default)]
    pub wrap_none: bool,
    /// a:bodyPr anchor: "top" | "middle" | "bottom".
    #[serde(default)]
    pub anchor: Option<String>,
    /// Text insets as slide fractions (l/r of slide width, t/b of
    /// slide height) from a:bodyPr lIns/tIns/rIns/bIns.
    #[serde(default)]
    pub inset_l: f64,
    #[serde(default)]
    pub inset_t: f64,
    #[serde(default)]
    pub inset_r: f64,
    #[serde(default)]
    pub inset_b: f64,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default)]
pub struct PptSlide {
    pub shapes: Vec<PptShape>,
    /// Speaker notes plain text, when present.
    #[serde(default)]
    pub notes: Option<String>,
    /// Solid slide background "#RRGGBB", when declared on p:bg.
    #[serde(default)]
    pub background_color: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PptDocumentData {
    pub path: Option<String>,
    pub file_name: String,
    pub source_format: String, // "pptx" | "ppt"
    pub mode: String,          // "pptx_native" | "ppt_converted" | "new_ppt"
    #[serde(default)]
    pub notice: Option<String>,
    /// Slide size in EMU (914400 per inch); frontend uses the ratio.
    pub slide_width_emu: i64,
    pub slide_height_emu: i64,
    pub slides: Vec<PptSlide>,
    #[serde(default)]
    pub file_modified_ms: Option<u64>,
    #[serde(default)]
    pub warnings: Vec<String>,
    /// True when docProps/app.xml identifies this deck as generated by LiteOffice.
    #[serde(default)]
    pub is_liteoffice_native: bool,
    /// True when the deck contains unmodeled features (master styling, charts,
    /// animations, SmartArt, external templates) so saving should default to Save As.
    #[serde(default)]
    pub has_unsupported_features: bool,
    /// True when loading hit a slide/shape/image/text cap.
    #[serde(default)]
    pub load_truncated: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SavePptxRequest {
    pub target_path: String,
    pub slide_width_emu: i64,
    pub slide_height_emu: i64,
    pub slides: Vec<PptSlide>,
    #[serde(default)]
    pub expected_modified_ms: Option<u64>,
    #[serde(default)]
    pub force_overwrite: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct PptImageData {
    pub data_uri: String,
    pub width: u32,
    pub height: u32,
    pub mime: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SystemFontItem {
    pub label: String,
    pub family: String,
    pub css_family: String,
}
