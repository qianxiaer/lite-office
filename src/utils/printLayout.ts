import type { PrintConfig, PptSlide } from "../api/office";

export interface ExcelPrintCell {
  text: string;
  hidden: boolean;
  rowSpan?: number;
  colSpan?: number;
  fontSizePt?: number;
  style: Record<string, string | undefined>;
}

export interface ExcelPrintPreviewPayload {
  kind: "excel";
  sheetName: string;
  rows: number;
  cols: number;
  totalRows: number;
  startRow?: number;
  startCol?: number;
  hasPrintArea?: boolean;
  printAreaLabel?: string | null;
  defaultFontFamily?: string | null;
  defaultFontSizePt?: number;
  repeatRowCount?: number;
  truncatedPreview: boolean;
  colWidths: number[];
  rowHeights?: number[];
  cells: ExcelPrintCell[][];
}

export interface WordDocxPrintPreviewPayload {
  kind: "word_docx";
  stylesCss: string;
  sectionHtmls: string[];
}

export interface WordDraftPrintPreviewPayload {
  kind: "word_draft";
  blocks: Array<{ text: string; isHeading: boolean }>;
}

export interface MarkdownPrintPreviewPayload {
  kind: "markdown";
  html: string;
}

export interface PptPrintPreviewPayload {
  kind: "ppt";
  slides: PptSlide[];
  slideWidthEmu: number;
  slideHeightEmu: number;
}

export type PrintPreviewPayload =
  | ExcelPrintPreviewPayload
  | WordDocxPrintPreviewPayload
  | WordDraftPrintPreviewPayload
  | MarkdownPrintPreviewPayload
  | PptPrintPreviewPayload;

export interface PaperMetrics {
  widthMm: number;
  heightMm: number;
  marginMm: number;
  marginTopMm: number;
  marginRightMm: number;
  marginBottomMm: number;
  marginLeftMm: number;
  widthPx: number;
  heightPx: number;
  marginPx: number;
  marginTopPx: number;
  marginRightPx: number;
  marginBottomPx: number;
  marginLeftPx: number;
  innerWidthPx: number;
  innerHeightPx: number;
}

const PX_PER_MM = 96 / 25.4;

const PAPER_SIZE_MM: Record<PrintConfig["paperSize"], { w: number; h: number }> = {
  A4: { w: 210, h: 297 },
  A5: { w: 148, h: 210 },
  A3: { w: 297, h: 420 },
  Letter: { w: 215.9, h: 279.4 },
};

const MARGIN_MM: Record<"normal" | "narrow" | "wide", number> = {
  normal: 14,
  narrow: 6,
  wide: 22,
};

export function getPaperMetrics(cfg: PrintConfig): PaperMetrics {
  const base = PAPER_SIZE_MM[cfg.paperSize] || PAPER_SIZE_MM.A4;
  const widthMm = cfg.orientation === "landscape" ? base.h : base.w;
  const heightMm = cfg.orientation === "landscape" ? base.w : base.h;
  const fallbackMm =
    cfg.margin === "narrow" || cfg.margin === "wide" ? MARGIN_MM[cfg.margin] : MARGIN_MM.normal;
  const sm = cfg.margin === "sheet" ? cfg.sheetMarginsMm : null;
  const marginTopMm = sm && Number.isFinite(sm.top) ? Math.max(0, sm.top) : fallbackMm;
  const marginRightMm = sm && Number.isFinite(sm.right) ? Math.max(0, sm.right) : fallbackMm;
  const marginBottomMm = sm && Number.isFinite(sm.bottom) ? Math.max(0, sm.bottom) : fallbackMm;
  const marginLeftMm = sm && Number.isFinite(sm.left) ? Math.max(0, sm.left) : fallbackMm;
  const marginMm =
    Math.round(((marginTopMm + marginRightMm + marginBottomMm + marginLeftMm) / 4) * 10) / 10;

  const widthPx = widthMm * PX_PER_MM;
  const heightPx = heightMm * PX_PER_MM;
  const marginTopPx = marginTopMm * PX_PER_MM;
  const marginRightPx = marginRightMm * PX_PER_MM;
  const marginBottomPx = marginBottomMm * PX_PER_MM;
  const marginLeftPx = marginLeftMm * PX_PER_MM;
  return {
    widthMm,
    heightMm,
    marginMm,
    marginTopMm,
    marginRightMm,
    marginBottomMm,
    marginLeftMm,
    widthPx,
    heightPx,
    marginPx: ((marginTopPx + marginLeftPx) / 2),
    marginTopPx,
    marginRightPx,
    marginBottomPx,
    marginLeftPx,
    innerWidthPx: Math.max(40, widthPx - marginLeftPx - marginRightPx),
    innerHeightPx: Math.max(40, heightPx - marginTopPx - marginBottomPx),
  };
}

export interface ExcelPrintScaleResult {
  scale: number;
  mode: NonNullable<PrintConfig["excelScaleMode"]>;
  naturalWidthPx: number;
  naturalHeightPx: number;
}

const EXCEL_MIN_SCALE = 0.25;
const EXCEL_MAX_SCALE = 2.0;
const EXCEL_FIT_SAFETY = 0.985;

export function resolveExcelScaleMode(
  cfg: PrintConfig
): NonNullable<PrintConfig["excelScaleMode"]> {
  if (cfg.excelScaleMode) return cfg.excelScaleMode;
  return cfg.fitWidth ? "fit-width" : "percent";
}

export function computeExcelPrintScale(
  colWidths: number[],
  rowHeights: number[],
  cfg: PrintConfig,
  measuredHeightPx?: number
): ExcelPrintScaleResult {
  const paper = getPaperMetrics(cfg);
  const mode = resolveExcelScaleMode(cfg);
  const headerColW = cfg.showHeaders ? 34 : 0;
  const headerRowH = cfg.showHeaders ? 24 : 0;
  const naturalWidthPx = Math.max(
    40,
    headerColW + colWidths.reduce((s, w) => s + (w > 0 && Number.isFinite(w) ? w : 108), 0)
  );
  const naturalHeightPx = Math.max(
    24,
    measuredHeightPx ??
      headerRowH + rowHeights.reduce((s, h) => s + (h > 0 && Number.isFinite(h) ? h : 22), 0)
  );
  const availW = paper.innerWidthPx * EXCEL_FIT_SAFETY;
  const availH = paper.innerHeightPx * EXCEL_FIT_SAFETY;

  let scale = 1;
  if (mode === "percent") {
    const pct = Number.isFinite(cfg.excelScalePercent) ? (cfg.excelScalePercent as number) : 100;
    scale = Math.min(EXCEL_MAX_SCALE, Math.max(EXCEL_MIN_SCALE, pct / 100));
  } else if (mode === "fit-width") {
    scale = Math.min(1, Math.max(EXCEL_MIN_SCALE, availW / naturalWidthPx));
  } else if (mode === "fit-height") {
    scale = Math.min(1, Math.max(EXCEL_MIN_SCALE, availH / naturalHeightPx));
  } else {
    scale = Math.min(
      1,
      Math.max(EXCEL_MIN_SCALE, Math.min(availW / naturalWidthPx, availH / naturalHeightPx))
    );
  }

  return { scale, mode, naturalWidthPx, naturalHeightPx };
}

export interface ParsedPageRange {
  valid: boolean;
  pages: Set<number> | null;
  error: string | null;
}

/**
 * Parse page range like "1-3, 5, 8-10" (supports Chinese commas).
 * Empty string returns { valid: true, pages: null, error: null } meaning all pages.
 */
export function parsePageRange(raw: string | undefined, totalPages: number): ParsedPageRange {
  const trimmed = (raw || "").trim();
  if (!trimmed) {
    return { valid: true, pages: null, error: null };
  }
  const safeTotal = Math.max(1, totalPages);
  const tokens = trimmed
    .split(/[,，]+/)
    .map((s) => s.trim())
    .filter(Boolean);
  if (tokens.length === 0) {
    return { valid: true, pages: null, error: null };
  }

  const pages = new Set<number>();
  for (const token of tokens) {
    const rangeMatch = token.match(/^(\d+)\s*[-–—~]\s*(\d+)$/);
    if (rangeMatch) {
      const start = Number.parseInt(rangeMatch[1], 10);
      const end = Number.parseInt(rangeMatch[2], 10);
      if (start < 1 || end < 1) {
        return { valid: false, pages: null, error: "页码必须从 1 开始" };
      }
      if (start > end) {
        return { valid: false, pages: null, error: `页码范围 ${start}-${end} 无效` };
      }
      if (end > safeTotal) {
        return { valid: false, pages: null, error: `页码 ${end} 超出总页数（${safeTotal}）` };
      }
      for (let p = start; p <= end; p++) pages.add(p);
      continue;
    }

    if (/^\d+$/.test(token)) {
      const page = Number.parseInt(token, 10);
      if (page < 1 || page > safeTotal) {
        return { valid: false, pages: null, error: `页码 ${page} 超出总页数（1-${safeTotal}）` };
      }
      pages.add(page);
      continue;
    }

    return {
      valid: false,
      pages: null,
      error: `无法识别页码 "${token}"（示例: 1-3, 5）`,
    };
  }

  return { valid: true, pages, error: null };
}
