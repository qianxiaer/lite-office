import type { PrintConfig, PptSlide } from "../api/office";

export interface ExcelPrintCell {
  text: string;
  hidden: boolean;
  rowSpan?: number;
  colSpan?: number;
  style: Record<string, string | undefined>;
}

export interface ExcelPrintPreviewPayload {
  kind: "excel";
  sheetName: string;
  rows: number;
  cols: number;
  totalRows: number;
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
  widthPx: number;
  heightPx: number;
  marginPx: number;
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

const MARGIN_MM: Record<PrintConfig["margin"], number> = {
  normal: 14,
  narrow: 6,
  wide: 22,
};

export function getPaperMetrics(cfg: PrintConfig): PaperMetrics {
  const base = PAPER_SIZE_MM[cfg.paperSize] || PAPER_SIZE_MM.A4;
  const widthMm = cfg.orientation === "landscape" ? base.h : base.w;
  const heightMm = cfg.orientation === "landscape" ? base.w : base.h;
  const marginMm = MARGIN_MM[cfg.margin] ?? MARGIN_MM.normal;
  const widthPx = widthMm * PX_PER_MM;
  const heightPx = heightMm * PX_PER_MM;
  const marginPx = marginMm * PX_PER_MM;
  return {
    widthMm,
    heightMm,
    marginMm,
    widthPx,
    heightPx,
    marginPx,
    innerWidthPx: Math.max(40, widthPx - marginPx * 2),
    innerHeightPx: Math.max(40, heightPx - marginPx * 2),
  };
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
