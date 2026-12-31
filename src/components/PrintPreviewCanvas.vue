<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue";
import {
  AlertTriangle,
  ChevronLeft,
  ChevronRight,
  Maximize2,
  ZoomIn,
  ZoomOut,
} from "lucide-vue-next";
import type { PrintConfig } from "../api/office";
import {
  computeExcelPrintScale,
  getPaperMetrics,
  parsePageRange,
  resolveExcelScaleMode,
  type ExcelPrintCell,
  type ExcelPrintPreviewPayload,
  type PrintPreviewPayload,
  type WordDocxPrintPreviewPayload,
} from "../utils/printLayout";
import { fontFamilyToCss } from "../utils/fonts";
import PptSlideRenderer from "./PptSlideRenderer.vue";

const props = defineProps<{
  payload: PrintPreviewPayload | null;
  config: PrintConfig;
  docTitle?: string;
}>();

const emit = defineEmits<{
  (e: "total-pages", total: number): void;
  (e: "quick-update", patch: Partial<PrintConfig>): void;
  (e: "excel-scale-resolved", scale: number): void;
}>();

type ZoomMode = "fit-width" | "fit-page" | "custom";

const viewportEl = ref<HTMLElement | null>(null);
const measureHostEl = ref<HTMLElement | null>(null);
const viewportW = ref(720);
const viewportH = ref(560);
const zoomMode = ref<ZoomMode>("fit-page");
const customScale = ref(0.85);
const currentViewPage = ref(1);
const onlySelectedPages = ref(false);
const pageRefs = new Map<number, HTMLElement>();

// Measured pagination slices
const excelRowPages = ref<number[][]>([]);
const excelOverflowPct = ref(0);
const resolvedExcelScale = ref(1);
const markdownHtmlPages = ref<string[]>([]);
const wordDraftPages = ref<Array<Array<{ text: string; isHeading: boolean }>>>([]);
const wordDocxPages = ref<string[]>([]);
let lastWordMeasurePayload: WordDocxPrintPreviewPayload | null = null;
let lastWordMeasureKey = "";

const paper = computed(() => getPaperMetrics(props.config));

const activeExcelScale = computed(() => {
  if (props.payload?.kind !== "excel") return 1;
  return resolvedExcelScale.value;
});

const excelTableWidthPx = computed(() => {
  if (props.payload?.kind !== "excel") return 0;
  const s = activeExcelScale.value;
  const headerW = props.config.showHeaders ? 34 : 0;
  const colsSum = props.payload.colWidths.reduce(
    (sum, w) => sum + (w > 0 && Number.isFinite(w) ? w : 108),
    0
  );
  return Math.round((headerW + colsSum) * s * 100) / 100;
});

const excelTableStyle = computed(() => {
  if (props.payload?.kind !== "excel") return undefined;
  const s = activeExcelScale.value;
  const defaultPt = props.payload.defaultFontSizePt ?? 11;
  return {
    tableLayout: "fixed" as const,
    width: `${excelTableWidthPx.value}px`,
    fontFamily: fontFamilyToCss(props.payload.defaultFontFamily || "等线"),
    fontSize: `${(defaultPt * s).toFixed(2)}pt`,
    "--print-pad-y": `${(1.5 * s).toFixed(2)}px`,
    "--print-pad-x": `${(3.0 * s).toFixed(2)}px`,
    marginLeft: props.config.horizontalCentered ? "auto" : undefined,
    marginRight: props.config.horizontalCentered ? "auto" : undefined,
  };
});

const excelRepeatIndices = computed(() => {
  if (props.payload?.kind !== "excel") return [];
  const raw = props.payload.repeatRowCount ?? 0;
  const count = Math.max(0, Math.min(raw, props.payload.rows - 1));
  return Array.from({ length: count }, (_, i) => i);
});

function excelCellStyle(cell: ExcelPrintCell): Record<string, string | undefined> {
  if (!cell.fontSizePt) return cell.style;
  return {
    ...cell.style,
    fontSize: `${(cell.fontSizePt * activeExcelScale.value).toFixed(2)}pt`,
  };
}

function setPageRef(pageNum: number, el: unknown) {
  if (el instanceof HTMLElement) pageRefs.set(pageNum, el);
  else pageRefs.delete(pageNum);
}

function colLabel(idx: number): string {
  let n = idx;
  let s = "";
  while (n >= 0) {
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

function excelRowStyle(rIdx: number): Record<string, string> | undefined {
  if (props.payload?.kind !== "excel") return undefined;
  const h = props.payload.rowHeights?.[rIdx];
  if (typeof h === "number" && Number.isFinite(h) && h > 0) {
    return { height: `${(h * activeExcelScale.value).toFixed(2)}px` };
  }
  return undefined;
}

/** Total rendered physical pages across all document kinds. */
const totalPages = computed(() => {
  const p = props.payload;
  if (!p) return 1;
  if (p.kind === "ppt") return Math.max(1, p.slides.length);
  if (p.kind === "word_docx") {
    return Math.max(1, wordDocxPages.value.length || p.sectionHtmls.length);
  }
  if (p.kind === "excel") return Math.max(1, excelRowPages.value.length);
  if (p.kind === "markdown") return Math.max(1, markdownHtmlPages.value.length);
  if (p.kind === "word_draft") return Math.max(1, wordDraftPages.value.length);
  return 1;
});

watch(
  totalPages,
  (val) => {
    emit("total-pages", val);
    if (currentViewPage.value > val) currentViewPage.value = val;
  },
  { immediate: true }
);

const parsedRange = computed(() =>
  parsePageRange(props.config.pageRange, totalPages.value)
);

const selectedPageCount = computed(() => {
  if (!parsedRange.value.valid || !parsedRange.value.pages) return totalPages.value;
  return parsedRange.value.pages.size;
});

function isPageSelected(pageNum: number): boolean {
  if (!parsedRange.value.valid || !parsedRange.value.pages) return true;
  return parsedRange.value.pages.has(pageNum);
}

const isWordFlowSplit = computed(() => {
  const p = props.payload;
  return Boolean(
    p?.kind === "word_docx" &&
      wordDocxPages.value.length > Math.max(1, p.sectionHtmls.length)
  );
});

const isEstimatedPagination = computed(() => {
  const k = props.payload?.kind;
  return (
    k === "excel" ||
    k === "markdown" ||
    k === "word_draft" ||
    isWordFlowSplit.value
  );
});

function shouldRenderWordPage(pageNum: number): boolean {
  if (totalPages.value <= 20) return true;
  return Math.abs(pageNum - currentViewPage.value) <= 5;
}

const pptLandscapeAdvice = computed(() => {
  if (props.payload?.kind !== "ppt") return false;
  return (
    props.payload.slideWidthEmu > props.payload.slideHeightEmu &&
    props.config.orientation === "portrait"
  );
});

const pptSlideRatio = computed(() => {
  if (props.payload?.kind !== "ppt") return 16 / 9;
  const { slideWidthEmu, slideHeightEmu } = props.payload;
  const r = slideHeightEmu > 0 ? slideWidthEmu / slideHeightEmu : 16 / 9;
  return Number.isFinite(r) ? Math.min(Math.max(r, 0.25), 4) : 16 / 9;
});

function pptBoxStyle(hasNotes: boolean): Record<string, string> {
  const ratio = pptSlideRatio.value;
  const availW = paper.value.innerWidthPx;
  const notesReserve = hasNotes ? Math.min(120, paper.value.innerHeightPx * 0.24) : 0;
  const availH = Math.max(80, paper.value.innerHeightPx - notesReserve);
  let w = availW;
  let h = w / ratio;
  if (h > availH) {
    h = availH;
    w = h * ratio;
  }
  return {
    width: `${Math.round(w)}px`,
    height: `${Math.round(h)}px`,
  };
}

/** Scope docx-preview CSS away from global body/html selectors. */
const scopedWordCss = computed(() => {
  if (props.payload?.kind !== "word_docx") return "";
  return props.payload.stylesCss
    .replace(/(^|[},])\s*body\b/gi, "$1 .docx-preview-scope")
    .replace(/(^|[},])\s*html\b/gi, "$1 .docx-preview-scope");
});

const scaleFactor = computed(() => {
  const availW = Math.max(240, viewportW.value - 52);
  const availH = Math.max(220, viewportH.value - 48);
  if (zoomMode.value === "fit-width") {
    return Math.min(Math.max(availW / paper.value.widthPx, 0.25), 1.35);
  }
  if (zoomMode.value === "fit-page") {
    const sw = availW / paper.value.widthPx;
    const sh = availH / paper.value.heightPx;
    return Math.min(Math.max(Math.min(sw, sh), 0.22), 1.35);
  }
  return Math.min(Math.max(customScale.value, 0.35), 1.6);
});

const zoomLabel = computed(() => `${Math.round(scaleFactor.value * 100)}%`);

function stepZoom(delta: number) {
  const base = scaleFactor.value;
  zoomMode.value = "custom";
  customScale.value = Math.min(Math.max(Math.round((base + delta) * 20) / 20, 0.35), 1.6);
}

function jumpToPage(pageNum: number) {
  const clamped = Math.min(Math.max(pageNum, 1), totalPages.value);
  currentViewPage.value = clamped;
  const el = pageRefs.get(clamped);
  if (el) {
    el.scrollIntoView({ behavior: "smooth", block: "start" });
  }
}

// --- Offscreen pagination measurements ---
async function recomputePagination() {
  const p = props.payload;
  if (!p) return;

  if (p.kind === "ppt") {
    excelOverflowPct.value = 0;
    return;
  }

  const maxH = paper.value.innerHeightPx;
  const maxW = paper.value.innerWidthPx;

  if (p.kind === "word_docx") {
    excelOverflowPct.value = 0;
    const measureKey = `${p.sectionHtmls.length}:${Math.round(maxW)}:${Math.round(maxH)}`;
    if (lastWordMeasurePayload === p && lastWordMeasureKey === measureKey) {
      return;
    }
    if (lastWordMeasurePayload !== p) {
      wordDocxPages.value = [];
    }
    lastWordMeasurePayload = p;
    lastWordMeasureKey = measureKey;
    await nextTick();
    if (props.payload !== p) return;
    const host = measureHostEl.value;
    if (!host) return;
    measureWordDocx(host, p, maxH);
    return;
  }

  if (p.kind === "excel") {
    const initial = computeExcelPrintScale(p.colWidths, p.rowHeights || [], props.config);
    resolvedExcelScale.value = initial.scale;
    await nextTick();
    const host = measureHostEl.value;
    if (!host) return;
    await measureExcel(host, p, maxW, maxH, 0);
    return;
  }

  await nextTick();
  const host = measureHostEl.value;
  if (!host) return;

  if (p.kind === "markdown") {
    measureMarkdown(host, p.html, maxH);
  } else if (p.kind === "word_draft") {
    measureWordDraft(host, p.blocks, maxH);
  }
}

async function measureExcel(
  host: HTMLElement,
  p: ExcelPrintPreviewPayload,
  maxW: number,
  maxH: number,
  pass: number
) {
  const table = host.querySelector(".measure-excel-table") as HTMLTableElement | null;
  if (!table) {
    excelRowPages.value = [Array.from({ length: p.rows }, (_, i) => i)];
    excelOverflowPct.value = 0;
    emit("excel-scale-resolved", resolvedExcelScale.value);
    return;
  }

  const mode = resolveExcelScaleMode(props.config);
  const totalH = table.getBoundingClientRect().height;
  if (
    pass === 0 &&
    (mode === "fit-page" || mode === "fit-height") &&
    totalH > maxH * 0.995 &&
    resolvedExcelScale.value > 0.25
  ) {
    const ratio = (maxH * 0.98) / Math.max(1, totalH);
    const refined = Math.max(0.25, Math.min(resolvedExcelScale.value, resolvedExcelScale.value * ratio));
    if (refined < resolvedExcelScale.value - 0.002) {
      resolvedExcelScale.value = Math.round(refined * 1000) / 1000;
      await nextTick();
      await measureExcel(host, p, maxW, maxH, 1);
      return;
    }
  }

  emit("excel-scale-resolved", resolvedExcelScale.value);

  // Check horizontal overflow only when using unscaled/percent mode
  if (mode === "percent" && table.scrollWidth > maxW + 4) {
    excelOverflowPct.value = Math.round(((table.scrollWidth - maxW) / maxW) * 100);
  } else {
    excelOverflowPct.value = 0;
  }

  const headEl = table.querySelector("thead") as HTMLElement | null;
  const headH = headEl ? headEl.getBoundingClientRect().height : 0;
  const bodyRows = Array.from(table.querySelectorAll("tbody tr")) as HTMLElement[];
  const repeatCount = Math.max(0, Math.min(p.repeatRowCount ?? 0, bodyRows.length - 1));
  let repeatHeadH = 0;
  for (let r = 0; r < repeatCount; r++) {
    repeatHeadH += Math.max(8, bodyRows[r]?.getBoundingClientRect().height || 18);
  }

  if (
    (mode === "fit-page" || mode === "fit-height") &&
    bodyRows.length > 0 &&
    table.getBoundingClientRect().height <= maxH + 1.5
  ) {
    excelRowPages.value = [Array.from({ length: bodyRows.length }, (_, i) => i)];
    return;
  }

  const pages: number[][] = [];
  let currentRows: number[] = [];
  let usedH = headH;

  for (let i = 0; i < bodyRows.length; i++) {
    const rowH = Math.max(8, bodyRows[i].getBoundingClientRect().height || 18);
    if (currentRows.length > 0 && i >= repeatCount && usedH + rowH > maxH) {
      pages.push(currentRows);
      currentRows = [i];
      usedH = headH + repeatHeadH + rowH;
    } else {
      currentRows.push(i);
      usedH += rowH;
    }
  }
  if (currentRows.length > 0 || pages.length === 0) {
    pages.push(currentRows);
  }
  excelRowPages.value = pages;
}

function measureMarkdown(host: HTMLElement, html: string, maxH: number) {
  const container = host.querySelector(".measure-md-paper") as HTMLElement | null;
  if (!container) {
    markdownHtmlPages.value = [html];
    return;
  }
  const children = Array.from(container.children) as HTMLElement[];
  if (children.length === 0) {
    markdownHtmlPages.value = [html || "<p style='color:#94a3b8'>（空文档）</p>"];
    return;
  }

  const pages: string[] = [];
  let bucket: HTMLElement[] = [];
  let usedH = 0;

  for (let i = 0; i < children.length; i++) {
    const el = children[i];
    const rect = el.getBoundingClientRect();
    const cs = window.getComputedStyle(el);
    const mt = parseFloat(cs.marginTop) || 0;
    const mb = parseFloat(cs.marginBottom) || 0;
    const blockH = Math.max(8, rect.height + mt + mb);

    const isHeading = /^H[1-4]$/.test(el.tagName);
    const nextH =
      isHeading && i + 1 < children.length
        ? children[i + 1].getBoundingClientRect().height
        : 0;

    const shouldBreak =
      bucket.length > 0 &&
      (usedH + blockH > maxH || (isHeading && usedH + blockH + Math.min(nextH, 80) > maxH));

    if (shouldBreak) {
      pages.push(bucket.map((n) => n.outerHTML).join(""));
      bucket = [el];
      usedH = blockH;
    } else {
      bucket.push(el);
      usedH += blockH;
    }
  }

  if (bucket.length > 0 || pages.length === 0) {
    pages.push(bucket.map((n) => n.outerHTML).join(""));
  }
  markdownHtmlPages.value = pages;
}

function measureWordDraft(
  host: HTMLElement,
  blocks: Array<{ text: string; isHeading: boolean }>,
  maxH: number
) {
  if (blocks.length === 0) {
    wordDraftPages.value = [[]];
    return;
  }
  const container = host.querySelector(".measure-word-draft") as HTMLElement | null;
  if (!container) {
    wordDraftPages.value = [blocks];
    return;
  }
  const children = Array.from(container.children) as HTMLElement[];
  const pages: Array<Array<{ text: string; isHeading: boolean }>> = [];
  let bucket: Array<{ text: string; isHeading: boolean }> = [];
  let usedH = 0;

  for (let i = 0; i < blocks.length; i++) {
    const el = children[i];
    const h = el ? Math.max(16, el.getBoundingClientRect().height + 8) : 24;
    if (bucket.length > 0 && usedH + h > maxH) {
      pages.push(bucket);
      bucket = [blocks[i]];
      usedH = h;
    } else {
      bucket.push(blocks[i]);
      usedH += h;
    }
  }
  if (bucket.length > 0 || pages.length === 0) {
    pages.push(bucket);
  }
  wordDraftPages.value = pages;
}

function formatAttrTag(tag: string, el: Element | null, extraClass?: string): string {
  const attrs: string[] = [];
  let hasClass = false;
  if (el) {
    for (const a of Array.from(el.attributes)) {
      if (a.name === "class") {
        hasClass = true;
        const cls = extraClass ? `${a.value} ${extraClass}`.trim() : a.value;
        attrs.push(`class="${cls.replace(/"/g, "&quot;")}"`);
      } else {
        attrs.push(`${a.name}="${a.value.replace(/"/g, "&quot;")}"`);
      }
    }
  }
  if (!hasClass && extraClass) {
    attrs.push(`class="${extraClass}"`);
  }
  return `<${tag}${attrs.length ? " " + attrs.join(" ") : ""}>`;
}

function splitTableForPrint(
  table: HTMLTableElement,
  bodyMaxH: number,
  wrapPage: (chunks: string[]) => string,
  pages: string[],
  currentChunks: string[],
  usedH: number,
  prevMb: number
): { currentChunks: string[]; usedH: number; prevMb: number } {
  const tRect = table.getBoundingClientRect();
  const tCs = window.getComputedStyle(table);
  const tMt = parseFloat(tCs.marginTop) || 0;
  const tMb = parseFloat(tCs.marginBottom) || 0;
  const colGapBefore = currentChunks.length > 0 ? Math.max(prevMb, tMt) : 0;
  const fullH = Math.max(16, tRect.height);

  if (currentChunks.length === 0 && fullH <= bodyMaxH) {
    currentChunks.push(table.outerHTML);
    return { currentChunks, usedH: fullH, prevMb: tMb };
  }
  if (currentChunks.length > 0 && usedH + colGapBefore + fullH <= bodyMaxH) {
    currentChunks.push(table.outerHTML);
    return { currentChunks, usedH: usedH + colGapBefore + fullH, prevMb: tMb };
  }
  if (currentChunks.length > 0 && fullH <= bodyMaxH && usedH > bodyMaxH * 0.55) {
    pages.push(wrapPage(currentChunks));
    return { currentChunks: [table.outerHTML], usedH: fullH, prevMb: tMb };
  }

  const colgroups = Array.from(table.children)
    .filter((c) => c.tagName === "COLGROUP")
    .map((c) => c.outerHTML)
    .join("");
  const theadEl = Array.from(table.children).find((c) => c.tagName === "THEAD") as HTMLElement | undefined;
  const theadHtml = theadEl ? theadEl.outerHTML : "";
  const theadH = theadEl ? Math.max(0, theadEl.getBoundingClientRect().height) : 0;

  const bodyRows: HTMLTableRowElement[] = [];
  for (const child of Array.from(table.children)) {
    if (child.tagName === "TBODY" || child.tagName === "TFOOT") {
      for (const tr of Array.from(child.children)) {
        if (tr.tagName === "TR") bodyRows.push(tr as HTMLTableRowElement);
      }
    } else if (child.tagName === "TR") {
      bodyRows.push(child as HTMLTableRowElement);
    }
  }

  if (bodyRows.length <= 1) {
    if (currentChunks.length > 0 && usedH + colGapBefore + fullH > bodyMaxH) {
      pages.push(wrapPage(currentChunks));
      currentChunks = [];
      usedH = 0;
      prevMb = 0;
    }
    currentChunks.push(table.outerHTML);
    return { currentChunks, usedH: usedH + fullH, prevMb: tMb };
  }

  // Group rows spanned by rowSpan so vertical merges are not torn apart unless group > bodyMaxH
  const rowGroups: { html: string; h: number }[] = [];
  let gi = 0;
  while (gi < bodyRows.length) {
    let spanEnd = gi;
    let maxSpan = 1;
    for (let j = gi; j <= spanEnd && j < bodyRows.length; j++) {
      for (const cell of Array.from(bodyRows[j].cells)) {
        if (cell.rowSpan > 1) {
          spanEnd = Math.max(spanEnd, Math.min(bodyRows.length - 1, j + cell.rowSpan - 1));
          maxSpan = Math.max(maxSpan, cell.rowSpan);
        }
      }
    }
    let groupH = 0;
    let groupHtml = "";
    for (let j = gi; j <= spanEnd; j++) {
      groupH += Math.max(12, bodyRows[j].getBoundingClientRect().height || 18);
      groupHtml += bodyRows[j].outerHTML;
    }
    if (maxSpan > 1 && groupH > bodyMaxH * 0.9 && spanEnd > gi) {
      for (let j = gi; j <= spanEnd; j++) {
        rowGroups.push({
          html: bodyRows[j].outerHTML,
          h: Math.max(12, bodyRows[j].getBoundingClientRect().height || 18),
        });
      }
    } else {
      rowGroups.push({ html: groupHtml, h: groupH });
    }
    gi = spanEnd + 1;
  }

  const tableOpen = formatAttrTag("table", table);
  const wrapTable = (rowsHtml: string) => `${tableOpen}${colgroups}${theadHtml}<tbody>${rowsHtml}</tbody></table>`;

  let curRows: string[] = [];
  let tableBaseUsed = currentChunks.length > 0 ? usedH + colGapBefore : 0;
  let curTableH = theadH;

  for (const grp of rowGroups) {
    if (
      curRows.length > 0 &&
      tableBaseUsed + curTableH + grp.h > bodyMaxH
    ) {
      currentChunks.push(wrapTable(curRows.join("")));
      pages.push(wrapPage(currentChunks));
      currentChunks = [];
      curRows = [grp.html];
      tableBaseUsed = 0;
      curTableH = theadH + grp.h;
    } else if (
      curRows.length === 0 &&
      currentChunks.length > 0 &&
      tableBaseUsed + theadH + grp.h > bodyMaxH
    ) {
      pages.push(wrapPage(currentChunks));
      currentChunks = [];
      curRows = [grp.html];
      tableBaseUsed = 0;
      curTableH = theadH + grp.h;
    } else {
      curRows.push(grp.html);
      curTableH += grp.h;
    }
  }

  if (curRows.length > 0) {
    currentChunks.push(wrapTable(curRows.join("")));
    return {
      currentChunks,
      usedH: tableBaseUsed + curTableH,
      prevMb: tMb,
    };
  }
  return { currentChunks, usedH: tableBaseUsed, prevMb: tMb };
}

function measureWordDocx(
  host: HTMLElement,
  p: WordDocxPrintPreviewPayload,
  maxH: number
) {
  const container = host.querySelector(".measure-word-docx") as HTMLElement | null;
  if (!container) {
    wordDocxPages.value = [...p.sectionHtmls];
    return;
  }
  const sections = Array.from(container.querySelectorAll("section.docx")) as HTMLElement[];
  if (sections.length === 0) {
    wordDocxPages.value = [...p.sectionHtmls];
    return;
  }

  const pages: string[] = [];

  for (let sIdx = 0; sIdx < sections.length; sIdx++) {
    const sec = sections[sIdx];
    const secH = sec.getBoundingClientRect().height;
    if (secH <= maxH + 2) {
      pages.push(p.sectionHtmls[sIdx] || sec.outerHTML);
      continue;
    }

    const headerEl = Array.from(sec.children).find((c) => c.tagName === "HEADER") as HTMLElement | undefined;
    const footerEl = Array.from(sec.children).find((c) => c.tagName === "FOOTER") as HTMLElement | undefined;
    const headerHtml = headerEl ? headerEl.outerHTML : "";
    const footerHtml = footerEl ? footerEl.outerHTML : "";
    const headerH = headerEl ? Math.max(0, headerEl.getBoundingClientRect().height) : 0;
    const footerH = footerEl ? Math.max(0, footerEl.getBoundingClientRect().height) : 0;
    const bodyMaxH = Math.max(120, maxH - headerH - footerH);

    const articleEl = Array.from(sec.children).find((c) => c.tagName === "ARTICLE") as HTMLElement | undefined;
    const secOpen = formatAttrTag("section", sec);
    const articleOpen = articleEl ? formatAttrTag("article", articleEl) : "<article>";
    const wrapPage = (chunks: string[]) =>
      `${secOpen}${headerHtml}${articleOpen}${chunks.join("")}</article>${footerHtml}</section>`;

    const blocks = articleEl
      ? (Array.from(articleEl.children) as HTMLElement[])
      : (Array.from(sec.children).filter(
          (c) => c.tagName !== "HEADER" && c.tagName !== "FOOTER"
        ) as HTMLElement[]);

    if (blocks.length === 0) {
      pages.push(p.sectionHtmls[sIdx] || sec.outerHTML);
      continue;
    }

    let currentChunks: string[] = [];
    let usedH = 0;
    let prevMb = 0;

    for (let i = 0; i < blocks.length; i++) {
      const el = blocks[i];
      const cs = window.getComputedStyle(el);
      const breakBefore = (cs.breakBefore || cs.pageBreakBefore || "").toLowerCase();
      if ((breakBefore === "page" || breakBefore === "always") && currentChunks.length > 0) {
        pages.push(wrapPage(currentChunks));
        currentChunks = [];
        usedH = 0;
        prevMb = 0;
      }

      if (el.tagName === "TABLE") {
        const res = splitTableForPrint(
          el as HTMLTableElement,
          bodyMaxH,
          wrapPage,
          pages,
          currentChunks,
          usedH,
          prevMb
        );
        currentChunks = res.currentChunks;
        usedH = res.usedH;
        prevMb = res.prevMb;
        continue;
      }

      const rect = el.getBoundingClientRect();
      const mt = parseFloat(cs.marginTop) || 0;
      const mb = parseFloat(cs.marginBottom) || 0;
      const gap = currentChunks.length > 0 ? Math.max(prevMb, mt) : 0;
      const blockH = Math.max(8, rect.height);
      const isHeadingLike =
        /^H[1-6]$/.test(el.tagName) ||
        (cs.breakAfter || cs.pageBreakAfter || "").toLowerCase() === "avoid";
      const nextKeep =
        isHeadingLike && i + 1 < blocks.length
          ? Math.min(blocks[i + 1].getBoundingClientRect().height || 0, 48)
          : 0;

      if (currentChunks.length > 0 && usedH + gap + blockH + nextKeep > bodyMaxH) {
        pages.push(wrapPage(currentChunks));
        currentChunks = [el.outerHTML];
        usedH = blockH;
        prevMb = mb;
      } else {
        currentChunks.push(el.outerHTML);
        usedH += gap + blockH;
        prevMb = mb;
      }
    }

    if (currentChunks.length > 0) {
      pages.push(wrapPage(currentChunks));
    }
  }

  wordDocxPages.value = pages.length > 0 ? pages : [...p.sectionHtmls];
}

watch(
  [
    () => props.payload,
    () => props.config.paperSize,
    () => props.config.orientation,
    () => props.config.margin,
    () => props.config.sheetMarginsMm,
    () => props.config.fitWidth,
    () => props.config.excelScaleMode,
    () => props.config.excelScalePercent,
    () => props.config.showGrid,
    () => props.config.showHeaders,
    () => props.config.horizontalCentered,
    () => props.config.verticalCentered,
    () => props.config.showPageNumbers,
  ],
  () => {
    void recomputePagination();
  },
  { immediate: true, deep: false }
);

let resizeObs: ResizeObserver | null = null;
let resizeRaf = 0;
function updateViewportSize() {
  if (resizeRaf) return;
  resizeRaf = window.requestAnimationFrame(() => {
    resizeRaf = 0;
    const el = viewportEl.value;
    if (!el) return;
    viewportW.value = el.clientWidth;
    viewportH.value = el.clientHeight;
  });
}

function onViewportScroll() {
  const el = viewportEl.value;
  if (!el) return;
  const scrollTop = el.scrollTop;
  let closest = 1;
  let bestDist = Infinity;
  for (const [pageNum, node] of pageRefs.entries()) {
    const dist = Math.abs(node.offsetTop - 20 - scrollTop);
    if (dist < bestDist) {
      bestDist = dist;
      closest = pageNum;
    }
  }
  currentViewPage.value = closest;
}

onMounted(() => {
  updateViewportSize();
  if (viewportEl.value && typeof ResizeObserver !== "undefined") {
    resizeObs = new ResizeObserver(updateViewportSize);
    resizeObs.observe(viewportEl.value);
  }
  void recomputePagination();
});

onBeforeUnmount(() => {
  if (resizeRaf) window.cancelAnimationFrame(resizeRaf);
  resizeObs?.disconnect();
});

const visiblePageNumbers = computed(() => {
  const all = Array.from({ length: totalPages.value }, (_, i) => i + 1);
  if (!onlySelectedPages.value || !parsedRange.value.valid || !parsedRange.value.pages) {
    return all;
  }
  return all.filter((n) => parsedRange.value.pages!.has(n));
});
</script>

<template>
  <div class="preview-shell">
    <component :is="'style'" v-if="payload?.kind === 'word_docx' && scopedWordCss">{{
      scopedWordCss
    }}</component>
    <!-- Preview top bar -->
    <div class="preview-toolbar">
      <div class="preview-page-nav">
        <button
          type="button"
          class="btn btn-icon btn-xs"
          :disabled="currentViewPage <= 1"
          title="上一页"
          @click="jumpToPage(currentViewPage - 1)"
        >
          <ChevronLeft :size="14" />
        </button>
        <span class="preview-page-text">
          第 {{ currentViewPage }} / {{ totalPages }} 页
        </span>
        <button
          type="button"
          class="btn btn-icon btn-xs"
          :disabled="currentViewPage >= totalPages"
          title="下一页"
          @click="jumpToPage(currentViewPage + 1)"
        >
          <ChevronRight :size="14" />
        </button>

        <span v-if="parsedRange.pages && parsedRange.valid" class="selected-count-pill">
          将打印 {{ selectedPageCount }} / {{ totalPages }} 页
        </span>

        <label v-if="parsedRange.pages && parsedRange.valid" class="only-sel-check">
          <input v-model="onlySelectedPages" type="checkbox" />
          <span>仅看选中页</span>
        </label>
      </div>

      <div class="preview-zoom-group">
        <button
          type="button"
          class="btn btn-xs"
          :class="{ active: zoomMode === 'fit-width' }"
          @click="zoomMode = 'fit-width'"
        >
          适应宽度
        </button>
        <button
          type="button"
          class="btn btn-xs"
          :class="{ active: zoomMode === 'fit-page' }"
          @click="zoomMode = 'fit-page'"
        >
          <Maximize2 :size="12" />
          整页
        </button>
        <button type="button" class="btn btn-icon btn-xs" title="缩小" @click="stepZoom(-0.15)">
          <ZoomOut :size="13" />
        </button>
        <span class="zoom-readout">{{ zoomLabel }}</span>
        <button type="button" class="btn btn-icon btn-xs" title="放大" @click="stepZoom(0.15)">
          <ZoomIn :size="13" />
        </button>
      </div>
    </div>

    <!-- Contextual anti-waste advice banners -->
    <div v-if="pptLandscapeAdvice" class="preview-advice">
      <AlertTriangle :size="14" />
      <span>当前为纵向纸张，宽屏演示文稿上下留白较多，建议切换为横向打印。</span>
      <button
        type="button"
        class="btn btn-xs advice-btn"
        @click="emit('quick-update', { orientation: 'landscape' })"
      >
        一键切换横向
      </button>
    </div>

    <div v-else-if="excelOverflowPct > 0" class="preview-advice">
      <AlertTriangle :size="14" />
      <span>
        当前表格列宽超出纸张约 {{ excelOverflowPct }}%，部分列将被截断到后续页，建议调整版式后再打印。
      </span>
      <button
        type="button"
        class="btn btn-xs advice-btn"
        @click="emit('quick-update', { excelScaleMode: 'fit-width', fitWidth: true })"
      >
        开启适应一页宽
      </button>
      <button
        v-if="config.orientation === 'portrait'"
        type="button"
        class="btn btn-xs advice-btn"
        @click="emit('quick-update', { orientation: 'landscape' })"
      >
        切换横向
      </button>
    </div>

    <div
      v-if="payload?.kind === 'excel' && payload.truncatedPreview"
      class="preview-advice info"
    >
      <span>
        表格内容较多（共 {{ payload.totalRows }} 行），预览仅展示前 {{ payload.rows }} 行，实际打印将包含全部有效内容。
      </span>
    </div>

    <!-- Scrollable paper desk -->
    <div ref="viewportEl" class="preview-desk" @scroll="onViewportScroll">
      <div
        v-for="pageNum in visiblePageNumbers"
        :key="`sheet-${pageNum}`"
        :ref="(el) => setPageRef(pageNum, el)"
        class="paper-slot"
        :class="{ skipped: !isPageSelected(pageNum) }"
      >
        <div
          class="paper-scale-box"
          :style="{
            width: `${Math.round(paper.widthPx * scaleFactor)}px`,
            height: `${Math.round(paper.heightPx * scaleFactor)}px`,
          }"
        >
          <div
            class="paper-sheet"
            :style="{
              width: `${paper.widthPx}px`,
              height: `${paper.heightPx}px`,
              padding: `${paper.marginTopPx}px ${paper.marginRightPx}px ${paper.marginBottomPx}px ${paper.marginLeftPx}px`,
              transform: `scale(${scaleFactor})`,
            }"
          >
            <div
              class="paper-margin-guide"
              :style="{
                top: `${paper.marginTopPx}px`,
                right: `${paper.marginRightPx}px`,
                bottom: `${paper.marginBottomPx}px`,
                left: `${paper.marginLeftPx}px`,
              }"
            />
            <div v-if="!isPageSelected(pageNum)" class="skip-badge">跳过打印</div>

            <!-- PPT Page -->
            <div v-if="payload?.kind === 'ppt'" class="paper-ppt-wrap">
              <div
                class="paper-ppt-frame"
                :style="
                  pptBoxStyle(
                    Boolean(config.pptIncludeNotes && payload.slides[pageNum - 1]?.notes)
                  )
                "
              >
                <PptSlideRenderer
                  v-if="payload.slides[pageNum - 1]"
                  :slide="payload.slides[pageNum - 1]"
                  :slide-width-emu="payload.slideWidthEmu"
                  :slide-height-emu="payload.slideHeightEmu"
                />
              </div>
              <div
                v-if="config.pptIncludeNotes && payload.slides[pageNum - 1]?.notes"
                class="paper-ppt-notes"
              >
                <strong>演讲者备注：</strong>{{ payload.slides[pageNum - 1].notes }}
              </div>
            </div>

            <!-- Excel Page -->
            <div
              v-else-if="payload?.kind === 'excel'"
              class="paper-flow-clip"
              :class="{ 'v-centered': Boolean(config.verticalCentered) }"
            >
              <table
                class="excel-print-table preview-excel-table"
                :class="{ 'show-grid': config.showGrid }"
                :style="excelTableStyle"
              >
                <colgroup>
                  <col
                    v-if="config.showHeaders"
                    :style="{ width: `${(34 * activeExcelScale).toFixed(2)}px` }"
                  />
                  <col
                    v-for="(w, idx) in payload.colWidths"
                    :key="idx"
                    :style="{ width: `${((w > 0 ? w : 108) * activeExcelScale).toFixed(2)}px` }"
                  />
                </colgroup>
                <thead v-if="config.showHeaders || (pageNum > 1 && excelRepeatIndices.length > 0)">
                  <tr v-if="config.showHeaders">
                    <th></th>
                    <th v-for="c in payload.cols" :key="c">{{ colLabel((payload.startCol ?? 0) + c - 1) }}</th>
                  </tr>
                  <template v-if="pageNum > 1 && excelRepeatIndices.length > 0">
                    <tr
                      v-for="rIdx in excelRepeatIndices"
                      :key="`rep-${rIdx}`"
                      :style="excelRowStyle(rIdx)"
                    >
                      <th v-if="config.showHeaders">{{ (payload.startRow ?? 0) + rIdx + 1 }}</th>
                      <template v-for="(cell, cIdx) in payload.cells[rIdx] || []" :key="cIdx">
                        <td
                          v-if="!cell.hidden"
                          :rowspan="cell.rowSpan"
                          :colspan="cell.colSpan"
                          :style="excelCellStyle(cell)"
                        >
                          {{ cell.text }}
                        </td>
                      </template>
                    </tr>
                  </template>
                </thead>
                <tbody>
                  <tr v-for="rIdx in excelRowPages[pageNum - 1] || []" :key="rIdx" :style="excelRowStyle(rIdx)">
                    <th v-if="config.showHeaders">{{ (payload.startRow ?? 0) + rIdx + 1 }}</th>
                    <template v-for="(cell, cIdx) in payload.cells[rIdx] || []" :key="cIdx">
                      <td
                        v-if="!cell.hidden"
                        :rowspan="cell.rowSpan"
                        :colspan="cell.colSpan"
                        :style="excelCellStyle(cell)"
                      >
                        {{ cell.text }}
                      </td>
                    </template>
                  </tr>
                </tbody>
              </table>
            </div>

            <!-- Word Native DOCX Page -->
            <div v-else-if="payload?.kind === 'word_docx'" class="paper-word-docx docx-preview-scope">
              <div
                v-if="shouldRenderWordPage(pageNum)"
                class="docx-section-host"
                v-html="wordDocxPages[pageNum - 1] ?? payload.sectionHtmls[pageNum - 1] ?? ''"
              />
              <div v-else class="word-page-placeholder">第 {{ pageNum }} 页（滚动至此自动渲染）</div>
            </div>

            <!-- Word Draft Page -->
            <div v-else-if="payload?.kind === 'word_draft'" class="paper-flow-clip word-draft-preview">
              <template
                v-for="(b, bIdx) in wordDraftPages[pageNum - 1] || []"
                :key="`wd-${bIdx}`"
              >
                <h1 v-if="b.isHeading">{{ b.text }}</h1>
                <p v-else>{{ b.text }}</p>
              </template>
              <p
                v-if="(wordDraftPages[pageNum - 1] || []).length === 0"
                style="color: #94a3b8"
              >
                （空白文档）
              </p>
            </div>

            <!-- Markdown Page -->
            <div
              v-else-if="payload?.kind === 'markdown'"
              class="paper-flow-clip md-paper-preview"
              v-html="markdownHtmlPages[pageNum - 1] || ''"
            />
            <div
              v-if="config.showPageNumbers"
              class="paper-page-footer"
              :style="{ bottom: `${Math.max(4, Math.round(paper.marginBottomPx * 0.32))}px` }"
            >
              第 {{ pageNum }} 页 / 共 {{ totalPages }} 页
            </div>
          </div>
        </div>

        <div class="paper-caption">
          第 {{ pageNum }} 页
          <span v-if="!isPageSelected(pageNum)">（已排除）</span>
        </div>
      </div>
    </div>

    <!-- Bottom estimation note -->
    <div v-if="isEstimatedPagination" class="preview-footnote">
      注：表格与流式文档预览按 {{ config.paperSize }}
      {{ config.orientation === "landscape" ? "横向" : "纵向" }} 物理尺寸估算分页<span
        v-if="payload?.kind === 'excel'"
      >（当前缩放 {{ Math.round(activeExcelScale * 100) }}%）</span>，最终精确分页以系统打印窗口为准。
    </div>

    <!-- Hidden offscreen measurement container (exact printable inner width) -->
    <div
      ref="measureHostEl"
      class="measure-offscreen"
      aria-hidden="true"
      :style="{ width: `${paper.innerWidthPx}px` }"
    >
      <table
        v-if="payload?.kind === 'excel'"
        class="excel-print-table measure-excel-table"
        :class="{ 'show-grid': config.showGrid }"
        :style="excelTableStyle"
      >
        <colgroup>
          <col
            v-if="config.showHeaders"
            :style="{ width: `${(34 * activeExcelScale).toFixed(2)}px` }"
          />
          <col
            v-for="(w, idx) in payload.colWidths"
            :key="idx"
            :style="{ width: `${((w > 0 ? w : 108) * activeExcelScale).toFixed(2)}px` }"
          />
        </colgroup>
        <thead v-if="config.showHeaders">
          <tr>
            <th></th>
            <th v-for="c in payload.cols" :key="c">{{ colLabel((payload.startCol ?? 0) + c - 1) }}</th>
          </tr>
        </thead>
        <tbody>
          <tr v-for="(row, rIdx) in payload.cells" :key="rIdx" :style="excelRowStyle(rIdx)">
            <th v-if="config.showHeaders">{{ (payload.startRow ?? 0) + rIdx + 1 }}</th>
            <template v-for="(cell, cIdx) in row" :key="cIdx">
              <td
                v-if="!cell.hidden"
                :rowspan="cell.rowSpan"
                :colspan="cell.colSpan"
                :style="excelCellStyle(cell)"
              >
                {{ cell.text }}
              </td>
            </template>
          </tr>
        </tbody>
      </table>

      <div
        v-else-if="payload?.kind === 'markdown'"
        class="md-paper-preview measure-md-paper"
        v-html="payload.html"
      />

      <div
        v-else-if="payload?.kind === 'word_draft'"
        class="word-draft-preview measure-word-draft"
      >
        <template v-for="(b, bIdx) in payload.blocks" :key="`mwd-${bIdx}`">
          <h1 v-if="b.isHeading">{{ b.text }}</h1>
          <p v-else>{{ b.text }}</p>
        </template>
      </div>

      <div
        v-else-if="payload?.kind === 'word_docx'"
        class="measure-word-docx docx-preview-scope"
      >
        <div v-for="(secHtml, sIdx) in payload.sectionHtmls" :key="`mw-${sIdx}`" v-html="secHtml" />
      </div>
    </div>
  </div>
</template>

<style scoped>
.preview-shell {
  flex: 1;
  min-width: 0;
  min-height: 0;
  display: flex;
  flex-direction: column;
  background: #475569;
  position: relative;
}

.preview-toolbar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  flex-wrap: wrap;
  gap: 8px;
  padding: 7px 12px;
  background: #334155;
  color: #f8fafc;
  border-bottom: 1px solid rgba(255, 255, 255, 0.1);
  flex-shrink: 0;
}

.preview-page-nav,
.preview-zoom-group {
  display: flex;
  align-items: center;
  gap: 6px;
}

.preview-toolbar :deep(.btn) {
  color: #e2e8f0;
  border-color: rgba(255, 255, 255, 0.2);
  background: rgba(255, 255, 255, 0.08);
}

.preview-toolbar :deep(.btn:hover:not(:disabled)) {
  background: rgba(255, 255, 255, 0.18);
  color: #ffffff;
}

.preview-toolbar :deep(.btn.active) {
  background: var(--accent-primary, #1d4ed8);
  border-color: transparent;
  color: #ffffff;
}

.btn-xs {
  height: 24px;
  padding: 0 8px;
  font-size: 11.5px;
}

.preview-page-text,
.zoom-readout {
  font-variant-numeric: tabular-nums;
  font-size: 12px;
  color: #f1f5f9;
  min-width: 46px;
  text-align: center;
}

.selected-count-pill {
  font-size: 11.5px;
  padding: 2px 8px;
  border-radius: 999px;
  background: rgba(59, 130, 246, 0.28);
  color: #dbeafe;
}

.only-sel-check {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  font-size: 11.5px;
  color: #cbd5e1;
  cursor: pointer;
}

.preview-advice {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 8px;
  padding: 7px 12px;
  background: #fffbeb;
  color: #92400e;
  border-bottom: 1px solid #fde68a;
  font-size: 12px;
  flex-shrink: 0;
}

.preview-advice.info {
  background: #eff6ff;
  color: #1e40af;
  border-bottom-color: #bfdbfe;
}

.advice-btn {
  background: #ffffff;
  border: 1px solid #f59e0b;
  color: #92400e;
  font-weight: 600;
}

.advice-btn:hover {
  background: #fef3c7;
}

.preview-desk {
  flex: 1;
  min-height: 0;
  overflow: auto;
  padding: 20px 24px 44px;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 18px;
}

.paper-slot {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
  transition: opacity 150ms ease;
}

.paper-slot.skipped {
  opacity: 0.42;
}

.paper-scale-box {
  position: relative;
  flex-shrink: 0;
  box-shadow: 0 6px 24px rgba(15, 23, 42, 0.45);
}

.paper-sheet {
  position: relative;
  transform-origin: top left;
  background: #ffffff;
  color: #0f172a;
  box-sizing: border-box;
  overflow: hidden;
}

.paper-margin-guide {
  position: absolute;
  border: 1px dashed rgba(148, 163, 184, 0.25);
  pointer-events: none;
}

.skip-badge {
  position: absolute;
  top: 10px;
  right: 10px;
  z-index: 6;
  padding: 2px 8px;
  border-radius: 4px;
  background: #475569;
  color: #ffffff;
  font-size: 11px;
  font-weight: 600;
}

.paper-caption {
  font-size: 11.5px;
  color: #cbd5e1;
  font-variant-numeric: tabular-nums;
}

.paper-ppt-wrap {
  width: 100%;
  height: 100%;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 10px;
}

.paper-ppt-frame {
  border: 1px solid #e2e8f0;
  box-sizing: border-box;
  overflow: hidden;
  flex-shrink: 0;
}

.paper-ppt-notes {
  width: 100%;
  border-top: 1px solid #cbd5e1;
  padding-top: 8px;
  font-size: 12px;
  line-height: 1.5;
  color: #334155;
  white-space: pre-wrap;
  overflow: hidden;
}

.paper-flow-clip {
  width: 100%;
  height: 100%;
  overflow: hidden;
}

.paper-flow-clip.v-centered {
  display: flex;
  flex-direction: column;
  justify-content: center;
}

.paper-page-footer {
  position: absolute;
  left: 0;
  right: 0;
  text-align: center;
  font-size: 9pt;
  color: #475569;
  pointer-events: none;
  font-variant-numeric: tabular-nums;
}

/* Excel preview table matches print.css */
.preview-excel-table,
.measure-excel-table {
  border-collapse: collapse;
  table-layout: fixed;
  font-size: 10pt;
  color: #000000;
}

.preview-excel-table th,
.preview-excel-table td,
.measure-excel-table th,
.measure-excel-table td {
  padding: var(--print-pad-y, 1.5px) var(--print-pad-x, 3px);
  line-height: 1.25;
  box-sizing: border-box;
  word-break: break-word;
  vertical-align: middle;
}

.preview-excel-table.show-grid th,
.preview-excel-table.show-grid td,
.measure-excel-table.show-grid th,
.measure-excel-table.show-grid td {
  border: 0.5pt solid #94a3b8;
}

.preview-excel-table thead th,
.measure-excel-table thead th {
  background: #f1f5f9;
  font-weight: 600;
  text-align: center;
}

/* Word docx preview scaling inside physical page */
.paper-word-docx {
  width: 100%;
  height: 100%;
  overflow: hidden;
  display: flex;
  justify-content: center;
  align-items: flex-start;
}

.docx-section-host {
  width: 100%;
}

.paper-word-docx :deep(section.docx),
.measure-word-docx :deep(section.docx) {
  display: block !important;
  overflow: visible !important;
  box-shadow: none !important;
  margin: 0 !important;
  padding: 0 !important;
  width: 100% !important;
  min-height: auto !important;
  height: auto !important;
}

.paper-word-docx :deep(table),
.measure-word-docx :deep(table) {
  max-width: 100%;
}

.word-page-placeholder {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  color: #94a3b8;
  font-size: 13px;
}

/* Word draft preview */
.word-draft-preview {
  font-size: 12pt;
  line-height: 1.7;
  color: #000000;
}

.word-draft-preview h1 {
  font-size: 18pt;
  margin: 0.6em 0 0.4em;
  white-space: pre-wrap;
}

.word-draft-preview p {
  margin: 0.35em 0;
  white-space: pre-wrap;
}

/* Markdown preview matches .md-paper */
.md-paper-preview {
  color: #0f172a;
  font-size: 14px;
  line-height: 1.7;
}

.md-paper-preview :deep(h1),
.md-paper-preview :deep(h2),
.md-paper-preview :deep(h3),
.md-paper-preview :deep(h4) {
  color: #0f172a;
  font-weight: 700;
  line-height: 1.35;
  margin: 1.1em 0 0.5em;
}

.md-paper-preview :deep(h1) {
  font-size: 1.8em;
  margin-top: 0;
  padding-bottom: 0.3em;
  border-bottom: 1px solid #e2e8f0;
}

.md-paper-preview :deep(h2) {
  font-size: 1.4em;
  padding-bottom: 0.2em;
  border-bottom: 1px solid #eef2f7;
}

.md-paper-preview :deep(p) {
  margin: 0.6em 0;
}

.md-paper-preview :deep(blockquote) {
  margin: 0.8em 0;
  padding: 0.4em 0.9em;
  border-left: 3px solid var(--accent-md, #0f766e);
  background: #f0fdfa;
  color: #334155;
}

.md-paper-preview :deep(pre) {
  margin: 0.8em 0;
  padding: 10px 12px;
  border-radius: 6px;
  background: #f8fafc;
  border: 1px solid #e2e8f0;
  white-space: pre-wrap;
  word-break: break-word;
  font-size: 12px;
}

.md-paper-preview :deep(code) {
  font-family: var(--font-mono);
  font-size: 0.9em;
  padding: 1px 4px;
  background: #f1f5f9;
  border-radius: 3px;
}

.md-paper-preview :deep(table) {
  width: 100%;
  border-collapse: collapse;
  margin: 0.8em 0;
  font-size: 13px;
}

.md-paper-preview :deep(th),
.md-paper-preview :deep(td) {
  border: 1px solid #cbd5e1;
  padding: 5px 8px;
}

.md-paper-preview :deep(th) {
  background: #f8fafc;
}

.md-paper-preview :deep(img) {
  max-width: 100%;
  height: auto;
}

.preview-footnote {
  padding: 5px 12px;
  background: #1e293b;
  color: #94a3b8;
  font-size: 11px;
  border-top: 1px solid rgba(255, 255, 255, 0.08);
  flex-shrink: 0;
}

.measure-offscreen {
  position: fixed;
  left: -99999px;
  top: 0;
  visibility: hidden;
  pointer-events: none;
  background: #ffffff;
}
</style>
