<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue";
import { renderAsync } from "docx-preview";
import {
  Check,
  Edit3,
  Eye,
  FileText,
  Info,
  ListTree,
  PanelLeft,
  Plus,
  RotateCcw,
  Search,
  Trash2,
  X,
  ZoomIn,
  ZoomOut,
} from "lucide-vue-next";
import type { DocxBlock, PatchBlockUpdate, WordDocumentData } from "../api/office";
import type { PrintPreviewPayload } from "../utils/printLayout";
import { WORD_FONT_SIZES, fontFamilyToCss, useSystemFonts } from "../utils/fonts";
import ContextMenu, { type ContextMenuItem } from "./ContextMenu.vue";

const props = defineProps<{
  data: WordDocumentData;
}>();

const emit = defineEmits<{
  (e: "dirty", dirty: boolean): void;
  (e: "update-stats", stats: string): void;
  (e: "apply-patch", updates: PatchBlockUpdate[]): void;
  (e: "notice", text: string): void;
  (e: "request-print"): void;
}>();

const { pinnedFonts, installedFonts } = useSystemFonts();
const blockStyleOverrides = ref<Record<number, { font_family?: string; font_size?: number }>>({});

const hasPreview = computed(() => Boolean(props.data.docx_base64));
/** Existing docx / converted doc: safe in-place edit, with or without a
 *  preview payload (large files skip the preview to save memory). */
const isSafeEdit = computed(
  () =>
    Boolean(props.data.working_docx_path) &&
    (props.data.mode === "docx_native" || props.data.mode === "doc_converted")
);
/** "integrated": reading + click-to-edit inline; "list": fallback block list */
const viewMode = ref<"integrated" | "list">(hasPreview.value ? "integrated" : "list");
const zoom = ref(100);
const previewHost = ref<HTMLElement | null>(null);
const previewScrollEl = ref<HTMLElement | null>(null);
const blocksScrollEl = ref<HTMLElement | null>(null);
const freeScrollEl = ref<HTMLElement | null>(null);
const navSearchInputEl = ref<HTMLInputElement | null>(null);

const filterText = ref("");
const navSearchQuery = ref("");
const renderError = ref<string | null>(null);

// Editable copy of blocks
const draftBlocks = ref<DocxBlock[]>([]);
const originalMap = ref<Map<number, string>>(new Map());
const originalStyleMap = ref<Map<number, string>>(new Map());

// Navigation pane state
const navOpen = ref(false);
const navTab = ref<"outline" | "search" | "modified">("outline");
const activeOutlineId = ref<number | null>(null);
const flashedBlockId = ref<number | null>(null);
let flashTimer: number | null = null;
const searchRenderLimit = ref(300);

// DOM mapping between rendered docx-preview paragraphs and DocxBlock ids
const mappedBlockIds = ref<Set<number>>(new Set());
const blockDomMap = new Map<number, HTMLElement>();
const listCardRefs = new Map<number, HTMLElement>();
const freeRowRefs = new Map<number, HTMLElement>();

function setListCardRef(id: number, el: unknown) {
  if (el instanceof HTMLElement) listCardRefs.set(id, el);
  else listCardRefs.delete(id);
}

function setFreeRowRef(id: number, el: unknown) {
  if (el instanceof HTMLElement) freeRowRefs.set(id, el);
  else freeRowRefs.delete(id);
}

// Inline editing overlay state (when clicking a paragraph directly in integrated reading view)
interface InlineEditState {
  blockId: number;
  beforeText: string;
  top: number;
  left: number;
  width: number;
  minHeight: number;
  fontSize: string;
  fontWeight: string;
  fontStyle: string;
  fontFamily: string;
  lineHeight: string;
  color: string;
  textAlign: string;
}

const inlineEdit = ref<InlineEditState | null>(null);
const inlineTextareaEl = ref<HTMLTextAreaElement | null>(null);

const activeInlineBlock = computed<DocxBlock | null>(() => {
  if (!inlineEdit.value) return null;
  return draftBlocks.value.find((b) => b.id === inlineEdit.value!.blockId) || null;
});

const stateError = computed<string | null>(() => {
  const d = props.data;
  if (d.mode === "docx_native" || d.mode === "doc_converted") {
    if (!d.working_docx_path) {
      return "文档状态不一致：缺少工作文件路径，已禁用编辑与保存，请重新打开该文件。";
    }
  }
  if (d.mode === "new_doc" && d.working_docx_path) {
    return "文档状态不一致：新建文档不应有工作文件路径，已禁用保存，请新建文档后重试。";
  }
  const ids = new Set<number>();
  for (const b of d.blocks) {
    if (ids.has(b.id)) return "文档状态不一致：段落编号重复，已禁用编辑与保存。";
    ids.add(b.id);
  }
  return null;
});

const changedUpdates = computed(() => {
  const list: PatchBlockUpdate[] = [];
  for (const b of draftBlocks.value) {
    const orig = originalMap.value.get(b.id);
    const ov = blockStyleOverrides.value[b.id];
    const hasFontChange = Boolean(ov?.font_family || ov?.font_size);
    if (orig !== undefined && (orig !== b.text || hasFontChange)) {
      list.push({
        id: b.id,
        text: b.text,
        font_family: ov?.font_family || null,
        font_size: ov?.font_size ?? null,
      });
    }
  }
  return list;
});

function currentDirty(): boolean {
  if (isSafeEdit.value) return changedUpdates.value.length > 0;
  if (draftBlocks.value.length !== originalMap.value.size) return true;
  if (Object.values(blockStyleOverrides.value).some((ov) => Boolean(ov.font_family || ov.font_size))) {
    return true;
  }
  return draftBlocks.value.some(
    (b) =>
      originalMap.value.get(b.id) !== b.text ||
      (originalStyleMap.value.get(b.id) || "") !== (b.style_hint || "")
  );
}

function getHeadingLevel(b: DocxBlock): number | null {
  if (b.outline_level && b.outline_level >= 1 && b.outline_level <= 6) {
    return b.outline_level;
  }
  const raw = (b.style_hint || "").trim();
  if (!raw) return null;
  const lower = raw.toLowerCase();
  if (lower === "title" || raw === "标题") return 1;
  const m = lower.match(/^(?:heading|标题)\s*([1-6])$/);
  if (m) return Number.parseInt(m[1], 10);
  return null;
}

function isHeading(b: DocxBlock): boolean {
  return getHeadingLevel(b) !== null;
}

interface OutlineItem {
  id: number;
  level: number;
  text: string;
}

const outlineItems = computed<OutlineItem[]>(() => {
  const items: OutlineItem[] = [];
  for (const b of draftBlocks.value) {
    const lvl = getHeadingLevel(b);
    const txt = b.text.replace(/\s+/g, " ").trim();
    if (lvl !== null && txt) {
      items.push({ id: b.id, level: lvl, text: txt });
    }
  }
  return items;
});

function syncDraftFromProps() {
  const oldOriginal = originalMap.value;
  const oldDraft = new Map(draftBlocks.value.map((b) => [b.id, b]));
  const merged: DocxBlock[] = props.data.blocks.map((b) => {
    const draft = oldDraft.get(b.id);
    const wasEdited =
      draft !== undefined &&
      oldOriginal.get(b.id) !== undefined &&
      draft.text !== oldOriginal.get(b.id);
    if (wasEdited && draft.text !== b.text) {
      return { ...b, text: draft.text, style_hint: draft.style_hint };
    }
    if (
      draft !== undefined &&
      (originalStyleMap.value.get(b.id) || "") !== (draft.style_hint || "")
    ) {
      return { ...b, style_hint: draft.style_hint };
    }
    return { ...b };
  });
  if (!isSafeEdit.value) {
    for (const b of draftBlocks.value) {
      if (!props.data.blocks.some((x) => x.id === b.id) && !oldOriginal.has(b.id)) {
        merged.push({ ...b });
      }
    }
  }
  draftBlocks.value = merged;
  const map = new Map<number, string>();
  const styleMap = new Map<number, string>();
  for (const b of props.data.blocks) {
    map.set(b.id, b.text);
    styleMap.set(b.id, b.style_hint || "");
  }
  blockStyleOverrides.value = {};
  originalMap.value = map;
  originalStyleMap.value = styleMap;
  emit("dirty", currentDirty());
}

// Auto-expand navigation pane on initial open when document has headings
let initialNavSet = false;
function maybeAutoOpenNav() {
  if (initialNavSet) return;
  initialNavSet = true;
  if (outlineItems.value.length > 0) {
    navOpen.value = true;
    navTab.value = "outline";
  }
}

watch(
  () => props.data,
  async (newVal, oldVal) => {
    if (newVal?.path !== oldVal?.path) {
      initialNavSet = false;
    }
    inlineEdit.value = null;
    syncDraftFromProps();
    if (!hasPreview.value) {
      viewMode.value = "list";
    }
    maybeAutoOpenNav();
    await nextTick();
    if (hasPreview.value) {
      await renderDocxPreview();
    }
  },
  { deep: false }
);

function base64ToArrayBuffer(b64: string): ArrayBuffer {
  const binary = atob(b64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) bytes[i] = binary.charCodeAt(i);
  return bytes.buffer;
}

let renderToken = 0;
let renderedForB64: string | null = null;
let renderInFlight: Promise<void> | null = null;

function sanitizePreviewDom(root: HTMLElement) {
  root
    .querySelectorAll("script, iframe, object, embed, form, link, meta, base")
    .forEach((el) => el.remove());
  root.querySelectorAll("*").forEach((el) => {
    for (const attr of Array.from(el.attributes)) {
      const name = attr.name.toLowerCase();
      const value = attr.value.trim().toLowerCase();
      if (
        name.startsWith("on") ||
        ((name === "href" || name === "src" || name === "xlink:href") &&
          (value.startsWith("javascript:") || value.startsWith("vbscript:")))
      ) {
        el.removeAttribute(attr.name);
      }
    }
  });
  root.querySelectorAll("a").forEach((a) => {
    a.removeAttribute("target");
    a.setAttribute("rel", "noopener noreferrer");
  });
}

function normalizeCmp(s: string): string {
  return s.replace(/\s+/g, "");
}

function hasEmbeddedMedia(el: Element): boolean {
  return Boolean(el.querySelector("img, svg, canvas, video, audio, object"));
}

/**
 * Safely update a rendered docx-preview <p> element's text without wiping
 * embedded images/drawings or injecting HTML.
 */
function applyTextToDomParagraph(p: HTMLElement, newText: string) {
  const spans = Array.from(p.children).filter(
    (child): child is HTMLElement =>
      child.tagName === "SPAN" && !hasEmbeddedMedia(child)
  );

  const writeLinesInto = (target: HTMLElement, text: string) => {
    while (target.firstChild) target.removeChild(target.firstChild);
    const lines = text.split("\n");
    lines.forEach((line, idx) => {
      if (idx > 0) target.appendChild(document.createElement("br"));
      target.appendChild(document.createTextNode(line));
    });
  };

  if (spans.length > 0) {
    writeLinesInto(spans[0], newText);
    for (let i = 1; i < spans.length; i++) {
      spans[i].textContent = "";
    }
  } else {
    // Remove direct loose text nodes without touching media containers
    for (const node of Array.from(p.childNodes)) {
      if (node.nodeType === Node.TEXT_NODE || node.nodeName === "BR") {
        p.removeChild(node);
      }
    }
    const span = document.createElement("span");
    writeLinesInto(span, newText);
    p.insertBefore(span, p.firstChild);
  }
}

/**
 * Bind DOM <p> elements inside section.docx > article to DocxBlock ids.
 * Headers, footers and footnotes live outside <article> and are never touched.
 */
function bindEditableParagraphs() {
  blockDomMap.clear();
  const mapped = new Set<number>();
  const host = previewHost.value;
  if (!host || !isSafeEdit.value) {
    mappedBlockIds.value = mapped;
    return;
  }

  const domParas = Array.from(
    host.querySelectorAll("section.docx article p")
  ) as HTMLElement[];
  const blocks = draftBlocks.value;
  let bIdx = 0;

  for (const p of domParas) {
    if (bIdx >= blocks.length) break;
    const domNorm = normalizeCmp(p.textContent || "");

    // Look ahead within a small window to skip any unrendered nested/empty blocks
    let matchedIdx = -1;
    const limit = Math.min(blocks.length, bIdx + 12);
    for (let j = bIdx; j < limit; j++) {
      const origNorm = normalizeCmp(originalMap.value.get(blocks[j].id) ?? blocks[j].text);
      if (domNorm === origNorm) {
        matchedIdx = j;
        break;
      }
    }

    if (matchedIdx === -1 && domNorm === "") {
      for (let j = bIdx; j < Math.min(blocks.length, bIdx + 4); j++) {
        const origNorm = normalizeCmp(originalMap.value.get(blocks[j].id) ?? blocks[j].text);
        if (origNorm === "") {
          matchedIdx = j;
          break;
        }
      }
    }

    if (matchedIdx !== -1) {
      const block = blocks[matchedIdx];
      p.dataset.blockId = String(block.id);
      p.classList.add("docx-editable-para");
      p.title = stateError.value ? "" : "单击就地改字（划选可复制）";
      blockDomMap.set(block.id, p);
      mapped.add(block.id);

      const origText = originalMap.value.get(block.id);
      if (origText !== undefined && block.text !== origText) {
        applyTextToDomParagraph(p, block.text);
        p.classList.add("docx-para-modified");
      } else {
        p.classList.remove("docx-para-modified");
      }
      bIdx = matchedIdx + 1;
    }
  }

  mappedBlockIds.value = mapped;
}

async function renderDocxPreview(force = false) {
  if (!props.data.docx_base64 || !previewHost.value) return;
  const b64 = props.data.docx_base64;
  if (!force && renderedForB64 === b64 && previewHost.value.childElementCount > 0) {
    return;
  }
  if (renderInFlight) {
    await renderInFlight;
    return renderDocxPreview(force);
  }
  const token = ++renderToken;
  renderError.value = null;
  const preserveScroll = renderedForB64 !== null ? previewScrollEl.value?.scrollTop ?? 0 : 0;

  const run = (async () => {
    if (!previewHost.value) return;
    previewHost.value.innerHTML = "";
    try {
      const buf = base64ToArrayBuffer(b64);
      await renderAsync(buf, previewHost.value, undefined, {
        className: "docx",
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        ignoreFonts: false,
        breakPages: true,
        useBase64URL: true,
        renderAltChunks: false,
      } as Parameters<typeof renderAsync>[3]);
      if (token !== renderToken) return;
      renderedForB64 = b64;
      if (previewHost.value) {
        sanitizePreviewDom(previewHost.value);
        bindEditableParagraphs();
        if (preserveScroll > 0 && previewScrollEl.value) {
          previewScrollEl.value.scrollTop = preserveScroll;
        }
        updateActiveOutline();
      }
    } catch (err) {
      if (token !== renderToken) return;
      renderedForB64 = null;
      renderError.value = err instanceof Error ? err.message : String(err);
    }
  })();
  renderInFlight = run;
  try {
    await run;
  } finally {
    if (renderInFlight === run) renderInFlight = null;
  }
  if (props.data.docx_base64 && props.data.docx_base64 !== renderedForB64 && !renderError.value) {
    await renderDocxPreview();
  }
}

// --- Inline click-to-edit in integrated reading view ---
function openInlineEdit(blockId: number, el: HTMLElement) {
  if (stateError.value) return;
  const block = draftBlocks.value.find((b) => b.id === blockId);
  const scroller = previewScrollEl.value;
  if (!block || !scroller) return;

  if (inlineEdit.value?.blockId === blockId) return;
  commitInlineEdit();

  const elRect = el.getBoundingClientRect();
  const scRect = scroller.getBoundingClientRect();
  const cs = window.getComputedStyle(el);

  const top = elRect.top - scRect.top + scroller.scrollTop;
  const left = elRect.left - scRect.left + scroller.scrollLeft;
  const width = Math.max(140, elRect.width);
  const minHeight = Math.max(28, elRect.height + 6);

  el.classList.add("docx-para-editing");
  inlineEdit.value = {
    blockId,
    beforeText: block.text,
    top,
    left,
    width,
    minHeight,
    fontSize: cs.fontSize || "14px",
    fontWeight: cs.fontWeight || "400",
    fontStyle: cs.fontStyle || "normal",
    fontFamily: cs.fontFamily || "inherit",
    lineHeight: cs.lineHeight || "1.5",
    color: cs.color || "#0f172a",
    textAlign: cs.textAlign || "left",
  };

  void nextTick(() => {
    const ta = inlineTextareaEl.value;
    if (ta) {
      ta.style.height = "auto";
      ta.style.height = `${Math.max(minHeight, ta.scrollHeight + 4)}px`;
      ta.focus();
      const len = ta.value.length;
      ta.setSelectionRange(len, len);
    }
  });
}

function onInlineInput(e: Event) {
  const ta = e.target as HTMLTextAreaElement;
  const block = activeInlineBlock.value;
  if (!block) return;
  block.text = ta.value;
  ta.style.height = "auto";
  ta.style.height = `${Math.max(inlineEdit.value?.minHeight ?? 28, ta.scrollHeight + 4)}px`;

  const domEl = blockDomMap.get(block.id);
  if (domEl) {
    applyTextToDomParagraph(domEl, block.text);
    const orig = originalMap.value.get(block.id);
    if (orig !== undefined && block.text !== orig) {
      domEl.classList.add("docx-para-modified");
    } else {
      domEl.classList.remove("docx-para-modified");
    }
  }
  emit("dirty", currentDirty());
}

function commitInlineEdit() {
  if (!inlineEdit.value) return;
  const domEl = blockDomMap.get(inlineEdit.value.blockId);
  domEl?.classList.remove("docx-para-editing");
  inlineEdit.value = null;
}

function cancelInlineEdit() {
  if (!inlineEdit.value) return;
  const { blockId, beforeText } = inlineEdit.value;
  const block = draftBlocks.value.find((b) => b.id === blockId);
  if (block) {
    block.text = beforeText;
    const domEl = blockDomMap.get(blockId);
    if (domEl) {
      applyTextToDomParagraph(domEl, beforeText);
      const orig = originalMap.value.get(blockId);
      if (orig !== undefined && beforeText !== orig) {
        domEl.classList.add("docx-para-modified");
      } else {
        domEl.classList.remove("docx-para-modified");
      }
    }
    emit("dirty", currentDirty());
  }
  commitInlineEdit();
}

function onInlineKeydown(e: KeyboardEvent) {
  if (e.key === "Escape") {
    e.preventDefault();
    e.stopPropagation();
    cancelInlineEdit();
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
    e.preventDefault();
    e.stopPropagation();
    commitInlineEdit();
    return;
  }
  e.stopPropagation();
}

function onPreviewClick(e: MouseEvent) {
  const target = e.target as HTMLElement;
  const anchor = target.closest("a");
  if (anchor) {
    e.preventDefault();
    const href = anchor.getAttribute("href") || "";
    if (/^(https?:|mailto:)/i.test(href)) {
      emit("notice", `文档内链接未自动打开（安全原因）：${href}`);
    } else if (href) {
      emit("notice", "已拦截文档内的不安全链接。");
    }
    return;
  }

  if (target.closest(".inline-edit-overlay")) return;

  // Respect text selection for copying without triggering inline edit
  const sel = window.getSelection()?.toString() || "";
  if (sel.trim().length > 0) return;

  if (!isSafeEdit.value || viewMode.value !== "integrated") return;

  const paraEl = target.closest("[data-block-id]") as HTMLElement | null;
  if (paraEl) {
    const id = Number(paraEl.dataset.blockId);
    if (Number.isFinite(id)) {
      openInlineEdit(id, paraEl);
      return;
    }
  }
  commitInlineEdit();
}

watch(zoom, () => {
  commitInlineEdit();
});

onMounted(async () => {
  syncDraftFromProps();
  maybeAutoOpenNav();
  await nextTick();
  if (hasPreview.value) {
    await renderDocxPreview();
  }
});

onBeforeUnmount(() => {
  if (flashTimer !== null) window.clearTimeout(flashTimer);
  if (scrollRaf) window.cancelAnimationFrame(scrollRaf);
});

const totalChars = computed(() => {
  return draftBlocks.value.reduce((sum, b) => sum + b.text.replace(/\s+/g, "").length, 0);
});

watch(
  [totalChars, () => draftBlocks.value.length, () => props.data.mode],
  () => {
    const modeLabel =
      props.data.mode === "docx_native"
        ? "DOCX 原格式模式"
        : props.data.mode === "doc_converted"
          ? "DOC 已转换"
          : props.data.mode === "doc_fallback"
            ? "DOC 文本提取模式"
            : "新建 DOCX";
    emit("update-stats", `${modeLabel} · ${draftBlocks.value.length} 段 · ${totalChars.value} 字`);
  },
  { immediate: true }
);

function onBlockInput(b?: DocxBlock) {
  if (b && isSafeEdit.value) {
    const domEl = blockDomMap.get(b.id);
    if (domEl) {
      applyTextToDomParagraph(domEl, b.text);
      const orig = originalMap.value.get(b.id);
      if (orig !== undefined && b.text !== orig) {
        domEl.classList.add("docx-para-modified");
      } else {
        domEl.classList.remove("docx-para-modified");
      }
    }
  }
  emit("dirty", currentDirty());
}

function setBlockFontOverride(
  blockId: number,
  patch: { font_family?: string | undefined; font_size?: number | undefined }
) {
  const cur = blockStyleOverrides.value[blockId] || {};
  const next = { ...cur, ...patch };
  if (!next.font_family && !next.font_size) {
    const copy = { ...blockStyleOverrides.value };
    delete copy[blockId];
    blockStyleOverrides.value = copy;
  } else {
    blockStyleOverrides.value = { ...blockStyleOverrides.value, [blockId]: next };
  }
  const cssFont = next.font_family ? fontFamilyToCss(next.font_family) : undefined;
  const cssSize = next.font_size ? `${next.font_size}pt` : undefined;
  if (inlineEdit.value?.blockId === blockId) {
    if (patch.font_family !== undefined || "font_family" in patch) {
      inlineEdit.value.fontFamily = cssFont || "inherit";
    }
    if (patch.font_size !== undefined || "font_size" in patch) {
      inlineEdit.value.fontSize = cssSize || "14px";
    }
  }
  const domEl = blockDomMap.get(blockId);
  if (domEl) {
    domEl.style.fontFamily = cssFont || "";
    domEl.style.fontSize = cssSize || "";
    const b = draftBlocks.value.find((x) => x.id === blockId);
    const orig = originalMap.value.get(blockId);
    if (next.font_family || next.font_size || (b && orig !== undefined && b.text !== orig)) {
      domEl.classList.add("docx-para-modified");
    } else {
      domEl.classList.remove("docx-para-modified");
    }
  }
  emit("dirty", currentDirty());
}

function onInlineTextareaBlur(e: FocusEvent) {
  const next = e.relatedTarget as HTMLElement | null;
  if (next && next.closest(".inline-edit-overlay")) {
    return;
  }
  commitInlineEdit();
}

function resetBlock(b: DocxBlock) {
  const orig = originalMap.value.get(b.id);
  if (orig !== undefined) {
    b.text = orig;
    if (inlineEdit.value?.blockId === b.id) {
      inlineEdit.value.beforeText = orig;
    }
    if (blockStyleOverrides.value[b.id]) {
      setBlockFontOverride(b.id, { font_family: undefined, font_size: undefined });
    }
    onBlockInput(b);
  }
}

function resetAllBlocks() {
  if (changedUpdates.value.length === 0) return;
  if (!window.confirm(`确定撤销全部 ${changedUpdates.value.length} 处未保存修改吗？`)) {
    return;
  }
  commitInlineEdit();
  blockStyleOverrides.value = {};
  for (const b of draftBlocks.value) {
    const orig = originalMap.value.get(b.id);
    const domEl = blockDomMap.get(b.id);
    if (domEl) {
      domEl.style.fontFamily = "";
      domEl.style.fontSize = "";
    }
    if (orig !== undefined && b.text !== orig) {
      b.text = orig;
      if (domEl) {
        applyTextToDomParagraph(domEl, orig);
        domEl.classList.remove("docx-para-modified");
      }
    }
  }
  emit("dirty", currentDirty());
}

function isBlockModified(b: DocxBlock): boolean {
  const orig = originalMap.value.get(b.id);
  return orig !== undefined && orig !== b.text;
}

function blockLabel(b: DocxBlock): string {
  if (b.kind === "table_cell") {
    return `表格${b.table_index} · 第${b.row_index}行第${b.col_index}列`;
  }
  const lvl = getHeadingLevel(b);
  if (lvl !== null) return `标题 ${lvl}`;
  return `段落 #${b.id + 1}`;
}

// --- Navigation search & active outline tracking ---
const navSearchMatches = computed(() => {
  const q = navSearchQuery.value.trim().toLowerCase();
  if (!q) return [];
  return draftBlocks.value.filter((b) => b.text.toLowerCase().includes(q));
});

const visibleNavSearchMatches = computed(() =>
  navSearchMatches.value.slice(0, searchRenderLimit.value)
);

watch(navSearchQuery, () => {
  searchRenderLimit.value = 300;
});

function splitHighlight(
  text: string,
  query: string
): Array<{ text: string; hit: boolean }> {
  const q = query.trim();
  const compact = text.replace(/\s+/g, " ").trim();
  if (!q) return [{ text: compact.slice(0, 120), hit: false }];
  const lower = compact.toLowerCase();
  const qLower = q.toLowerCase();
  const firstIdx = lower.indexOf(qLower);
  if (firstIdx < 0) return [{ text: compact.slice(0, 120), hit: false }];

  // Build snippet window around first match
  const start = Math.max(0, firstIdx - 28);
  const end = Math.min(compact.length, firstIdx + q.length + 72);
  const slice = compact.slice(start, end);
  const sliceLower = slice.toLowerCase();

  const segs: Array<{ text: string; hit: boolean }> = [];
  if (start > 0) segs.push({ text: "…", hit: false });
  let pos = 0;
  while (pos < slice.length) {
    const idx = sliceLower.indexOf(qLower, pos);
    if (idx < 0) {
      segs.push({ text: slice.slice(pos), hit: false });
      break;
    }
    if (idx > pos) segs.push({ text: slice.slice(pos, idx), hit: false });
    segs.push({ text: slice.slice(idx, idx + q.length), hit: true });
    pos = idx + q.length;
  }
  if (end < compact.length) segs.push({ text: "…", hit: false });
  return segs;
}

function triggerFlash(blockId: number, el?: HTMLElement | null) {
  flashedBlockId.value = blockId;
  if (el) {
    el.classList.remove("docx-para-flash");
    void el.offsetWidth;
    el.classList.add("docx-para-flash");
  }
  if (flashTimer !== null) window.clearTimeout(flashTimer);
  flashTimer = window.setTimeout(() => {
    flashedBlockId.value = null;
    el?.classList.remove("docx-para-flash");
  }, 1500);
}

async function scrollToBlock(blockId: number, startInlineEdit = false) {
  commitInlineEdit();
  activeOutlineId.value = blockId;

  if (!isSafeEdit.value) {
    const idx = draftBlocks.value.findIndex((b) => b.id === blockId);
    if (idx >= 0 && idx >= blockRenderLimit.value) {
      blockRenderLimit.value = idx + 50;
      await nextTick();
    }
    const rowEl = freeRowRefs.get(blockId);
    if (rowEl) {
      rowEl.scrollIntoView({ behavior: "smooth", block: "center" });
      triggerFlash(blockId, rowEl);
      if (startInlineEdit) {
        rowEl.querySelector("textarea")?.focus();
      }
    }
    return;
  }

  if (viewMode.value === "integrated" && hasPreview.value) {
    const domEl = blockDomMap.get(blockId);
    if (domEl) {
      domEl.scrollIntoView({ behavior: "smooth", block: "center" });
      triggerFlash(blockId, domEl);
      if (startInlineEdit) {
        await new Promise((r) => window.setTimeout(r, 120));
        openInlineEdit(blockId, domEl);
      }
      return;
    }
    // Unmapped paragraph fallback: switch to block list view and focus it
    viewMode.value = "list";
    filterText.value = "";
    await nextTick();
  }

  const idx = filteredBlocks.value.findIndex((b) => b.id === blockId);
  if (idx < 0) {
    filterText.value = "";
    await nextTick();
  }
  const fullIdx = filteredBlocks.value.findIndex((b) => b.id === blockId);
  if (fullIdx >= 0 && fullIdx >= blockRenderLimit.value) {
    blockRenderLimit.value = fullIdx + 50;
    await nextTick();
  }
  const cardEl = listCardRefs.get(blockId);
  if (cardEl) {
    cardEl.scrollIntoView({ behavior: "smooth", block: "center" });
    triggerFlash(blockId, cardEl);
    if (startInlineEdit) {
      cardEl.querySelector("textarea")?.focus();
    }
  }
}

let scrollRaf = 0;
function updateActiveOutline() {
  if (outlineItems.value.length === 0) return;
  const scroller = isSafeEdit.value
    ? viewMode.value === "integrated"
      ? previewScrollEl.value
      : blocksScrollEl.value
    : freeScrollEl.value;
  if (!scroller) return;

  const threshold = scroller.getBoundingClientRect().top + 96;
  let currentId = outlineItems.value[0].id;
  for (const item of outlineItems.value) {
    const el = isSafeEdit.value
      ? viewMode.value === "integrated"
        ? blockDomMap.get(item.id)
        : listCardRefs.get(item.id)
      : freeRowRefs.get(item.id);
    if (!el) continue;
    if (el.getBoundingClientRect().top <= threshold) {
      currentId = item.id;
    } else {
      break;
    }
  }
  activeOutlineId.value = currentId;
}

function onWorkspaceScroll() {
  if (scrollRaf) return;
  scrollRaf = window.requestAnimationFrame(() => {
    scrollRaf = 0;
    updateActiveOutline();
  });
}

function openNavSearch() {
  navOpen.value = true;
  navTab.value = "search";
  void nextTick(() => {
    navSearchInputEl.value?.focus();
    navSearchInputEl.value?.select();
  });
}

// List view filtering
const filteredBlocks = computed(() => {
  const q = filterText.value.trim().toLowerCase();
  return draftBlocks.value.filter((b) => {
    if (!q) return true;
    return b.text.toLowerCase().includes(q);
  });
});

const blockRenderLimit = ref(500);
watch(filterText, () => {
  blockRenderLimit.value = 500;
});
const visibleBlocks = computed(() => filteredBlocks.value.slice(0, blockRenderLimit.value));
const visibleFreeBlocks = computed(() => draftBlocks.value.slice(0, blockRenderLimit.value));

function addFreeBlock(isHeadingFlag = false) {
  const nextId = draftBlocks.value.reduce((m, b) => Math.max(m, b.id), -1) + 1;
  blockRenderLimit.value = Math.max(blockRenderLimit.value, draftBlocks.value.length + 1);
  draftBlocks.value.push({
    id: nextId,
    kind: "paragraph",
    text: "",
    style_hint: isHeadingFlag ? "Heading1" : "Normal",
    outline_level: isHeadingFlag ? 1 : null,
  });
  emit("dirty", currentDirty());
}

function removeFreeBlock(idx: number) {
  const block = draftBlocks.value[idx];
  if (
    block &&
    block.text.trim() !== "" &&
    !window.confirm("确定删除这一段吗？删除后无法撤销。")
  ) {
    return;
  }
  draftBlocks.value.splice(idx, 1);
  emit("dirty", currentDirty());
}

function toggleHeading(b: DocxBlock) {
  const nextHeading = !isHeading(b);
  b.style_hint = nextHeading ? "Heading1" : "Normal";
  b.outline_level = nextHeading ? 1 : null;
  emit("dirty", currentDirty());
}

function getPendingUpdates() {
  commitInlineEdit();
  return changedUpdates.value;
}

function getFreeformBlocks() {
  return draftBlocks.value.map((b) => {
    const ov = blockStyleOverrides.value[b.id];
    return {
      text: b.text,
      is_heading: isHeading(b),
      font_family: ov?.font_family || null,
      font_size: ov?.font_size ?? null,
    };
  });
}

async function switchToPreview() {
  commitInlineEdit();
  viewMode.value = "integrated";
  await nextTick();
  await renderDocxPreview();
}

/**
 * Only fall back to draft printing if preview is unavailable or an unmapped
 * paragraph (outside normal <article><p>) has unsaved edits. Mapped inline
 * edits are already synced live into the rendered docx-preview DOM.
 */
const hasUnmappedModified = computed(() =>
  changedUpdates.value.some((u) => !mappedBlockIds.value.has(u.id))
);

const printUsesDraft = computed(
  () => isSafeEdit.value && (!hasPreview.value || hasUnmappedModified.value)
);

async function prepareForPrint(): Promise<void> {
  commitInlineEdit();
  if (hasPreview.value && !printUsesDraft.value) {
    await switchToPreview();
  }
  await nextTick();
}

function cleanSectionHtmlForPrint(sec: Element): string {
  const clone = sec.cloneNode(true) as HTMLElement;
  clone.classList.remove("print-page-excluded");
  clone.querySelectorAll("[data-block-id]").forEach((el) => {
    el.removeAttribute("data-block-id");
    el.removeAttribute("title");
    el.classList.remove(
      "docx-editable-para",
      "docx-para-modified",
      "docx-para-flash",
      "docx-para-editing"
    );
  });
  return clone.outerHTML;
}

async function getPrintPreviewData(): Promise<PrintPreviewPayload> {
  commitInlineEdit();
  if (hasPreview.value && !printUsesDraft.value) {
    await renderDocxPreview();
    await nextTick();
    const host = previewHost.value;
    if (host) {
      const stylesCss = Array.from(host.querySelectorAll("style"))
        .map((s) => s.textContent || "")
        .join("\n");
      const sectionHtmls = Array.from(
        host.querySelectorAll(".docx-wrapper > section.docx")
      ).map((sec) => cleanSectionHtmlForPrint(sec));
      if (sectionHtmls.length > 0) {
        return { kind: "word_docx", stylesCss, sectionHtmls };
      }
    }
  }
  return {
    kind: "word_draft",
    blocks: draftBlocks.value
      .filter((b) => b.text.trim() !== "")
      .map((b) => ({ text: b.text, isHeading: isHeading(b) })),
  };
}

function applyPrintPageFilter(selectedPages: Set<number> | null) {
  const host = previewHost.value;
  if (!host) return;
  const sections = host.querySelectorAll(".docx-wrapper > section.docx");
  sections.forEach((sec, idx) => {
    if (selectedPages && !selectedPages.has(idx + 1)) {
      sec.classList.add("print-page-excluded");
    } else {
      sec.classList.remove("print-page-excluded");
    }
  });
}

const wordCtxMenu = ref<{ open: boolean; x: number; y: number; items: ContextMenuItem[] }>({
  open: false,
  x: 0,
  y: 0,
  items: [],
});

async function copyWordText(text: string) {
  try {
    await navigator.clipboard.writeText(text);
    emit("notice", "已复制到剪贴板");
  } catch {
    emit("notice", "无法写入系统剪贴板");
  }
}

function onWordContextMenu(e: MouseEvent) {
  const target = e.target as HTMLElement | null;
  if (target?.closest("input, textarea, [contenteditable='true']")) {
    return;
  }
  e.preventDefault();

  const blockEl = target?.closest("[data-block-id]") as HTMLElement | null;
  const blockIdAttr = blockEl?.getAttribute("data-block-id");
  const blockId = blockIdAttr !== null && blockIdAttr !== undefined ? Number(blockIdAttr) : null;
  const targetBlock =
    blockId !== null && Number.isFinite(blockId)
      ? draftBlocks.value.find((b) => b.id === blockId) || null
      : null;

  const selectedText = (window.getSelection()?.toString() || "").trim();
  const items: ContextMenuItem[] = [];

  if (isSafeEdit.value && hasPreview.value && viewMode.value === "integrated" && targetBlock && blockEl) {
    items.push({
      id: "word-inline-edit",
      label: "原地改字",
      action: () => openInlineEdit(targetBlock.id, blockEl),
    });
  }

  if (selectedText) {
    items.push({
      id: "word-copy-sel",
      label: "复制选中文字",
      shortcut: "Ctrl+C",
      action: () => void copyWordText(selectedText),
    });
  } else if (targetBlock && targetBlock.text.trim()) {
    items.push({
      id: "word-copy-para",
      label: "复制本段文本",
      action: () => void copyWordText(targetBlock.text),
    });
  }

  if (isSafeEdit.value && targetBlock && isBlockModified(targetBlock)) {
    items.push({
      id: "word-revert-para",
      label: "撤销本段修改",
      action: () => resetBlock(targetBlock),
    });
  }

  if (!isSafeEdit.value) {
    items.push({
      id: "word-add-para",
      label: "添加新段落",
      action: () => addFreeBlock(false),
    });
  }

  if (items.length > 0) {
    items.push({ kind: "divider" });
  }

  items.push(
    {
      id: "word-find",
      label: "在文档中查找",
      shortcut: "Ctrl+F",
      action: () => {
        if (selectedText) navSearchQuery.value = selectedText.slice(0, 60);
        openNavSearch();
      },
    },
    {
      id: "word-nav-toggle",
      label: "显示左侧导航视图",
      checked: navOpen.value,
      action: () => {
        navOpen.value = !navOpen.value;
      },
    },
    {
      id: "word-zoom-sub",
      label: `页面缩放 (${zoom.value}%)`,
      children: [
        {
          id: "word-zoom-in",
          label: "放大 +10%",
          action: () => {
            zoom.value = Math.min(180, zoom.value + 10);
          },
        },
        {
          id: "word-zoom-out",
          label: "缩小 -10%",
          action: () => {
            zoom.value = Math.max(60, zoom.value - 10);
          },
        },
        {
          id: "word-zoom-reset",
          label: "恢复默认 (100%)",
          action: () => {
            zoom.value = 100;
          },
        },
      ],
    },
    { kind: "divider" },
    {
      id: "word-print",
      label: "打印预览...",
      shortcut: "Ctrl+P",
      action: () => emit("request-print"),
    }
  );

  wordCtxMenu.value = { open: true, x: e.clientX, y: e.clientY, items };
}

defineExpose({
  getPendingUpdates,
  getFreeformBlocks,
  hasPreview,
  switchToPreview,
  prepareForPrint,
  getPrintPreviewData,
  applyPrintPageFilter,
  printUsesDraft,
  stateError,
  openNavSearch,
  commitInlineEdit,
});
</script>

<template>
  <div class="word-workspace">
    <div v-if="data.notice" class="notice-banner no-print">
      <Info :size="14" />
      <span>{{ data.notice }}</span>
    </div>
    <div
      v-for="(warning, wi) in data.warnings || []"
      :key="wi"
      class="notice-banner notice-warn no-print"
      role="alert"
    >
      <Info :size="14" />
      <span>{{ warning }}</span>
    </div>
    <div v-if="stateError" class="notice-banner notice-error no-print" role="alert">
      <Info :size="14" />
      <span>{{ stateError }}</span>
    </div>

    <!-- Unified Word subbar -->
    <div class="word-subbar no-print">
      <button
        class="btn btn-outline btn-xs"
        :class="{ 'nav-active': navOpen }"
        title="显示/隐藏文档导航视图 (Ctrl+F 查找)"
        @click="navOpen = !navOpen"
      >
        <PanelLeft :size="14" />
        <span>导航</span>
        <span v-if="outlineItems.length > 0" class="nav-count">{{ outlineItems.length }}</span>
      </button>

      <template v-if="isSafeEdit">
        <div v-if="hasPreview && viewMode === 'integrated'" class="inline-tip-pill">
          <FileText :size="12" />
          <span>阅读即编辑 · 单击段落直接改字</span>
        </div>
        <div v-else class="free-mode-label">
          <Edit3 :size="13" />
          <span>段落列表改字</span>
        </div>
      </template>
      <div v-else class="free-mode-label">
        <Edit3 :size="14" />
        <span>{{ data.mode === "new_doc" ? "新建文档编辑" : "DOC 文本编辑（另存为 .docx）" }}</span>
      </div>

      <div class="spacer"></div>

      <template v-if="isSafeEdit && changedUpdates.length > 0">
        <button
          class="btn btn-outline btn-xs"
          title="撤销全部未保存修改"
          @click="resetAllBlocks"
        >
          <RotateCcw :size="12" />
          全部还原
        </button>
        <button
          class="btn btn-primary btn-xs"
          :disabled="Boolean(stateError)"
          @click="emit('apply-patch', getPendingUpdates())"
        >
          <Check :size="13" />
          应用并保存 ({{ changedUpdates.length }})
        </button>
      </template>

      <template v-if="isSafeEdit && hasPreview && viewMode === 'integrated'">
        <button class="btn btn-icon" @click="zoom = Math.max(60, zoom - 10)" title="缩小">
          <ZoomOut :size="14" />
        </button>
        <span class="zoom-label">{{ zoom }}%</span>
        <button class="btn btn-icon" @click="zoom = Math.min(180, zoom + 10)" title="放大">
          <ZoomIn :size="14" />
        </button>
      </template>

      <template v-if="isSafeEdit && hasPreview">
        <button
          class="btn btn-outline btn-xs"
          :title="viewMode === 'integrated' ? '切换到纯段落列表视图' : '返回一体化阅读改字视图'"
          @click="
            viewMode === 'integrated'
              ? (commitInlineEdit(), (viewMode = 'list'))
              : switchToPreview()
          "
        >
          <component :is="viewMode === 'integrated' ? ListTree : Eye" :size="13" />
          <span>{{ viewMode === "integrated" ? "段落列表" : "阅读视图" }}</span>
        </button>
      </template>

      <template v-if="isSafeEdit && viewMode === 'list'">
        <div class="block-search">
          <Search :size="13" />
          <input v-model="filterText" placeholder="筛选段落或表格..." />
        </div>
      </template>

      <template v-if="!isSafeEdit">
        <button class="btn btn-outline btn-xs" @click="addFreeBlock(true)">
          <Plus :size="12" />添加标题
        </button>
        <button class="btn btn-outline btn-xs" @click="addFreeBlock(false)">
          <Plus :size="12" />添加段落
        </button>
      </template>
    </div>

    <div class="word-body">
      <!-- Left Document Navigation Pane -->
      <aside v-if="navOpen" class="word-nav-pane no-print" aria-label="文档导航视图">
        <div class="nav-tabs" role="tablist">
          <button
            class="nav-tab"
            :class="{ active: navTab === 'outline' }"
            @click="navTab = 'outline'"
          >
            目录
          </button>
          <button
            class="nav-tab"
            :class="{ active: navTab === 'search' }"
            @click="navTab = 'search'"
          >
            查找
          </button>
          <button
            v-if="isSafeEdit"
            class="nav-tab"
            :class="{ active: navTab === 'modified' }"
            @click="navTab = 'modified'"
          >
            已改
            <span v-if="changedUpdates.length > 0" class="nav-tab-badge">
              {{ changedUpdates.length }}
            </span>
          </button>
        </div>

        <!-- Tab 1: Outline -->
        <div v-if="navTab === 'outline'" class="nav-content">
          <div v-if="outlineItems.length === 0" class="nav-empty">
            <p>未检测到 Word 标题样式（标题 1–6）。</p>
            <button class="btn btn-outline btn-xs" @click="openNavSearch">
              <Search :size="12" />
              使用全文查找定位
            </button>
          </div>
          <ul v-else class="outline-list">
            <li v-for="item in outlineItems" :key="item.id">
              <button
                class="outline-item"
                :class="{
                  active: activeOutlineId === item.id,
                  modified:
                    originalMap.get(item.id) !== undefined &&
                    draftBlocks.find((b) => b.id === item.id)?.text !== originalMap.get(item.id),
                }"
                :style="{ paddingLeft: `${10 + (item.level - 1) * 14}px` }"
                :title="item.text"
                @click="scrollToBlock(item.id)"
              >
                <span class="outline-lvl">H{{ item.level }}</span>
                <span class="outline-text">{{ item.text }}</span>
              </button>
            </li>
          </ul>
        </div>

        <!-- Tab 2: Search -->
        <div v-else-if="navTab === 'search'" class="nav-content">
          <div class="nav-search-box">
            <Search :size="13" />
            <input
              ref="navSearchInputEl"
              v-model="navSearchQuery"
              placeholder="查找正文或表格内容..."
              @keydown.esc="navSearchQuery = ''"
            />
            <button
              v-if="navSearchQuery"
              class="nav-clear-btn"
              title="清空"
              @click="navSearchQuery = ''"
            >
              <X :size="12" />
            </button>
          </div>

          <div v-if="!navSearchQuery.trim()" class="nav-empty">
            <p>输入关键词定位段落，点击结果可直达页面位置并改字。</p>
          </div>
          <div v-else-if="navSearchMatches.length === 0" class="nav-empty">
            <p>未找到包含“{{ navSearchQuery }}”的内容。</p>
          </div>
          <template v-else>
            <div class="nav-search-meta">共找到 {{ navSearchMatches.length }} 处</div>
            <ul class="nav-hit-list">
              <li v-for="b in visibleNavSearchMatches" :key="b.id" class="nav-hit-item">
                <div class="nav-hit-main" @click="scrollToBlock(b.id)">
                  <div class="nav-hit-tag">{{ blockLabel(b) }}</div>
                  <div class="nav-hit-snippet">
                    <template
                      v-for="(seg, si) in splitHighlight(b.text, navSearchQuery)"
                      :key="si"
                    >
                      <mark v-if="seg.hit" class="nav-mark">{{ seg.text }}</mark>
                      <template v-else>{{ seg.text }}</template>
                    </template>
                  </div>
                </div>
                <button
                  v-if="isSafeEdit"
                  class="nav-hit-edit"
                  title="定位并改字"
                  @click="scrollToBlock(b.id, true)"
                >
                  <Edit3 :size="12" />
                </button>
              </li>
            </ul>
            <button
              v-if="navSearchMatches.length > visibleNavSearchMatches.length"
              class="btn btn-outline btn-xs"
              style="margin: 8px; width: calc(100% - 16px)"
              @click="searchRenderLimit += 300"
            >
              显示更多 ({{ visibleNavSearchMatches.length }} / {{ navSearchMatches.length }})
            </button>
          </template>
        </div>

        <!-- Tab 3: Modified blocks -->
        <div v-else class="nav-content">
          <div v-if="changedUpdates.length === 0" class="nav-empty">
            <p>暂无未保存的改字记录。在右侧阅读时单击任意段落即可直接改字。</p>
          </div>
          <ul v-else class="nav-mod-list">
            <li v-for="u in changedUpdates" :key="u.id" class="nav-mod-card">
              <div class="nav-mod-head">
                <button class="nav-mod-jump" @click="scrollToBlock(u.id)">
                  {{ blockLabel(draftBlocks.find((b) => b.id === u.id)!) }}
                </button>
                <button
                  class="btn-reset"
                  title="还原此段"
                  @click="resetBlock(draftBlocks.find((b) => b.id === u.id)!)"
                >
                  <RotateCcw :size="11" />还原
                </button>
              </div>
              <div class="nav-mod-old" :title="originalMap.get(u.id)">
                原：{{ originalMap.get(u.id) || "（空）" }}
              </div>
              <div class="nav-mod-new" :title="u.text">
                改：{{ u.text || "（空）" }}
              </div>
            </li>
          </ul>
        </div>
      </aside>

      <!-- Right Main Reading / Editing Surface -->
      <div class="word-main-stage">
        <!-- Integrated high-fidelity docx preview & inline edit surface -->
        <div
          v-show="hasPreview && (!isSafeEdit || viewMode === 'integrated')"
          ref="previewScrollEl"
          class="word-preview-scroll"
          :class="{ 'print-suppressed': printUsesDraft }"
          @click="onPreviewClick"
          @contextmenu="onWordContextMenu"
          @scroll="onWorkspaceScroll"
        >
          <div v-if="renderError" class="render-error no-print">
            渲染预览失败：{{ renderError }}（仍可切换到“段落列表”查看与改字）
          </div>
          <div class="docx-zoom-frame" :style="{ zoom: `${zoom}%` }">
            <div ref="previewHost"></div>
          </div>

          <!-- Seamless inline editor overlay positioned right over clicked paragraph -->
          <div
            v-if="inlineEdit && activeInlineBlock"
            class="inline-edit-overlay no-print"
            :style="{
              top: `${inlineEdit.top - 2}px`,
              left: `${inlineEdit.left - 4}px`,
              width: `${inlineEdit.width + 8}px`,
            }"
            @click.stop
          >
            <div class="inline-edit-bar">
              <span class="inline-edit-label">{{ blockLabel(activeInlineBlock) }}</span>
              <div class="inline-edit-actions">
                <select
                  class="inline-font-select"
                  :value="blockStyleOverrides[activeInlineBlock.id]?.font_family || ''"
                  aria-label="段落字体"
                  title="修改本段字体"
                  @mousedown.stop
                  @change="
                    setBlockFontOverride(activeInlineBlock.id, {
                      font_family: ($event.target as HTMLSelectElement).value || undefined,
                    })
                  "
                >
                  <option value="">原字体</option>
                  <optgroup label="常用办公字体">
                    <option v-for="f in pinnedFonts" :key="`wp-${f.family}`" :value="f.family">
                      {{ f.label }}
                    </option>
                  </optgroup>
                  <optgroup v-if="installedFonts.length > 0" label="本机已安装字体">
                    <option v-for="f in installedFonts" :key="`ws-${f.family}`" :value="f.family">
                      {{ f.label }}
                    </option>
                  </optgroup>
                </select>
                <select
                  class="inline-size-select"
                  :value="blockStyleOverrides[activeInlineBlock.id]?.font_size || ''"
                  aria-label="段落字号"
                  title="修改本段字号 (pt)"
                  @mousedown.stop
                  @change="
                    setBlockFontOverride(activeInlineBlock.id, {
                      font_size: ($event.target as HTMLSelectElement).value
                        ? Number(($event.target as HTMLSelectElement).value)
                        : undefined,
                    })
                  "
                >
                  <option value="">原字号</option>
                  <option v-for="sz in WORD_FONT_SIZES" :key="`wsz-${sz}`" :value="sz">
                    {{ sz }}pt
                  </option>
                </select>
                <button
                  v-if="isBlockModified(activeInlineBlock)"
                  class="inline-bar-btn"
                  title="还原为原文"
                  @click="resetBlock(activeInlineBlock)"
                >
                  <RotateCcw :size="11" />还原
                </button>
                <button
                  class="inline-bar-btn"
                  title="取消本次改字 (Esc)"
                  @click="cancelInlineEdit"
                >
                  取消
                </button>
                <button
                  class="inline-bar-btn primary"
                  title="完成本段改字 (Ctrl+Enter)"
                  @click="commitInlineEdit"
                >
                  <Check :size="11" />完成
                </button>
              </div>
            </div>
            <textarea
              ref="inlineTextareaEl"
              class="inline-edit-textarea"
              :value="activeInlineBlock.text"
              :style="{
                minHeight: `${inlineEdit.minHeight}px`,
                fontSize: inlineEdit.fontSize,
                fontWeight: inlineEdit.fontWeight,
                fontStyle: inlineEdit.fontStyle,
                fontFamily: inlineEdit.fontFamily,
                lineHeight: inlineEdit.lineHeight,
                color: inlineEdit.color,
                textAlign: inlineEdit.textAlign as any,
              }"
              placeholder="（空段落）"
              @input="onInlineInput"
              @blur="onInlineTextareaBlur"
              @keydown="onInlineKeydown"
            />
          </div>
        </div>

        <!-- Print surface for unsaved unmapped changes / freeform docs -->
        <div v-if="printUsesDraft || !isSafeEdit" class="word-draft-print print-only" aria-hidden="true">
          <template v-for="b in draftBlocks" :key="`print-${b.id}`">
            <h1 v-if="isHeading(b) && b.text.trim()">{{ b.text }}</h1>
            <p v-else-if="b.text.trim()">{{ b.text }}</p>
          </template>
        </div>

        <!-- Fallback paragraph list view (for >32MB large files or unmapped blocks) -->
        <div
          v-if="isSafeEdit && viewMode === 'list'"
          ref="blocksScrollEl"
          class="word-blocks-scroll no-print"
          @contextmenu="onWordContextMenu"
          @scroll="onWorkspaceScroll"
        >
          <div class="blocks-container">
            <div class="blocks-tip">
              段落列表模式仅原位替换文字节点，保留页眉页脚、样式边框与图片；页眉页脚文字不在此显示。
            </div>

            <div
              v-for="b in visibleBlocks"
              :key="b.id"
              :ref="(el) => setListCardRef(b.id, el)"
              :data-block-id="b.id"
              class="block-card"
              :class="{
                modified: isBlockModified(b),
                empty: b.text.trim() === '',
                'docx-para-flash': flashedBlockId === b.id,
              }"
            >
              <div class="block-meta">
                <span class="block-tag" :class="{ table: b.kind === 'table_cell' }">
                  {{ blockLabel(b) }}
                </span>
                <button
                  v-if="isBlockModified(b)"
                  class="btn-reset"
                  title="还原为原文"
                  @click="resetBlock(b)"
                >
                  <RotateCcw :size="12" />还原
                </button>
              </div>
              <textarea
                v-model="b.text"
                class="block-textarea"
                :rows="Math.max(1, Math.min(6, Math.ceil((b.text.length + 1) / 48)))"
                placeholder="（空段落）"
                :disabled="Boolean(stateError)"
                :aria-label="`段落 ${b.id + 1} 编辑`"
                @input="onBlockInput(b)"
              ></textarea>
            </div>

            <div v-if="filteredBlocks.length === 0" class="empty-filter">
              未找到包含“{{ filterText }}”的段落。
            </div>
            <button
              v-if="filteredBlocks.length > visibleBlocks.length"
              class="btn btn-outline"
              @click="blockRenderLimit += 500"
            >
              加载更多段落（已显示 {{ visibleBlocks.length }} / {{ filteredBlocks.length }}）
            </button>
          </div>
        </div>

        <!-- Freeform paper editor (for new_doc & .doc zero-dependency fallback) -->
        <div
          v-if="!isSafeEdit"
          ref="freeScrollEl"
          class="word-preview-scroll print-suppressed"
          @contextmenu="onWordContextMenu"
          @scroll="onWorkspaceScroll"
        >
          <div class="word-paper-editor">
            <div
              v-for="(b, idx) in visibleFreeBlocks"
              :key="b.id"
              :ref="(el) => setFreeRowRef(b.id, el)"
              class="paper-block-row"
              :class="{ 'docx-para-flash': flashedBlockId === b.id }"
            >
              <textarea
                v-model="b.text"
                class="paper-textarea"
                :class="{ heading: isHeading(b) }"
                :style="{
                  fontFamily: blockStyleOverrides[b.id]?.font_family
                    ? fontFamilyToCss(blockStyleOverrides[b.id].font_family)
                    : undefined,
                  fontSize: blockStyleOverrides[b.id]?.font_size
                    ? `${blockStyleOverrides[b.id].font_size}pt`
                    : undefined,
                }"
                :rows="Math.max(1, Math.ceil((b.text.length + 1) / (isHeading(b) ? 28 : 44)))"
                :placeholder="isHeading(b) ? '输入标题...' : '输入正文内容...'"
                @input="onBlockInput(b)"
              ></textarea>
              <div class="paper-block-tools no-print">
                <select
                  class="free-font-select"
                  :value="blockStyleOverrides[b.id]?.font_family || ''"
                  aria-label="段落字体"
                  title="设置本段字体"
                  @change="
                    setBlockFontOverride(b.id, {
                      font_family: ($event.target as HTMLSelectElement).value || undefined,
                    })
                  "
                >
                  <option value="">默认字体</option>
                  <optgroup label="常用办公字体">
                    <option v-for="f in pinnedFonts" :key="`fp-${f.family}`" :value="f.family">
                      {{ f.label }}
                    </option>
                  </optgroup>
                  <optgroup v-if="installedFonts.length > 0" label="本机已安装字体">
                    <option v-for="f in installedFonts" :key="`fs-${f.family}`" :value="f.family">
                      {{ f.label }}
                    </option>
                  </optgroup>
                </select>
                <select
                  class="free-size-select"
                  :value="blockStyleOverrides[b.id]?.font_size || ''"
                  aria-label="段落字号"
                  title="设置本段字号"
                  @change="
                    setBlockFontOverride(b.id, {
                      font_size: ($event.target as HTMLSelectElement).value
                        ? Number(($event.target as HTMLSelectElement).value)
                        : undefined,
                    })
                  "
                >
                  <option value="">默认字号</option>
                  <option v-for="sz in WORD_FONT_SIZES" :key="`fsz-${sz}`" :value="sz">
                    {{ sz }}pt
                  </option>
                </select>
                <button
                  class="mini-tool"
                  :title="isHeading(b) ? '转为正文' : '转为标题'"
                  @click="toggleHeading(b)"
                >
                  {{ isHeading(b) ? "正文" : "标题" }}
                </button>
                <button
                  class="mini-tool danger"
                  title="删除此段"
                  @click="removeFreeBlock(idx)"
                >
                  <Trash2 :size="12" />
                </button>
              </div>
            </div>
            <button
              v-if="draftBlocks.length > visibleFreeBlocks.length"
              class="add-paper-line no-print"
              @click="blockRenderLimit += 500"
            >
              加载更多段落（已显示 {{ visibleFreeBlocks.length }} / {{ draftBlocks.length }}）
            </button>
            <button class="add-paper-line no-print" @click="addFreeBlock(false)">
              <Plus :size="14" /> 添加新段落
            </button>
          </div>
        </div>
      </div>
    </div>

    <ContextMenu
      :open="wordCtxMenu.open"
      :x="wordCtxMenu.x"
      :y="wordCtxMenu.y"
      :items="wordCtxMenu.items"
      @close="wordCtxMenu.open = false"
    />
  </div>
</template>

<style scoped>
.word-workspace {
  flex: 1;
  min-height: 0;
  display: flex;
  flex-direction: column;
}

.word-subbar {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 8px;
  padding: 6px 12px;
  background: var(--bg-surface);
  border-bottom: 1px solid var(--border);
  flex-shrink: 0;
}

.btn-xs {
  height: 26px;
  padding: 0 9px;
  font-size: 12px;
}

.nav-active {
  background: var(--accent-word-soft);
  border-color: #93c5fd;
  color: var(--accent-word);
}

.nav-count {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 16px;
  height: 16px;
  padding: 0 4px;
  border-radius: 99px;
  background: rgba(29, 78, 216, 0.12);
  color: var(--accent-word);
  font-size: 10.5px;
  font-weight: 700;
}

.inline-tip-pill {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  padding: 3px 9px;
  border-radius: 999px;
  background: var(--accent-word-soft);
  color: var(--accent-word);
  font-size: 11.5px;
  font-weight: 500;
}

.free-mode-label {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 12.5px;
  font-weight: 600;
  color: var(--accent-word);
}

.spacer {
  flex: 1;
}

.zoom-label {
  min-width: 40px;
  text-align: center;
  font-size: 12px;
  color: var(--text-secondary);
  font-family: var(--font-mono);
}

.block-search {
  display: flex;
  align-items: center;
  gap: 5px;
  height: 26px;
  padding: 0 8px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--bg-subtle);
  color: var(--text-muted);
}

.block-search input {
  border: none;
  outline: none;
  background: transparent;
  width: 155px;
  font-size: 12px;
}

.word-body {
  flex: 1;
  min-height: 0;
  display: flex;
}

/* Left Document Navigation Pane */
.word-nav-pane {
  width: 264px;
  flex-shrink: 0;
  display: flex;
  flex-direction: column;
  background: var(--bg-surface);
  border-right: 1px solid var(--border);
  min-height: 0;
}

.nav-tabs {
  display: grid;
  grid-auto-flow: column;
  grid-auto-columns: 1fr;
  padding: 6px 8px 0;
  gap: 4px;
  border-bottom: 1px solid var(--border);
  background: var(--bg-subtle);
  flex-shrink: 0;
}

.nav-tab {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  height: 30px;
  border: none;
  border-bottom: 2px solid transparent;
  background: transparent;
  font-size: 12px;
  font-weight: 500;
  color: var(--text-secondary);
}

.nav-tab:hover {
  color: var(--text-primary);
}

.nav-tab.active {
  color: var(--accent-word);
  font-weight: 600;
  border-bottom-color: var(--accent-word);
}

.nav-tab-badge {
  min-width: 16px;
  height: 16px;
  padding: 0 4px;
  border-radius: 99px;
  background: var(--accent-warn);
  color: #ffffff;
  font-size: 10.5px;
  line-height: 16px;
  font-weight: 700;
}

.nav-content {
  flex: 1;
  min-height: 0;
  overflow-y: auto;
  padding: 8px 0;
}

.nav-empty {
  padding: 24px 14px;
  text-align: center;
  color: var(--text-muted);
  font-size: 12px;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 10px;
}

.nav-empty p {
  margin: 0;
  line-height: 1.5;
}

.outline-list,
.nav-hit-list,
.nav-mod-list {
  list-style: none;
  margin: 0;
  padding: 0;
}

.outline-item {
  width: 100%;
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 6px 10px;
  border: none;
  border-left: 2.5px solid transparent;
  background: transparent;
  text-align: left;
  font-size: 12.5px;
  color: var(--text-primary);
  transition: background 120ms ease, border-color 120ms ease;
}

.outline-item:hover {
  background: var(--bg-subtle);
}

.outline-item.active {
  background: var(--accent-word-soft);
  border-left-color: var(--accent-word);
  color: var(--accent-word);
  font-weight: 600;
}

.outline-item.modified .outline-text::after {
  content: " ●";
  color: var(--accent-warn);
  font-size: 10px;
}

.outline-lvl {
  font-size: 10px;
  font-family: var(--font-mono);
  color: var(--text-muted);
  flex-shrink: 0;
}

.outline-text {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.nav-search-box {
  margin: 4px 10px 8px;
  display: flex;
  align-items: center;
  gap: 6px;
  height: 30px;
  padding: 0 8px;
  border: 1px solid var(--border-strong);
  border-radius: var(--radius-sm);
  background: var(--bg-subtle);
  color: var(--text-muted);
}

.nav-search-box:focus-within {
  border-color: var(--accent-word);
  background: #ffffff;
}

.nav-search-box input {
  flex: 1;
  min-width: 0;
  border: none;
  outline: none;
  background: transparent;
  font-size: 12px;
  color: var(--text-primary);
}

.nav-clear-btn {
  border: none;
  background: transparent;
  color: var(--text-muted);
  padding: 2px;
  display: inline-flex;
}

.nav-search-meta {
  padding: 2px 12px 6px;
  font-size: 11px;
  color: var(--text-muted);
}

.nav-hit-item {
  display: flex;
  align-items: flex-start;
  gap: 4px;
  padding: 7px 10px;
  border-bottom: 1px solid var(--border);
  transition: background 120ms ease;
}

.nav-hit-item:hover {
  background: var(--bg-subtle);
}

.nav-hit-main {
  flex: 1;
  min-width: 0;
  cursor: pointer;
}

.nav-hit-tag {
  font-size: 10.5px;
  font-weight: 600;
  color: var(--accent-word);
  margin-bottom: 2px;
}

.nav-hit-snippet {
  font-size: 12px;
  line-height: 1.45;
  color: var(--text-secondary);
  word-break: break-word;
}

.nav-mark {
  background: #fef08a;
  color: #0f172a;
  padding: 0 2px;
  border-radius: 2px;
}

.nav-hit-edit {
  border: none;
  background: transparent;
  color: var(--text-muted);
  padding: 4px;
  border-radius: 4px;
  flex-shrink: 0;
}

.nav-hit-edit:hover {
  background: var(--accent-word-soft);
  color: var(--accent-word);
}

.nav-mod-list {
  padding: 4px 10px;
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.nav-mod-card {
  padding: 8px;
  border: 1px solid #fde68a;
  background: #fffdf5;
  border-radius: var(--radius-sm);
  display: flex;
  flex-direction: column;
  gap: 4px;
}

.nav-mod-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
}

.nav-mod-jump {
  border: none;
  background: transparent;
  padding: 0;
  font-size: 11px;
  font-weight: 600;
  color: var(--accent-word);
  cursor: pointer;
}

.nav-mod-jump:hover {
  text-decoration: underline;
}

.nav-mod-old {
  font-size: 11.5px;
  color: var(--text-muted);
  text-decoration: line-through;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.nav-mod-new {
  font-size: 12px;
  color: var(--text-primary);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

/* Main Stage */
.word-main-stage {
  flex: 1;
  min-width: 0;
  min-height: 0;
  display: flex;
  flex-direction: column;
}

.word-preview-scroll {
  position: relative;
  flex: 1;
  min-height: 0;
  overflow: auto;
  padding: 20px 16px 48px;
  background: #e9edf3;
}

.docx-zoom-frame {
  width: max-content;
  min-width: 100%;
  margin: 0 auto;
  display: flex;
  justify-content: center;
}

.notice-warn {
  background: #fffbeb;
  color: #92400e;
  border-bottom-color: #fde68a;
}

.notice-error {
  background: var(--accent-danger-soft);
  color: var(--accent-danger);
  border-bottom-color: #fecaca;
}

.word-draft-print {
  font-size: 12pt;
  line-height: 1.7;
  color: #000;
}

.word-draft-print h1 {
  font-size: 18pt;
  margin: 0.6em 0 0.4em;
  white-space: pre-wrap;
}

.word-draft-print p {
  margin: 0.35em 0;
  white-space: pre-wrap;
}

.word-preview-scroll :deep(.docx-wrapper) {
  background: transparent;
  padding: 0;
}

.word-preview-scroll :deep(.docx-wrapper > section.docx) {
  box-shadow: var(--shadow-paper);
  margin-bottom: 18px;
  background: #ffffff;
}

/* Interactive inline-editable paragraphs inside docx-preview */
.word-preview-scroll :deep(.docx-editable-para) {
  cursor: text;
  border-radius: 3px;
  transition: outline-color 120ms ease, background-color 120ms ease;
}

.word-preview-scroll :deep(.docx-editable-para:hover) {
  outline: 1px dashed rgba(29, 78, 216, 0.45);
  outline-offset: 2px;
  background: rgba(239, 246, 255, 0.35);
}

.word-preview-scroll :deep(.docx-para-modified) {
  border-left: 3px solid #f59e0b !important;
  padding-left: 5px;
  background: rgba(255, 251, 235, 0.55);
}

.word-preview-scroll :deep(.docx-para-editing) {
  opacity: 0.15;
}

.word-preview-scroll :deep(.docx-para-flash),
.docx-para-flash {
  animation: para-pulse 1.4s ease;
}

@keyframes para-pulse {
  0% {
    box-shadow: 0 0 0 3px rgba(29, 78, 216, 0.45);
    background-color: rgba(219, 234, 254, 0.75);
  }
  100% {
    box-shadow: 0 0 0 0 rgba(29, 78, 216, 0);
  }
}

/* Seamless inline edit overlay */
.inline-edit-overlay {
  position: absolute;
  z-index: 30;
  background: #ffffff;
  border: 1.5px solid var(--accent-word);
  border-radius: 5px;
  box-shadow: 0 6px 22px rgba(15, 23, 42, 0.18);
  padding: 2px 4px;
}

.inline-edit-bar {
  position: absolute;
  left: -1px;
  top: -28px;
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 3px 7px;
  border-radius: 5px;
  background: #1e293b;
  color: #f8fafc;
  font-size: 11px;
  white-space: nowrap;
  box-shadow: 0 2px 8px rgba(15, 23, 42, 0.2);
}

.inline-edit-label {
  color: #93c5fd;
  font-weight: 600;
}

.inline-edit-actions {
  display: flex;
  align-items: center;
  gap: 4px;
}

.inline-bar-btn {
  display: inline-flex;
  align-items: center;
  gap: 3px;
  height: 20px;
  padding: 0 7px;
  border: none;
  border-radius: 3px;
  background: rgba(255, 255, 255, 0.14);
  color: #f8fafc;
  font-size: 11px;
}

.inline-bar-btn:hover {
  background: rgba(255, 255, 255, 0.24);
}

.inline-bar-btn.primary {
  background: var(--accent-word);
  color: #ffffff;
  font-weight: 600;
}

.inline-bar-btn.primary:hover {
  background: var(--accent-primary-hover);
}

.inline-font-select,
.inline-size-select {
  height: 21px;
  padding: 0 4px;
  border-radius: 3px;
  border: 1px solid rgba(255, 255, 255, 0.25);
  background: rgba(15, 23, 42, 0.45);
  color: #ffffff;
  font-size: 11px;
  outline: none;
}

.inline-font-select {
  max-width: 108px;
}

.inline-font-select option,
.inline-font-select optgroup,
.inline-size-select option {
  color: #0f172a;
  background: #ffffff;
}

.free-font-select,
.free-size-select {
  height: 22px;
  padding: 0 4px;
  border: 1px solid var(--border);
  border-radius: 4px;
  background: var(--bg-surface);
  color: var(--text-secondary);
  font-size: 11px;
}

.free-font-select {
  max-width: 96px;
}

.inline-edit-textarea {
  width: 100%;
  border: none;
  outline: none;
  resize: none;
  padding: 0;
  margin: 0;
  background: transparent;
  overflow: hidden;
  display: block;
}

.render-error {
  max-width: 680px;
  margin: 0 auto 14px;
  padding: 10px 14px;
  background: var(--accent-danger-soft);
  color: var(--accent-danger);
  border: 1px solid #fecaca;
  border-radius: var(--radius-md);
  font-size: 12.5px;
}

/* Safe block editor fallback list */
.word-blocks-scroll {
  flex: 1;
  min-height: 0;
  overflow: auto;
  padding: 18px 20px 40px;
  background: var(--bg-app);
}

.blocks-container {
  max-width: 820px;
  margin: 0 auto;
  display: flex;
  flex-direction: column;
  gap: 10px;
}

.blocks-tip {
  padding: 9px 12px;
  background: var(--accent-word-soft);
  border: 1px solid #bfdbfe;
  border-radius: var(--radius-md);
  color: #1e40af;
  font-size: 12px;
}

.block-card {
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  padding: 8px 10px;
  transition: border-color var(--transition-fast);
}

.block-card.modified {
  border-color: #f59e0b;
  background: #fffdf5;
}

.block-card.empty {
  opacity: 0.72;
}

.block-meta {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-bottom: 5px;
}

.block-tag {
  font-size: 11px;
  font-weight: 600;
  color: var(--text-muted);
  background: var(--bg-subtle);
  padding: 1px 7px;
  border-radius: 4px;
}

.block-tag.table {
  color: var(--accent-excel);
  background: var(--accent-excel-soft);
}

.btn-reset {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  border: none;
  background: transparent;
  color: var(--accent-warn);
  font-size: 11.5px;
  padding: 1px 6px;
  border-radius: 4px;
}

.btn-reset:hover {
  background: var(--accent-warn-soft);
}

.block-textarea {
  width: 100%;
  border: 1px solid transparent;
  border-radius: 4px;
  padding: 5px 7px;
  background: transparent;
  resize: vertical;
  font-size: 13.5px;
  line-height: 1.6;
  outline: none;
}

.block-textarea:focus {
  border-color: var(--accent-word);
  background: #ffffff;
}

.empty-filter {
  text-align: center;
  padding: 36px;
  color: var(--text-muted);
}

/* Paper editor */
.word-paper-editor {
  max-width: 794px;
  min-height: 1000px;
  margin: 0 auto;
  background: #ffffff;
  box-shadow: var(--shadow-paper);
  padding: 58px 66px;
  display: flex;
  flex-direction: column;
  gap: 10px;
}

.paper-block-row {
  position: relative;
  display: flex;
  align-items: flex-start;
  gap: 8px;
}

.paper-textarea {
  flex: 1;
  border: 1px solid transparent;
  border-radius: 4px;
  padding: 4px 6px;
  background: transparent;
  resize: none;
  font-size: 14px;
  line-height: 1.75;
  color: #0f172a;
  outline: none;
}

.paper-textarea.heading {
  font-size: 21px;
  font-weight: 700;
  line-height: 1.4;
  margin-top: 8px;
}

.paper-textarea:focus {
  border-color: #bfdbfe;
  background: #f8fbff;
}

.paper-block-tools {
  display: flex;
  align-items: center;
  gap: 3px;
  opacity: 0;
  transition: opacity var(--transition-fast);
  padding-top: 4px;
}

.paper-block-row:hover .paper-block-tools,
.paper-block-row:focus-within .paper-block-tools {
  opacity: 1;
}

.mini-tool {
  height: 22px;
  padding: 0 6px;
  border: 1px solid var(--border);
  border-radius: 4px;
  background: var(--bg-surface);
  color: var(--text-secondary);
  font-size: 11px;
}

.mini-tool.danger:hover {
  color: var(--accent-danger);
  border-color: #fecaca;
}

.add-paper-line {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 6px;
  margin-top: 10px;
  height: 32px;
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-sm);
  background: transparent;
  color: var(--text-secondary);
  font-size: 12.5px;
}

.add-paper-line:hover {
  border-color: var(--accent-word);
  color: var(--accent-word);
  background: var(--accent-word-soft);
}

@media (max-width: 780px) {
  .word-nav-pane {
    width: 210px;
  }
}
</style>
