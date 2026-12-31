<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue";
import { renderAsync } from "docx-preview";
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  BookOpen,
  Check,
  ChevronDown,
  ChevronRight,
  Edit3,
  FileText,
  Info,
  Italic,
  ListTree,
  Maximize2,
  Minus,
  Palette,
  PanelLeft,
  Plus,
  Redo2,
  Replace,
  RotateCcw,
  Search,
  Underline,
  Undo2,
  X,
} from "lucide-vue-next";
import type {
  CreateDocxBlock,
  DocxBlock,
  InsertDocxBlock,
  PatchBlockUpdate,
  WordDocumentData,
} from "../api/office";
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

type WordAlign = "left" | "center" | "right" | "justify";
type WordViewMode = "page" | "reading" | "list";
type ReadingTheme = "white" | "warm" | "green" | "dark";

interface WordBlockStyleOverride {
  font_family?: string;
  font_size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  align?: WordAlign;
  heading_level?: number;
}

interface WordHistoryEntry {
  blocks: DocxBlock[];
  overrides: Record<number, WordBlockStyleOverride>;
  insertedAnchorMap: Record<number, number>;
  activeBlockId: number | null;
}

interface DetectedBlockComputed {
  fontFamily: string;
  fontSizePt: number | null;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  color: string;
  align: WordAlign;
}

const WORD_PALETTE = [
  "#0F172A",
  "#DC2626",
  "#EA580C",
  "#CA8A04",
  "#16A34A",
  "#0D9488",
  "#2563EB",
  "#7C3AED",
  "#475569",
  "#64748B",
];

const READING_THEMES: Array<{ id: ReadingTheme; label: string; dot: string }> = [
  { id: "white", label: "标准白纸", dot: "#ffffff" },
  { id: "warm", label: "羊皮暖黄", dot: "#f7f0df" },
  { id: "green", label: "护眼豆沙绿", dot: "#e3efe3" },
  { id: "dark", label: "深邃夜间", dot: "#1e293b" },
];

const { pinnedFonts, installedFonts } = useSystemFonts();
const blockStyleOverrides = ref<Record<number, WordBlockStyleOverride>>({});

const hasPreview = computed(() => Boolean(props.data.docx_base64));
/** Existing docx / converted doc: safe in-place XML patch mode. */
const isSafeEdit = computed(
  () =>
    Boolean(props.data.working_docx_path) &&
    (props.data.mode === "docx_native" || props.data.mode === "doc_converted")
);

const viewMode = ref<WordViewMode>("page");
const readingTheme = ref<ReadingTheme>("white");
const readingWide = ref(false);
const zoom = ref(100);
const colorMenuOpen = ref(false);

const previewHost = ref<HTMLElement | null>(null);
const previewScrollEl = ref<HTMLElement | null>(null);
const blocksScrollEl = ref<HTMLElement | null>(null);
const freeScrollEl = ref<HTMLElement | null>(null);
const navSearchInputEl = ref<HTMLInputElement | null>(null);
const replaceInputEl = ref<HTMLInputElement | null>(null);

const filterText = ref("");
const navSearchQuery = ref("");
const replaceQuery = ref("");
const showReplaceRow = ref(false);
const activeSearchIdx = ref(0);
const renderError = ref<string | null>(null);

// Editable copy of blocks & baseline snapshots
const draftBlocks = ref<DocxBlock[]>([]);
const originalMap = ref<Map<number, string>>(new Map());
const originalStyleMap = ref<Map<number, string>>(new Map());
const originalOutlineMap = ref<Map<number, number | null>>(new Map());
const insertedAnchorMap = ref<Record<number, number>>({});
let nextInsertedBlockId = -1;

// Navigation pane state
const navOpen = ref(false);
const navTab = ref<"outline" | "search" | "modified">("outline");
const activeOutlineId = ref<number | null>(null);
const collapsedOutlineIds = ref<Set<number>>(new Set());
const flashedBlockId = ref<number | null>(null);
let flashTimer: number | null = null;
const searchRenderLimit = ref(300);

// Active paragraph selection & direct DOM editing (no blocking overlay)
const activeBlockId = ref<number | null>(null);
const mappedBlockIds = ref<Set<number>>(new Set());
const originalDomMap = new Map<number, HTMLElement>();
const blockDomMap = new Map<number, HTMLElement>();
const listCardRefs = new Map<number, HTMLElement>();
const freeRowRefs = new Map<number, HTMLElement>();

// Active live contenteditable node inside docx-preview
let activeEditableEl: HTMLElement | null = null;
let activeEditableBlockEl: HTMLElement | null = null;
let activeEditableBlockId: number | null = null;
let suppressFreeNewlineBlockId: number | null = null;
let suppressFreeNewlineAt = 0;
let suppressDomNewlineBlockId: number | null = null;
let suppressDomNewlineAt = 0;

// 50-step Undo/Redo stack
const undoStack = ref<WordHistoryEntry[]>([]);
const redoStack = ref<WordHistoryEntry[]>([]);
const pendingTextUndoBase = ref<WordHistoryEntry | null>(null);
let textUndoCommitTimer: number | null = null;
let textUndoBlockId: number | null = null;

// Snapshot of base computed styles from rendered DOM per block
const domComputedCache = ref<Record<number, DetectedBlockComputed>>({});

function setListCardRef(id: number, el: unknown) {
  if (el instanceof HTMLElement) listCardRefs.set(id, el);
  else listCardRefs.delete(id);
}

function setFreeRowRef(id: number, el: unknown) {
  if (el instanceof HTMLElement) freeRowRefs.set(id, el);
  else freeRowRefs.delete(id);
  if (el instanceof HTMLElement) {
    const ta = el.querySelector("textarea");
    if (ta) autoResizeFreeTextarea(ta);
  }
}

function cloneOverrides(
  src: Record<number, WordBlockStyleOverride>
): Record<number, WordBlockStyleOverride> {
  const out: Record<number, WordBlockStyleOverride> = {};
  for (const [k, v] of Object.entries(src)) {
    out[Number(k)] = { ...v };
  }
  return out;
}

function hasAnyStyleOverride(ov: WordBlockStyleOverride | undefined): boolean {
  if (!ov) return false;
  return Boolean(
    ov.font_family ||
      ov.font_size !== undefined ||
      ov.bold !== undefined ||
      ov.italic !== undefined ||
      ov.underline !== undefined ||
      ov.color ||
      ov.align ||
      ov.heading_level !== undefined
  );
}

function captureHistorySnapshot(): WordHistoryEntry {
  return {
    blocks: draftBlocks.value.map((b) => ({ ...b })),
    overrides: cloneOverrides(blockStyleOverrides.value),
    insertedAnchorMap: { ...insertedAnchorMap.value },
    activeBlockId: activeBlockId.value,
  };
}

function flushPendingTextUndo() {
  if (textUndoCommitTimer !== null) {
    window.clearTimeout(textUndoCommitTimer);
    textUndoCommitTimer = null;
  }
  if (pendingTextUndoBase.value) {
    pushUndoSnapshot(pendingTextUndoBase.value);
    pendingTextUndoBase.value = null;
    textUndoBlockId = null;
  }
}

function pushUndoSnapshot(snapshot?: WordHistoryEntry) {
  const entry = snapshot ?? captureHistorySnapshot();
  undoStack.value.push(entry);
  if (undoStack.value.length > 50) {
    undoStack.value.shift();
  }
  redoStack.value = [];
}

function scheduleCoalescedTextUndo(blockId: number) {
  if (textUndoBlockId !== blockId && pendingTextUndoBase.value) {
    flushPendingTextUndo();
  }
  if (!pendingTextUndoBase.value) {
    pendingTextUndoBase.value = captureHistorySnapshot();
    textUndoBlockId = blockId;
  }
  if (textUndoCommitTimer !== null) {
    window.clearTimeout(textUndoCommitTimer);
  }
  textUndoCommitTimer = window.setTimeout(() => {
    flushPendingTextUndo();
  }, 750);
}

function applyHistoryEntry(entry: WordHistoryEntry) {
  deactivateDomEditing(false);
  draftBlocks.value = entry.blocks.map((b) => ({ ...b }));
  blockStyleOverrides.value = cloneOverrides(entry.overrides);
  insertedAnchorMap.value = { ...(entry.insertedAnchorMap || {}) };
  activeBlockId.value = entry.activeBlockId;
  if (isSafeEdit.value) {
    reconcileSafeEditDom();
  } else {
    void nextTick(() => resizeAllFreeTextareas());
  }
  emit("dirty", currentDirty());
}

function undoWord() {
  flushPendingTextUndo();
  if (undoStack.value.length === 0) return;
  const current = captureHistorySnapshot();
  const prev = undoStack.value.pop()!;
  redoStack.value.push(current);
  applyHistoryEntry(prev);
}

function redoWord() {
  flushPendingTextUndo();
  if (redoStack.value.length === 0) return;
  const current = captureHistorySnapshot();
  const next = redoStack.value.pop()!;
  undoStack.value.push(current);
  applyHistoryEntry(next);
}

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
  if (!isSafeEdit.value) return [];
  const list: PatchBlockUpdate[] = [];
  const draftById = new Map<number, DocxBlock>();
  for (const b of draftBlocks.value) {
    if (b.id >= 0) draftById.set(b.id, b);
  }

  const insertsByAnchor = new Map<number, InsertDocxBlock[]>();
  let lastSeenOrigId: number | null = null;
  for (const b of draftBlocks.value) {
    if (b.id >= 0) {
      lastSeenOrigId = b.id;
      continue;
    }
    const anchorId = insertedAnchorMap.value[b.id] ?? lastSeenOrigId;
    if (anchorId === null || anchorId === undefined || !originalMap.value.has(anchorId)) {
      continue;
    }
    const ov = blockStyleOverrides.value[b.id];
    const hLvl = getHeadingLevel(b);
    const bucket = insertsByAnchor.get(anchorId) || [];
    bucket.push({
      text: b.text,
      heading_level: hLvl && hLvl >= 1 && hLvl <= 3 ? hLvl : ov?.heading_level ?? null,
      font_family: ov?.font_family || null,
      font_size: ov?.font_size ?? null,
      bold: ov?.bold ?? null,
      italic: ov?.italic ?? null,
      underline: ov?.underline ?? null,
      color: ov?.color || null,
      align: ov?.align || null,
    });
    insertsByAnchor.set(anchorId, bucket);
  }

  for (const origId of originalMap.value.keys()) {
    const origText = originalMap.value.get(origId) ?? "";
    const draft = draftById.get(origId);
    const isDeleted = !draft;
    const ov = blockStyleOverrides.value[origId];
    const hasStyleChange = hasAnyStyleOverride(ov);
    const textChanged = !isDeleted && draft.text !== origText;
    const inserts = insertsByAnchor.get(origId) || [];
    if (isDeleted || textChanged || hasStyleChange || inserts.length > 0) {
      list.push({
        id: origId,
        text: isDeleted ? "" : draft.text,
        font_family: isDeleted ? null : ov?.font_family || null,
        font_size: isDeleted ? null : ov?.font_size ?? null,
        bold: isDeleted ? null : ov?.bold ?? null,
        italic: isDeleted ? null : ov?.italic ?? null,
        underline: isDeleted ? null : ov?.underline ?? null,
        color: isDeleted ? null : ov?.color || null,
        align: isDeleted ? null : ov?.align || null,
        heading_level: isDeleted ? null : ov?.heading_level ?? null,
        delete: isDeleted,
        insert_after: inserts.length > 0 ? inserts : undefined,
      });
    }
  }
  return list;
});

function currentDirty(): boolean {
  if (isSafeEdit.value) return changedUpdates.value.length > 0;
  if (draftBlocks.value.length !== originalMap.value.size) return true;
  if (Object.values(blockStyleOverrides.value).some((ov) => hasAnyStyleOverride(ov))) {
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
  hasChildren: boolean;
  visible: boolean;
  collapsed: boolean;
}

const rawOutlineItems = computed(() => {
  const items: Array<{ id: number; level: number; text: string }> = [];
  for (const b of draftBlocks.value) {
    const lvl = getHeadingLevel(b);
    const txt = b.text.replace(/\s+/g, " ").trim();
    if (lvl !== null && txt) {
      items.push({ id: b.id, level: lvl, text: txt });
    }
  }
  return items;
});

const outlineItems = computed<OutlineItem[]>(() => {
  const src = rawOutlineItems.value;
  const collapsed = collapsedOutlineIds.value;
  const out: OutlineItem[] = [];
  const stack: Array<{ level: number; collapsed: boolean }> = [];

  for (let i = 0; i < src.length; i++) {
    const cur = src[i];
    while (stack.length > 0 && stack[stack.length - 1].level >= cur.level) {
      stack.pop();
    }
    const visible = stack.every((a) => !a.collapsed);
    const hasChildren = i + 1 < src.length && src[i + 1].level > cur.level;
    const isCol = collapsed.has(cur.id);
    out.push({
      id: cur.id,
      level: cur.level,
      text: cur.text,
      hasChildren,
      visible,
      collapsed: isCol,
    });
    stack.push({ level: cur.level, collapsed: isCol });
  }
  return out;
});

const visibleOutlineItems = computed(() => outlineItems.value.filter((x) => x.visible));

function toggleOutlineCollapse(id: number) {
  const next = new Set(collapsedOutlineIds.value);
  if (next.has(id)) next.delete(id);
  else next.add(id);
  collapsedOutlineIds.value = next;
}

function setAllOutlinesCollapsed(collapse: boolean) {
  if (!collapse) {
    collapsedOutlineIds.value = new Set();
    return;
  }
  const next = new Set<number>();
  for (const it of outlineItems.value) {
    if (it.hasChildren) next.add(it.id);
  }
  collapsedOutlineIds.value = next;
}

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
  const outlineMap = new Map<number, number | null>();
  for (const b of props.data.blocks) {
    map.set(b.id, b.text);
    styleMap.set(b.id, b.style_hint || "");
    outlineMap.set(b.id, getHeadingLevel(b));
  }
  blockStyleOverrides.value = {};
  insertedAnchorMap.value = {};
  nextInsertedBlockId = -1;
  domComputedCache.value = {};
  undoStack.value = [];
  redoStack.value = [];
  pendingTextUndoBase.value = null;
  originalMap.value = map;
  originalStyleMap.value = styleMap;
  originalOutlineMap.value = outlineMap;
  if (!isSafeEdit.value && merged.length > 0 && activeBlockId.value === null) {
    activeBlockId.value = merged[0].id;
  }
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
      activeBlockId.value = null;
      collapsedOutlineIds.value = new Set();
    }
    deactivateDomEditing(false);
    syncDraftFromProps();
    if (isSafeEdit.value && !hasPreview.value && viewMode.value === "page") {
      viewMode.value = "list";
    } else if (!isSafeEdit.value && viewMode.value === "list") {
      viewMode.value = "page";
    }
    maybeAutoOpenNav();
    await nextTick();
    if (hasPreview.value) {
      await renderDocxPreview();
    } else {
      resizeAllFreeTextareas();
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

function applyDomParagraphStyles(domEl: HTMLElement, blockId: number) {
  const ov = blockStyleOverrides.value[blockId];
  const b = draftBlocks.value.find((x) => x.id === blockId);
  const orig = originalMap.value.get(blockId);

  const cssFont = (ov?.font_family && fontFamilyToCss(ov.font_family)) || "";
  const cssSize = ov?.font_size ? `${ov.font_size}pt` : "";
  const cssWeight =
    ov?.bold === true ? "700" : ov?.bold === false ? "400" : "";
  const cssStyle =
    ov?.italic === true ? "italic" : ov?.italic === false ? "normal" : "";
  const cssDeco =
    ov?.underline === true ? "underline" : ov?.underline === false ? "none" : "";
  const cssColor = ov?.color || "";
  const cssAlign = ov?.align || "";

  domEl.style.fontFamily = cssFont;
  domEl.style.fontSize = cssSize;
  domEl.style.fontWeight = cssWeight;
  domEl.style.fontStyle = cssStyle;
  domEl.style.textDecoration = cssDeco;
  domEl.style.color = cssColor;
  domEl.style.textAlign = cssAlign;

  // Inherited run spans inside docx-preview may carry inline styles that mask parent rules
  for (const child of Array.from(domEl.children) as HTMLElement[]) {
    if (child.tagName === "SPAN" && !hasEmbeddedMedia(child)) {
      if (cssFont) child.style.fontFamily = cssFont;
      else child.style.removeProperty("font-family");
      if (cssSize) child.style.fontSize = cssSize;
      else child.style.removeProperty("font-size");
      if (cssWeight) child.style.fontWeight = cssWeight;
      else child.style.removeProperty("font-weight");
      if (cssStyle) child.style.fontStyle = cssStyle;
      else child.style.removeProperty("font-style");
      if (cssDeco) child.style.textDecoration = cssDeco;
      else child.style.removeProperty("text-decoration");
      if (cssColor) child.style.color = cssColor;
      else child.style.removeProperty("color");
    }
  }

  domEl.classList.remove(
    "docx-heading-preview-0",
    "docx-heading-preview-1",
    "docx-heading-preview-2",
    "docx-heading-preview-3"
  );
  if (ov?.heading_level !== undefined) {
    domEl.classList.add(`docx-heading-preview-${ov.heading_level}`);
  } else if (blockId < 0) {
    const hLvl = b ? getHeadingLevel(b) : null;
    domEl.classList.add(`docx-heading-preview-${hLvl && hLvl >= 1 && hLvl <= 3 ? hLvl : 0}`);
  }

  const modified =
    blockId < 0 ||
    hasAnyStyleOverride(ov) ||
    (b !== undefined && orig !== undefined && b.text !== orig);
  domEl.classList.toggle("docx-para-modified", modified);
}

let cachedBodyParaStyle: { fontFamily: string; fontSize: string; lineHeight: string } | null = null;

function createInsertedDomPara(block: DocxBlock, refEl: HTMLElement): HTMLElement {
  const p = document.createElement("p");
  p.dataset.blockId = String(block.id);
  p.className = "docx-editable-para docx-inserted-para docx-para-modified";
  p.title = `${blockLabel(block)} · 点击纸面原位编辑`;
  if (cachedBodyParaStyle) {
    if (cachedBodyParaStyle.fontFamily) p.style.fontFamily = cachedBodyParaStyle.fontFamily;
    if (cachedBodyParaStyle.fontSize) p.style.fontSize = cachedBodyParaStyle.fontSize;
    if (cachedBodyParaStyle.lineHeight) p.style.lineHeight = cachedBodyParaStyle.lineHeight;
  } else {
    const refCs = window.getComputedStyle(refEl);
    if (refCs.fontFamily) p.style.fontFamily = refCs.fontFamily;
    p.style.fontSize = "11pt";
    p.style.lineHeight = "1.55";
  }
  p.style.margin = "0 0 6pt 0";
  applyTextToDomParagraph(p, block.text);
  applyDomParagraphStyles(p, block.id);
  return p;
}

function refreshMappedBlockIds() {
  mappedBlockIds.value = new Set(blockDomMap.keys());
}

function reconcileSafeEditDom() {
  const host = previewHost.value;
  if (!host || !isSafeEdit.value) {
    blockDomMap.clear();
    mappedBlockIds.value = new Set();
    return;
  }

  host.querySelectorAll(".docx-inserted-para").forEach((el) => el.remove());
  blockDomMap.clear();

  const presentIds = new Set(draftBlocks.value.map((b) => b.id));
  for (const [origId, domEl] of originalDomMap.entries()) {
    if (presentIds.has(origId)) {
      domEl.classList.remove("docx-para-deleted");
      const block = draftBlocks.value.find((b) => b.id === origId);
      const orig = originalMap.value.get(origId);
      if (block) {
        if (orig !== undefined && block.text !== orig) {
          applyTextToDomParagraph(domEl, block.text);
          domEl.dataset.textTouched = "1";
        } else if (orig !== undefined && domEl.dataset.textTouched === "1") {
          applyTextToDomParagraph(domEl, orig);
          delete domEl.dataset.textTouched;
        }
        applyDomParagraphStyles(domEl, origId);
      }
      blockDomMap.set(origId, domEl);
    } else {
      domEl.classList.add("docx-para-deleted");
    }
  }

  let lastPositionedEl: HTMLElement | null = null;
  for (const b of draftBlocks.value) {
    if (b.id >= 0) {
      const el = blockDomMap.get(b.id);
      if (el) lastPositionedEl = el;
      continue;
    }
    const anchorId = insertedAnchorMap.value[b.id];
    const refEl =
      lastPositionedEl ||
      (anchorId !== undefined ? originalDomMap.get(anchorId) ?? null : null);
    if (refEl) {
      const newEl = createInsertedDomPara(b, refEl);
      refEl.after(newEl);
      blockDomMap.set(b.id, newEl);
      lastPositionedEl = newEl;
    }
  }

  refreshMappedBlockIds();
}

/**
 * Bind DOM <p> elements inside section.docx > article to DocxBlock ids.
 * Headers, footers and footnotes live outside <article> and are never touched.
 */
function bindEditableParagraphs() {
  originalDomMap.clear();
  blockDomMap.clear();
  cachedBodyParaStyle = null;
  const host = previewHost.value;
  if (!host || !isSafeEdit.value) {
    mappedBlockIds.value = new Set();
    return;
  }

  const domParas = Array.from(
    host.querySelectorAll("section.docx article p")
  ) as HTMLElement[];
  const origBlocks = props.data.blocks;
  let bIdx = 0;

  for (const p of domParas) {
    if (bIdx >= origBlocks.length) break;
    const domNorm = normalizeCmp(p.textContent || "");

    let matchedIdx = -1;
    const limit = Math.min(origBlocks.length, bIdx + 12);
    for (let j = bIdx; j < limit; j++) {
      const origNorm = normalizeCmp(origBlocks[j].text);
      if (domNorm === origNorm) {
        matchedIdx = j;
        break;
      }
    }

    if (matchedIdx === -1 && domNorm === "") {
      for (let j = bIdx; j < Math.min(origBlocks.length, bIdx + 4); j++) {
        const origNorm = normalizeCmp(origBlocks[j].text);
        if (origNorm === "") {
          matchedIdx = j;
          break;
        }
      }
    }

    if (matchedIdx !== -1) {
      const block = origBlocks[matchedIdx];
      p.dataset.blockId = String(block.id);
      p.classList.add("docx-editable-para");
      p.title = `${blockLabel(block)} · 点击纸面原位编辑`;
      originalDomMap.set(block.id, p);
      if (
        !cachedBodyParaStyle &&
        block.kind === "paragraph" &&
        !isHeading(block) &&
        !p.closest("td, th") &&
        block.text.trim() !== ""
      ) {
        const sample =
          (Array.from(p.children).find(
            (c) => c.tagName === "SPAN" && !hasEmbeddedMedia(c)
          ) as HTMLElement | undefined) || p;
        const cs = window.getComputedStyle(sample);
        cachedBodyParaStyle = {
          fontFamily: cs.fontFamily || "",
          fontSize: cs.fontSize || "11pt",
          lineHeight: cs.lineHeight || "1.55",
        };
      }
      bIdx = matchedIdx + 1;
    }
  }

  reconcileSafeEditDom();

  // Keep toolbar active immediately upon opening an existing document, just like Word/WPS.
  if (activeBlockId.value === null || !blockDomMap.has(activeBlockId.value)) {
    const firstMapped = draftBlocks.value.find((b) => blockDomMap.has(b.id));
    if (firstMapped) {
      const firstEl = blockDomMap.get(firstMapped.id);
      if (firstEl) {
        activeBlockId.value = firstMapped.id;
        captureDomComputedStyle(firstMapped.id, firstEl);
      }
    }
  }
}

async function renderDocxPreview(force = false) {
  const b64 = props.data.docx_base64;
  if (!b64 || !previewHost.value) return;
  if (!force && b64 === renderedForB64 && previewHost.value.childElementCount > 0) {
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
    deactivateDomEditing(false);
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

// --- Zero-overlay in-place paper editing for docx-preview ---
function cssRgbToHex(rgb: string): string {
  const m = rgb.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (!m) return "#0F172A";
  const toHex = (n: string) => Number(n).toString(16).padStart(2, "0").toUpperCase();
  return `#${toHex(m[1])}${toHex(m[2])}${toHex(m[3])}`;
}

function captureDomComputedStyle(blockId: number, el: HTMLElement) {
  const sample =
    (Array.from(el.children).find(
      (c) => c.tagName === "SPAN" && !hasEmbeddedMedia(c)
    ) as HTMLElement | undefined) || el;
  const cs = window.getComputedStyle(sample);
  const pcs = window.getComputedStyle(el);
  const px = parseFloat(cs.fontSize);
  const pt = Number.isFinite(px) && px > 0 ? Math.round((px * 72) / 96 * 2) / 2 : null;
  const weightNum = Number.parseInt(cs.fontWeight || "400", 10);
  const bold = cs.fontWeight === "bold" || (Number.isFinite(weightNum) && weightNum >= 600);
  const alignRaw = (pcs.textAlign || "left").toLowerCase();
  const align: WordAlign =
    alignRaw === "center" || alignRaw === "right" || alignRaw === "justify"
      ? alignRaw
      : "left";
  domComputedCache.value = {
    ...domComputedCache.value,
    [blockId]: {
      fontFamily: (cs.fontFamily || "").split(",")[0].replace(/['"]/g, "").trim(),
      fontSizePt: pt,
      bold,
      italic: cs.fontStyle === "italic" || cs.fontStyle === "oblique",
      underline: (cs.textDecorationLine || cs.textDecoration || "").includes("underline"),
      color: cssRgbToHex(cs.color || ""),
      align,
    },
  };
}

function readEditableParagraphText(paraEl: HTMLElement, fallbackHadTrailingNl: boolean): string {
  // Collect text from non-media child nodes / <br> cleanly
  let out = "";
  const walk = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      out += node.textContent || "";
      return;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return;
    const el = node as HTMLElement;
    if (el.tagName === "IMG" || el.tagName === "SVG" || el.tagName === "CANVAS") return;
    if (el.tagName === "BR") {
      out += "\n";
      return;
    }
    const isBlockDiv = el !== paraEl && (el.tagName === "DIV" || el.tagName === "P");
    if (isBlockDiv && out.length > 0 && !out.endsWith("\n")) {
      out += "\n";
    }
    for (const child of Array.from(el.childNodes)) {
      walk(child);
    }
  };
  walk(paraEl);
  if (!fallbackHadTrailingNl && out.endsWith("\n")) {
    out = out.slice(0, -1);
  }
  return out;
}

function getCaretTextOffsetInTarget(target: HTMLElement): number | null {
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0 || !sel.isCollapsed) return null;
  const range = sel.getRangeAt(0);
  if (!target.contains(range.startContainer)) return null;

  let acc = 0;
  let lastWasNl = false;
  let found = false;

  const appendNl = () => {
    acc += 1;
    lastWasNl = true;
  };

  const walk = (node: Node) => {
    if (found) return;
    if (node === range.startContainer) {
      if (node.nodeType === Node.TEXT_NODE) {
        const len = Math.min(range.startOffset, node.textContent?.length ?? 0);
        acc += len;
        found = true;
        return;
      }
      const children = Array.from(node.childNodes);
      const stopAt = Math.min(range.startOffset, children.length);
      for (let i = 0; i < stopAt; i++) {
        walk(children[i]);
        if (found) return;
      }
      found = true;
      return;
    }
    if (node.nodeType === Node.TEXT_NODE) {
      const txt = node.textContent || "";
      acc += txt.length;
      if (txt.length > 0) lastWasNl = txt.endsWith("\n");
      return;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return;
    const el = node as HTMLElement;
    if (el.tagName === "IMG" || el.tagName === "SVG" || el.tagName === "CANVAS") return;
    if (el.tagName === "BR") {
      appendNl();
      return;
    }
    const isBlockDiv = el !== target && (el.tagName === "DIV" || el.tagName === "P");
    if (isBlockDiv && acc > 0 && !lastWasNl) {
      appendNl();
    }
    for (const child of Array.from(el.childNodes)) {
      walk(child);
      if (found) return;
    }
  };

  walk(target);
  return acc;
}

function placeCaretAtTextOffset(target: HTMLElement, offset: number) {
  const sel = window.getSelection();
  if (!sel) return;
  let remaining = Math.max(0, offset);
  const range = document.createRange();
  let placed = false;

  const walk = (node: Node) => {
    if (placed) return;
    if (node.nodeType === Node.TEXT_NODE) {
      const len = node.textContent?.length ?? 0;
      if (remaining <= len) {
        range.setStart(node, remaining);
        range.collapse(true);
        placed = true;
        return;
      }
      remaining -= len;
      return;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return;
    const el = node as HTMLElement;
    if (el.tagName === "IMG" || el.tagName === "SVG" || el.tagName === "CANVAS") return;
    if (el.tagName === "BR") {
      if (remaining === 0) {
        range.setStartBefore(el);
        range.collapse(true);
        placed = true;
        return;
      }
      if (remaining === 1) {
        range.setStartAfter(el);
        range.collapse(true);
        placed = true;
        return;
      }
      remaining -= 1;
      return;
    }
    for (const child of Array.from(el.childNodes)) {
      walk(child);
      if (placed) return;
    }
  };

  walk(target);
  if (!placed) {
    range.selectNodeContents(target);
    range.collapse(false);
  }
  sel.removeAllRanges();
  sel.addRange(range);
}

function insertParagraphAfterSafeEdit(
  sourceBlockId: number,
  afterText: string,
  focusStart = true
): DocxBlock | null {
  if (stateError.value || !isSafeEdit.value || viewMode.value !== "page") return null;
  const idx = draftBlocks.value.findIndex((b) => b.id === sourceBlockId);
  if (idx < 0) return null;
  const sourceBlock = draftBlocks.value[idx];
  const sourceEl = blockDomMap.get(sourceBlockId);
  if (!sourceEl || sourceBlock.kind === "table_cell" || sourceEl.closest("td, th")) {
    return null;
  }

  const anchorId =
    sourceBlock.id >= 0 ? sourceBlock.id : insertedAnchorMap.value[sourceBlock.id];
  if (anchorId === undefined) return null;

  const newId = nextInsertedBlockId--;
  const newBlock: DocxBlock = {
    id: newId,
    kind: "paragraph",
    text: afterText,
    style_hint: "Normal",
    outline_level: null,
  };
  insertedAnchorMap.value = { ...insertedAnchorMap.value, [newId]: anchorId };
  draftBlocks.value.splice(idx + 1, 0, newBlock);

  const newEl = createInsertedDomPara(newBlock, sourceEl);
  sourceEl.after(newEl);
  blockDomMap.set(newId, newEl);
  refreshMappedBlockIds();

  deactivateDomEditing(false);
  suppressDomNewlineBlockId = newId;
  suppressDomNewlineAt = performance.now();
  startDomEditing(newId, newEl);
  if (focusStart && activeEditableEl) {
    placeCaretAtTextOffset(activeEditableEl, 0);
  }
  emit("dirty", currentDirty());
  return newBlock;
}

function placeCaretAtPointOrEnd(target: HTMLElement, clientX?: number, clientY?: number) {
  const sel = window.getSelection();
  if (!sel) return;
  if (clientX !== undefined && clientY !== undefined) {
    const docAny = document as Document & {
      caretRangeFromPoint?: (x: number, y: number) => Range | null;
      caretPositionFromPoint?: (
        x: number,
        y: number
      ) => { offsetNode: Node; offset: number } | null;
    };
    if (typeof docAny.caretRangeFromPoint === "function") {
      const range = docAny.caretRangeFromPoint(clientX, clientY);
      if (range && target.contains(range.startContainer)) {
        sel.removeAllRanges();
        sel.addRange(range);
        return;
      }
    } else if (typeof docAny.caretPositionFromPoint === "function") {
      const pos = docAny.caretPositionFromPoint(clientX, clientY);
      if (pos && target.contains(pos.offsetNode)) {
        const range = document.createRange();
        range.setStart(pos.offsetNode, pos.offset);
        range.collapse(true);
        sel.removeAllRanges();
        sel.addRange(range);
        return;
      }
    }
  }
  const range = document.createRange();
  range.selectNodeContents(target);
  range.collapse(false);
  sel.removeAllRanges();
  sel.addRange(range);
}

function getCaretEdgesInTarget(target: HTMLElement): { atStart: boolean; atEnd: boolean } {
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0 || !sel.isCollapsed) {
    return { atStart: false, atEnd: false };
  }
  const range = sel.getRangeAt(0);
  if (!target.contains(range.startContainer)) {
    return { atStart: false, atEnd: false };
  }
  const before = document.createRange();
  before.selectNodeContents(target);
  before.setEnd(range.startContainer, range.startOffset);
  const atStart = before.toString().length === 0;

  const after = document.createRange();
  after.selectNodeContents(target);
  after.setStart(range.startContainer, range.startOffset);
  const atEnd = after.toString().length === 0;

  return { atStart, atEnd };
}

function resolveEditableTargetForPara(paraEl: HTMLElement): HTMLElement {
  if (!hasEmbeddedMedia(paraEl)) {
    return paraEl;
  }
  const span = Array.from(paraEl.children).find(
    (c): c is HTMLElement => c.tagName === "SPAN" && !hasEmbeddedMedia(c)
  );
  if (span) return span;
  const fresh = document.createElement("span");
  paraEl.insertBefore(fresh, paraEl.firstChild);
  return fresh;
}

function onDomEditableInput() {
  if (activeEditableBlockId === null || !activeEditableBlockEl) return;
  const block = draftBlocks.value.find((b) => b.id === activeEditableBlockId);
  if (!block) return;
  scheduleCoalescedTextUndo(block.id);
  const nextText = readEditableParagraphText(
    activeEditableBlockEl,
    block.text.endsWith("\n")
  );
  if (nextText !== block.text) {
    block.text = nextText;
    activeEditableBlockEl.dataset.textTouched = "1";
    const orig = originalMap.value.get(block.id);
    const hasOv = hasAnyStyleOverride(blockStyleOverrides.value[block.id]);
    activeEditableBlockEl.classList.toggle(
      "docx-para-modified",
      block.id < 0 || hasOv || (orig !== undefined && block.text !== orig)
    );
    emit("dirty", currentDirty());
  }
}

function onDomEditableBeforeInput(e: Event) {
  const ie = e as InputEvent;
  if (
    suppressDomNewlineBlockId !== null &&
    suppressDomNewlineBlockId === activeEditableBlockId &&
    performance.now() - suppressDomNewlineAt < 120 &&
    (ie.inputType === "insertLineBreak" ||
      ie.inputType === "insertParagraph" ||
      (ie.inputType === "insertText" && (ie.data === "\n" || ie.data === "\r")))
  ) {
    ie.preventDefault();
    suppressDomNewlineBlockId = null;
  }
}

function onDomEditablePaste(e: ClipboardEvent) {
  e.preventDefault();
  const plain = (e.clipboardData?.getData("text/plain") || "").replace(/\r\n/g, "\n");
  if (!plain) return;
  document.execCommand("insertText", false, plain);
}

function onDomEditableKeydown(e: KeyboardEvent) {
  if (activeEditableBlockId === null || !activeEditableEl || !activeEditableBlockEl) return;
  const mod = e.ctrlKey || e.metaKey;
  if (mod && e.key.toLowerCase() === "b") {
    e.preventDefault();
    toggleActiveStyle("bold");
    return;
  }
  if (mod && e.key.toLowerCase() === "i") {
    e.preventDefault();
    toggleActiveStyle("italic");
    return;
  }
  if (mod && e.key.toLowerCase() === "u") {
    e.preventDefault();
    toggleActiveStyle("underline");
    return;
  }
  if (mod && e.key.toLowerCase() === "z" && !e.shiftKey) {
    e.preventDefault();
    undoWord();
    return;
  }
  if (mod && (e.key.toLowerCase() === "y" || (e.shiftKey && e.key.toLowerCase() === "z"))) {
    e.preventDefault();
    redoWord();
    return;
  }
  if (e.isComposing || e.keyCode === 229) {
    e.stopPropagation();
    return;
  }
  if (activeEditableBlockId === suppressDomNewlineBlockId) {
    suppressDomNewlineBlockId = null;
  }
  if (e.key === "Escape") {
    e.preventDefault();
    e.stopPropagation();
    flushPendingTextUndo();
    deactivateDomEditing(false);
    return;
  }
  if (e.key === "Enter" && !e.shiftKey && !mod && !e.altKey) {
    const idx = draftBlocks.value.findIndex((b) => b.id === activeEditableBlockId);
    const block = idx >= 0 ? draftBlocks.value[idx] : null;
    if (block && block.kind === "paragraph" && !activeEditableBlockEl.closest("td, th")) {
      e.preventDefault();
      e.stopPropagation();
      const offset = getCaretTextOffsetInTarget(activeEditableEl) ?? block.text.length;
      const before = block.text.slice(0, offset);
      const after = block.text.slice(offset);
      flushPendingTextUndo();
      pushUndoSnapshot();
      block.text = before;
      applyTextToDomParagraph(activeEditableBlockEl, before);
      activeEditableBlockEl.dataset.textTouched = "1";
      applyDomParagraphStyles(activeEditableBlockEl, block.id);
      insertParagraphAfterSafeEdit(block.id, after, true);
      return;
    }
  }
  if (e.key === "Backspace" && !e.shiftKey && !mod && !e.altKey) {
    const offset = getCaretTextOffsetInTarget(activeEditableEl);
    const sel = window.getSelection();
    if (offset === 0 && sel?.isCollapsed) {
      const idx = draftBlocks.value.findIndex((b) => b.id === activeEditableBlockId);
      const block = idx >= 0 ? draftBlocks.value[idx] : null;
      if (
        block &&
        idx > 0 &&
        block.kind === "paragraph" &&
        !activeEditableBlockEl.closest("td, th") &&
        !(block.id >= 0 && hasEmbeddedMedia(activeEditableBlockEl))
      ) {
        const prev = draftBlocks.value[idx - 1];
        const prevEl = blockDomMap.get(prev.id);
        if (block.text === "") {
          e.preventDefault();
          e.stopPropagation();
          flushPendingTextUndo();
          pushUndoSnapshot();
          const curEl = activeEditableBlockEl;
          deactivateDomEditing(false);
          draftBlocks.value.splice(idx, 1);
          if (block.id >= 0) {
            curEl.classList.add("docx-para-deleted");
            blockDomMap.delete(block.id);
          } else {
            curEl.remove();
            blockDomMap.delete(block.id);
            const copy = { ...insertedAnchorMap.value };
            delete copy[block.id];
            insertedAnchorMap.value = copy;
          }
          refreshMappedBlockIds();
          if (prevEl) {
            startDomEditing(prev.id, prevEl);
          } else {
            activeBlockId.value = draftBlocks.value[Math.max(0, idx - 1)]?.id ?? null;
          }
          emit("dirty", currentDirty());
          return;
        }
        if (prev.kind === "paragraph" && prevEl && !prevEl.closest("td, th")) {
          e.preventDefault();
          e.stopPropagation();
          flushPendingTextUndo();
          pushUndoSnapshot();
          const curEl = activeEditableBlockEl;
          deactivateDomEditing(false);
          const joinOffset = prev.text.length;
          prev.text += block.text;
          applyTextToDomParagraph(prevEl, prev.text);
          prevEl.dataset.textTouched = "1";
          applyDomParagraphStyles(prevEl, prev.id);
          draftBlocks.value.splice(idx, 1);
          if (block.id >= 0) {
            curEl.classList.add("docx-para-deleted");
            blockDomMap.delete(block.id);
          } else {
            curEl.remove();
            blockDomMap.delete(block.id);
            const copy = { ...insertedAnchorMap.value };
            delete copy[block.id];
            insertedAnchorMap.value = copy;
          }
          refreshMappedBlockIds();
          startDomEditing(prev.id, prevEl);
          if (activeEditableEl) {
            placeCaretAtTextOffset(activeEditableEl, joinOffset);
          }
          emit("dirty", currentDirty());
          return;
        }
      }
    }
  }
  if (e.key === "ArrowUp" || e.key === "ArrowDown") {
    const edges = getCaretEdgesInTarget(activeEditableEl);
    if ((e.key === "ArrowUp" && edges.atStart) || (e.key === "ArrowDown" && edges.atEnd)) {
      const mappedOrderedIds = draftBlocks.value
        .map((b) => b.id)
        .filter((id) => blockDomMap.has(id));
      const curPos = mappedOrderedIds.indexOf(activeEditableBlockId);
      const nextPos = e.key === "ArrowUp" ? curPos - 1 : curPos + 1;
      if (nextPos >= 0 && nextPos < mappedOrderedIds.length) {
        e.preventDefault();
        const nextId = mappedOrderedIds[nextPos];
        const nextEl = blockDomMap.get(nextId);
        if (nextEl) {
          startDomEditing(nextId, nextEl);
          nextEl.scrollIntoView({ behavior: "smooth", block: "nearest" });
        }
      }
      return;
    }
  }
  e.stopPropagation();
}

function onDomEditableBlur(e: FocusEvent) {
  const next = e.relatedTarget as HTMLElement | null;
  if (next && next.closest(".word-home-bar, .word-color-pop, .word-nav-pane")) {
    // Keep activeBlockId selected so toolbar formatting continues targeting this block
    deactivateDomEditing(false);
    return;
  }
  deactivateDomEditing(false);
}

function deactivateDomEditing(clearSelection = false) {
  flushPendingTextUndo();
  if (activeEditableEl) {
    activeEditableEl.removeEventListener("beforeinput", onDomEditableBeforeInput);
    activeEditableEl.removeEventListener("input", onDomEditableInput);
    activeEditableEl.removeEventListener("paste", onDomEditablePaste);
    activeEditableEl.removeEventListener("keydown", onDomEditableKeydown);
    activeEditableEl.removeEventListener("blur", onDomEditableBlur);
    activeEditableEl.removeAttribute("contenteditable");
    activeEditableEl.removeAttribute("spellcheck");
  }
  if (activeEditableBlockEl) {
    activeEditableBlockEl.classList.remove("docx-para-editing");
  }
  activeEditableEl = null;
  activeEditableBlockEl = null;
  activeEditableBlockId = null;
  if (clearSelection) {
    activeBlockId.value = null;
  }
}

function startDomEditing(
  blockId: number,
  paraEl: HTMLElement,
  clientX?: number,
  clientY?: number
) {
  if (stateError.value || viewMode.value !== "page") return;
  const block = draftBlocks.value.find((b) => b.id === blockId);
  if (!block) return;

  activeBlockId.value = blockId;
  captureDomComputedStyle(blockId, paraEl);

  if (activeEditableBlockId === blockId && activeEditableEl) {
    return;
  }

  deactivateDomEditing(false);

  const editTarget = resolveEditableTargetForPara(paraEl);
  paraEl.classList.add("docx-para-editing");
  // "plaintext-only" prevents rich HTML pastes in Chromium/WebView2
  editTarget.setAttribute("contenteditable", "plaintext-only");
  editTarget.setAttribute("spellcheck", "false");
  editTarget.addEventListener("beforeinput", onDomEditableBeforeInput);
  editTarget.addEventListener("input", onDomEditableInput);
  editTarget.addEventListener("paste", onDomEditablePaste);
  editTarget.addEventListener("keydown", onDomEditableKeydown);
  editTarget.addEventListener("blur", onDomEditableBlur);

  activeEditableEl = editTarget;
  activeEditableBlockEl = paraEl;
  activeEditableBlockId = blockId;

  editTarget.focus({ preventScroll: true });
  placeCaretAtPointOrEnd(editTarget, clientX, clientY);
}

function onPreviewClick(e: MouseEvent) {
  colorMenuOpen.value = false;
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

  if (viewMode.value === "reading") return;

  const sel = window.getSelection()?.toString() || "";
  if (sel.trim().length > 0) return;

  if (!isSafeEdit.value || viewMode.value !== "page") return;

  const paraEl = target.closest("[data-block-id]") as HTMLElement | null;
  if (paraEl) {
    const id = Number(paraEl.dataset.blockId);
    if (Number.isFinite(id)) {
      startDomEditing(id, paraEl, e.clientX, e.clientY);
      return;
    }
  }

  // Click on paper margin or empty trailing paper sheet appends / continues typing cleanly
  const sec = target.closest("section.docx") as HTMLElement | null;
  if (sec && !target.closest("table")) {
    const secParas = Array.from(
      sec.querySelectorAll("article p[data-block-id]")
    ) as HTMLElement[];
    for (const pEl of secParas) {
      if (pEl.classList.contains("docx-para-deleted")) continue;
      const rect = pEl.getBoundingClientRect();
      if (e.clientY >= rect.top - 6 && e.clientY <= rect.bottom + 6) {
        const id = Number(pEl.dataset.blockId);
        if (Number.isFinite(id)) {
          startDomEditing(id, pEl, e.clientX, e.clientY);
          return;
        }
      }
    }

    let lastBodyBlock: DocxBlock | null = null;
    let lastBodyEl: HTMLElement | null = null;
    for (let i = draftBlocks.value.length - 1; i >= 0; i--) {
      const candidate = draftBlocks.value[i];
      const el = blockDomMap.get(candidate.id);
      if (candidate.kind === "paragraph" && el && !el.closest("td, th")) {
        lastBodyBlock = candidate;
        lastBodyEl = el;
        break;
      }
    }
    if (lastBodyBlock && lastBodyEl) {
      const lastRect = lastBodyEl.getBoundingClientRect();
      if (e.clientY > lastRect.bottom + 4) {
        if (lastBodyBlock.text === "") {
          startDomEditing(lastBodyBlock.id, lastBodyEl);
        } else if (!stateError.value) {
          flushPendingTextUndo();
          pushUndoSnapshot();
          insertParagraphAfterSafeEdit(lastBodyBlock.id, "", true);
        }
        return;
      }
    }
  }

  deactivateDomEditing(false);
}

// --- Active Paragraph & Format Bar State ---
const activeBlock = computed<DocxBlock | null>(() => {
  if (activeBlockId.value === null) return null;
  return draftBlocks.value.find((b) => b.id === activeBlockId.value) || null;
});

const activeHeadingValue = computed<string>(() => {
  const b = activeBlock.value;
  if (!b) return "0";
  const lvl = getHeadingLevel(b);
  if (lvl && lvl >= 1 && lvl <= 3) return String(lvl);
  return "0";
});

const activeFormatState = computed(() => {
  const id = activeBlockId.value;
  const ov = id !== null ? blockStyleOverrides.value[id] : undefined;
  const det = id !== null ? domComputedCache.value[id] : undefined;
  const b = activeBlock.value;
  const hLvl = b ? getHeadingLevel(b) : null;
  const freeDefaultSize = hLvl === 1 ? 16 : hLvl === 2 ? 14 : hLvl === 3 ? 12 : 11;

  return {
    fontFamily: ov?.font_family || det?.fontFamily || "",
    fontSize: ov?.font_size ?? det?.fontSizePt ?? (isSafeEdit.value ? null : freeDefaultSize),
    bold: ov?.bold ?? det?.bold ?? (hLvl !== null),
    italic: ov?.italic ?? det?.italic ?? false,
    underline: ov?.underline ?? det?.underline ?? false,
    color: ov?.color || det?.color || "#0F172A",
    align: ov?.align || det?.align || "left",
  };
});

function patchActiveStyle(patch: Partial<WordBlockStyleOverride>, recordUndo = true) {
  const id = activeBlockId.value;
  if (id === null || stateError.value) return;
  if (recordUndo) {
    flushPendingTextUndo();
    pushUndoSnapshot();
  }
  const cur = blockStyleOverrides.value[id] || {};
  const next: WordBlockStyleOverride = { ...cur, ...patch };
  for (const k of Object.keys(next) as Array<keyof WordBlockStyleOverride>) {
    if (next[k] === undefined || next[k] === "") {
      delete next[k];
    }
  }
  if (!hasAnyStyleOverride(next)) {
    const copy = { ...blockStyleOverrides.value };
    delete copy[id];
    blockStyleOverrides.value = copy;
  } else {
    blockStyleOverrides.value = { ...blockStyleOverrides.value, [id]: next };
  }
  if (isSafeEdit.value) {
    const domEl = blockDomMap.get(id);
    if (domEl) applyDomParagraphStyles(domEl, id);
  } else {
    void nextTick(() => {
      const ta = freeRowRefs.get(id)?.querySelector("textarea");
      if (ta) autoResizeFreeTextarea(ta);
    });
  }
  emit("dirty", currentDirty());
}

function toggleActiveStyle(key: "bold" | "italic" | "underline") {
  if (activeBlockId.value === null) return;
  const cur = activeFormatState.value[key];
  patchActiveStyle({ [key]: !cur });
}

function stepActiveFontSize(delta: number) {
  if (activeBlockId.value === null) return;
  const base = activeFormatState.value.fontSize ?? 11;
  const next = Math.min(72, Math.max(8, Math.round((base + delta) * 2) / 2));
  patchActiveStyle({ font_size: next });
}

function setActiveHeadingLevel(lvlStr: string) {
  const b = activeBlock.value;
  if (!b || stateError.value) return;
  const lvl = Number.parseInt(lvlStr, 10);
  flushPendingTextUndo();
  pushUndoSnapshot();
  if (lvl >= 1 && lvl <= 3) {
    b.style_hint = `Heading${lvl}`;
    b.outline_level = lvl;
  } else {
    b.style_hint = "Normal";
    b.outline_level = null;
  }
  if (isSafeEdit.value) {
    const cur = blockStyleOverrides.value[b.id] || {};
    const next: WordBlockStyleOverride = { ...cur };
    const origLvl = originalOutlineMap.value.get(b.id) ?? null;
    const origCode = origLvl && origLvl >= 1 && origLvl <= 3 ? origLvl : 0;
    const targetCode = lvl >= 1 && lvl <= 3 ? lvl : 0;
    if (b.id >= 0 && targetCode === origCode) {
      delete next.heading_level;
    } else {
      next.heading_level = targetCode;
    }
    if (!hasAnyStyleOverride(next)) {
      const copy = { ...blockStyleOverrides.value };
      delete copy[b.id];
      blockStyleOverrides.value = copy;
    } else {
      blockStyleOverrides.value = { ...blockStyleOverrides.value, [b.id]: next };
    }
    const domEl = blockDomMap.get(b.id);
    if (domEl) applyDomParagraphStyles(domEl, b.id);
  } else {
    void nextTick(() => {
      const ta = freeRowRefs.get(b.id)?.querySelector("textarea");
      if (ta) autoResizeFreeTextarea(ta);
    });
  }
  emit("dirty", currentDirty());
}

// --- Statistics & Editing Helpers ---
const totalChars = computed(() => {
  return draftBlocks.value.reduce((sum, b) => sum + b.text.replace(/\s+/g, "").length, 0);
});

const activeBlockPositionText = computed(() => {
  const total = draftBlocks.value.length;
  if (total === 0) return "0 段";
  if (activeBlockId.value === null) return `共 ${total} 段`;
  const idx = draftBlocks.value.findIndex((b) => b.id === activeBlockId.value);
  return idx >= 0 ? `第 ${idx + 1} / ${total} 段` : `共 ${total} 段`;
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
    if (domEl && domEl !== activeEditableBlockEl) {
      applyTextToDomParagraph(domEl, b.text);
      applyDomParagraphStyles(domEl, b.id);
    }
  }
  emit("dirty", currentDirty());
}

function resetBlock(b: DocxBlock) {
  flushPendingTextUndo();
  pushUndoSnapshot();
  if (b.id < 0) {
    if (activeEditableBlockId === b.id) deactivateDomEditing(false);
    const idx = draftBlocks.value.findIndex((x) => x.id === b.id);
    if (idx >= 0) draftBlocks.value.splice(idx, 1);
    const anchorCopy = { ...insertedAnchorMap.value };
    delete anchorCopy[b.id];
    insertedAnchorMap.value = anchorCopy;
    const ovCopy = { ...blockStyleOverrides.value };
    delete ovCopy[b.id];
    blockStyleOverrides.value = ovCopy;
    reconcileSafeEditDom();
    emit("dirty", currentDirty());
    return;
  }
  const orig = originalMap.value.get(b.id);
  if (orig !== undefined) {
    b.text = orig;
  }
  b.style_hint = originalStyleMap.value.get(b.id) || "Normal";
  b.outline_level = originalOutlineMap.value.get(b.id) ?? null;
  if (blockStyleOverrides.value[b.id]) {
    const copy = { ...blockStyleOverrides.value };
    delete copy[b.id];
    blockStyleOverrides.value = copy;
  }
  const domEl = blockDomMap.get(b.id);
  if (domEl) {
    if (orig !== undefined) applyTextToDomParagraph(domEl, b.text);
    delete domEl.dataset.textTouched;
    applyDomParagraphStyles(domEl, b.id);
  }
  emit("dirty", currentDirty());
}

function patchUpdateTitle(u: PatchBlockUpdate): string {
  const b = draftBlocks.value.find((x) => x.id === u.id);
  if (u.delete) {
    const insertSuffix = u.insert_after?.length ? `（后附新增 ${u.insert_after.length} 段）` : "";
    return `段落 #${u.id + 1} · 已删除${insertSuffix}`;
  }
  const base = b ? blockLabel(b) : `段落 #${u.id + 1}`;
  if (u.insert_after?.length) {
    return `${base}（+新增 ${u.insert_after.length} 段）`;
  }
  return base;
}

function resetPatchUpdate(origId: number) {
  deactivateDomEditing(false);
  flushPendingTextUndo();
  pushUndoSnapshot();

  const removeIds = new Set<number>();
  for (const [insIdStr, anchor] of Object.entries(insertedAnchorMap.value)) {
    if (anchor === origId) removeIds.add(Number(insIdStr));
  }
  if (removeIds.size > 0) {
    draftBlocks.value = draftBlocks.value.filter((b) => !removeIds.has(b.id));
    const nextAnchors = { ...insertedAnchorMap.value };
    const nextOverrides = { ...blockStyleOverrides.value };
    for (const rid of removeIds) {
      delete nextAnchors[rid];
      delete nextOverrides[rid];
    }
    insertedAnchorMap.value = nextAnchors;
    blockStyleOverrides.value = nextOverrides;
  }

  let existing = draftBlocks.value.find((b) => b.id === origId);
  if (!existing) {
    const origBlock = props.data.blocks.find((b) => b.id === origId);
    if (origBlock) {
      const insertAt = draftBlocks.value.findIndex((b) => b.id >= 0 && b.id > origId);
      const restored = { ...origBlock };
      if (insertAt < 0) draftBlocks.value.push(restored);
      else draftBlocks.value.splice(insertAt, 0, restored);
      existing = restored;
    }
  }
  if (existing) {
    const orig = originalMap.value.get(origId);
    if (orig !== undefined) existing.text = orig;
    existing.style_hint = originalStyleMap.value.get(origId) || "Normal";
    existing.outline_level = originalOutlineMap.value.get(origId) ?? null;
  }
  if (blockStyleOverrides.value[origId]) {
    const copy = { ...blockStyleOverrides.value };
    delete copy[origId];
    blockStyleOverrides.value = copy;
  }
  reconcileSafeEditDom();
  emit("dirty", currentDirty());
}

function resetAllBlocks() {
  if (changedUpdates.value.length === 0) return;
  if (!window.confirm(`确定撤销全部 ${changedUpdates.value.length} 处未保存修改吗？`)) {
    return;
  }
  deactivateDomEditing(false);
  flushPendingTextUndo();
  pushUndoSnapshot();
  blockStyleOverrides.value = {};
  insertedAnchorMap.value = {};
  draftBlocks.value = props.data.blocks.map((b) => ({ ...b }));
  for (const domEl of originalDomMap.values()) {
    delete domEl.dataset.textTouched;
  }
  reconcileSafeEditDom();
  emit("dirty", currentDirty());
}

function isBlockModified(b: DocxBlock): boolean {
  if (b.id < 0) return true;
  const orig = originalMap.value.get(b.id);
  return (
    (orig !== undefined && orig !== b.text) ||
    hasAnyStyleOverride(blockStyleOverrides.value[b.id])
  );
}

function blockLabel(b: DocxBlock): string {
  if (b.kind === "table_cell") {
    return `表格${b.table_index} · 第${b.row_index}行第${b.col_index}列`;
  }
  const lvl = getHeadingLevel(b);
  if (lvl !== null) return `标题 ${lvl}`;
  return `段落 #${b.id + 1}`;
}

// --- Navigation Search & Replace ---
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
  activeSearchIdx.value = 0;
});

function jumpToSearchMatch(step: number) {
  const matches = navSearchMatches.value;
  if (matches.length === 0) return;
  const idx =
    ((activeSearchIdx.value + step) % matches.length + matches.length) % matches.length;
  activeSearchIdx.value = idx;
  void scrollToBlock(matches[idx].id, isSafeEdit.value && viewMode.value === "page");
}

function replaceCaseInsensitiveOnce(text: string, query: string, rep: string): string {
  const idx = text.toLowerCase().indexOf(query.toLowerCase());
  if (idx < 0) return text;
  return text.slice(0, idx) + rep + text.slice(idx + query.length);
}

function replaceCaseInsensitiveAll(
  text: string,
  query: string,
  rep: string
): { next: string; count: number } {
  const qLower = query.toLowerCase();
  const tLower = text.toLowerCase();
  let pos = 0;
  let out = "";
  let count = 0;
  while (pos < text.length) {
    const idx = tLower.indexOf(qLower, pos);
    if (idx < 0) {
      out += text.slice(pos);
      break;
    }
    out += text.slice(pos, idx) + rep;
    pos = idx + query.length;
    count++;
  }
  return { next: out, count };
}

function replaceCurrentMatch() {
  const q = navSearchQuery.value;
  if (!q || navSearchMatches.value.length === 0 || stateError.value) return;
  const safeIdx = Math.min(activeSearchIdx.value, navSearchMatches.value.length - 1);
  const target = navSearchMatches.value[safeIdx];
  if (!target) return;
  deactivateDomEditing(false);
  flushPendingTextUndo();
  pushUndoSnapshot();
  target.text = replaceCaseInsensitiveOnce(target.text, q, replaceQuery.value);
  onBlockInput(target);
  if (navSearchMatches.value.length > 0) {
    const nextIdx = Math.min(safeIdx, navSearchMatches.value.length - 1);
    activeSearchIdx.value = nextIdx;
    void scrollToBlock(navSearchMatches.value[nextIdx].id);
  }
}

function replaceAllMatches() {
  const q = navSearchQuery.value;
  if (!q || navSearchMatches.value.length === 0 || stateError.value) return;
  deactivateDomEditing(false);
  flushPendingTextUndo();
  pushUndoSnapshot();
  let totalCount = 0;
  for (const b of draftBlocks.value) {
    const res = replaceCaseInsensitiveAll(b.text, q, replaceQuery.value);
    if (res.count > 0) {
      b.text = res.next;
      totalCount += res.count;
      onBlockInput(b);
    }
  }
  if (totalCount > 0) {
    emit("notice", `已替换 ${totalCount} 处匹配内容`);
  }
}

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

async function scrollToBlock(blockId: number, startEdit = false) {
  deactivateDomEditing(false);
  activeOutlineId.value = blockId;
  activeBlockId.value = blockId;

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
      if (startEdit && viewMode.value !== "reading") {
        rowEl.querySelector("textarea")?.focus();
      }
    }
    return;
  }

  if (viewMode.value !== "list" && hasPreview.value) {
    const domEl = blockDomMap.get(blockId);
    if (domEl) {
      domEl.scrollIntoView({ behavior: "smooth", block: "center" });
      triggerFlash(blockId, domEl);
      if (startEdit && viewMode.value === "page") {
        await new Promise((r) => window.setTimeout(r, 120));
        startDomEditing(blockId, domEl);
      }
      return;
    }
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
    if (startEdit) {
      cardEl.querySelector("textarea")?.focus();
    }
  }
}

let scrollRaf = 0;
function updateActiveOutline() {
  if (outlineItems.value.length === 0) return;
  const scroller = isSafeEdit.value
    ? viewMode.value === "list"
      ? blocksScrollEl.value
      : previewScrollEl.value
    : freeScrollEl.value;
  if (!scroller) return;

  const threshold = scroller.getBoundingClientRect().top + 96;
  let currentId = outlineItems.value[0].id;
  for (const item of outlineItems.value) {
    const el = isSafeEdit.value
      ? viewMode.value === "list"
        ? listCardRefs.get(item.id)
        : blockDomMap.get(item.id)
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

function openNavSearch(withReplace = false) {
  navOpen.value = true;
  navTab.value = "search";
  if (withReplace) showReplaceRow.value = true;
  void nextTick(() => {
    if (withReplace && navSearchQuery.value.trim()) {
      replaceInputEl.value?.focus();
    } else {
      navSearchInputEl.value?.focus();
      navSearchInputEl.value?.select();
    }
  });
}

// --- List & Freeform Paper Editing ---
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

function nextFreeBlockId(): number {
  return draftBlocks.value.reduce((m, b) => Math.max(m, b.id), -1) + 1;
}

function autoResizeFreeTextarea(ta: HTMLTextAreaElement) {
  ta.style.height = "auto";
  ta.style.height = `${Math.max(24, ta.scrollHeight)}px`;
}

function resizeAllFreeTextareas() {
  for (const rowEl of freeRowRefs.values()) {
    const ta = rowEl.querySelector("textarea");
    if (ta) autoResizeFreeTextarea(ta);
  }
}

function freeParagraphStyle(b: DocxBlock): Record<string, string | undefined> {
  const ov = blockStyleOverrides.value[b.id];
  return {
    fontFamily: ov?.font_family ? fontFamilyToCss(ov.font_family) : undefined,
    fontSize: ov?.font_size ? `${ov.font_size}pt` : undefined,
    fontWeight: ov?.bold === true ? "700" : ov?.bold === false ? "400" : undefined,
    fontStyle: ov?.italic === true ? "italic" : ov?.italic === false ? "normal" : undefined,
    textDecoration:
      ov?.underline === true ? "underline" : ov?.underline === false ? "none" : undefined,
    color: ov?.color || undefined,
    textAlign: ov?.align || undefined,
  };
}

function onFreeTextareaFocus(b: DocxBlock) {
  activeBlockId.value = b.id;
}

function onFreeTextareaBeforeInput(b: DocxBlock, e: Event) {
  const ie = e as InputEvent;
  if (
    suppressFreeNewlineBlockId === b.id &&
    performance.now() - suppressFreeNewlineAt < 120 &&
    (ie.inputType === "insertLineBreak" ||
      (ie.inputType === "insertText" && (ie.data === "\n" || ie.data === "\r")))
  ) {
    ie.preventDefault();
    suppressFreeNewlineBlockId = null;
  }
}

function onFreeTextareaInput(b: DocxBlock, e: Event) {
  const ta = e.target as HTMLTextAreaElement;
  scheduleCoalescedTextUndo(b.id);
  b.text = ta.value;
  autoResizeFreeTextarea(ta);
  emit("dirty", currentDirty());
}

function focusFreeBlockAt(blockId: number, caretOffset: number) {
  void nextTick(() => {
    const rowEl = freeRowRefs.get(blockId);
    const ta = rowEl?.querySelector("textarea");
    if (ta) {
      autoResizeFreeTextarea(ta);
      ta.focus();
      const clamped = Math.min(Math.max(caretOffset, 0), ta.value.length);
      ta.setSelectionRange(clamped, clamped);
    }
  });
}

function onFreeTextareaPaste(b: DocxBlock, idx: number, e: ClipboardEvent) {
  const raw = e.clipboardData?.getData("text/plain");
  if (!raw || (!raw.includes("\n") && !raw.includes("\r"))) return;
  const lines = raw.replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
  if (lines.length <= 1) return;

  e.preventDefault();
  const ta = e.target as HTMLTextAreaElement;
  const start = ta.selectionStart ?? b.text.length;
  const end = ta.selectionEnd ?? start;
  const before = b.text.slice(0, start);
  const after = b.text.slice(end);

  flushPendingTextUndo();
  pushUndoSnapshot();

  b.text = before + lines[0];
  let insertId = b.id;
  const createdBlocks: DocxBlock[] = [];
  let maxId = draftBlocks.value.reduce((m, x) => Math.max(m, x.id), -1);
  for (let i = 1; i < lines.length; i++) {
    maxId++;
    const isLast = i === lines.length - 1;
    const text = isLast ? lines[i] + after : lines[i];
    insertId = maxId;
    createdBlocks.push({
      id: maxId,
      kind: "paragraph",
      text,
      style_hint: "Normal",
      outline_level: null,
    });
  }
  blockRenderLimit.value = Math.max(
    blockRenderLimit.value,
    draftBlocks.value.length + createdBlocks.length
  );
  draftBlocks.value.splice(idx + 1, 0, ...createdBlocks);
  activeBlockId.value = insertId;
  emit("dirty", currentDirty());
  focusFreeBlockAt(insertId, lines[lines.length - 1].length);
}

function onFreeTextareaKeydown(b: DocxBlock, idx: number, e: KeyboardEvent) {
  const mod = e.ctrlKey || e.metaKey;
  if (mod && e.key.toLowerCase() === "b") {
    e.preventDefault();
    toggleActiveStyle("bold");
    return;
  }
  if (mod && e.key.toLowerCase() === "i") {
    e.preventDefault();
    toggleActiveStyle("italic");
    return;
  }
  if (mod && e.key.toLowerCase() === "u") {
    e.preventDefault();
    toggleActiveStyle("underline");
    return;
  }
  if (mod && e.key.toLowerCase() === "z" && !e.shiftKey) {
    e.preventDefault();
    undoWord();
    return;
  }
  if (mod && (e.key.toLowerCase() === "y" || (e.shiftKey && e.key.toLowerCase() === "z"))) {
    e.preventDefault();
    redoWord();
    return;
  }

  if (e.isComposing || e.keyCode === 229) return;
  if (suppressFreeNewlineBlockId === b.id) {
    suppressFreeNewlineBlockId = null;
  }
  const ta = e.target as HTMLTextAreaElement;
  const selStart = ta.selectionStart ?? 0;
  const selEnd = ta.selectionEnd ?? selStart;

  if (e.key === "Enter" && !e.shiftKey) {
    e.preventDefault();
    e.stopPropagation();
    flushPendingTextUndo();
    pushUndoSnapshot();
    const before = b.text.slice(0, selStart);
    const after = b.text.slice(selEnd);
    b.text = before;
    const newId = nextFreeBlockId();
    const wasHeading = isHeading(b);
    const inheritHeading = wasHeading && after.length > 0 && before.length === 0;
    const newBlock: DocxBlock = {
      id: newId,
      kind: "paragraph",
      text: after,
      style_hint: inheritHeading ? b.style_hint : "Normal",
      outline_level: inheritHeading ? b.outline_level : null,
    };
    if (inheritHeading) {
      b.style_hint = "Normal";
      b.outline_level = null;
    }
    blockRenderLimit.value = Math.max(blockRenderLimit.value, draftBlocks.value.length + 1);
    draftBlocks.value.splice(idx + 1, 0, newBlock);
    activeBlockId.value = newId;
    suppressFreeNewlineBlockId = newId;
    suppressFreeNewlineAt = performance.now();
    void nextTick(() => resizeAllFreeTextareas());
    emit("dirty", currentDirty());
    focusFreeBlockAt(newId, 0);
    return;
  }

  if (e.key === "Backspace" && selStart === 0 && selEnd === 0) {
    if (isHeading(b)) {
      e.preventDefault();
      flushPendingTextUndo();
      pushUndoSnapshot();
      b.style_hint = "Normal";
      b.outline_level = null;
      void nextTick(() => autoResizeFreeTextarea(ta));
      emit("dirty", currentDirty());
      return;
    }
    if (idx > 0) {
      e.preventDefault();
      flushPendingTextUndo();
      pushUndoSnapshot();
      const prev = draftBlocks.value[idx - 1];
      const joinOffset = prev.text.length;
      prev.text += b.text;
      draftBlocks.value.splice(idx, 1);
      activeBlockId.value = prev.id;
      void nextTick(() => resizeAllFreeTextareas());
      emit("dirty", currentDirty());
      focusFreeBlockAt(prev.id, joinOffset);
    }
    return;
  }

  if (e.key === "ArrowUp" && selStart === 0 && selEnd === 0 && idx > 0) {
    e.preventDefault();
    const prev = draftBlocks.value[idx - 1];
    activeBlockId.value = prev.id;
    focusFreeBlockAt(prev.id, prev.text.length);
    return;
  }

  if (
    e.key === "ArrowDown" &&
    selStart === ta.value.length &&
    selEnd === ta.value.length &&
    idx < draftBlocks.value.length - 1
  ) {
    e.preventDefault();
    const next = draftBlocks.value[idx + 1];
    activeBlockId.value = next.id;
    focusFreeBlockAt(next.id, 0);
  }
}

function onFreePaperClick(e: MouseEvent) {
  colorMenuOpen.value = false;
  if (viewMode.value === "reading") return;
  const target = e.target as HTMLElement | null;
  if (target?.closest("textarea, button")) return;
  const last = draftBlocks.value[draftBlocks.value.length - 1];
  if (last) {
    activeBlockId.value = last.id;
    focusFreeBlockAt(last.id, last.text.length);
  }
}

function getPendingUpdates() {
  deactivateDomEditing(false);
  return changedUpdates.value;
}

function getFreeformBlocks(): CreateDocxBlock[] {
  return draftBlocks.value.map((b) => {
    const ov = blockStyleOverrides.value[b.id];
    const lvl = getHeadingLevel(b);
    return {
      text: b.text,
      is_heading: lvl !== null,
      heading_level: lvl && lvl >= 1 && lvl <= 3 ? lvl : null,
      font_family: ov?.font_family || null,
      font_size: ov?.font_size ?? null,
      bold: ov?.bold ?? null,
      italic: ov?.italic ?? null,
      underline: ov?.underline ?? null,
      color: ov?.color || null,
      align: ov?.align || null,
    };
  });
}

// --- View Switching, Reading Mode & Zoom ---
async function setViewMode(mode: WordViewMode) {
  deactivateDomEditing(false);
  if (mode === "reading" && viewMode.value !== "reading") {
    navOpen.value = false;
  }
  viewMode.value = mode;
  if (mode !== "list") {
    await nextTick();
    if (hasPreview.value) {
      await renderDocxPreview();
    } else if (!isSafeEdit.value) {
      resizeAllFreeTextareas();
    }
  }
}

function fitPageWidth() {
  const scroller = isSafeEdit.value ? previewScrollEl.value : freeScrollEl.value;
  if (!scroller) return;
  const pageEl = isSafeEdit.value
    ? (previewHost.value?.querySelector("section.docx") as HTMLElement | null)
    : (scroller.querySelector(".word-paper-editor") as HTMLElement | null);
  const avail = Math.max(320, scroller.clientWidth - 48);
  const pageW = pageEl ? Math.max(320, pageEl.offsetWidth) : 794;
  const ratio = Math.round(((avail / pageW) * 100) / 5) * 5;
  zoom.value = Math.min(180, Math.max(60, ratio));
}

function onPreviewWheel(e: WheelEvent) {
  if (!e.ctrlKey && !e.metaKey) return;
  e.preventDefault();
  const delta = e.deltaY < 0 ? 10 : -10;
  zoom.value = Math.min(200, Math.max(50, zoom.value + delta));
}

function onWorkspaceKeydown(e: KeyboardEvent) {
  if (e.key === "Escape" && viewMode.value === "reading") {
    e.preventDefault();
    e.stopPropagation();
    void setViewMode("page");
  }
}

// --- Print Preview & System Print ---
const hasUnmappedModified = computed(() =>
  changedUpdates.value.some((u) => !u.delete && !mappedBlockIds.value.has(u.id))
);

const printUsesDraft = computed(
  () => isSafeEdit.value && (!hasPreview.value || hasUnmappedModified.value)
);

async function prepareForPrint(): Promise<void> {
  deactivateDomEditing(false);
  if (hasPreview.value && !printUsesDraft.value && viewMode.value === "list") {
    await setViewMode("page");
  }
  await nextTick();
}

function cleanSectionHtmlForPrint(sec: Element): string {
  const clone = sec.cloneNode(true) as HTMLElement;
  clone.classList.remove("print-page-excluded");
  clone.querySelectorAll(".docx-para-deleted").forEach((el) => el.remove());
  clone.querySelectorAll("[contenteditable]").forEach((el) => {
    el.removeAttribute("contenteditable");
    el.removeAttribute("spellcheck");
  });
  clone.querySelectorAll("[data-block-id]").forEach((el) => {
    el.removeAttribute("data-block-id");
    el.removeAttribute("title");
    el.classList.remove(
      "docx-editable-para",
      "docx-inserted-para",
      "docx-para-modified",
      "docx-para-flash",
      "docx-para-editing",
      "docx-heading-preview-0",
      "docx-heading-preview-1",
      "docx-heading-preview-2",
      "docx-heading-preview-3"
    );
  });
  return clone.outerHTML;
}

async function getPrintPreviewData(): Promise<PrintPreviewPayload> {
  deactivateDomEditing(false);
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

// --- Context Menu ---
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
    emit("notice", "复制失败：请手动选中后按 Ctrl+C 复制。");
  }
}

function onWordContextMenu(e: MouseEvent) {
  const target = e.target as HTMLElement | null;
  if (target?.closest("input, textarea, [contenteditable='plaintext-only'], [contenteditable='true']")) {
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

  if (
    isSafeEdit.value &&
    hasPreview.value &&
    viewMode.value === "page" &&
    targetBlock &&
    blockEl
  ) {
    items.push({
      id: "word-inline-edit",
      label: "在此处编辑",
      action: () => startDomEditing(targetBlock.id, blockEl, e.clientX, e.clientY),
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

  if (!isSafeEdit.value && viewMode.value !== "reading" && draftBlocks.value.length > 0) {
    items.push({
      id: "word-add-para",
      label: "在末尾添加新段落",
      action: () => {
        const last = draftBlocks.value[draftBlocks.value.length - 1];
        if (!last) return;
        flushPendingTextUndo();
        pushUndoSnapshot();
        const nextId = nextFreeBlockId();
        blockRenderLimit.value = Math.max(blockRenderLimit.value, draftBlocks.value.length + 1);
        draftBlocks.value.push({
          id: nextId,
          kind: "paragraph",
          text: "",
          style_hint: "Normal",
          outline_level: null,
        });
        activeBlockId.value = nextId;
        emit("dirty", currentDirty());
        focusFreeBlockAt(nextId, 0);
      },
    });
  }

  if (items.length > 0) {
    items.push({ kind: "divider" });
  }

  items.push(
    {
      id: "word-find",
      label: "在文档中查找与替换",
      shortcut: "Ctrl+F",
      action: () => {
        if (selectedText) navSearchQuery.value = selectedText.slice(0, 60);
        openNavSearch(false);
      },
    },
    {
      id: "word-reading-toggle",
      label: viewMode.value === "reading" ? "退出阅读模式" : "专注阅读模式",
      checked: viewMode.value === "reading",
      action: () => void setViewMode(viewMode.value === "reading" ? "page" : "reading"),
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
          id: "word-zoom-fit",
          label: "适合页宽",
          action: () => fitPageWidth(),
        },
        {
          id: "word-zoom-in",
          label: "放大 +10%",
          action: () => {
            zoom.value = Math.min(200, zoom.value + 10);
          },
        },
        {
          id: "word-zoom-out",
          label: "缩小 -10%",
          action: () => {
            zoom.value = Math.max(50, zoom.value - 10);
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

watch(zoom, () => {
  if (!isSafeEdit.value) {
    void nextTick(() => resizeAllFreeTextareas());
  }
});

onMounted(async () => {
  syncDraftFromProps();
  maybeAutoOpenNav();
  await nextTick();
  if (hasPreview.value) {
    await renderDocxPreview();
  } else if (!isSafeEdit.value) {
    resizeAllFreeTextareas();
    if (props.data.mode === "new_doc" && draftBlocks.value.length > 0) {
      activeBlockId.value = draftBlocks.value[0].id;
      focusFreeBlockAt(draftBlocks.value[0].id, 0);
    }
  }
});

onBeforeUnmount(() => {
  deactivateDomEditing(false);
  if (flashTimer !== null) window.clearTimeout(flashTimer);
  if (textUndoCommitTimer !== null) window.clearTimeout(textUndoCommitTimer);
  if (scrollRaf) window.cancelAnimationFrame(scrollRaf);
});

defineExpose({
  getPendingUpdates,
  getFreeformBlocks,
  hasPreview,
  switchToPreview: () => setViewMode("page"),
  prepareForPrint,
  getPrintPreviewData,
  applyPrintPageFilter,
  printUsesDraft,
  stateError,
  openNavSearch,
  commitInlineEdit: () => deactivateDomEditing(false),
});
</script>

<template>
  <div class="word-workspace" tabindex="-1" @keydown="onWorkspaceKeydown">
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

    <!-- Word / WPS Unified Home Format Toolbar (hidden in focused Reading mode) -->
    <div
      v-if="viewMode !== 'reading'"
      class="word-home-bar no-print"
      @click.self="colorMenuOpen = false"
    >
      <button
        type="button"
        class="btn btn-outline btn-xs"
        :class="{ 'nav-active': navOpen }"
        title="显示/隐藏文档导航视图 (Ctrl+F)"
        @click="navOpen = !navOpen"
      >
        <PanelLeft :size="14" />
        <span>导航</span>
        <span v-if="outlineItems.length > 0" class="nav-count">{{ outlineItems.length }}</span>
      </button>

      <div class="fmt-group">
        <button
          type="button"
          class="fmt-btn"
          :disabled="undoStack.length === 0"
          title="撤销 (Ctrl+Z)"
          @mousedown.prevent
          @click="undoWord"
        >
          <Undo2 :size="14" />
        </button>
        <button
          type="button"
          class="fmt-btn"
          :disabled="redoStack.length === 0"
          title="重做 (Ctrl+Y)"
          @mousedown.prevent
          @click="redoWord"
        >
          <Redo2 :size="14" />
        </button>
      </div>

      <span class="bar-divider" />

      <!-- Format Controls -->
      <div class="fmt-group" :class="{ disabled: activeBlockId === null || viewMode === 'list' }">
        <select
          class="fmt-select style-select"
          :disabled="activeBlockId === null || viewMode === 'list'"
          :value="activeHeadingValue"
          aria-label="段落样式"
          title="段落样式"
          @mousedown.stop
          @change="setActiveHeadingLevel(($event.target as HTMLSelectElement).value)"
        >
          <option value="0">正文</option>
          <option value="1">标题 1</option>
          <option value="2">标题 2</option>
          <option value="3">标题 3</option>
        </select>

        <select
          class="fmt-select font-select"
          :disabled="activeBlockId === null || viewMode === 'list'"
          :value="activeFormatState.fontFamily"
          aria-label="字体"
          title="段落字体"
          @mousedown.stop
          @change="
            patchActiveStyle({
              font_family: ($event.target as HTMLSelectElement).value || undefined,
            })
          "
        >
          <option value="">默认字体</option>
          <option
            v-if="
              activeFormatState.fontFamily &&
              !pinnedFonts.some((f) => f.family === activeFormatState.fontFamily) &&
              !installedFonts.some((f) => f.family === activeFormatState.fontFamily)
            "
            :value="activeFormatState.fontFamily"
          >
            {{ activeFormatState.fontFamily }}
          </option>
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
          class="fmt-select size-select"
          :disabled="activeBlockId === null || viewMode === 'list'"
          :value="activeFormatState.fontSize ?? ''"
          aria-label="字号"
          title="段落字号 (pt)"
          @mousedown.stop
          @change="
            patchActiveStyle({
              font_size: ($event.target as HTMLSelectElement).value
                ? Number(($event.target as HTMLSelectElement).value)
                : undefined,
            })
          "
        >
          <option value="">默认</option>
          <option
            v-if="
              activeFormatState.fontSize !== null &&
              !WORD_FONT_SIZES.includes(activeFormatState.fontSize)
            "
            :value="activeFormatState.fontSize"
          >
            {{ activeFormatState.fontSize }}pt
          </option>
          <option v-for="sz in WORD_FONT_SIZES" :key="`wsz-${sz}`" :value="sz">
            {{ sz }}pt
          </option>
        </select>

        <button
          type="button"
          class="fmt-btn text-step"
          :disabled="activeBlockId === null || viewMode === 'list'"
          title="增大字号"
          @mousedown.prevent
          @click="stepActiveFontSize(1)"
        >
          A+
        </button>
        <button
          type="button"
          class="fmt-btn text-step"
          :disabled="activeBlockId === null || viewMode === 'list'"
          title="减小字号"
          @mousedown.prevent
          @click="stepActiveFontSize(-1)"
        >
          A-
        </button>
      </div>

      <span class="bar-divider" />

      <div class="fmt-group">
        <button
          type="button"
          class="fmt-btn"
          :class="{ active: activeBlockId !== null && activeFormatState.bold }"
          :disabled="activeBlockId === null || viewMode === 'list'"
          title="加粗 (Ctrl+B)"
          @mousedown.prevent
          @click="toggleActiveStyle('bold')"
        >
          <Bold :size="14" />
        </button>
        <button
          type="button"
          class="fmt-btn"
          :class="{ active: activeBlockId !== null && activeFormatState.italic }"
          :disabled="activeBlockId === null || viewMode === 'list'"
          title="斜体 (Ctrl+I)"
          @mousedown.prevent
          @click="toggleActiveStyle('italic')"
        >
          <Italic :size="14" />
        </button>
        <button
          type="button"
          class="fmt-btn"
          :class="{ active: activeBlockId !== null && activeFormatState.underline }"
          :disabled="activeBlockId === null || viewMode === 'list'"
          title="下划线 (Ctrl+U)"
          @mousedown.prevent
          @click="toggleActiveStyle('underline')"
        >
          <Underline :size="14" />
        </button>

        <div class="color-picker-wrap">
          <button
            type="button"
            class="fmt-btn color-btn"
            :disabled="activeBlockId === null || viewMode === 'list'"
            title="文字颜色"
            @mousedown.prevent
            @click="colorMenuOpen = !colorMenuOpen"
          >
            <Palette :size="13" />
            <span
              class="color-indicator"
              :style="{ background: activeFormatState.color || '#0F172A' }"
            />
          </button>
          <div v-if="colorMenuOpen" class="word-color-pop" @mousedown.prevent>
            <div class="color-swatches">
              <button
                v-for="c in WORD_PALETTE"
                :key="c"
                type="button"
                class="color-swatch"
                :style="{ background: c }"
                :title="c"
                @click="
                  patchActiveStyle({ color: c });
                  colorMenuOpen = false;
                "
              />
            </div>
            <button
              type="button"
              class="color-reset-btn"
              @click="
                patchActiveStyle({ color: undefined });
                colorMenuOpen = false;
              "
            >
              恢复默认颜色
            </button>
          </div>
        </div>
      </div>

      <span class="bar-divider" />

      <div class="fmt-group">
        <button
          type="button"
          class="fmt-btn"
          :class="{ active: activeBlockId !== null && activeFormatState.align === 'left' }"
          :disabled="activeBlockId === null || viewMode === 'list'"
          title="左对齐"
          @mousedown.prevent
          @click="patchActiveStyle({ align: 'left' })"
        >
          <AlignLeft :size="14" />
        </button>
        <button
          type="button"
          class="fmt-btn"
          :class="{ active: activeBlockId !== null && activeFormatState.align === 'center' }"
          :disabled="activeBlockId === null || viewMode === 'list'"
          title="居中对齐"
          @mousedown.prevent
          @click="patchActiveStyle({ align: 'center' })"
        >
          <AlignCenter :size="14" />
        </button>
        <button
          type="button"
          class="fmt-btn"
          :class="{ active: activeBlockId !== null && activeFormatState.align === 'right' }"
          :disabled="activeBlockId === null || viewMode === 'list'"
          title="右对齐"
          @mousedown.prevent
          @click="patchActiveStyle({ align: 'right' })"
        >
          <AlignRight :size="14" />
        </button>
        <button
          type="button"
          class="fmt-btn"
          :class="{ active: activeBlockId !== null && activeFormatState.align === 'justify' }"
          :disabled="activeBlockId === null || viewMode === 'list'"
          title="两端对齐"
          @mousedown.prevent
          @click="patchActiveStyle({ align: 'justify' })"
        >
          <AlignJustify :size="14" />
        </button>
      </div>

      <div class="spacer" />

      <button
        v-if="isSafeEdit && activeBlock && isBlockModified(activeBlock)"
        type="button"
        class="btn btn-outline btn-xs"
        title="还原当前段落的文字与格式"
        @mousedown.prevent
        @click="resetBlock(activeBlock)"
      >
        <RotateCcw :size="12" />
        <span>还原此段</span>
      </button>

      <button
        type="button"
        class="btn btn-outline btn-xs"
        title="查找与替换 (Ctrl+H)"
        @click="openNavSearch(true)"
      >
        <Replace :size="13" />
        <span>查找替换</span>
      </button>

      <template v-if="isSafeEdit && changedUpdates.length > 0">
        <button
          type="button"
          class="btn btn-outline btn-xs"
          title="撤销全部未保存修改"
          @click="resetAllBlocks"
        >
          <RotateCcw :size="12" />
          <span>全部还原</span>
        </button>
        <button
          type="button"
          class="btn btn-primary btn-xs"
          :disabled="Boolean(stateError)"
          @click="emit('apply-patch', getPendingUpdates())"
        >
          <Check :size="13" />
          <span>应用并保存 ({{ changedUpdates.length }})</span>
        </button>
      </template>

      <template v-if="isSafeEdit && viewMode === 'list'">
        <div class="block-search">
          <Search :size="13" />
          <input v-model="filterText" placeholder="筛选段落或表格..." />
        </div>
      </template>
    </div>

    <div class="word-body">
      <!-- Left Document Navigation Pane -->
      <aside v-if="navOpen" class="word-nav-pane no-print" aria-label="文档导航视图">
        <div class="nav-tabs" role="tablist">
          <button
            type="button"
            class="nav-tab"
            :class="{ active: navTab === 'outline' }"
            @click="navTab = 'outline'"
          >
            目录
          </button>
          <button
            type="button"
            class="nav-tab"
            :class="{ active: navTab === 'search' }"
            @click="navTab = 'search'"
          >
            查找替换
          </button>
          <button
            v-if="isSafeEdit"
            type="button"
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

        <!-- Tab 1: Collapsible Outline -->
        <div v-if="navTab === 'outline'" class="nav-content">
          <div v-if="outlineItems.length === 0" class="nav-empty">
            <p>未检测到 Word 标题样式（标题 1–6）。</p>
            <button type="button" class="btn btn-outline btn-xs" @click="openNavSearch(false)">
              <Search :size="12" />
              使用全文查找定位
            </button>
          </div>
          <template v-else>
            <div v-if="outlineItems.some((x) => x.hasChildren)" class="outline-actions">
              <button
                type="button"
                class="outline-action-link"
                @click="setAllOutlinesCollapsed(false)"
              >
                全部展开
              </button>
              <button
                type="button"
                class="outline-action-link"
                @click="setAllOutlinesCollapsed(true)"
              >
                全部折叠
              </button>
            </div>
            <ul class="outline-list">
              <li v-for="item in visibleOutlineItems" :key="item.id">
                <button
                  type="button"
                  class="outline-item"
                  :class="{
                    active: activeOutlineId === item.id,
                    modified:
                      originalMap.get(item.id) !== undefined &&
                      draftBlocks.find((b) => b.id === item.id)?.text !== originalMap.get(item.id),
                  }"
                  :style="{ paddingLeft: `${8 + (item.level - 1) * 12}px` }"
                  :title="item.text"
                  @click="scrollToBlock(item.id)"
                >
                  <span
                    v-if="item.hasChildren"
                    class="outline-chevron"
                    @click.stop="toggleOutlineCollapse(item.id)"
                  >
                    <ChevronRight v-if="item.collapsed" :size="12" />
                    <ChevronDown v-else :size="12" />
                  </span>
                  <span v-else class="outline-chevron-spacer" />
                  <span class="outline-lvl">H{{ item.level }}</span>
                  <span class="outline-text">{{ item.text }}</span>
                </button>
              </li>
            </ul>
          </template>
        </div>

        <!-- Tab 2: Find & Replace -->
        <div v-else-if="navTab === 'search'" class="nav-content">
          <div class="nav-search-box">
            <Search :size="13" />
            <input
              ref="navSearchInputEl"
              v-model="navSearchQuery"
              placeholder="查找正文或表格内容..."
              @keydown.enter.exact.prevent="jumpToSearchMatch(1)"
              @keydown.enter.shift.prevent="jumpToSearchMatch(-1)"
              @keydown.esc="navSearchQuery = ''"
            />
            <button
              v-if="navSearchQuery"
              type="button"
              class="nav-clear-btn"
              title="清空"
              @click="navSearchQuery = ''"
            >
              <X :size="12" />
            </button>
            <button
              type="button"
              class="nav-clear-btn"
              :class="{ active: showReplaceRow }"
              title="展开/收起替换"
              @click="showReplaceRow = !showReplaceRow"
            >
              <Replace :size="12" />
            </button>
          </div>

          <div v-if="showReplaceRow" class="nav-replace-box">
            <div class="nav-search-box">
              <Replace :size="13" />
              <input
                ref="replaceInputEl"
                v-model="replaceQuery"
                placeholder="替换为..."
                @keydown.enter.exact.prevent="replaceCurrentMatch"
              />
            </div>
            <div class="nav-replace-actions">
              <button
                type="button"
                class="btn btn-outline btn-xs"
                :disabled="!navSearchQuery.trim() || navSearchMatches.length === 0"
                @click="replaceCurrentMatch"
              >
                替换当前
              </button>
              <button
                type="button"
                class="btn btn-primary btn-xs"
                :disabled="!navSearchQuery.trim() || navSearchMatches.length === 0"
                @click="replaceAllMatches"
              >
                全部替换
              </button>
            </div>
          </div>

          <div v-if="!navSearchQuery.trim()" class="nav-empty">
            <p>输入关键词定位段落，Enter 跳至下一处，点右侧图标展开替换。</p>
          </div>
          <div v-else-if="navSearchMatches.length === 0" class="nav-empty">
            <p>未找到包含“{{ navSearchQuery }}”的内容。</p>
          </div>
          <template v-else>
            <div class="nav-search-meta-row">
              <span>
                共 {{ navSearchMatches.length }} 处（{{ Math.min(activeSearchIdx + 1, navSearchMatches.length) }}/{{ navSearchMatches.length }}）
              </span>
              <div class="nav-hit-nav">
                <button
                  type="button"
                  class="nav-clear-btn"
                  title="上一处 (Shift+Enter)"
                  @click="jumpToSearchMatch(-1)"
                >
                  ↑
                </button>
                <button
                  type="button"
                  class="nav-clear-btn"
                  title="下一处 (Enter)"
                  @click="jumpToSearchMatch(1)"
                >
                  ↓
                </button>
              </div>
            </div>
            <ul class="nav-hit-list">
              <li
                v-for="(b, hitIdx) in visibleNavSearchMatches"
                :key="b.id"
                class="nav-hit-item"
                :class="{ current: hitIdx === activeSearchIdx }"
              >
                <div class="nav-hit-main" @click="activeSearchIdx = hitIdx; scrollToBlock(b.id)">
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
                  type="button"
                  class="nav-hit-edit"
                  title="定位并原位编辑"
                  @click="activeSearchIdx = hitIdx; scrollToBlock(b.id, true)"
                >
                  <Edit3 :size="12" />
                </button>
              </li>
            </ul>
            <button
              v-if="navSearchMatches.length > visibleNavSearchMatches.length"
              type="button"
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
            <p>暂无未保存的修改。在右侧页面直接点击段落即可编辑与调整格式。</p>
          </div>
          <ul v-else class="nav-mod-list">
            <li v-for="u in changedUpdates" :key="u.id" class="nav-mod-card">
              <div class="nav-mod-head">
                <button
                  type="button"
                  class="nav-mod-jump"
                  :disabled="Boolean(u.delete)"
                  @click="!u.delete && scrollToBlock(u.id)"
                >
                  {{ patchUpdateTitle(u) }}
                </button>
                <button
                  type="button"
                  class="btn-reset"
                  title="还原此段"
                  @click="resetPatchUpdate(u.id)"
                >
                  <RotateCcw :size="11" />还原
                </button>
              </div>
              <div class="nav-mod-old" :title="originalMap.get(u.id)">
                原：{{ originalMap.get(u.id) || "（空）" }}
              </div>
              <div class="nav-mod-new" :title="u.delete ? '（已删除）' : u.text">
                {{ u.delete ? "改：（已删除）" : `改：${u.text || "（空）"}` }}
              </div>
            </li>
          </ul>
        </div>
      </aside>

      <!-- Right Main Reading / Editing Surface -->
      <div class="word-main-stage">
        <!-- Focused Reading Floating Bar -->
        <div v-if="viewMode === 'reading'" class="reading-float-bar no-print">
          <button
            type="button"
            class="btn btn-outline btn-xs"
            title="退出专注阅读模式 (Esc)"
            @click="setViewMode('page')"
          >
            <Edit3 :size="12" />
            <span>返回编辑</span>
          </button>
          <button
            type="button"
            class="btn btn-outline btn-xs"
            :class="{ 'nav-active': navOpen }"
            @click="navOpen = !navOpen"
          >
            <PanelLeft :size="12" />
            <span>目录</span>
          </button>
          <button type="button" class="btn btn-outline btn-xs" @click="openNavSearch(false)">
            <Search :size="12" />
            <span>查找</span>
          </button>
          <div class="reading-dots">
            <button
              v-for="th in READING_THEMES"
              :key="th.id"
              type="button"
              class="theme-dot"
              :class="{ active: readingTheme === th.id }"
              :style="{ background: th.dot }"
              :title="th.label"
              @click="readingTheme = th.id"
            />
          </div>
          <button
            type="button"
            class="btn btn-outline btn-xs"
            :class="{ 'nav-active': readingWide }"
            @click="readingWide = !readingWide"
          >
            <Maximize2 :size="12" />
            <span>{{ readingWide ? "标准页宽" : "宽屏阅读" }}</span>
          </button>
        </div>

        <!-- Integrated high-fidelity docx preview & zero-overlay direct edit -->
        <div
          v-show="hasPreview && (!isSafeEdit || viewMode !== 'list')"
          ref="previewScrollEl"
          class="word-preview-scroll"
          :class="[
            `theme-${readingTheme}`,
            {
              'reading-mode': viewMode === 'reading',
              'reading-wide': viewMode === 'reading' && readingWide,
              'print-suppressed': printUsesDraft,
            },
          ]"
          @click="onPreviewClick"
          @contextmenu="onWordContextMenu"
          @scroll="onWorkspaceScroll"
          @wheel="onPreviewWheel"
        >
          <div v-if="renderError" class="render-error no-print">
            渲染预览失败：{{ renderError }}（可切换底部「段落列表」继续查看与改字）
          </div>
          <div class="docx-zoom-frame" :style="{ zoom: `${zoom}%` }">
            <div ref="previewHost"></div>
          </div>
        </div>

        <!-- Print surface for unsaved unmapped changes / freeform docs -->
        <div v-if="printUsesDraft || !isSafeEdit" class="word-draft-print print-only" aria-hidden="true">
          <template v-for="b in draftBlocks" :key="`print-${b.id}`">
            <h1 v-if="isHeading(b) && b.text.trim()" :style="freeParagraphStyle(b)">{{ b.text }}</h1>
            <p v-else-if="b.text.trim()" :style="freeParagraphStyle(b)">{{ b.text }}</p>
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
                  type="button"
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
              type="button"
              class="btn btn-outline"
              @click="blockRenderLimit += 500"
            >
              加载更多段落（已显示 {{ visibleBlocks.length }} / {{ filteredBlocks.length }}）
            </button>
          </div>
        </div>

        <!-- Freeform paper editor (continuous Word-like A4 sheet without row clutter) -->
        <div
          v-if="!isSafeEdit"
          ref="freeScrollEl"
          class="word-preview-scroll print-suppressed"
          :class="[
            `theme-${readingTheme}`,
            {
              'reading-mode': viewMode === 'reading',
              'reading-wide': viewMode === 'reading' && readingWide,
            },
          ]"
          @click="colorMenuOpen = false"
          @contextmenu="onWordContextMenu"
          @scroll="onWorkspaceScroll"
          @wheel="onPreviewWheel"
        >
          <div class="docx-zoom-frame" :style="{ zoom: `${zoom}%` }">
            <div class="word-paper-editor" @click="onFreePaperClick">
              <div
                v-for="(b, idx) in visibleFreeBlocks"
                :key="b.id"
                :ref="(el) => setFreeRowRef(b.id, el)"
                class="paper-block-row"
                :class="{
                  active: activeBlockId === b.id && viewMode !== 'reading',
                  'docx-para-flash': flashedBlockId === b.id,
                }"
              >
                <textarea
                  :value="b.text"
                  class="paper-textarea"
                  :class="[
                    getHeadingLevel(b) === 1
                      ? 'heading-1'
                      : getHeadingLevel(b) === 2
                        ? 'heading-2'
                        : getHeadingLevel(b) === 3
                          ? 'heading-3'
                          : '',
                  ]"
                  :style="freeParagraphStyle(b)"
                  :readonly="viewMode === 'reading'"
                  :rows="1"
                  @focus="onFreeTextareaFocus(b)"
                  @beforeinput="onFreeTextareaBeforeInput(b, $event)"
                  @input="onFreeTextareaInput(b, $event)"
                  @paste="onFreeTextareaPaste(b, idx, $event)"
                  @keydown="onFreeTextareaKeydown(b, idx, $event)"
                ></textarea>
              </div>
              <button
                v-if="draftBlocks.length > visibleFreeBlocks.length"
                type="button"
                class="add-paper-line no-print"
                @click="blockRenderLimit += 500"
              >
                加载更多段落（已显示 {{ visibleFreeBlocks.length }} / {{ draftBlocks.length }}）
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- Bottom Word / WPS View & Zoom Bar -->
    <div class="word-bottom-bar no-print">
      <div class="bottom-left">
        <span class="bottom-stat">{{ activeBlockPositionText }}</span>
        <span class="bottom-sep">·</span>
        <span class="bottom-stat">{{ totalChars }} 字</span>
        <template v-if="isSafeEdit && changedUpdates.length > 0">
          <span class="bottom-sep">·</span>
          <span class="bottom-stat modified">未保存 {{ changedUpdates.length }} 处</span>
        </template>
      </div>

      <div class="bottom-right">
        <div class="reading-dots" title="阅读背景纸色">
          <button
            v-for="th in READING_THEMES"
            :key="`b-${th.id}`"
            type="button"
            class="theme-dot"
            :class="{ active: readingTheme === th.id }"
            :style="{ background: th.dot }"
            :title="th.label"
            @click="readingTheme = th.id"
          />
        </div>

        <div class="view-switch-group" role="group" aria-label="文档视图模式">
          <button
            v-if="!isSafeEdit || hasPreview"
            type="button"
            class="view-pill"
            :class="{ active: viewMode === 'page' }"
            title="页面编辑视图"
            @click="setViewMode('page')"
          >
            <FileText :size="12" />
            <span>页面</span>
          </button>
          <button
            v-if="!isSafeEdit || hasPreview"
            type="button"
            class="view-pill"
            :class="{ active: viewMode === 'reading' }"
            title="专注阅读模式 (Esc 退出)"
            @click="setViewMode('reading')"
          >
            <BookOpen :size="12" />
            <span>阅读</span>
          </button>
          <button
            v-if="isSafeEdit"
            type="button"
            class="view-pill"
            :class="{ active: viewMode === 'list' }"
            title="纯段落列表模式"
            @click="setViewMode('list')"
          >
            <ListTree :size="12" />
            <span>列表</span>
          </button>
        </div>

        <button
          v-if="viewMode !== 'list'"
          type="button"
          class="view-pill"
          title="适合页面宽度"
          @click="fitPageWidth"
        >
          <Maximize2 :size="11" />
          <span>适合页宽</span>
        </button>

        <div v-if="viewMode !== 'list'" class="zoom-slider-wrap">
          <button
            type="button"
            class="zoom-step-btn"
            title="缩小 10%"
            @click="zoom = Math.max(50, zoom - 10)"
          >
            <Minus :size="12" />
          </button>
          <input
            v-model.number="zoom"
            type="range"
            class="zoom-slider"
            min="50"
            max="200"
            step="5"
            aria-label="页面缩放百分比"
          />
          <button
            type="button"
            class="zoom-step-btn"
            title="放大 10%"
            @click="zoom = Math.min(200, zoom + 10)"
          >
            <Plus :size="12" />
          </button>
          <button
            type="button"
            class="zoom-pct-btn"
            title="点击恢复 100%"
            @click="zoom = 100"
          >
            {{ zoom }}%
          </button>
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
  outline: none;
}

/* Unified Home Format Toolbar */
.word-home-bar {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 5px;
  padding: 5px 12px;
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

.bar-divider {
  width: 1px;
  height: 18px;
  background: var(--border);
  margin: 0 2px;
}

.fmt-group {
  display: inline-flex;
  align-items: center;
  gap: 2px;
}

.fmt-group.disabled {
  opacity: 0.55;
}

.fmt-select {
  height: 25px;
  padding: 0 5px;
  border: 1px solid var(--border);
  border-radius: 4px;
  background: var(--bg-surface);
  color: var(--text-primary);
  font-size: 12px;
  outline: none;
}

.fmt-select:focus {
  border-color: var(--accent-word);
}

.fmt-select:disabled {
  opacity: 0.55;
  cursor: not-allowed;
}

.style-select {
  width: 78px;
}

.font-select {
  width: 118px;
}

.size-select {
  width: 68px;
}

.fmt-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 26px;
  height: 25px;
  padding: 0 5px;
  border: 1px solid transparent;
  border-radius: 4px;
  background: transparent;
  color: var(--text-secondary);
  font-size: 12px;
}

.fmt-btn:hover:not(:disabled) {
  background: var(--bg-subtle);
  color: var(--text-primary);
}

.fmt-btn:disabled {
  opacity: 0.4;
  cursor: not-allowed;
}

.fmt-btn.active {
  background: var(--accent-word-soft);
  border-color: #93c5fd;
  color: var(--accent-word);
}

.fmt-btn.text-step {
  font-weight: 600;
  font-size: 11.5px;
}

.color-picker-wrap {
  position: relative;
}

.color-btn {
  flex-direction: column;
  gap: 1px;
  padding: 2px 5px;
}

.color-indicator {
  width: 14px;
  height: 3px;
  border-radius: 1px;
}

.word-color-pop {
  position: absolute;
  top: 30px;
  left: 0;
  z-index: 60;
  padding: 8px;
  background: var(--bg-surface);
  border: 1px solid var(--border-strong);
  border-radius: var(--radius-md);
  box-shadow: var(--shadow-md);
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.color-swatches {
  display: grid;
  grid-template-columns: repeat(5, 20px);
  gap: 5px;
}

.color-swatch {
  width: 20px;
  height: 20px;
  border: 1px solid rgba(15, 23, 42, 0.16);
  border-radius: 4px;
  cursor: pointer;
}

.color-swatch:hover {
  transform: scale(1.1);
}

.color-reset-btn {
  height: 24px;
  border: 1px solid var(--border);
  border-radius: 4px;
  background: var(--bg-subtle);
  color: var(--text-secondary);
  font-size: 11.5px;
}

.color-reset-btn:hover {
  background: var(--bg-surface);
  color: var(--text-primary);
}

.spacer {
  flex: 1;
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
  width: 145px;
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

.outline-actions {
  display: flex;
  justify-content: flex-end;
  gap: 10px;
  padding: 0 10px 6px;
  border-bottom: 1px solid var(--border);
  margin-bottom: 4px;
}

.outline-action-link {
  border: none;
  background: transparent;
  color: var(--text-muted);
  font-size: 11px;
  padding: 2px 4px;
}

.outline-action-link:hover {
  color: var(--accent-word);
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
  gap: 5px;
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

.outline-chevron {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 16px;
  height: 16px;
  border-radius: 3px;
  color: var(--text-muted);
  flex-shrink: 0;
}

.outline-chevron:hover {
  background: rgba(15, 23, 42, 0.08);
  color: var(--text-primary);
}

.outline-chevron-spacer {
  width: 16px;
  flex-shrink: 0;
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
  margin: 4px 10px 6px;
  display: flex;
  align-items: center;
  gap: 5px;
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
  padding: 2px 4px;
  border-radius: 3px;
  display: inline-flex;
  align-items: center;
  font-size: 12px;
}

.nav-clear-btn:hover,
.nav-clear-btn.active {
  color: var(--accent-word);
  background: var(--accent-word-soft);
}

.nav-replace-box {
  margin-bottom: 6px;
}

.nav-replace-actions {
  display: flex;
  justify-content: flex-end;
  gap: 6px;
  padding: 0 10px 4px;
}

.nav-search-meta-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 2px 12px 6px;
  font-size: 11px;
  color: var(--text-muted);
}

.nav-hit-nav {
  display: inline-flex;
  gap: 2px;
}

.nav-hit-item {
  display: flex;
  align-items: flex-start;
  gap: 4px;
  padding: 7px 10px;
  border-bottom: 1px solid var(--border);
  transition: background 120ms ease;
}

.nav-hit-item:hover,
.nav-hit-item.current {
  background: var(--bg-subtle);
}

.nav-hit-item.current {
  border-left: 2.5px solid var(--accent-word);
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
  border: 1px solid #bfdbfe;
  background: #f8fbff;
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
  position: relative;
  flex: 1;
  min-width: 0;
  min-height: 0;
  display: flex;
  flex-direction: column;
}

.reading-float-bar {
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 8px;
  padding: 6px 12px;
  background: var(--bg-surface);
  border-bottom: 1px solid var(--border);
  flex-shrink: 0;
}

.word-preview-scroll {
  position: relative;
  flex: 1;
  min-height: 0;
  overflow: auto;
  padding: 20px 18px 48px;
  background: #e9edf3;
  transition: background-color 180ms ease;
}

.word-preview-scroll.theme-warm {
  background: #dfd6c3;
}

.word-preview-scroll.theme-green {
  background: #c7d9c7;
}

.word-preview-scroll.theme-dark {
  background: #0f172a;
}

.word-preview-scroll.theme-warm :deep(.docx-wrapper > section.docx),
.word-preview-scroll.theme-warm .word-paper-editor {
  background: #fbf6e9;
}

.word-preview-scroll.theme-green :deep(.docx-wrapper > section.docx),
.word-preview-scroll.theme-green .word-paper-editor {
  background: #eaf4ea;
}

.word-preview-scroll.theme-dark :deep(.docx-wrapper > section.docx),
.word-preview-scroll.theme-dark .word-paper-editor {
  background: #1e293b;
  color: #e2e8f0;
}

.word-preview-scroll.theme-dark .paper-textarea {
  color: #e2e8f0;
}

.word-preview-scroll.theme-dark :deep(section.docx p),
.word-preview-scroll.theme-dark :deep(section.docx span) {
  color: #e2e8f0;
}

.word-preview-scroll.reading-wide .word-paper-editor {
  max-width: 980px;
}

.word-preview-scroll.reading-wide :deep(.docx-wrapper > section.docx) {
  max-width: none;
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

/* Zero-overlay direct paper editing inside docx-preview */
.word-preview-scroll:not(.reading-mode) :deep(.docx-editable-para) {
  cursor: text;
  border-radius: 2px;
  transition: outline-color 120ms ease, background-color 120ms ease;
}

.word-preview-scroll:not(.reading-mode) :deep(.docx-editable-para:hover) {
  outline: 1px dashed rgba(37, 99, 235, 0.35);
  outline-offset: 2px;
}

.word-preview-scroll :deep(.docx-para-modified) {
  border-left: 2.5px solid #2563eb !important;
  padding-left: 6px;
}

.word-preview-scroll :deep(.docx-para-deleted) {
  display: none !important;
}

.word-preview-scroll :deep(.docx-inserted-para) {
  min-height: 1.4em;
}

.word-preview-scroll :deep(.docx-heading-preview-1),
.word-preview-scroll :deep(.docx-heading-preview-1 > span) {
  font-size: 16pt;
  font-weight: 700;
  line-height: 1.4;
}

.word-preview-scroll :deep(.docx-heading-preview-2),
.word-preview-scroll :deep(.docx-heading-preview-2 > span) {
  font-size: 14pt;
  font-weight: 700;
  line-height: 1.45;
}

.word-preview-scroll :deep(.docx-heading-preview-3),
.word-preview-scroll :deep(.docx-heading-preview-3 > span) {
  font-size: 12pt;
  font-weight: 700;
  line-height: 1.5;
}

.word-preview-scroll :deep(.docx-heading-preview-0),
.word-preview-scroll :deep(.docx-heading-preview-0 > span) {
  font-size: 11pt;
  font-weight: 400;
}

.word-preview-scroll :deep(.docx-para-editing) {
  outline: 1.5px solid rgba(37, 99, 235, 0.65) !important;
  outline-offset: 3px;
  background: rgba(239, 246, 255, 0.25);
  caret-color: #1d4ed8;
}

.word-preview-scroll :deep([contenteditable="plaintext-only"]:focus),
.word-preview-scroll :deep([contenteditable="true"]:focus) {
  outline: none;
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
  border-color: #2563eb;
  background: #f8fbff;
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

/* Pure A4 Freeform Paper Editor */
.word-paper-editor {
  width: 794px;
  min-height: 1060px;
  margin: 0 auto;
  background: #ffffff;
  box-shadow: var(--shadow-paper);
  padding: 64px 72px;
  display: flex;
  flex-direction: column;
  gap: 4px;
}

.paper-block-row {
  position: relative;
  border-left: 2px solid transparent;
  padding-left: 4px;
  border-radius: 2px;
}

.paper-block-row.active {
  border-left-color: rgba(37, 99, 235, 0.45);
}

.paper-textarea {
  width: 100%;
  border: none;
  padding: 2px 4px;
  background: transparent;
  resize: none;
  overflow: hidden;
  font-size: 11pt;
  line-height: 1.75;
  color: #0f172a;
  outline: none;
  display: block;
}

.paper-textarea.heading-1 {
  font-size: 16pt;
  font-weight: 700;
  line-height: 1.4;
  margin-top: 8px;
}

.paper-textarea.heading-2 {
  font-size: 14pt;
  font-weight: 700;
  line-height: 1.45;
  margin-top: 6px;
}

.paper-textarea.heading-3 {
  font-size: 12pt;
  font-weight: 700;
  line-height: 1.5;
  margin-top: 4px;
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

/* Bottom Word / WPS View & Zoom Bar */
.word-bottom-bar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  flex-wrap: wrap;
  gap: 8px;
  padding: 4px 12px;
  background: var(--bg-subtle);
  border-top: 1px solid var(--border);
  font-size: 11.5px;
  color: var(--text-secondary);
  flex-shrink: 0;
}

.bottom-left,
.bottom-right {
  display: flex;
  align-items: center;
  gap: 8px;
}

.bottom-sep {
  color: var(--border-strong);
}

.bottom-stat.modified {
  color: var(--accent-word);
  font-weight: 600;
}

.reading-dots {
  display: inline-flex;
  align-items: center;
  gap: 5px;
}

.theme-dot {
  width: 14px;
  height: 14px;
  border-radius: 50%;
  border: 1px solid rgba(15, 23, 42, 0.25);
  cursor: pointer;
}

.theme-dot.active {
  outline: 2px solid var(--accent-word);
  outline-offset: 1px;
}

.view-switch-group {
  display: inline-flex;
  align-items: center;
  gap: 2px;
  background: rgba(15, 23, 42, 0.05);
  padding: 2px;
  border-radius: 5px;
}

.view-pill {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 22px;
  padding: 0 8px;
  border: none;
  border-radius: 4px;
  background: transparent;
  color: var(--text-secondary);
  font-size: 11.5px;
}

.view-pill:hover {
  color: var(--text-primary);
}

.view-pill.active {
  background: var(--bg-surface);
  color: var(--accent-word);
  font-weight: 600;
  box-shadow: 0 1px 2px rgba(15, 23, 42, 0.08);
}

.zoom-slider-wrap {
  display: inline-flex;
  align-items: center;
  gap: 4px;
}

.zoom-step-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 20px;
  height: 20px;
  border: none;
  border-radius: 4px;
  background: transparent;
  color: var(--text-secondary);
}

.zoom-step-btn:hover {
  background: rgba(15, 23, 42, 0.08);
  color: var(--text-primary);
}

.zoom-slider {
  width: 78px;
  accent-color: var(--accent-word);
  cursor: pointer;
}

.zoom-pct-btn {
  min-width: 40px;
  height: 22px;
  padding: 0 4px;
  border: none;
  border-radius: 4px;
  background: transparent;
  color: var(--text-secondary);
  font-family: var(--font-mono);
  font-size: 11.5px;
}

.zoom-pct-btn:hover {
  background: rgba(15, 23, 42, 0.08);
  color: var(--text-primary);
}

@media (max-width: 780px) {
  .word-nav-pane {
    width: 210px;
  }
}
</style>
