<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue";
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDown,
  ArrowUp,
  ArrowUpToLine,
  ArrowDownToLine,
  Bold,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Circle,
  Columns2,
  Copy,
  Edit3,
  Eye,
  Grid3x3,
  ImagePlus,
  Italic,
  LayoutTemplate,
  Minus,
  Play,
  Plus,
  Presentation,
  Redo2,
  RectangleHorizontal,
  Square,
  StickyNote,
  Trash2,
  Type,
  Underline,
  Undo2,
  ZoomIn,
  ZoomOut,
} from "lucide-vue-next";
import {
  isTauriRuntime,
  pickImageFile,
  readPptImage,
  type PptDocumentData,
  type PptParagraph,
  type PptRun,
  type PptShape,
  type PptSlide,
  type PrintConfig,
} from "../api/office";
import { parsePageRange, type PptPrintPreviewPayload } from "../utils/printLayout";
import {
  PPT_FONT_SIZES,
  canonicalFontFamily,
  useSystemFonts,
} from "../utils/fonts";
import PptSlideRenderer, { type ResizeHandle } from "./PptSlideRenderer.vue";
import PptSlideshowOverlay from "./PptSlideshowOverlay.vue";
import ContextMenu, { type ContextMenuItem } from "./ContextMenu.vue";

const props = defineProps<{
  data: PptDocumentData;
  printConfig?: PrintConfig;
}>();

const emit = defineEmits<{
  (e: "dirty", dirty: boolean): void;
  (e: "update-stats", stats: string): void;
  (e: "notice", text: string): void;
  (e: "request-print"): void;
}>();

type LayoutKind = "cover" | "title_body" | "two_col" | "blank";

interface HistorySnapshot {
  slides: PptSlide[];
  widthEmu: number;
  heightEmu: number;
  current: number;
}

const { pinnedFonts: PPT_PINNED_FONTS, installedFonts: pptInstalledFonts } = useSystemFonts();

const MAX_HISTORY = 50;

/** Clone slides structurally while reusing immutable image_data_uri strings. */
function cloneRun(r: PptRun): PptRun {
  return { ...r };
}

function clonePara(p: PptParagraph): PptParagraph {
  return {
    ...p,
    runs: p.runs.map(cloneRun),
  };
}

function cloneShape(s: PptShape): PptShape {
  return {
    ...s,
    paragraphs: s.paragraphs.map(clonePara),
    table_rows: s.table_rows.map((row) => [...row]),
    // Reuse image_data_uri string reference rather than duplicating base64 buffers.
    image_data_uri: s.image_data_uri ?? null,
  };
}

function cloneSlide(sl: PptSlide): PptSlide {
  return {
    ...sl,
    shapes: sl.shapes.map(cloneShape),
  };
}

function cloneSlides(list: PptSlide[]): PptSlide[] {
  return list.map(cloneSlide);
}

const draftSlides = ref<PptSlide[]>(cloneSlides(props.data.slides));
const draftWidthEmu = ref<number>(props.data.slide_width_emu || 12_192_000);
const draftHeightEmu = ref<number>(props.data.slide_height_emu || 6_858_000);
const current = ref(0);
const mode = ref<"view" | "edit">(props.data.mode === "new_ppt" ? "edit" : "view");
const zoomPercent = ref<number | "fit">("fit");
const stageScrollEl = ref<HTMLElement | null>(null);
const stageFrameEl = ref<HTMLElement | null>(null);
const stageAvailableW = ref(920);
const stageAvailableH = ref(540);

const selectedShapeIdx = ref<number | null>(null);
const editingShapeIdx = ref<number | null>(null);
const alignGuides = ref<{ v?: number | null; h?: number | null }>({});
const clipboardShape = ref<PptShape | null>(null);

const undoStack = ref<HistorySnapshot[]>([]);
const redoStack = ref<HistorySnapshot[]>([]);

const layoutMenuOpen = ref(false);
const shapeMenuOpen = ref(false);
const tablePickerOpen = ref(false);
const tableRowsPick = ref(3);
const tableColsPick = ref(3);
const notesExpanded = ref(false);
const dragSlideIdx = ref<number | null>(null);
const dragOverSlideIdx = ref<number | null>(null);
const browserImageInputEl = ref<HTMLInputElement | null>(null);

// Slideshow state
const slideshowOpen = ref(false);
const slideshowStartIndex = ref(0);

// Lazy thumbnail rendering
const thumbsContainerEl = ref<HTMLElement | null>(null);
const visibleThumbIndices = ref<Set<number>>(new Set([0, 1, 2, 3, 4]));
let thumbObserver: IntersectionObserver | null = null;
const thumbNodeMap = new Map<number, HTMLElement>();

function setThumbRef(idx: number, el: unknown) {
  const prev = thumbNodeMap.get(idx);
  if (prev && thumbObserver) thumbObserver.unobserve(prev);
  if (el instanceof HTMLElement) {
    el.dataset.thumbIdx = String(idx);
    thumbNodeMap.set(idx, el);
    thumbObserver?.observe(el);
  } else {
    thumbNodeMap.delete(idx);
  }
}

function setupThumbObserver() {
  thumbObserver?.disconnect();
  if (!thumbsContainerEl.value || typeof IntersectionObserver === "undefined") {
    visibleThumbIndices.value = new Set(draftSlides.value.map((_, i) => i));
    return;
  }
  thumbObserver = new IntersectionObserver(
    (entries) => {
      const next = new Set(visibleThumbIndices.value);
      for (const entry of entries) {
        const idx = Number((entry.target as HTMLElement).dataset.thumbIdx);
        if (Number.isFinite(idx) && entry.isIntersecting) {
          next.add(idx);
        }
      }
      visibleThumbIndices.value = next;
    },
    { root: thumbsContainerEl.value, rootMargin: "220px 0px", threshold: 0.01 }
  );
  for (const [, el] of thumbNodeMap) {
    thumbObserver.observe(el);
  }
}

const slideRatio = computed(() => {
  const ratio = draftHeightEmu.value > 0 ? draftWidthEmu.value / draftHeightEmu.value : 16 / 9;
  return Number.isFinite(ratio) ? Math.min(Math.max(ratio, 0.25), 4) : 16 / 9;
});

const isWidescreen = computed(() => Math.abs(slideRatio.value - 16 / 9) < 0.15);

const stageWidthPx = computed(() => {
  if (zoomPercent.value === "fit") {
    const maxW = Math.max(stageAvailableW.value - 48, 320);
    const maxH = Math.max(stageAvailableH.value - 52, 220);
    return Math.min(maxW, maxH * slideRatio.value, 1180);
  }
  return Math.round((960 * zoomPercent.value) / 100);
});

const effectiveZoomLabel = computed(() => {
  if (zoomPercent.value === "fit") return "适应";
  return `${zoomPercent.value}%`;
});

const currentSlide = computed(() => draftSlides.value[current.value] ?? null);
const selectedShape = computed<PptShape | null>(() => {
  if (selectedShapeIdx.value === null) return null;
  return currentSlide.value?.shapes[selectedShapeIdx.value] ?? null;
});

// Active style proxy derived from selected shape's first paragraph/run
const activeFontRaw = computed(() => {
  const run = selectedShape.value?.paragraphs[0]?.runs[0];
  return run?.east_asian_font || run?.latin_font || "微软雅黑";
});
const activeFontFamily = computed(() => canonicalFontFamily(activeFontRaw.value));
const isUnlistedPptFont = computed(() => {
  const k = activeFontFamily.value.toLowerCase();
  if (!k) return false;
  return (
    !PPT_PINNED_FONTS.some((f) => f.family.toLowerCase() === k) &&
    !pptInstalledFonts.value.some((f) => f.family.toLowerCase() === k)
  );
});
const activeFontSize = computed(() => {
  const sz = selectedShape.value?.paragraphs[0]?.runs[0]?.font_size;
  return Math.round(sz ?? 18);
});
const activeBold = computed(() => Boolean(selectedShape.value?.paragraphs[0]?.runs[0]?.bold));
const activeItalic = computed(() => Boolean(selectedShape.value?.paragraphs[0]?.runs[0]?.italic));
const activeUnderline = computed(() =>
  Boolean(selectedShape.value?.paragraphs[0]?.runs[0]?.underline)
);
const activeTextColor = computed(
  () => selectedShape.value?.paragraphs[0]?.runs[0]?.color || "#0F172A"
);
const activeAlign = computed(() => selectedShape.value?.paragraphs[0]?.align || "left");
const activeAnchor = computed(() => selectedShape.value?.anchor || "top");
const activeLineSpacing = computed(
  () => selectedShape.value?.paragraphs[0]?.line_spacing ?? 1.2
);
const activeFillColor = computed(() => selectedShape.value?.fill_color || "#EFF6FF");
const activeHasFill = computed(() => Boolean(selectedShape.value?.fill_color));
const activeBorderColor = computed(() => selectedShape.value?.border_color || "#2563EB");
const activeBorderWidth = computed(() => selectedShape.value?.border_width_pt ?? 0);
const activeSlideBg = computed(() => currentSlide.value?.background_color || "#FFFFFF");

function currentSnapshot(): HistorySnapshot {
  return {
    slides: cloneSlides(draftSlides.value),
    widthEmu: draftWidthEmu.value,
    heightEmu: draftHeightEmu.value,
    current: current.value,
  };
}

function pushHistorySnapshot(snap?: HistorySnapshot) {
  undoStack.value.push(snap ?? currentSnapshot());
  if (undoStack.value.length > MAX_HISTORY) {
    undoStack.value.shift();
  }
  redoStack.value = [];
  emit("dirty", true);
}

function undo() {
  commitPendingTextEdit();
  const prev = undoStack.value.pop();
  if (!prev) return;
  redoStack.value.push(currentSnapshot());
  draftSlides.value = cloneSlides(prev.slides);
  draftWidthEmu.value = prev.widthEmu;
  draftHeightEmu.value = prev.heightEmu;
  current.value = Math.min(Math.max(prev.current, 0), Math.max(draftSlides.value.length - 1, 0));
  selectedShapeIdx.value = null;
  editingShapeIdx.value = null;
  emit("dirty", true);
}

function redo() {
  commitPendingTextEdit();
  const next = redoStack.value.pop();
  if (!next) return;
  undoStack.value.push(currentSnapshot());
  draftSlides.value = cloneSlides(next.slides);
  draftWidthEmu.value = next.widthEmu;
  draftHeightEmu.value = next.heightEmu;
  current.value = Math.min(Math.max(next.current, 0), Math.max(draftSlides.value.length - 1, 0));
  selectedShapeIdx.value = null;
  editingShapeIdx.value = null;
  emit("dirty", true);
}

function goTo(idx: number) {
  commitPendingTextEdit();
  const clamped = Math.min(Math.max(idx, 0), Math.max(draftSlides.value.length - 1, 0));
  if (clamped !== current.value) {
    current.value = clamped;
    selectedShapeIdx.value = null;
    editingShapeIdx.value = null;
    visibleThumbIndices.value.add(clamped);
  }
}

function switchMode(nextMode: "view" | "edit") {
  if (nextMode === mode.value) return;
  commitPendingTextEdit();
  mode.value = nextMode;
  selectedShapeIdx.value = null;
  editingShapeIdx.value = null;
  layoutMenuOpen.value = false;
  shapeMenuOpen.value = false;
  tablePickerOpen.value = false;
  if (nextMode === "edit" && props.data.has_unsupported_features) {
    emit(
      "notice",
      "已进入编辑模式：原稿中的复杂动画、图表或母版样式未完整建模，保存时建议另存为新文件。"
    );
  }
}

function adjustZoom(delta: number | "fit") {
  if (delta === "fit") {
    zoomPercent.value = "fit";
    return;
  }
  const base = zoomPercent.value === "fit" ? 100 : zoomPercent.value;
  zoomPercent.value = Math.min(Math.max(base + delta, 50), 200);
}

// --- Slide creation / layout templates ---
function makeTextShape(opts: {
  x: number;
  y: number;
  w: number;
  h: number;
  text: string;
  fontSize?: number;
  bold?: boolean;
  color?: string;
  align?: "left" | "center" | "right";
  anchor?: "top" | "middle" | "bottom";
  fillColor?: string | null;
  borderColor?: string | null;
  borderWidthPt?: number | null;
  preset?: "rect" | "roundRect" | "ellipse";
}): PptShape {
  const lines = opts.text.split("\n");
  return {
    kind: "text",
    x: opts.x,
    y: opts.y,
    w: opts.w,
    h: opts.h,
    fill_color: opts.fillColor ?? null,
    border_color: opts.borderColor ?? null,
    border_width_pt: opts.borderWidthPt ?? null,
    shape_preset: opts.preset ?? "rect",
    wrap_none: false,
    anchor: opts.anchor ?? "top",
    inset_l: 0.01,
    inset_t: 0.01,
    inset_r: 0.01,
    inset_b: 0.01,
    table_rows: [],
    image_data_uri: null,
    paragraphs: lines.map((line) => ({
      align: opts.align ?? "left",
      level: 0,
      line_spacing: 1.25,
      space_before_pt: 0,
      space_after_pt: 4,
      runs: [
        {
          text: line,
          bold: Boolean(opts.bold),
          italic: false,
          underline: false,
          font_size: opts.fontSize ?? 18,
          color: opts.color ?? "#0F172A",
          latin_font: "Arial",
          east_asian_font: "Microsoft YaHei",
        },
      ],
    })),
  };
}

function buildSlideTemplate(kind: LayoutKind): PptSlide {
  if (kind === "blank") {
    return { shapes: [], notes: null, background_color: null };
  }
  if (kind === "cover") {
    return {
      background_color: null,
      notes: null,
      shapes: [
        makeTextShape({
          x: 0.08,
          y: 0.28,
          w: 0.84,
          h: 0.2,
          text: "双击输入演示文稿标题",
          fontSize: 40,
          bold: true,
          align: "center",
          anchor: "middle",
          color: "#0F172A",
        }),
        makeTextShape({
          x: 0.14,
          y: 0.52,
          w: 0.72,
          h: 0.12,
          text: "副标题或汇报人信息",
          fontSize: 20,
          align: "center",
          anchor: "middle",
          color: "#475569",
        }),
      ],
    };
  }
  if (kind === "two_col") {
    return {
      background_color: null,
      notes: null,
      shapes: [
        makeTextShape({
          x: 0.06,
          y: 0.06,
          w: 0.88,
          h: 0.13,
          text: "双击编辑页面标题",
          fontSize: 28,
          bold: true,
          anchor: "middle",
        }),
        makeTextShape({
          x: 0.06,
          y: 0.23,
          w: 0.42,
          h: 0.67,
          text: "左侧内容标题\n在此输入要点一\n在此输入要点二",
          fontSize: 18,
          fillColor: "#F8FAFC",
          borderColor: "#CBD5E1",
          borderWidthPt: 1,
          preset: "roundRect",
        }),
        makeTextShape({
          x: 0.52,
          y: 0.23,
          w: 0.42,
          h: 0.67,
          text: "右侧内容标题\n在此输入要点一\n在此输入要点二",
          fontSize: 18,
          fillColor: "#F8FAFC",
          borderColor: "#CBD5E1",
          borderWidthPt: 1,
          preset: "roundRect",
        }),
      ],
    };
  }
  return {
    background_color: null,
    notes: null,
    shapes: [
      makeTextShape({
        x: 0.06,
        y: 0.06,
        w: 0.88,
        h: 0.14,
        text: "双击编辑页面标题",
        fontSize: 28,
        bold: true,
        anchor: "middle",
      }),
      makeTextShape({
        x: 0.06,
        y: 0.24,
        w: 0.88,
        h: 0.66,
        text: "• 双击输入正文内容\n• 支持多行输入与样式调整",
        fontSize: 18,
      }),
    ],
  };
}

function addSlideWithLayout(kind: LayoutKind) {
  layoutMenuOpen.value = false;
  commitPendingTextEdit();
  pushHistorySnapshot();
  const insertAt = current.value + 1;
  draftSlides.value.splice(insertAt, 0, buildSlideTemplate(kind));
  current.value = insertAt;
  selectedShapeIdx.value = null;
  editingShapeIdx.value = null;
  visibleThumbIndices.value.add(insertAt);
}

function duplicateSlide(idx: number) {
  commitPendingTextEdit();
  const src = draftSlides.value[idx];
  if (!src) return;
  pushHistorySnapshot();
  const insertAt = idx + 1;
  draftSlides.value.splice(insertAt, 0, cloneSlide(src));
  current.value = insertAt;
  selectedShapeIdx.value = null;
  editingShapeIdx.value = null;
  visibleThumbIndices.value.add(insertAt);
}

function deleteSlide(idx: number) {
  if (draftSlides.value.length <= 1) {
    emit("notice", "演示文稿至少保留 1 页幻灯片");
    return;
  }
  commitPendingTextEdit();
  pushHistorySnapshot();
  draftSlides.value.splice(idx, 1);
  if (current.value >= draftSlides.value.length) {
    current.value = draftSlides.value.length - 1;
  }
  selectedShapeIdx.value = null;
  editingShapeIdx.value = null;
}

function moveSlide(from: number, to: number) {
  if (from === to || to < 0 || to >= draftSlides.value.length) return;
  commitPendingTextEdit();
  pushHistorySnapshot();
  const [item] = draftSlides.value.splice(from, 1);
  draftSlides.value.splice(to, 0, item);
  if (current.value === from) {
    current.value = to;
  } else if (from < current.value && to >= current.value) {
    current.value -= 1;
  } else if (from > current.value && to <= current.value) {
    current.value += 1;
  }
  selectedShapeIdx.value = null;
  editingShapeIdx.value = null;
}

function onThumbDragStart(idx: number, e: DragEvent) {
  if (mode.value !== "edit") return;
  dragSlideIdx.value = idx;
  if (e.dataTransfer) {
    e.dataTransfer.effectAllowed = "move";
    e.dataTransfer.setData("text/plain", String(idx));
  }
}

function onThumbDragOver(idx: number, e: DragEvent) {
  if (mode.value !== "edit" || dragSlideIdx.value === null) return;
  e.preventDefault();
  dragOverSlideIdx.value = idx;
}

function onThumbDrop(idx: number, e: DragEvent) {
  if (mode.value !== "edit" || dragSlideIdx.value === null) return;
  e.preventDefault();
  const from = dragSlideIdx.value;
  dragSlideIdx.value = null;
  dragOverSlideIdx.value = null;
  if (from !== idx) moveSlide(from, idx);
}

function onThumbDragEnd() {
  dragSlideIdx.value = null;
  dragOverSlideIdx.value = null;
}

function toggleAspectRatio(kind: "16:9" | "4:3") {
  commitPendingTextEdit();
  const targetW = kind === "16:9" ? 12_192_000 : 9_144_000;
  const targetH = 6_858_000;
  if (draftWidthEmu.value === targetW && draftHeightEmu.value === targetH) return;
  pushHistorySnapshot();
  draftWidthEmu.value = targetW;
  draftHeightEmu.value = targetH;
}

function updateSlideBg(color: string | null) {
  if (!currentSlide.value) return;
  pushHistorySnapshot();
  currentSlide.value.background_color = color;
}

function applyBgToAllSlides() {
  if (!currentSlide.value) return;
  pushHistorySnapshot();
  const bg = currentSlide.value.background_color ?? null;
  for (const s of draftSlides.value) {
    s.background_color = bg;
  }
  emit("notice", "已将当前页面背景应用到全部幻灯片");
}

// --- Element insertion ---
function insertTextBox() {
  if (!currentSlide.value) return;
  commitPendingTextEdit();
  pushHistorySnapshot();
  const shape = makeTextShape({
    x: 0.15,
    y: 0.34,
    w: 0.7,
    h: 0.2,
    text: "双击输入文本",
    fontSize: 20,
    anchor: "middle",
  });
  currentSlide.value.shapes.push(shape);
  const idx = currentSlide.value.shapes.length - 1;
  selectedShapeIdx.value = idx;
  editingShapeIdx.value = idx;
}

function insertGeometry(preset: "rect" | "roundRect" | "ellipse") {
  shapeMenuOpen.value = false;
  if (!currentSlide.value) return;
  commitPendingTextEdit();
  pushHistorySnapshot();
  const shape = makeTextShape({
    x: 0.32,
    y: 0.32,
    w: preset === "ellipse" ? 0.24 : 0.36,
    h: preset === "ellipse" ? 0.32 : 0.24,
    text: "",
    fontSize: 18,
    align: "center",
    anchor: "middle",
    fillColor: "#EFF6FF",
    borderColor: "#2563EB",
    borderWidthPt: 1.5,
    preset,
  });
  currentSlide.value.shapes.push(shape);
  selectedShapeIdx.value = currentSlide.value.shapes.length - 1;
  editingShapeIdx.value = null;
}

function insertTableConfirm() {
  tablePickerOpen.value = false;
  if (!currentSlide.value) return;
  commitPendingTextEdit();
  pushHistorySnapshot();
  const rows = Math.min(Math.max(tableRowsPick.value, 1), 12);
  const cols = Math.min(Math.max(tableColsPick.value, 1), 10);
  const tableRows: string[][] = [];
  for (let r = 0; r < rows; r++) {
    const row: string[] = [];
    for (let c = 0; c < cols; c++) {
      row.push(r === 0 ? `列 ${c + 1}` : "");
    }
    tableRows.push(row);
  }
  currentSlide.value.shapes.push({
    kind: "table",
    x: 0.12,
    y: 0.24,
    w: 0.76,
    h: Math.min(0.14 + rows * 0.08, 0.68),
    paragraphs: [],
    image_data_uri: null,
    table_rows: tableRows,
    fill_color: null,
    border_color: null,
    border_width_pt: null,
    shape_preset: null,
    wrap_none: false,
    anchor: null,
    inset_l: 0,
    inset_t: 0,
    inset_r: 0,
    inset_b: 0,
  });
  selectedShapeIdx.value = currentSlide.value.shapes.length - 1;
  editingShapeIdx.value = null;
}

function insertImageIntoSlide(dataUri: string, width: number, height: number) {
  if (!currentSlide.value) return;
  commitPendingTextEdit();
  pushHistorySnapshot();
  const imgRatio = height > 0 ? width / height : 1.5;
  let w = 0.45;
  let h = (w * slideRatio.value) / imgRatio;
  if (h > 0.65) {
    h = 0.65;
    w = (h * imgRatio) / slideRatio.value;
  }
  w = Math.min(Math.max(w, 0.08), 0.88);
  h = Math.min(Math.max(h, 0.08), 0.88);
  currentSlide.value.shapes.push({
    kind: "image",
    x: (1 - w) / 2,
    y: (1 - h) / 2,
    w,
    h,
    paragraphs: [],
    image_data_uri: dataUri,
    table_rows: [],
    fill_color: null,
    border_color: null,
    border_width_pt: null,
    shape_preset: null,
    wrap_none: false,
    anchor: null,
    inset_l: 0,
    inset_t: 0,
    inset_r: 0,
    inset_b: 0,
  });
  selectedShapeIdx.value = currentSlide.value.shapes.length - 1;
  editingShapeIdx.value = null;
}

async function handleInsertImage() {
  if (isTauriRuntime()) {
    try {
      const path = await pickImageFile();
      if (!path) return;
      const img = await readPptImage(path);
      insertImageIntoSlide(img.data_uri, img.width, img.height);
    } catch (err) {
      emit("notice", err instanceof Error ? err.message : String(err));
    }
    return;
  }
  browserImageInputEl.value?.click();
}

function onBrowserImageSelected(e: Event) {
  const input = e.target as HTMLInputElement;
  const file = input.files?.[0];
  input.value = "";
  if (!file) return;
  if (file.size > 16 * 1024 * 1024) {
    emit("notice", "图片超过 16 MB 上限");
    return;
  }
  const reader = new FileReader();
  reader.onload = () => {
    const uri = typeof reader.result === "string" ? reader.result : "";
    if (!uri) return;
    const img = new Image();
    img.onload = () => insertImageIntoSlide(uri, img.naturalWidth || 800, img.naturalHeight || 600);
    img.onerror = () => emit("notice", "无法解析所选图片");
    img.src = uri;
  };
  reader.readAsDataURL(file);
}

// --- Selected shape editing & styling ---
function ensureEditableParagraphs(shape: PptShape) {
  if (shape.paragraphs.length === 0) {
    shape.paragraphs.push({
      align: "left",
      level: 0,
      line_spacing: 1.2,
      space_before_pt: 0,
      space_after_pt: 0,
      runs: [
        {
          text: "",
          bold: false,
          italic: false,
          underline: false,
          font_size: 18,
          color: "#0F172A",
          latin_font: "Arial",
          east_asian_font: "Microsoft YaHei",
        },
      ],
    });
  }
  for (const para of shape.paragraphs) {
    if (para.runs.length === 0) {
      para.runs.push({
        text: "",
        bold: false,
        italic: false,
        underline: false,
        font_size: 18,
        color: "#0F172A",
        latin_font: "Arial",
        east_asian_font: "Microsoft YaHei",
      });
    }
  }
}

function mutateSelectedRuns(mutator: (run: PptRun, para: PptParagraph) => void) {
  const shape = selectedShape.value;
  if (!shape || shape.kind !== "text") return;
  pushHistorySnapshot();
  ensureEditableParagraphs(shape);
  for (const para of shape.paragraphs) {
    for (const run of para.runs) {
      mutator(run, para);
    }
  }
}

function setShapeFont(family: string) {
  mutateSelectedRuns((run) => {
    run.east_asian_font = family;
    if (/^[a-zA-Z0-9\s-]+$/.test(family)) {
      run.latin_font = family;
    }
  });
}

function setShapeFontSize(pt: number) {
  const clamped = Math.min(Math.max(pt, 8), 144);
  mutateSelectedRuns((run) => {
    run.font_size = clamped;
  });
}

function toggleShapeBold() {
  const target = !activeBold.value;
  mutateSelectedRuns((run) => {
    run.bold = target;
  });
}

function toggleShapeItalic() {
  const target = !activeItalic.value;
  mutateSelectedRuns((run) => {
    run.italic = target;
  });
}

function toggleShapeUnderline() {
  const target = !activeUnderline.value;
  mutateSelectedRuns((run) => {
    run.underline = target;
  });
}

function setShapeTextColor(color: string) {
  mutateSelectedRuns((run) => {
    run.color = color;
  });
}

function setShapeAlign(align: "left" | "center" | "right") {
  const shape = selectedShape.value;
  if (!shape || shape.kind !== "text") return;
  pushHistorySnapshot();
  ensureEditableParagraphs(shape);
  for (const para of shape.paragraphs) {
    para.align = align;
  }
}

function setShapeAnchor(anchor: "top" | "middle" | "bottom") {
  const shape = selectedShape.value;
  if (!shape || shape.kind !== "text") return;
  pushHistorySnapshot();
  shape.anchor = anchor;
}

function setShapeLineSpacing(ls: number) {
  const shape = selectedShape.value;
  if (!shape || shape.kind !== "text") return;
  pushHistorySnapshot();
  ensureEditableParagraphs(shape);
  for (const para of shape.paragraphs) {
    para.line_spacing = ls;
  }
}

function setShapeFill(color: string | null) {
  const shape = selectedShape.value;
  if (!shape) return;
  pushHistorySnapshot();
  shape.fill_color = color;
}

function setShapeBorder(color: string | null, widthPt?: number) {
  const shape = selectedShape.value;
  if (!shape) return;
  pushHistorySnapshot();
  shape.border_color = color;
  shape.border_width_pt = color ? widthPt ?? shape.border_width_pt ?? 1.5 : null;
}

function reorderSelectedShape(dir: "front" | "back" | "up" | "down") {
  if (!currentSlide.value || selectedShapeIdx.value === null) return;
  const shapes = currentSlide.value.shapes;
  const idx = selectedShapeIdx.value;
  if (idx < 0 || idx >= shapes.length) return;
  let target = idx;
  if (dir === "front") target = shapes.length - 1;
  else if (dir === "back") target = 0;
  else if (dir === "up") target = Math.min(idx + 1, shapes.length - 1);
  else if (dir === "down") target = Math.max(idx - 1, 0);
  if (target === idx) return;
  pushHistorySnapshot();
  const [item] = shapes.splice(idx, 1);
  shapes.splice(target, 0, item);
  selectedShapeIdx.value = target;
}

function deleteSelectedShape() {
  if (!currentSlide.value || selectedShapeIdx.value === null) return;
  commitPendingTextEdit();
  pushHistorySnapshot();
  currentSlide.value.shapes.splice(selectedShapeIdx.value, 1);
  selectedShapeIdx.value = null;
  editingShapeIdx.value = null;
}

function duplicateSelectedShape() {
  if (!currentSlide.value || selectedShapeIdx.value === null) return;
  const src = currentSlide.value.shapes[selectedShapeIdx.value];
  if (!src) return;
  commitPendingTextEdit();
  pushHistorySnapshot();
  const copy = cloneShape(src);
  copy.x = Math.min(copy.x + 0.03, 0.92);
  copy.y = Math.min(copy.y + 0.03, 0.92);
  currentSlide.value.shapes.push(copy);
  selectedShapeIdx.value = currentSlide.value.shapes.length - 1;
  editingShapeIdx.value = null;
}

// Table operations
function modifySelectedTable(action: "addRow" | "delRow" | "addCol" | "delCol") {
  const shape = selectedShape.value;
  if (!shape || shape.kind !== "table") return;
  const rows = shape.table_rows;
  if (action === "delRow" && rows.length <= 1) return;
  const colCount = rows[0]?.length ?? 1;
  if (action === "delCol" && colCount <= 1) return;
  pushHistorySnapshot();
  if (action === "addRow") {
    rows.push(Array(colCount).fill(""));
  } else if (action === "delRow") {
    rows.pop();
  } else if (action === "addCol") {
    for (let r = 0; r < rows.length; r++) {
      rows[r].push(r === 0 ? `列 ${colCount + 1}` : "");
    }
  } else if (action === "delCol") {
    for (const r of rows) {
      if (r.length > 1) r.pop();
    }
  }
}

// --- Inline text & table cell editing with clean undo snapshot ---
let textEditBeforeSnap: HistorySnapshot | null = null;
let textEditDirty = false;
let tableEditBeforeSnap: HistorySnapshot | null = null;
let tableEditDirty = false;
let notesBeforeSnap: HistorySnapshot | null = null;
let notesDirty = false;

function enterTextEdit(idx: number) {
  if (mode.value !== "edit") return;
  if (editingShapeIdx.value === idx) return;
  commitPendingTextEdit();
  selectedShapeIdx.value = idx;
  textEditBeforeSnap = currentSnapshot();
  textEditDirty = false;
  editingShapeIdx.value = idx;
}

function updateShapeText(idx: number, rawText: string) {
  const shape = currentSlide.value?.shapes[idx];
  if (!shape || shape.kind !== "text") return;
  if (!textEditBeforeSnap) {
    textEditBeforeSnap = currentSnapshot();
  }
  textEditDirty = true;
  const templateRun: PptRun = shape.paragraphs[0]?.runs[0]
    ? { ...shape.paragraphs[0].runs[0] }
    : {
        text: "",
        bold: false,
        italic: false,
        underline: false,
        font_size: 18,
        color: "#0F172A",
        latin_font: "Arial",
        east_asian_font: "Microsoft YaHei",
      };
  const baseAlign = shape.paragraphs[0]?.align ?? "left";
  const baseSpacing = shape.paragraphs[0]?.line_spacing ?? 1.2;
  const lines = rawText.split("\n");
  shape.paragraphs = lines.map((line, i) => {
    const existing = shape.paragraphs[i];
    const runTemplate = existing?.runs[0] ? { ...existing.runs[0] } : { ...templateRun };
    return {
      align: existing?.align ?? baseAlign,
      level: existing?.level ?? 0,
      line_spacing: existing?.line_spacing ?? baseSpacing,
      space_before_pt: existing?.space_before_pt ?? 0,
      space_after_pt: existing?.space_after_pt ?? 0,
      runs: [{ ...runTemplate, text: line }],
    };
  });
  emit("dirty", true);
}

function commitPendingTextEdit() {
  if (textEditDirty && textEditBeforeSnap) {
    pushHistorySnapshot(textEditBeforeSnap);
  }
  textEditBeforeSnap = null;
  textEditDirty = false;
  editingShapeIdx.value = null;

  if (tableEditDirty && tableEditBeforeSnap) {
    pushHistorySnapshot(tableEditBeforeSnap);
  }
  tableEditBeforeSnap = null;
  tableEditDirty = false;

  if (notesDirty && notesBeforeSnap) {
    pushHistorySnapshot(notesBeforeSnap);
  }
  notesBeforeSnap = null;
  notesDirty = false;
}

function updateTableCell(idx: number, row: number, col: number, value: string) {
  const shape = currentSlide.value?.shapes[idx];
  if (!shape || shape.kind !== "table") return;
  if (!tableEditBeforeSnap) {
    tableEditBeforeSnap = currentSnapshot();
  }
  tableEditDirty = true;
  if (shape.table_rows[row]) {
    shape.table_rows[row][col] = value;
  }
  emit("dirty", true);
}

function onNotesFocus() {
  if (!notesBeforeSnap) {
    notesBeforeSnap = currentSnapshot();
    notesDirty = false;
  }
}

function onNotesInput(val: string) {
  if (!currentSlide.value) return;
  if (!notesBeforeSnap) {
    notesBeforeSnap = currentSnapshot();
  }
  notesDirty = true;
  currentSlide.value.notes = val.trim().length > 0 ? val : null;
  emit("dirty", true);
}

function onNotesBlur() {
  if (notesDirty && notesBeforeSnap) {
    pushHistorySnapshot(notesBeforeSnap);
  }
  notesBeforeSnap = null;
  notesDirty = false;
}

// --- Canvas pointer drag & 8-handle resize ---
interface ActivePointerOp {
  kind: "drag" | "resize";
  shapeIdx: number;
  handle?: ResizeHandle;
  startX: number;
  startY: number;
  rectW: number;
  rectH: number;
  origX: number;
  origY: number;
  origW: number;
  origH: number;
  beforeSnap: HistorySnapshot;
  moved: boolean;
}

let pointerOp: ActivePointerOp | null = null;

function startDrag(idx: number, ev: MouseEvent) {
  if (mode.value !== "edit" || ev.button !== 0) return;
  if (editingShapeIdx.value === idx) return;
  commitPendingTextEdit();
  selectedShapeIdx.value = idx;
  const shape = currentSlide.value?.shapes[idx];
  const rect = stageFrameEl.value?.getBoundingClientRect();
  if (!shape || !rect || rect.width <= 0 || rect.height <= 0) return;
  pointerOp = {
    kind: "drag",
    shapeIdx: idx,
    startX: ev.clientX,
    startY: ev.clientY,
    rectW: rect.width,
    rectH: rect.height,
    origX: shape.x,
    origY: shape.y,
    origW: shape.w,
    origH: shape.h,
    beforeSnap: currentSnapshot(),
    moved: false,
  };
  window.addEventListener("mousemove", onPointerMove);
  window.addEventListener("mouseup", onPointerUp);
}

function startResize(idx: number, handle: ResizeHandle, ev: MouseEvent) {
  if (mode.value !== "edit" || ev.button !== 0) return;
  commitPendingTextEdit();
  const shape = currentSlide.value?.shapes[idx];
  const rect = stageFrameEl.value?.getBoundingClientRect();
  if (!shape || !rect || rect.width <= 0 || rect.height <= 0) return;
  pointerOp = {
    kind: "resize",
    shapeIdx: idx,
    handle,
    startX: ev.clientX,
    startY: ev.clientY,
    rectW: rect.width,
    rectH: rect.height,
    origX: shape.x,
    origY: shape.y,
    origW: shape.w,
    origH: shape.h,
    beforeSnap: currentSnapshot(),
    moved: false,
  };
  window.addEventListener("mousemove", onPointerMove);
  window.addEventListener("mouseup", onPointerUp);
}

function onPointerMove(ev: MouseEvent) {
  if (!pointerOp || !currentSlide.value) return;
  const shape = currentSlide.value.shapes[pointerOp.shapeIdx];
  if (!shape) return;
  const dxPx = ev.clientX - pointerOp.startX;
  const dyPx = ev.clientY - pointerOp.startY;
  if (!pointerOp.moved && Math.hypot(dxPx, dyPx) < 3) return;
  pointerOp.moved = true;

  const dx = dxPx / pointerOp.rectW;
  const dy = dyPx / pointerOp.rectH;

  if (pointerOp.kind === "drag") {
    let nx = Math.min(Math.max(pointerOp.origX + dx, -0.5), 1.4);
    let ny = Math.min(Math.max(pointerOp.origY + dy, -0.5), 1.4);
    const cx = nx + shape.w / 2;
    const cy = ny + shape.h / 2;
    const guides: { v?: number | null; h?: number | null } = {};
    if (Math.abs(cx - 0.5) < 0.008) {
      nx = 0.5 - shape.w / 2;
      guides.v = 0.5;
    }
    if (Math.abs(cy - 0.5) < 0.008) {
      ny = 0.5 - shape.h / 2;
      guides.h = 0.5;
    }
    alignGuides.value = guides;
    shape.x = nx;
    shape.y = ny;
  } else if (pointerOp.kind === "resize" && pointerOp.handle) {
    const h = pointerOp.handle;
    let x = pointerOp.origX;
    let y = pointerOp.origY;
    let w = pointerOp.origW;
    let height = pointerOp.origH;
    const minW = 0.04;
    const minH = 0.03;

    if (h.includes("e")) {
      w = Math.max(minW, pointerOp.origW + dx);
    }
    if (h.includes("s")) {
      height = Math.max(minH, pointerOp.origH + dy);
    }
    if (h.includes("w")) {
      const nextW = Math.max(minW, pointerOp.origW - dx);
      x = pointerOp.origX + (pointerOp.origW - nextW);
      w = nextW;
    }
    if (h.includes("n")) {
      const nextH = Math.max(minH, pointerOp.origH - dy);
      y = pointerOp.origY + (pointerOp.origH - nextH);
      height = nextH;
    }

    // Preserve aspect ratio for images when dragging corners or holding Shift
    const isCorner = h.length === 2;
    if ((shape.kind === "image" && isCorner) || ev.shiftKey) {
      const ratio = pointerOp.origH > 0 ? pointerOp.origW / pointerOp.origH : 1;
      if (Math.abs(w - pointerOp.origW) >= Math.abs(height - pointerOp.origH)) {
        const nextH = Math.max(minH, w / ratio);
        if (h.includes("n")) y = pointerOp.origY + (pointerOp.origH - nextH);
        height = nextH;
      } else {
        const nextW = Math.max(minW, height * ratio);
        if (h.includes("w")) x = pointerOp.origX + (pointerOp.origW - nextW);
        w = nextW;
      }
    }

    shape.x = x;
    shape.y = y;
    shape.w = w;
    shape.h = height;
  }
}

function onPointerUp() {
  window.removeEventListener("mousemove", onPointerMove);
  window.removeEventListener("mouseup", onPointerUp);
  alignGuides.value = {};
  if (pointerOp?.moved) {
    pushHistorySnapshot(pointerOp.beforeSnap);
  }
  pointerOp = null;
}

// --- Slideshow ---
function startSlideshow(fromCurrent = false) {
  commitPendingTextEdit();
  slideshowStartIndex.value = fromCurrent ? current.value : 0;
  slideshowOpen.value = true;
}

function exitSlideshow() {
  slideshowOpen.value = false;
}

function isSlideshowActive(): boolean {
  return slideshowOpen.value;
}

// --- Print surface ---
const printArmed = ref(false);
let printMedia: MediaQueryList | null = null;
function armPrint() {
  commitPendingTextEdit();
  printArmed.value = true;
}
function disarmPrint() {
  printArmed.value = false;
}
function onPrintMediaChange(e: MediaQueryListEvent) {
  printArmed.value = e.matches;
}
function prepareForPrint() {
  commitPendingTextEdit();
}

// --- Stage ResizeObserver ---
let stageResizeObserver: ResizeObserver | null = null;
let stageResizeRaf = 0;
function updateStageViewport() {
  if (stageResizeRaf) return;
  stageResizeRaf = window.requestAnimationFrame(() => {
    stageResizeRaf = 0;
    const el = stageScrollEl.value;
    if (!el) return;
    stageAvailableW.value = el.clientWidth;
    stageAvailableH.value = el.clientHeight;
  });
}

onMounted(() => {
  window.addEventListener("beforeprint", armPrint);
  window.addEventListener("afterprint", disarmPrint);
  printMedia = window.matchMedia("print");
  printMedia.addEventListener("change", onPrintMediaChange);
  setupThumbObserver();
  updateStageViewport();
  if (stageScrollEl.value && typeof ResizeObserver !== "undefined") {
    stageResizeObserver = new ResizeObserver(updateStageViewport);
    stageResizeObserver.observe(stageScrollEl.value);
  }
  emitStats();
});

onBeforeUnmount(() => {
  window.removeEventListener("beforeprint", armPrint);
  window.removeEventListener("afterprint", disarmPrint);
  window.removeEventListener("mousemove", onPointerMove);
  window.removeEventListener("mouseup", onPointerUp);
  if (stageResizeRaf) window.cancelAnimationFrame(stageResizeRaf);
  printMedia?.removeEventListener("change", onPrintMediaChange);
  thumbObserver?.disconnect();
  stageResizeObserver?.disconnect();
});

// Sync when opening a different deck (avoid blowing away live draft on metadata-only refresh)
let lastLoadedRef: PptDocumentData | null = props.data;
watch(
  () => props.data,
  (val) => {
    if (val === lastLoadedRef) return;
    lastLoadedRef = val;
    draftSlides.value = cloneSlides(val.slides);
    draftWidthEmu.value = val.slide_width_emu || 12_192_000;
    draftHeightEmu.value = val.slide_height_emu || 6_858_000;
    current.value = Math.min(current.value, Math.max(val.slides.length - 1, 0));
    selectedShapeIdx.value = null;
    editingShapeIdx.value = null;
    undoStack.value = [];
    redoStack.value = [];
    mode.value = val.mode === "new_ppt" ? "edit" : "view";
    visibleThumbIndices.value = new Set([0, 1, 2, 3, 4]);
    void nextTick(setupThumbObserver);
    emitStats();
  }
);

function emitStats() {
  const modeText = mode.value === "edit" ? "编辑模式" : "查看模式";
  emit(
    "update-stats",
    `演示文稿 · 共 ${draftSlides.value.length} 页 · 第 ${current.value + 1} 页（${modeText}）`
  );
}
watch([current, () => draftSlides.value.length, mode], emitStats);

// --- Keyboard shortcuts on workspace ---
function isTextInputElement(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  const tag = target.tagName;
  return (
    tag === "INPUT" ||
    tag === "TEXTAREA" ||
    tag === "SELECT" ||
    target.isContentEditable
  );
}

function onKeydown(e: KeyboardEvent) {
  if (slideshowOpen.value) return;
  if (isTextInputElement(e.target)) return;

  if (e.key === "Escape") {
    if (layoutMenuOpen.value || shapeMenuOpen.value || tablePickerOpen.value) {
      layoutMenuOpen.value = false;
      shapeMenuOpen.value = false;
      tablePickerOpen.value = false;
      e.stopPropagation();
      return;
    }
    if (selectedShapeIdx.value !== null) {
      selectedShapeIdx.value = null;
      e.stopPropagation();
      return;
    }
  }

  if (mode.value === "view") {
    if (e.key === "ArrowRight" || e.key === "PageDown" || e.key === " ") {
      e.preventDefault();
      goTo(current.value + 1);
    } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
      e.preventDefault();
      goTo(current.value - 1);
    }
    return;
  }

  // Edit mode shortcuts
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z") {
    e.preventDefault();
    if (e.shiftKey) redo();
    else undo();
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "y") {
    e.preventDefault();
    redo();
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "c" && selectedShape.value) {
    e.preventDefault();
    copySelectedShape();
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "v" && clipboardShape.value && currentSlide.value) {
    e.preventDefault();
    pasteCopiedShape();
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "d" && selectedShape.value) {
    e.preventDefault();
    duplicateSelectedShape();
    return;
  }

  if (selectedShape.value && (e.key === "Delete" || e.key === "Backspace")) {
    e.preventDefault();
    deleteSelectedShape();
    return;
  }

  if (
    selectedShape.value &&
    ["ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"].includes(e.key)
  ) {
    e.preventDefault();
    const step = e.shiftKey ? 0.02 : 0.005;
    pushHistorySnapshot();
    if (e.key === "ArrowLeft") selectedShape.value.x -= step;
    if (e.key === "ArrowRight") selectedShape.value.x += step;
    if (e.key === "ArrowUp") selectedShape.value.y -= step;
    if (e.key === "ArrowDown") selectedShape.value.y += step;
    return;
  }

  if (e.key === "PageDown") {
    e.preventDefault();
    goTo(current.value + 1);
  } else if (e.key === "PageUp") {
    e.preventDefault();
    goTo(current.value - 1);
  }
}

function onStageBackgroundClick() {
  commitPendingTextEdit();
  selectedShapeIdx.value = null;
  layoutMenuOpen.value = false;
  shapeMenuOpen.value = false;
  tablePickerOpen.value = false;
}

function copySelectedShape() {
  if (!selectedShape.value) return;
  clipboardShape.value = cloneShape(selectedShape.value);
}

function pasteCopiedShape() {
  if (!clipboardShape.value || !currentSlide.value || mode.value !== "edit") return;
  commitPendingTextEdit();
  pushHistorySnapshot();
  const pasted = cloneShape(clipboardShape.value);
  pasted.x = Math.min(pasted.x + 0.03, 0.9);
  pasted.y = Math.min(pasted.y + 0.03, 0.9);
  currentSlide.value.shapes.push(pasted);
  selectedShapeIdx.value = currentSlide.value.shapes.length - 1;
  editingShapeIdx.value = null;
}

const pptCtxMenu = ref<{ open: boolean; x: number; y: number; items: ContextMenuItem[] }>({
  open: false,
  x: 0,
  y: 0,
  items: [],
});

function onThumbContextMenu(idx: number, e: MouseEvent) {
  e.preventDefault();
  goTo(idx);
  const canEdit = mode.value === "edit";
  const items: ContextMenuItem[] = [
    {
      id: "ppt-show-cur",
      label: "从当前页开始放映",
      shortcut: "Shift+F5",
      action: () => startSlideshow(true),
    },
    { kind: "divider" },
    {
      id: "ppt-add-slide-sub",
      label: "新建幻灯片",
      disabled: !canEdit,
      children: [
        { id: "ppt-new-tb", label: "标题与正文", action: () => addSlideWithLayout("title_body") },
        { id: "ppt-new-cov", label: "封面页", action: () => addSlideWithLayout("cover") },
        { id: "ppt-new-two", label: "两栏对比", action: () => addSlideWithLayout("two_col") },
        { id: "ppt-new-blk", label: "空白页", action: () => addSlideWithLayout("blank") },
      ],
    },
    {
      id: "ppt-dup-slide",
      label: "复制当前页",
      disabled: !canEdit,
      action: () => duplicateSlide(idx),
    },
    {
      id: "ppt-move-up",
      label: "上移一页",
      disabled: !canEdit || idx === 0,
      action: () => moveSlide(idx, idx - 1),
    },
    {
      id: "ppt-move-down",
      label: "下移一页",
      disabled: !canEdit || idx >= draftSlides.value.length - 1,
      action: () => moveSlide(idx, idx + 1),
    },
    { kind: "divider" },
    {
      id: "ppt-del-slide",
      label: "删除当前页",
      danger: true,
      disabled: !canEdit || draftSlides.value.length <= 1,
      action: () => deleteSlide(idx),
    },
  ];
  pptCtxMenu.value = { open: true, x: e.clientX, y: e.clientY, items };
}

function onShapeContextMenu(idx: number, e: MouseEvent) {
  const target = e.target as HTMLElement | null;
  if (editingShapeIdx.value === idx && target?.closest("textarea, input")) {
    return;
  }
  e.preventDefault();
  if (mode.value !== "edit") {
    onStageContextMenu(e);
    return;
  }
  commitPendingTextEdit();
  selectedShapeIdx.value = idx;
  const shape = currentSlide.value?.shapes[idx];
  if (!shape) return;

  const items: ContextMenuItem[] = [];
  if (shape.kind === "text") {
    items.push({
      id: "ppt-shape-edit-txt",
      label: "编辑文字",
      action: () => enterTextEdit(idx),
    });
  }
  items.push(
    {
      id: "ppt-shape-copy",
      label: "复制元素",
      shortcut: "Ctrl+C",
      action: copySelectedShape,
    },
    {
      id: "ppt-shape-dup",
      label: "原地再制",
      shortcut: "Ctrl+D",
      action: duplicateSelectedShape,
    },
    {
      id: "ppt-shape-paste",
      label: "粘贴元素",
      shortcut: "Ctrl+V",
      disabled: !clipboardShape.value,
      action: pasteCopiedShape,
    },
    { kind: "divider" },
    {
      id: "ppt-shape-order-sub",
      label: "排列层级",
      children: [
        { id: "ppt-ord-front", label: "置于顶层", action: () => reorderSelectedShape("front") },
        { id: "ppt-ord-up", label: "上移一层", action: () => reorderSelectedShape("up") },
        { id: "ppt-ord-down", label: "下移一层", action: () => reorderSelectedShape("down") },
        { id: "ppt-ord-back", label: "置于底层", action: () => reorderSelectedShape("back") },
      ],
    },
    { kind: "divider" },
    {
      id: "ppt-shape-del",
      label: "删除元素",
      shortcut: "Delete",
      danger: true,
      action: deleteSelectedShape,
    }
  );
  pptCtxMenu.value = { open: true, x: e.clientX, y: e.clientY, items };
}

function onStageContextMenu(e: MouseEvent) {
  const target = e.target as HTMLElement | null;
  if (target?.closest("textarea, input")) return;
  e.preventDefault();

  if (mode.value === "view") {
    const items: ContextMenuItem[] = [
      {
        id: "ppt-v-prev",
        label: "上一页",
        disabled: current.value <= 0,
        action: () => goTo(current.value - 1),
      },
      {
        id: "ppt-v-next",
        label: "下一页",
        disabled: current.value >= draftSlides.value.length - 1,
        action: () => goTo(current.value + 1),
      },
      { kind: "divider" },
      {
        id: "ppt-v-show",
        label: "从当前页开始放映",
        shortcut: "Shift+F5",
        action: () => startSlideshow(true),
      },
      {
        id: "ppt-v-edit",
        label: "切换到编辑模式",
        action: () => switchMode("edit"),
      },
      { kind: "divider" },
      {
        id: "ppt-v-print",
        label: "打印预览...",
        shortcut: "Ctrl+P",
        action: () => emit("request-print"),
      },
    ];
    pptCtxMenu.value = { open: true, x: e.clientX, y: e.clientY, items };
    return;
  }

  selectedShapeIdx.value = null;
  const items: ContextMenuItem[] = [
    {
      id: "ppt-e-paste",
      label: "粘贴元素",
      shortcut: "Ctrl+V",
      disabled: !clipboardShape.value,
      action: pasteCopiedShape,
    },
    {
      id: "ppt-e-insert-sub",
      label: "插入元素",
      children: [
        { id: "ppt-ins-text", label: "文本框", action: insertTextBox },
        { id: "ppt-ins-rect", label: "矩形", action: () => insertGeometry("rect") },
        { id: "ppt-ins-rrect", label: "圆角矩形", action: () => insertGeometry("roundRect") },
        { id: "ppt-ins-oval", label: "圆形 / 椭圆", action: () => insertGeometry("ellipse") },
        { kind: "divider" },
        { id: "ppt-ins-img", label: "图片...", action: () => void handleInsertImage() },
        {
          id: "ppt-ins-tbl",
          label: "表格 (3×3)",
          action: () => {
            tableRowsPick.value = 3;
            tableColsPick.value = 3;
            insertTableConfirm();
          },
        },
      ],
    },
    { kind: "divider" },
    {
      id: "ppt-e-show",
      label: "从当前页开始放映",
      shortcut: "Shift+F5",
      action: () => startSlideshow(true),
    },
    {
      id: "ppt-e-print",
      label: "打印预览...",
      shortcut: "Ctrl+P",
      action: () => emit("request-print"),
    },
  ];
  pptCtxMenu.value = { open: true, x: e.clientX, y: e.clientY, items };
}

function getSavePayload() {
  commitPendingTextEdit();
  return {
    slide_width_emu: draftWidthEmu.value,
    slide_height_emu: draftHeightEmu.value,
    slides: cloneSlides(draftSlides.value),
  };
}

function markSaved() {
  // Keep draftSlides/undoStack intact so undo after save still works smoothly.
}

function getSlideCount(): number {
  return draftSlides.value.length;
}

function getPrintPreviewData(): PptPrintPreviewPayload {
  prepareForPrint();
  return {
    kind: "ppt",
    slides: cloneSlides(draftSlides.value),
    slideWidthEmu: draftWidthEmu.value,
    slideHeightEmu: draftHeightEmu.value,
  };
}

const filteredPrintSlides = computed(() => {
  const parsed = parsePageRange(props.printConfig?.pageRange, draftSlides.value.length);
  if (!parsed.valid || !parsed.pages) return draftSlides.value;
  return draftSlides.value.filter((_, idx) => parsed.pages!.has(idx + 1));
});

defineExpose({
  getSavePayload,
  markSaved,
  startSlideshow,
  isSlideshowActive,
  exitSlideshow,
  getSlideCount,
  prepareForPrint,
  getPrintPreviewData,
});
</script>

<template>
  <div class="ppt-workspace" tabindex="0" @keydown="onKeydown">
    <div v-if="data.notice" class="notice-banner no-print">{{ data.notice }}</div>

    <!-- Main PPT subbar -->
    <div class="ppt-subbar no-print">
      <Presentation :size="15" style="color: var(--accent-ppt); flex-shrink: 0" />
      <span class="ppt-subbar-title" :title="data.file_name">{{ data.file_name }}</span>

      <div class="mode-switch" role="tablist" aria-label="演示文稿模式">
        <button
          class="mode-btn"
          :class="{ active: mode === 'view' }"
          @click="switchMode('view')"
        >
          <Eye :size="13" />
          查看
        </button>
        <button
          class="mode-btn"
          :class="{ active: mode === 'edit' }"
          @click="switchMode('edit')"
        >
          <Edit3 :size="13" />
          编辑
        </button>
      </div>

      <div class="subbar-sep" />

      <!-- Slideshow controls -->
      <button
        class="btn btn-ppt"
        title="从头开始放映幻灯片 (F5)"
        @click="startSlideshow(false)"
      >
        <Play :size="13" />
        从头放映
      </button>
      <button
        class="btn btn-outline btn-xs"
        title="从当前页开始放映 (Shift+F5)"
        @click="startSlideshow(true)"
      >
        从当前页
      </button>

      <!-- Edit actions -->
      <template v-if="mode === 'edit'">
        <div class="subbar-sep" />
        <button
          class="btn btn-icon"
          :disabled="undoStack.length === 0"
          title="撤销 (Ctrl+Z)"
          @click="undo"
        >
          <Undo2 :size="14" />
        </button>
        <button
          class="btn btn-icon"
          :disabled="redoStack.length === 0"
          title="重做 (Ctrl+Y)"
          @click="redo"
        >
          <Redo2 :size="14" />
        </button>

        <div class="dropdown-wrap">
          <button
            class="btn btn-outline btn-xs"
            title="新建幻灯片"
            @click="layoutMenuOpen = !layoutMenuOpen; shapeMenuOpen = false; tablePickerOpen = false"
          >
            <Plus :size="13" />
            新建页
            <ChevronDown :size="12" />
          </button>
          <div v-if="layoutMenuOpen" class="pop-menu">
            <button class="pop-item" @click="addSlideWithLayout('title_body')">
              <LayoutTemplate :size="13" /> 标题与正文
            </button>
            <button class="pop-item" @click="addSlideWithLayout('cover')">
              <Presentation :size="13" /> 封面页
            </button>
            <button class="pop-item" @click="addSlideWithLayout('two_col')">
              <Columns2 :size="13" /> 两栏对比
            </button>
            <button class="pop-item" @click="addSlideWithLayout('blank')">
              <Square :size="13" /> 空白页
            </button>
          </div>
        </div>

        <button class="btn btn-outline btn-xs" title="插入文本框" @click="insertTextBox">
          <Type :size="13" />
          文本框
        </button>

        <div class="dropdown-wrap">
          <button
            class="btn btn-outline btn-xs"
            title="插入几何形状"
            @click="shapeMenuOpen = !shapeMenuOpen; layoutMenuOpen = false; tablePickerOpen = false"
          >
            <RectangleHorizontal :size="13" />
            形状
            <ChevronDown :size="12" />
          </button>
          <div v-if="shapeMenuOpen" class="pop-menu">
            <button class="pop-item" @click="insertGeometry('rect')">
              <Square :size="13" /> 矩形
            </button>
            <button class="pop-item" @click="insertGeometry('roundRect')">
              <RectangleHorizontal :size="13" /> 圆角矩形
            </button>
            <button class="pop-item" @click="insertGeometry('ellipse')">
              <Circle :size="13" /> 圆形 / 椭圆
            </button>
          </div>
        </div>

        <button class="btn btn-outline btn-xs" title="插入图片" @click="handleInsertImage">
          <ImagePlus :size="13" />
          图片
        </button>

        <div class="dropdown-wrap">
          <button
            class="btn btn-outline btn-xs"
            title="插入表格"
            @click="tablePickerOpen = !tablePickerOpen; layoutMenuOpen = false; shapeMenuOpen = false"
          >
            <Grid3x3 :size="13" />
            表格
          </button>
          <div v-if="tablePickerOpen" class="pop-menu table-pop">
            <div class="table-pop-row">
              <label>行数</label>
              <input v-model.number="tableRowsPick" type="number" min="1" max="12" />
            </div>
            <div class="table-pop-row">
              <label>列数</label>
              <input v-model.number="tableColsPick" type="number" min="1" max="10" />
            </div>
            <button class="btn btn-ppt btn-xs" style="width: 100%" @click="insertTableConfirm">
              插入 {{ tableRowsPick }}×{{ tableColsPick }} 表格
            </button>
          </div>
        </div>

        <div class="subbar-sep" />

        <div class="ratio-group" title="切换画布比例">
          <button
            class="ratio-btn"
            :class="{ active: isWidescreen }"
            @click="toggleAspectRatio('16:9')"
          >
            16:9
          </button>
          <button
            class="ratio-btn"
            :class="{ active: !isWidescreen }"
            @click="toggleAspectRatio('4:3')"
          >
            4:3
          </button>
        </div>

        <label class="bg-picker" title="当前页背景色">
          <span>背景</span>
          <input
            type="color"
            :value="activeSlideBg"
            @change="updateSlideBg(($event.target as HTMLInputElement).value.toUpperCase())"
          />
        </label>
        <button
          v-if="currentSlide?.background_color"
          class="btn btn-xs"
          title="恢复白色背景"
          @click="updateSlideBg(null)"
        >
          重置
        </button>
        <button
          class="btn btn-xs"
          title="将当前背景色应用到全部幻灯片"
          @click="applyBgToAllSlides"
        >
          应用全部
        </button>
      </template>

      <div class="ppt-nav">
        <button class="btn btn-icon" title="缩小" @click="adjustZoom(-15)">
          <ZoomOut :size="14" />
        </button>
        <button class="btn btn-xs" title="重置为适应窗口" @click="adjustZoom('fit')">
          {{ effectiveZoomLabel }}
        </button>
        <button class="btn btn-icon" title="放大" @click="adjustZoom(15)">
          <ZoomIn :size="14" />
        </button>
        <div class="subbar-sep" />
        <button
          class="btn btn-icon"
          :disabled="current <= 0"
          title="上一页 (←)"
          @click="goTo(current - 1)"
        >
          <ChevronLeft :size="15" />
        </button>
        <span class="ppt-page-indicator">{{ current + 1 }} / {{ draftSlides.length }}</span>
        <button
          class="btn btn-icon"
          :disabled="current >= draftSlides.length - 1"
          title="下一页 (→)"
          @click="goTo(current + 1)"
        >
          <ChevronRight :size="15" />
        </button>
      </div>
    </div>

    <!-- Contextual property bar when a shape is selected in edit mode -->
    <div v-if="mode === 'edit' && selectedShape" class="ppt-prop-bar no-print">
      <template v-if="selectedShape.kind === 'text'">
        <select
          class="prop-select"
          :value="activeFontFamily"
          title="字体"
          @change="setShapeFont(($event.target as HTMLSelectElement).value)"
        >
          <option v-if="isUnlistedPptFont" :value="activeFontRaw">{{ activeFontRaw }}</option>
          <optgroup label="常用办公字体">
            <option v-for="f in PPT_PINNED_FONTS" :key="`p-${f.family}`" :value="f.family">
              {{ f.label }}
            </option>
          </optgroup>
          <optgroup v-if="pptInstalledFonts.length > 0" label="本机已安装字体">
            <option v-for="f in pptInstalledFonts" :key="`sys-${f.family}`" :value="f.family">
              {{ f.label }}
            </option>
          </optgroup>
        </select>

        <button class="btn btn-icon btn-xs" title="减小字号" @click="setShapeFontSize(activeFontSize - 2)">
          <Minus :size="12" />
        </button>
        <select
          class="prop-select size"
          :value="activeFontSize"
          title="字号 (pt)"
          @change="setShapeFontSize(Number(($event.target as HTMLSelectElement).value))"
        >
          <option v-if="!PPT_FONT_SIZES.includes(activeFontSize)" :value="activeFontSize">
            {{ activeFontSize }}
          </option>
          <option v-for="sz in PPT_FONT_SIZES" :key="sz" :value="sz">{{ sz }}</option>
        </select>
        <button class="btn btn-icon btn-xs" title="增大字号" @click="setShapeFontSize(activeFontSize + 2)">
          <Plus :size="12" />
        </button>

        <div class="subbar-sep" />

        <button
          class="btn btn-icon btn-xs"
          :class="{ active: activeBold }"
          title="加粗"
          @click="toggleShapeBold"
        >
          <Bold :size="13" />
        </button>
        <button
          class="btn btn-icon btn-xs"
          :class="{ active: activeItalic }"
          title="斜体"
          @click="toggleShapeItalic"
        >
          <Italic :size="13" />
        </button>
        <button
          class="btn btn-icon btn-xs"
          :class="{ active: activeUnderline }"
          title="下划线"
          @click="toggleShapeUnderline"
        >
          <Underline :size="13" />
        </button>
        <label class="prop-color" title="文字颜色">
          <span>字色</span>
          <input
            type="color"
            :value="activeTextColor"
            @change="setShapeTextColor(($event.target as HTMLInputElement).value.toUpperCase())"
          />
        </label>

        <div class="subbar-sep" />

        <button
          class="btn btn-icon btn-xs"
          :class="{ active: activeAlign === 'left' }"
          title="左对齐"
          @click="setShapeAlign('left')"
        >
          <AlignLeft :size="13" />
        </button>
        <button
          class="btn btn-icon btn-xs"
          :class="{ active: activeAlign === 'center' }"
          title="居中对齐"
          @click="setShapeAlign('center')"
        >
          <AlignCenter :size="13" />
        </button>
        <button
          class="btn btn-icon btn-xs"
          :class="{ active: activeAlign === 'right' }"
          title="右对齐"
          @click="setShapeAlign('right')"
        >
          <AlignRight :size="13" />
        </button>

        <select
          class="prop-select"
          :value="activeAnchor"
          title="垂直对齐"
          @change="
            setShapeAnchor(
              ($event.target as HTMLSelectElement).value as 'top' | 'middle' | 'bottom'
            )
          "
        >
          <option value="top">顶对齐</option>
          <option value="middle">垂直居中</option>
          <option value="bottom">底对齐</option>
        </select>

        <select
          class="prop-select"
          :value="String(Number(activeLineSpacing.toFixed(2)))"
          title="行距"
          @change="setShapeLineSpacing(Number(($event.target as HTMLSelectElement).value))"
        >
          <option value="1">1.0x 行距</option>
          <option value="1.2">1.2x 行距</option>
          <option value="1.5">1.5x 行距</option>
          <option value="2">2.0x 行距</option>
        </select>

        <div class="subbar-sep" />

        <label class="prop-color" title="填充背景色">
          <span>填充</span>
          <input
            type="color"
            :value="activeFillColor"
            @change="setShapeFill(($event.target as HTMLInputElement).value.toUpperCase())"
          />
        </label>
        <button
          v-if="activeHasFill"
          class="btn btn-xs"
          title="设为透明填充"
          @click="setShapeFill(null)"
        >
          无填充
        </button>

        <label class="prop-color" title="边框颜色">
          <span>边框</span>
          <input
            type="color"
            :value="activeBorderColor"
            @change="setShapeBorder(($event.target as HTMLInputElement).value.toUpperCase())"
          />
        </label>
        <select
          class="prop-select"
          :value="activeBorderWidth"
          title="边框线宽"
          @change="
            Number(($event.target as HTMLSelectElement).value) === 0
              ? setShapeBorder(null)
              : setShapeBorder(activeBorderColor, Number(($event.target as HTMLSelectElement).value))
          "
        >
          <option :value="0">无边框</option>
          <option :value="1">1pt</option>
          <option :value="1.5">1.5pt</option>
          <option :value="2">2pt</option>
          <option :value="3">3pt</option>
        </select>
      </template>

      <template v-else-if="selectedShape.kind === 'table'">
        <button class="btn btn-outline btn-xs" @click="modifySelectedTable('addRow')">
          + 增加行
        </button>
        <button
          class="btn btn-outline btn-xs"
          :disabled="selectedShape.table_rows.length <= 1"
          @click="modifySelectedTable('delRow')"
        >
          - 删除行
        </button>
        <button class="btn btn-outline btn-xs" @click="modifySelectedTable('addCol')">
          + 增加列
        </button>
        <button
          class="btn btn-outline btn-xs"
          :disabled="(selectedShape.table_rows[0]?.length ?? 1) <= 1"
          @click="modifySelectedTable('delCol')"
        >
          - 删除列
        </button>
      </template>

      <template v-else>
        <span class="prop-tip">图片元素（拖拽边角可等比缩放，Delete 删除）</span>
      </template>

      <div class="prop-right">
        <button class="btn btn-icon btn-xs" title="置顶" @click="reorderSelectedShape('front')">
          <ArrowUpToLine :size="13" />
        </button>
        <button class="btn btn-icon btn-xs" title="上移一层" @click="reorderSelectedShape('up')">
          <ArrowUp :size="13" />
        </button>
        <button class="btn btn-icon btn-xs" title="下移一层" @click="reorderSelectedShape('down')">
          <ArrowDown :size="13" />
        </button>
        <button class="btn btn-icon btn-xs" title="置底" @click="reorderSelectedShape('back')">
          <ArrowDownToLine :size="13" />
        </button>
        <button class="btn btn-icon btn-xs" title="复制元素 (Ctrl+D)" @click="duplicateSelectedShape">
          <Copy :size="13" />
        </button>
        <button
          class="btn btn-icon btn-xs danger"
          title="删除选中元素 (Delete)"
          @click="deleteSelectedShape"
        >
          <Trash2 :size="13" />
        </button>
      </div>
    </div>

    <div class="ppt-body">
      <!-- Real visual thumbnail rail -->
      <aside ref="thumbsContainerEl" class="ppt-thumbs no-print" aria-label="幻灯片缩略图">
        <div
          v-for="(slide, idx) in draftSlides"
          :key="idx"
          :ref="(el) => setThumbRef(idx, el)"
          class="ppt-thumb-card"
          :class="{
            active: idx === current,
            'drag-over': dragOverSlideIdx === idx && dragSlideIdx !== idx,
          }"
          :draggable="mode === 'edit'"
          @click="goTo(idx)"
          @contextmenu="onThumbContextMenu(idx, $event)"
          @dragstart="onThumbDragStart(idx, $event)"
          @dragover="onThumbDragOver(idx, $event)"
          @drop="onThumbDrop(idx, $event)"
          @dragend="onThumbDragEnd"
        >
          <div class="ppt-thumb-head">
            <span class="ppt-thumb-num">{{ idx + 1 }}</span>
            <div v-if="mode === 'edit'" class="ppt-thumb-ops" @click.stop>
              <button
                class="thumb-op-btn"
                :disabled="idx === 0"
                title="上移一页"
                @click="moveSlide(idx, idx - 1)"
              >
                <ArrowUp :size="11" />
              </button>
              <button
                class="thumb-op-btn"
                :disabled="idx === draftSlides.length - 1"
                title="下移一页"
                @click="moveSlide(idx, idx + 1)"
              >
                <ArrowDown :size="11" />
              </button>
              <button class="thumb-op-btn" title="复制页" @click="duplicateSlide(idx)">
                <Copy :size="11" />
              </button>
              <button
                class="thumb-op-btn danger"
                :disabled="draftSlides.length <= 1"
                title="删除页"
                @click="deleteSlide(idx)"
              >
                <Trash2 :size="11" />
              </button>
            </div>
          </div>

          <div class="ppt-thumb-frame" :style="{ aspectRatio: String(slideRatio) }">
            <PptSlideRenderer
              v-if="visibleThumbIndices.has(idx) || idx === current"
              :slide="slide"
              :slide-width-emu="draftWidthEmu"
              :slide-height-emu="draftHeightEmu"
            />
            <div v-else class="ppt-thumb-placeholder">第 {{ idx + 1 }} 页</div>
          </div>
        </div>

        <button
          v-if="mode === 'edit'"
          class="ppt-thumb-add"
          @click="addSlideWithLayout('title_body')"
        >
          <Plus :size="14" />
          新建幻灯片
        </button>
      </aside>

      <!-- Center stage + speaker notes -->
      <div class="ppt-main-col screen-only">
        <div
          ref="stageScrollEl"
          class="ppt-stage-wrap"
          @click="mode === 'edit' && onStageBackgroundClick()"
          @contextmenu.self="onStageContextMenu"
        >
          <div
            ref="stageFrameEl"
            class="ppt-slide-frame"
            :style="{ width: `${stageWidthPx}px` }"
            @click.stop="mode === 'view' && goTo(current + 1)"
            :title="mode === 'view' ? '点击进入下一页' : undefined"
          >
            <PptSlideRenderer
              v-if="currentSlide"
              :slide="currentSlide"
              :slide-width-emu="draftWidthEmu"
              :slide-height-emu="draftHeightEmu"
              :interactive="mode === 'edit'"
              :selected-shape-index="selectedShapeIdx"
              :editing-shape-index="editingShapeIdx"
              :align-guides="alignGuides"
              @select-shape="(i) => (selectedShapeIdx = i)"
              @start-drag="startDrag"
              @start-resize="startResize"
              @enter-text-edit="enterTextEdit"
              @update-shape-text="updateShapeText"
              @commit-text-edit="commitPendingTextEdit"
              @update-table-cell="updateTableCell"
              @commit-table-cell="commitPendingTextEdit"
              @stage-background-click="onStageBackgroundClick"
              @shape-contextmenu="onShapeContextMenu"
              @stage-contextmenu="onStageContextMenu"
            />
          </div>

          <p v-if="mode === 'view'" class="ppt-fidelity-note no-print">
            {{
              data.is_liteoffice_native
                ? "点击画面可翻页，按 F5 从头放映，或切换上方“编辑”修改内容。"
                : "外部演示文稿为近似还原（母版、主题特效与动画不还原），可按 F5 放映或切换“编辑”。"
            }}
          </p>
        </div>

        <!-- Speaker notes bar -->
        <div
          v-if="mode === 'edit' || currentSlide?.notes"
          class="ppt-notes-bar no-print"
          :class="{ expanded: notesExpanded }"
        >
          <div class="ppt-notes-head">
            <span class="ppt-notes-label">
              <StickyNote :size="13" />
              演讲者备注（第 {{ current + 1 }} 页）
            </span>
            <button
              v-if="mode === 'edit'"
              class="btn btn-xs"
              @click="notesExpanded = !notesExpanded"
            >
              {{ notesExpanded ? "收起" : "展开" }}
            </button>
          </div>
          <textarea
            v-if="mode === 'edit'"
            class="ppt-notes-editor"
            :rows="notesExpanded ? 4 : 2"
            :value="currentSlide?.notes || ''"
            placeholder="在此输入本页演讲者备注..."
            @focus="onNotesFocus"
            @input="onNotesInput(($event.target as HTMLTextAreaElement).value)"
            @blur="onNotesBlur"
            @keydown.stop
          />
          <div v-else class="ppt-notes-readonly">{{ currentSlide?.notes }}</div>
        </div>
      </div>
    </div>

    <!-- Hidden browser fallback image picker -->
    <input
      ref="browserImageInputEl"
      type="file"
      accept="image/png,image/jpeg,image/gif,image/bmp,image/webp"
      style="display: none"
      @change="onBrowserImageSelected"
    />

    <!-- Fullscreen slideshow overlay -->
    <PptSlideshowOverlay
      v-if="slideshowOpen"
      :slides="draftSlides"
      :slide-width-emu="draftWidthEmu"
      :slide-height-emu="draftHeightEmu"
      :start-index="slideshowStartIndex"
      :title="data.file_name"
      @exit="exitSlideshow"
    />

    <!-- Print surface: always renders latest draft slides -->
    <div v-if="printArmed" class="ppt-print print-only" aria-hidden="true">
      <div
        v-for="(slide, idx) in filteredPrintSlides"
        :key="`print-${idx}`"
        class="ppt-slide-print"
      >
        <PptSlideRenderer
          :slide="slide"
          :slide-width-emu="draftWidthEmu"
          :slide-height-emu="draftHeightEmu"
        />
        <div
          v-if="printConfig?.pptIncludeNotes && slide.notes"
          class="ppt-slide-print-notes"
        >
          <strong>演讲者备注：</strong>{{ slide.notes }}
        </div>
      </div>
    </div>

    <ContextMenu
      :open="pptCtxMenu.open"
      :x="pptCtxMenu.x"
      :y="pptCtxMenu.y"
      :items="pptCtxMenu.items"
      @close="pptCtxMenu.open = false"
    />
  </div>
</template>

<style scoped>
.ppt-workspace {
  display: flex;
  flex-direction: column;
  height: 100%;
  outline: none;
  min-height: 0;
}

.ppt-subbar {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 6px;
  padding: 6px 12px;
  background: var(--bg-surface, #ffffff);
  border-bottom: 1px solid var(--border, #e5e7eb);
  flex-shrink: 0;
}

.ppt-subbar-title {
  font-weight: 600;
  max-width: 180px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.mode-switch {
  display: inline-flex;
  padding: 2px;
  background: var(--bg-subtle, #f8fafc);
  border: 1px solid var(--border, #e5e7eb);
  border-radius: 7px;
  gap: 2px;
}

.mode-btn {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 24px;
  padding: 0 9px;
  border: none;
  border-radius: 5px;
  background: transparent;
  color: var(--text-secondary, #475569);
  font-size: 12px;
  font-weight: 500;
}

.mode-btn.active {
  background: var(--bg-surface, #ffffff);
  color: var(--accent-ppt, #c2410c);
  box-shadow: 0 1px 2px rgba(15, 23, 42, 0.08);
  font-weight: 600;
}

.btn-ppt {
  background: var(--accent-ppt, #c2410c);
  color: #ffffff;
  height: 26px;
  padding: 0 10px;
  font-size: 12px;
}

.btn-ppt:hover:not(:disabled) {
  background: #9a3412;
}

.btn-xs {
  height: 26px;
  padding: 0 8px;
  font-size: 12px;
}

.subbar-sep {
  width: 1px;
  height: 18px;
  background: var(--border, #e5e7eb);
  margin: 0 2px;
}

.dropdown-wrap {
  position: relative;
}

.pop-menu {
  position: absolute;
  top: calc(100% + 4px);
  left: 0;
  z-index: 40;
  min-width: 148px;
  padding: 4px;
  border-radius: 8px;
  background: var(--bg-surface, #ffffff);
  border: 1px solid var(--border-strong, #cbd5e1);
  box-shadow: var(--shadow-md);
  display: flex;
  flex-direction: column;
  gap: 2px;
}

.pop-item {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 6px 9px;
  border: none;
  border-radius: 5px;
  background: transparent;
  text-align: left;
  font-size: 12px;
  color: var(--text-primary, #0f172a);
}

.pop-item:hover {
  background: var(--accent-ppt-soft, #fff7ed);
  color: var(--accent-ppt, #c2410c);
}

.table-pop {
  padding: 10px;
  gap: 8px;
  min-width: 168px;
}

.table-pop-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-size: 12px;
}

.table-pop-row input {
  width: 64px;
  height: 24px;
  padding: 0 6px;
  border: 1px solid var(--border-strong, #cbd5e1);
  border-radius: 4px;
}

.ratio-group {
  display: inline-flex;
  border: 1px solid var(--border, #e5e7eb);
  border-radius: 5px;
  overflow: hidden;
}

.ratio-btn {
  height: 24px;
  padding: 0 7px;
  border: none;
  background: transparent;
  font-size: 11.5px;
  color: var(--text-secondary, #475569);
}

.ratio-btn.active {
  background: var(--accent-ppt-soft, #fff7ed);
  color: var(--accent-ppt, #c2410c);
  font-weight: 600;
}

.bg-picker,
.prop-color {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  font-size: 12px;
  color: var(--text-secondary, #475569);
  cursor: pointer;
}

.bg-picker input,
.prop-color input {
  width: 22px;
  height: 22px;
  padding: 0;
  border: 1px solid var(--border-strong, #cbd5e1);
  border-radius: 4px;
  background: transparent;
  cursor: pointer;
}

.ppt-nav {
  margin-left: auto;
  display: flex;
  align-items: center;
  gap: 4px;
}

.ppt-page-indicator {
  font-variant-numeric: tabular-nums;
  min-width: 54px;
  text-align: center;
  font-size: 12px;
}

.ppt-prop-bar {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 5px;
  padding: 5px 12px;
  background: var(--bg-subtle, #f8fafc);
  border-bottom: 1px solid var(--border, #e5e7eb);
  flex-shrink: 0;
}

.prop-select {
  height: 24px;
  padding: 0 6px;
  border: 1px solid var(--border-strong, #cbd5e1);
  border-radius: 4px;
  background: var(--bg-surface, #ffffff);
  font-size: 12px;
}

.prop-select.size {
  width: 54px;
}

.prop-tip {
  font-size: 12px;
  color: var(--text-muted, #64748b);
}

.prop-right {
  margin-left: auto;
  display: flex;
  align-items: center;
  gap: 3px;
}

.btn.danger:hover:not(:disabled) {
  background: var(--accent-danger-soft, #fef2f2);
  color: var(--accent-danger, #dc2626);
}

.ppt-body {
  flex: 1;
  display: flex;
  min-height: 0;
}

.ppt-thumbs {
  width: 196px;
  flex-shrink: 0;
  overflow-y: auto;
  padding: 10px 8px;
  display: flex;
  flex-direction: column;
  gap: 8px;
  background: var(--bg-subtle, #f8fafc);
  border-right: 1px solid var(--border, #e5e7eb);
}

.ppt-thumb-card {
  display: flex;
  flex-direction: column;
  gap: 4px;
  padding: 6px;
  border-radius: 8px;
  border: 1.5px solid transparent;
  background: var(--bg-surface, #ffffff);
  cursor: pointer;
  transition: border-color 140ms ease, background 140ms ease;
}

.ppt-thumb-card:hover {
  border-color: var(--border-strong, #cbd5e1);
}

.ppt-thumb-card.active {
  border-color: var(--accent-ppt, #c2410c);
  background: var(--accent-ppt-soft, #fff7ed);
}

.ppt-thumb-card.drag-over {
  border-top: 2px solid var(--accent-ppt, #c2410c);
}

.ppt-thumb-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  min-height: 18px;
}

.ppt-thumb-num {
  font-size: 11px;
  font-weight: 700;
  color: var(--accent-ppt, #c2410c);
}

.ppt-thumb-ops {
  display: flex;
  align-items: center;
  gap: 2px;
  opacity: 0;
  transition: opacity 120ms ease;
}

.ppt-thumb-card:hover .ppt-thumb-ops,
.ppt-thumb-card.active .ppt-thumb-ops {
  opacity: 1;
}

.thumb-op-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 18px;
  height: 18px;
  padding: 0;
  border: none;
  border-radius: 4px;
  background: transparent;
  color: var(--text-secondary, #475569);
}

.thumb-op-btn:hover:not(:disabled) {
  background: rgba(15, 23, 42, 0.08);
  color: var(--text-primary, #0f172a);
}

.thumb-op-btn.danger:hover:not(:disabled) {
  background: var(--accent-danger-soft, #fef2f2);
  color: var(--accent-danger, #dc2626);
}

.ppt-thumb-frame {
  width: 100%;
  border: 1px solid var(--border, #e5e7eb);
  border-radius: 4px;
  overflow: hidden;
  background: #ffffff;
  pointer-events: none;
}

.ppt-thumb-placeholder {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 11px;
  color: var(--text-muted, #64748b);
}

.ppt-thumb-add {
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 6px;
  height: 32px;
  border: 1px dashed var(--border-strong, #cbd5e1);
  border-radius: 7px;
  background: transparent;
  color: var(--text-secondary, #475569);
  font-size: 12px;
  flex-shrink: 0;
}

.ppt-thumb-add:hover {
  border-color: var(--accent-ppt, #c2410c);
  color: var(--accent-ppt, #c2410c);
  background: var(--accent-ppt-soft, #fff7ed);
}

.ppt-main-col {
  flex: 1;
  min-width: 0;
  min-height: 0;
  display: flex;
  flex-direction: column;
}

.ppt-stage-wrap {
  flex: 1;
  overflow: auto;
  padding: 20px;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: flex-start;
  gap: 12px;
  background: var(--bg-app, #f3f5f8);
}

.ppt-slide-frame {
  box-shadow: 0 4px 20px rgba(15, 23, 42, 0.14);
  flex-shrink: 0;
}

.ppt-fidelity-note {
  margin: 0;
  font-size: 12px;
  color: var(--text-muted, #64748b);
}

.ppt-notes-bar {
  border-top: 1px solid var(--border, #e5e7eb);
  background: var(--bg-surface, #ffffff);
  padding: 6px 14px 8px;
  flex-shrink: 0;
}

.ppt-notes-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-bottom: 4px;
}

.ppt-notes-label {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  font-size: 11.5px;
  font-weight: 600;
  color: var(--text-secondary, #475569);
}

.ppt-notes-editor {
  width: 100%;
  border: 1px solid var(--border, #e5e7eb);
  border-radius: 6px;
  padding: 6px 8px;
  resize: vertical;
  font-size: 12.5px;
  background: var(--bg-subtle, #f8fafc);
}

.ppt-notes-editor:focus {
  outline: none;
  border-color: var(--accent-ppt, #c2410c);
  background: #ffffff;
}

.ppt-notes-readonly {
  font-size: 12.5px;
  color: var(--text-primary, #0f172a);
  white-space: pre-wrap;
  max-height: 72px;
  overflow-y: auto;
}
</style>
