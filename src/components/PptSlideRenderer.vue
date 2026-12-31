<script setup lang="ts">
import { computed, nextTick, ref, watch } from "vue";
import type { PptParagraph, PptRun, PptShape, PptSlide } from "../api/office";

export type ResizeHandle = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w";

const props = withDefaults(
  defineProps<{
    slide: PptSlide;
    slideWidthEmu: number;
    slideHeightEmu: number;
    interactive?: boolean;
    selectedShapeIndex?: number | null;
    editingShapeIndex?: number | null;
    alignGuides?: { v?: number | null; h?: number | null };
  }>(),
  {
    interactive: false,
    selectedShapeIndex: null,
    editingShapeIndex: null,
  }
);

const emit = defineEmits<{
  (e: "select-shape", index: number): void;
  (e: "start-drag", index: number, ev: MouseEvent): void;
  (e: "start-resize", index: number, handle: ResizeHandle, ev: MouseEvent): void;
  (e: "enter-text-edit", index: number): void;
  (e: "update-shape-text", index: number, text: string): void;
  (e: "commit-text-edit", index: number): void;
  (e: "update-table-cell", index: number, row: number, col: number, value: string): void;
  (e: "commit-table-cell", index: number): void;
  (e: "stage-background-click", ev: MouseEvent): void;
  (e: "shape-contextmenu", index: number, ev: MouseEvent): void;
  (e: "stage-contextmenu", ev: MouseEvent): void;
}>();

const RESIZE_HANDLES: ResizeHandle[] = ["nw", "n", "ne", "e", "se", "s", "sw", "w"];

const slideRatio = computed(() => {
  const ratio =
    props.slideHeightEmu > 0 ? props.slideWidthEmu / props.slideHeightEmu : 16 / 9;
  return Number.isFinite(ratio) ? Math.min(Math.max(ratio, 0.25), 4) : 16 / 9;
});

/** Reference slide width in points (EMU / 12700) for font scaling. */
const slideWidthPt = computed(() => {
  const pt = props.slideWidthEmu / 12700;
  return Number.isFinite(pt) && pt > 0 ? Math.min(Math.max(pt, 100), 4000) : 960;
});

function fontCqw(pt: number): string {
  const clamped = Number.isFinite(pt) ? Math.min(Math.max(pt, 4), 200) : 18;
  return `${((clamped / slideWidthPt.value) * 100).toFixed(4)}cqw`;
}

function clampFrac(v: number, lo: number, hi: number): number {
  return Number.isFinite(v) ? Math.min(Math.max(v, lo), hi) : 0;
}

function shapeStyle(shape: PptShape, isSelected: boolean): Record<string, string> {
  const radius =
    shape.shape_preset === "ellipse"
      ? "50%"
      : shape.shape_preset === "roundRect"
        ? "1.6cqw"
        : "0";
  const border =
    shape.border_color && (shape.border_width_pt ?? 1) > 0
      ? `${fontCqw(shape.border_width_pt ?? 1)} solid ${shape.border_color}`
      : "none";
  return {
    left: `${clampFrac(shape.x, -1, 2) * 100}%`,
    top: `${clampFrac(shape.y, -1, 2) * 100}%`,
    width: `${clampFrac(shape.w, 0, 3) * 100}%`,
    height: `${clampFrac(shape.h, 0, 3) * 100}%`,
    background: shape.fill_color || "transparent",
    border,
    borderRadius: radius,
    boxSizing: "border-box",
    overflow: shape.kind === "text" || isSelected ? "visible" : "hidden",
  };
}

function textStyle(shape: PptShape): Record<string, string> {
  const insetX = (v?: number | null) => `${clampFrac(v ?? 0, 0, 0.25) * 100}cqw`;
  const insetY = (v?: number | null) =>
    `${((clampFrac(v ?? 0, 0, 0.25) / slideRatio.value) * 100).toFixed(4)}cqw`;
  return {
    paddingLeft: insetX(shape.inset_l),
    paddingRight: insetX(shape.inset_r),
    paddingTop: insetY(shape.inset_t),
    paddingBottom: insetY(shape.inset_b),
    justifyContent:
      shape.anchor === "middle"
        ? "center"
        : shape.anchor === "bottom"
          ? "flex-end"
          : "flex-start",
  };
}

const FONT_ALIASES: Record<string, string[]> = {
  simsun: ["SimSun", "宋体", "NSimSun", "新宋体", "STSong", "华文宋体"],
  宋体: ["SimSun", "宋体", "NSimSun", "新宋体", "STSong", "华文宋体"],
  nsimsun: ["NSimSun", "新宋体", "SimSun", "宋体", "STSong"],
  新宋体: ["NSimSun", "新宋体", "SimSun", "宋体", "STSong"],
  simhei: ["SimHei", "黑体", "STHeiti", "华文黑体"],
  黑体: ["SimHei", "黑体", "STHeiti", "华文黑体"],
  "microsoft yahei": ["Microsoft YaHei", "微软雅黑", "DengXian", "等线"],
  微软雅黑: ["Microsoft YaHei", "微软雅黑", "DengXian", "等线"],
  dengxian: ["DengXian", "等线", "Microsoft YaHei", "微软雅黑"],
  等线: ["DengXian", "等线", "Microsoft YaHei", "微软雅黑"],
  kaiti: ["KaiTi", "楷体", "STKaiti", "华文楷体"],
  楷体: ["KaiTi", "楷体", "STKaiti", "华文楷体"],
  fangsong: ["FangSong", "仿宋", "STFangsong", "华文仿宋"],
  仿宋: ["FangSong", "仿宋", "STFangsong", "华文仿宋"],
};

const SERIF_FONTS = new Set([
  "simsun", "宋体", "nsimsun", "新宋体", "stsong", "华文宋体",
  "kaiti", "楷体", "stkaiti", "华文楷体",
  "fangsong", "仿宋", "stfangsong", "华文仿宋",
  "times new roman", "times", "georgia", "garamond", "cambria",
  "book antiqua", "palatino linotype", "century schoolbook",
]);

function fontFamilyStack(latin?: string | null, eastAsian?: string | null): string {
  const names: string[] = [];
  let serif = false;
  for (const raw of [latin, eastAsian]) {
    const name = (raw || "").trim().replace(/["';{}<>\\]/g, "");
    if (!name) continue;
    const key = name.toLowerCase();
    if (SERIF_FONTS.has(key)) serif = true;
    for (const alias of FONT_ALIASES[key] || [name]) {
      if (!names.includes(alias)) names.push(alias);
    }
  }
  if (names.length === 0) return "inherit";
  const quoted = names.map((n) => `"${n}"`).join(", ");
  return `${quoted}, ${serif ? "serif" : "sans-serif"}`;
}

function runStyle(run: PptRun): Record<string, string> {
  return {
    fontWeight: run.bold ? "700" : "400",
    fontStyle: run.italic ? "italic" : "normal",
    textDecoration: run.underline ? "underline" : "none",
    fontSize: fontCqw(run.font_size ?? 18),
    color: run.color || "inherit",
    fontFamily: fontFamilyStack(run.latin_font, run.east_asian_font),
  };
}

function paraStyle(shape: PptShape, para: PptParagraph): Record<string, string> {
  const level = Number.isFinite(para.level) ? Math.min(Math.max(para.level, 0), 8) : 0;
  const spacing = para.line_spacing;
  return {
    textAlign: para.align || "left",
    paddingLeft: `calc(${fontCqw(18)} * ${level * 1.2})`,
    fontSize: fontCqw(18),
    lineHeight:
      spacing && Number.isFinite(spacing)
        ? String(Math.min(Math.max(spacing, 0.5), 3))
        : "1.2",
    marginTop: para.space_before_pt ? fontCqw(para.space_before_pt) : "0",
    marginBottom: para.space_after_pt ? fontCqw(para.space_after_pt) : "0",
    whiteSpace: shape.wrap_none ? "nowrap" : "pre-wrap",
  };
}

function shapePlainText(shape: PptShape): string {
  return shape.paragraphs
    .map((p) => p.runs.map((r) => r.text).join(""))
    .join("\n");
}

function editorStyle(shape: PptShape): Record<string, string> {
  const firstPara = shape.paragraphs[0];
  const firstRun = firstPara?.runs[0];
  const spacing = firstPara?.line_spacing;
  return {
    fontWeight: firstRun?.bold ? "700" : "400",
    fontStyle: firstRun?.italic ? "italic" : "normal",
    textDecoration: firstRun?.underline ? "underline" : "none",
    fontSize: fontCqw(firstRun?.font_size ?? 18),
    color: firstRun?.color || "#0f172a",
    fontFamily: fontFamilyStack(firstRun?.latin_font, firstRun?.east_asian_font),
    textAlign: (firstPara?.align as "left" | "center" | "right" | "justify") || "left",
    lineHeight:
      spacing && Number.isFinite(spacing)
        ? String(Math.min(Math.max(spacing, 0.5), 3))
        : "1.2",
  };
}

const textareaEl = ref<HTMLTextAreaElement | null>(null);
watch(
  () => props.editingShapeIndex,
  async (idx) => {
    if (idx !== null && idx !== undefined && props.interactive) {
      await nextTick();
      const el = Array.isArray(textareaEl.value) ? textareaEl.value[0] : textareaEl.value;
      if (el) {
        el.focus();
        el.select();
      }
    }
  }
);

function onTextareaKeydown(sIdx: number, e: KeyboardEvent) {
  if (e.key === "Escape") {
    e.preventDefault();
    e.stopPropagation();
    emit("commit-text-edit", sIdx);
    return;
  }
  e.stopPropagation();
}
</script>

<template>
  <div
    class="ppt-slide-surface"
    :style="{
      aspectRatio: String(slideRatio),
      background: slide.background_color || '#ffffff',
    }"
    @click="interactive && emit('stage-background-click', $event)"
    @contextmenu="emit('stage-contextmenu', $event)"
  >
    <div
      v-for="(shape, sIdx) in slide.shapes"
      :key="sIdx"
      class="ppt-shape"
      :class="{
        interactive,
        selected: interactive && selectedShapeIndex === sIdx,
        editing: interactive && editingShapeIndex === sIdx,
      }"
      :style="shapeStyle(shape, interactive && selectedShapeIndex === sIdx)"
      @mousedown="interactive && emit('start-drag', sIdx, $event)"
      @click.stop="interactive && emit('select-shape', sIdx)"
      @dblclick.stop="interactive && shape.kind === 'text' && emit('enter-text-edit', sIdx)"
      @contextmenu.stop="emit('shape-contextmenu', sIdx, $event)"
    >
      <img
        v-if="shape.kind === 'image' && shape.image_data_uri"
        :src="shape.image_data_uri"
        class="ppt-shape-img"
        alt=""
        draggable="false"
        decoding="async"
      />
      <table v-else-if="shape.kind === 'table'" class="ppt-table">
        <tbody>
          <tr
            v-for="(row, rIdx) in shape.table_rows"
            :key="rIdx"
            :class="{ header: rIdx === 0 }"
            :style="{ height: `${100 / Math.max(shape.table_rows.length, 1)}%` }"
          >
            <td v-for="(cell, cIdx) in row" :key="cIdx">
              <textarea
                v-if="interactive && selectedShapeIndex === sIdx"
                class="ppt-table-cell-input"
                :value="cell"
                rows="1"
                @mousedown.stop
                @click.stop
                @input="
                  emit(
                    'update-table-cell',
                    sIdx,
                    rIdx,
                    cIdx,
                    ($event.target as HTMLTextAreaElement).value
                  )
                "
                @blur="emit('commit-table-cell', sIdx)"
                @keydown.stop
              />
              <template v-else>{{ cell }}</template>
            </td>
          </tr>
        </tbody>
      </table>
      <div v-else class="ppt-shape-text" :style="textStyle(shape)">
        <textarea
          v-if="interactive && editingShapeIndex === sIdx"
          ref="textareaEl"
          class="ppt-inline-textarea"
          :style="editorStyle(shape)"
          :value="shapePlainText(shape)"
          placeholder="输入文本..."
          @mousedown.stop
          @click.stop
          @input="
            emit('update-shape-text', sIdx, ($event.target as HTMLTextAreaElement).value)
          "
          @blur="emit('commit-text-edit', sIdx)"
          @keydown="onTextareaKeydown(sIdx, $event)"
        />
        <template v-else>
          <p
            v-for="(para, pIdx) in shape.paragraphs"
            :key="pIdx"
            :style="paraStyle(shape, para)"
          >
            <span v-for="(run, rIdx) in para.runs" :key="rIdx" :style="runStyle(run)">{{
              run.text
            }}</span>
          </p>
        </template>
      </div>

      <!-- 8-point selection frame & resize handles -->
      <div
        v-if="interactive && selectedShapeIndex === sIdx && editingShapeIndex !== sIdx"
        class="ppt-selection-box"
      >
        <div
          v-if="shape.kind === 'table'"
          class="ppt-table-drag-bar"
          title="拖动移动表格"
          @mousedown.stop="emit('start-drag', sIdx, $event)"
        >
          ⋮⋮ 拖动表格
        </div>
        <span
          v-for="handle in RESIZE_HANDLES"
          :key="handle"
          class="ppt-resize-handle"
          :class="`h-${handle}`"
          @mousedown.stop="emit('start-resize', sIdx, handle, $event)"
        />
      </div>
    </div>

    <!-- Lightweight center snap guides -->
    <div
      v-if="interactive && alignGuides?.v !== null && alignGuides?.v !== undefined"
      class="ppt-guide-v"
      :style="{ left: `${alignGuides.v * 100}%` }"
    />
    <div
      v-if="interactive && alignGuides?.h !== null && alignGuides?.h !== undefined"
      class="ppt-guide-h"
      :style="{ top: `${alignGuides.h * 100}%` }"
    />
  </div>
</template>

<style scoped>
.ppt-slide-surface {
  position: relative;
  container-type: inline-size;
  width: 100%;
  overflow: hidden;
  user-select: none;
}

.ppt-shape {
  position: absolute;
}

.ppt-shape.interactive {
  cursor: move;
}

.ppt-shape.interactive:hover {
  outline: 1px dashed rgba(194, 65, 12, 0.45);
}

.ppt-shape.editing {
  cursor: text;
}

.ppt-shape-text {
  height: 100%;
  box-sizing: border-box;
  display: flex;
  flex-direction: column;
}

.ppt-shape-text p {
  margin: 0;
  line-height: 1.2;
  white-space: pre-wrap;
  word-break: break-word;
}

.ppt-inline-textarea {
  width: 100%;
  height: 100%;
  resize: none;
  border: none;
  outline: none;
  background: transparent;
  padding: 0;
  margin: 0;
  overflow: hidden;
}

.ppt-shape-img {
  width: 100%;
  height: 100%;
  object-fit: contain;
  pointer-events: none;
}

.ppt-table {
  border-collapse: collapse;
  width: 100%;
  height: 100%;
  table-layout: fixed;
  font-size: 1.35cqw;
  background: #ffffff;
}

.ppt-table tr.header td {
  background: #f1f5f9;
  font-weight: 600;
}

.ppt-table td {
  border: 1px solid #cbd5e1;
  padding: 0.4cqw 0.7cqw;
  white-space: pre-wrap;
  word-break: break-word;
  vertical-align: middle;
}

.ppt-table-cell-input {
  width: 100%;
  height: 100%;
  min-height: 1.6em;
  border: none;
  outline: none;
  background: transparent;
  resize: none;
  padding: 0;
  font: inherit;
  color: inherit;
  text-align: inherit;
}

.ppt-selection-box {
  position: absolute;
  inset: -1px;
  border: 1.5px solid var(--accent-ppt, #c2410c);
  pointer-events: none;
  z-index: 4;
}

.ppt-table-drag-bar {
  position: absolute;
  left: 0;
  top: -20px;
  height: 18px;
  padding: 0 7px;
  border-radius: 4px 4px 0 0;
  background: var(--accent-ppt, #c2410c);
  color: #ffffff;
  font-size: 11px;
  line-height: 18px;
  cursor: move;
  pointer-events: auto;
  white-space: nowrap;
}

.ppt-resize-handle {
  position: absolute;
  width: 8px;
  height: 8px;
  background: #ffffff;
  border: 1.5px solid var(--accent-ppt, #c2410c);
  border-radius: 2px;
  pointer-events: auto;
}

.ppt-resize-handle.h-nw {
  top: -4px;
  left: -4px;
  cursor: nwse-resize;
}
.ppt-resize-handle.h-n {
  top: -4px;
  left: 50%;
  transform: translateX(-50%);
  cursor: ns-resize;
}
.ppt-resize-handle.h-ne {
  top: -4px;
  right: -4px;
  cursor: nesw-resize;
}
.ppt-resize-handle.h-e {
  top: 50%;
  right: -4px;
  transform: translateY(-50%);
  cursor: ew-resize;
}
.ppt-resize-handle.h-se {
  bottom: -4px;
  right: -4px;
  cursor: nwse-resize;
}
.ppt-resize-handle.h-s {
  bottom: -4px;
  left: 50%;
  transform: translateX(-50%);
  cursor: ns-resize;
}
.ppt-resize-handle.h-sw {
  bottom: -4px;
  left: -4px;
  cursor: nesw-resize;
}
.ppt-resize-handle.h-w {
  top: 50%;
  left: -4px;
  transform: translateY(-50%);
  cursor: ew-resize;
}

.ppt-guide-v {
  position: absolute;
  top: 0;
  bottom: 0;
  width: 1px;
  border-left: 1px dashed #ea580c;
  pointer-events: none;
  z-index: 10;
}

.ppt-guide-h {
  position: absolute;
  left: 0;
  right: 0;
  height: 1px;
  border-top: 1px dashed #ea580c;
  pointer-events: none;
  z-index: 10;
}
</style>
