<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, watch } from "vue";
import { ChevronLeft, ChevronRight, Presentation } from "lucide-vue-next";
import type { PptDocumentData, PptShape } from "../api/office";

const props = defineProps<{
  data: PptDocumentData;
}>();

const emit = defineEmits<{
  (e: "update-stats", stats: string): void;
  (e: "notice", text: string): void;
}>();

const current = ref(0);

const slideRatio = computed(() => {
  const ratio =
    props.data.slide_height_emu > 0
      ? props.data.slide_width_emu / props.data.slide_height_emu
      : 16 / 9;
  return Number.isFinite(ratio) ? Math.min(Math.max(ratio, 0.25), 4) : 16 / 9;
});

/** Reference slide width in points (EMU / 12700) for font scaling. */
const slideWidthPt = computed(() => {
  const pt = props.data.slide_width_emu / 12700;
  return Number.isFinite(pt) && pt > 0 ? Math.min(Math.max(pt, 100), 4000) : 960;
});

/**
 * Font size as container-query units: 100cqw is the slide's own width
 * (screen stage or printed page alike), so text scales with whichever
 * surface renders it. The old px-from-stage-width sizing overflowed
 * and clipped on paper whenever print width differed from the screen.
 */
function fontCqw(pt: number): string {
  const clamped = Number.isFinite(pt) ? Math.min(Math.max(pt, 4), 200) : 18;
  return `${((clamped / slideWidthPt.value) * 100).toFixed(4)}cqw`;
}

const currentSlide = computed(() => props.data.slides[current.value]);

function goTo(idx: number) {
  current.value = Math.min(Math.max(idx, 0), props.data.slides.length - 1);
}

function clampFrac(v: number, lo: number, hi: number): number {
  return Number.isFinite(v) ? Math.min(Math.max(v, lo), hi) : 0;
}

function shapeStyle(shape: PptShape): Record<string, string> {
  return {
    left: `${clampFrac(shape.x, -1, 2) * 100}%`,
    top: `${clampFrac(shape.y, -1, 2) * 100}%`,
    width: `${clampFrac(shape.w, 0, 3) * 100}%`,
    height: `${clampFrac(shape.h, 0, 3) * 100}%`,
    background: shape.fill_color || "transparent",
  };
}

/** Run font size (pt on the original slide) in slide-relative units. */
function runStyle(run: { bold: boolean; italic: boolean; font_size?: number | null; color?: string | null }): Record<string, string> {
  return {
    fontWeight: run.bold ? "700" : "400",
    fontStyle: run.italic ? "italic" : "normal",
    fontSize: fontCqw(run.font_size ?? 18),
    color: run.color || "inherit",
  };
}

function paraStyle(para: { align?: string | null; level: number }): Record<string, string> {
  const level = Number.isFinite(para.level) ? Math.min(Math.max(para.level, 0), 8) : 0;
  return {
    textAlign: para.align || "left",
    // Indent in cqw too (1.2em at the 18pt base size), not fixed px.
    paddingLeft: `calc(${fontCqw(18)} * ${level * 1.2})`,
    // Base size so paragraph margins (em) scale with the slide.
    fontSize: fontCqw(18),
  };
}

/** Thumbnail label per slide, computed once (not on every render). */
const thumbTexts = computed(() =>
  props.data.slides.map((slide) => {
    let text = "";
    outer: for (const shape of slide.shapes) {
      for (const para of shape.paragraphs) {
        for (const run of para.runs) {
          text += `${run.text} `;
          if (text.length >= 60) break outer;
        }
      }
    }
    return text.trim().slice(0, 60) || "（无文字）";
  })
);

/**
 * The all-slides print surface is only mounted while printing. A large
 * deck otherwise pays for a second full DOM (plus image decodes) on
 * every open. beforeprint fires for both the app print flow
 * (window.print) and Ctrl+P; Vue flushes the mount in a microtask
 * before the print rendering is produced.
 */
const printArmed = ref(false);
let printMedia: MediaQueryList | null = null;
function armPrint() {
  printArmed.value = true;
}
function disarmPrint() {
  printArmed.value = false;
}
function onPrintMediaChange(e: MediaQueryListEvent) {
  printArmed.value = e.matches;
}
onMounted(() => {
  window.addEventListener("beforeprint", armPrint);
  window.addEventListener("afterprint", disarmPrint);
  printMedia = window.matchMedia("print");
  printMedia.addEventListener("change", onPrintMediaChange);
  emitStats();
});
onBeforeUnmount(() => {
  window.removeEventListener("beforeprint", armPrint);
  window.removeEventListener("afterprint", disarmPrint);
  printMedia?.removeEventListener("change", onPrintMediaChange);
});

function emitStats() {
  emit(
    "update-stats",
    `演示文稿 · 共 ${props.data.slides.length} 页 · 第 ${current.value + 1} 页（只读）`
  );
}
watch(current, emitStats);

function onKeydown(e: KeyboardEvent) {
  if (e.key === "ArrowRight" || e.key === "PageDown" || e.key === " ") {
    e.preventDefault();
    goTo(current.value + 1);
  } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
    e.preventDefault();
    goTo(current.value - 1);
  }
}
</script>

<template>
  <div class="ppt-workspace" tabindex="0" @keydown="onKeydown">
    <div v-if="data.notice" class="notice-banner no-print">{{ data.notice }}</div>

    <div class="ppt-subbar no-print">
      <Presentation :size="15" style="color: var(--accent-ppt)" />
      <span class="ppt-subbar-title">{{ data.file_name }}</span>
      <span class="ppt-readonly-badge">只读查看 · 可打印</span>
      <div class="ppt-nav">
        <button class="btn" :disabled="current <= 0" @click="goTo(current - 1)" title="上一页 (←)">
          <ChevronLeft :size="15" />
        </button>
        <span class="ppt-page-indicator">{{ current + 1 }} / {{ data.slides.length }}</span>
        <button
          class="btn"
          :disabled="current >= data.slides.length - 1"
          @click="goTo(current + 1)"
          title="下一页 (→)"
        >
          <ChevronRight :size="15" />
        </button>
      </div>
    </div>

    <div class="ppt-body">
      <!-- Thumbnail rail -->
      <aside class="ppt-thumbs no-print" aria-label="幻灯片列表">
        <button
          v-for="(_slide, idx) in data.slides"
          :key="idx"
          class="ppt-thumb"
          :class="{ active: idx === current }"
          @click="goTo(idx)"
        >
          <span class="ppt-thumb-num">{{ idx + 1 }}</span>
          <span class="ppt-thumb-text">{{ thumbTexts[idx] }}</span>
        </button>
      </aside>

      <!-- Screen stage: current slide only -->
      <div class="ppt-stage-wrap screen-only">
        <div
          class="ppt-slide"
          :style="{ aspectRatio: String(slideRatio) }"
          @click="goTo(current + 1)"
          title="点击进入下一页"
        >
          <template v-if="currentSlide">
            <div
              v-for="(shape, sIdx) in currentSlide.shapes"
              :key="sIdx"
              class="ppt-shape"
              :style="shapeStyle(shape)"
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
                  <tr v-for="(row, rIdx) in shape.table_rows" :key="rIdx">
                    <td v-for="(cell, cIdx) in row" :key="cIdx">{{ cell }}</td>
                  </tr>
                </tbody>
              </table>
              <div v-else class="ppt-shape-text">
                <p
                  v-for="(para, pIdx) in shape.paragraphs"
                  :key="pIdx"
                  :style="paraStyle(para)"
                >
                  <span v-for="(run, rIdx) in para.runs" :key="rIdx" :style="runStyle(run)">{{
                    run.text
                  }}</span>
                </p>
              </div>
            </div>
          </template>
        </div>
        <div v-if="currentSlide?.notes" class="ppt-notes no-print">
          <strong>备注：</strong>{{ currentSlide.notes }}
        </div>
        <p class="ppt-fidelity-note no-print">
          版式为近似还原（母版、主题与动画不还原），与 PowerPoint 显示可能有差异。
        </p>
      </div>
    </div>

    <!-- Print surface: every slide, one per page; mounted only while
         printing so large decks don't carry a second full DOM. -->
    <div v-if="printArmed" class="ppt-print print-only" aria-hidden="true">
      <div
        v-for="(slide, idx) in data.slides"
        :key="`print-${idx}`"
        class="ppt-slide ppt-slide-print"
        :style="{ aspectRatio: String(slideRatio) }"
      >
        <div
          v-for="(shape, sIdx) in slide.shapes"
          :key="sIdx"
          class="ppt-shape"
          :style="shapeStyle(shape)"
        >
          <img
            v-if="shape.kind === 'image' && shape.image_data_uri"
            :src="shape.image_data_uri"
            class="ppt-shape-img"
            alt=""
          />
          <table v-else-if="shape.kind === 'table'" class="ppt-table">
            <tbody>
              <tr v-for="(row, rIdx) in shape.table_rows" :key="rIdx">
                <td v-for="(cell, cIdx) in row" :key="cIdx">{{ cell }}</td>
              </tr>
            </tbody>
          </table>
          <div v-else class="ppt-shape-text">
            <p
              v-for="(para, pIdx) in shape.paragraphs"
              :key="pIdx"
              :style="paraStyle(para)"
            >
              <span v-for="(run, rIdx) in para.runs" :key="rIdx" :style="runStyle(run)">{{
                run.text
              }}</span>
            </p>
          </div>
        </div>
      </div>
    </div>
  </div>
</template>

<style scoped>
.ppt-workspace {
  display: flex;
  flex-direction: column;
  height: 100%;
  outline: none;
}
.ppt-subbar {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 6px 12px;
  border-bottom: 1px solid var(--border, #e5e7eb);
}
.ppt-subbar-title {
  font-weight: 600;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.ppt-readonly-badge {
  font-size: 12px;
  padding: 2px 8px;
  border-radius: 999px;
  background: var(--accent-ppt-soft, #fff7ed);
  color: var(--accent-ppt, #c2410c);
}
.ppt-nav {
  margin-left: auto;
  display: flex;
  align-items: center;
  gap: 6px;
}
.ppt-page-indicator {
  font-variant-numeric: tabular-nums;
  min-width: 64px;
  text-align: center;
}
.ppt-body {
  flex: 1;
  display: flex;
  min-height: 0;
}
.ppt-thumbs {
  width: 180px;
  flex-shrink: 0;
  overflow-y: auto;
  padding: 8px;
  display: flex;
  flex-direction: column;
  gap: 6px;
  border-right: 1px solid var(--border, #e5e7eb);
}
.ppt-thumb {
  display: flex;
  gap: 8px;
  text-align: left;
  padding: 8px;
  border: 1px solid var(--border, #e5e7eb);
  border-radius: 8px;
  background: transparent;
  cursor: pointer;
  font-size: 12px;
  line-height: 1.4;
}
.ppt-thumb.active {
  border-color: var(--accent-ppt, #c2410c);
  background: var(--accent-ppt-soft, #fff7ed);
}
.ppt-thumb-num {
  font-weight: 700;
  color: var(--accent-ppt, #c2410c);
}
.ppt-thumb-text {
  overflow: hidden;
  display: -webkit-box;
  -webkit-line-clamp: 3;
  -webkit-box-orient: vertical;
}
.ppt-stage-wrap {
  flex: 1;
  overflow: auto;
  padding: 20px;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 12px;
  background: var(--surface-muted, #f3f4f6);
}
.ppt-slide {
  position: relative;
  /* Establishes the container that cqw font sizes resolve against:
     the slide's own width on screen and on paper. */
  container-type: inline-size;
  width: min(100%, 1100px);
  background: #ffffff;
  box-shadow: 0 2px 16px rgba(0, 0, 0, 0.15);
  overflow: hidden;
  flex-shrink: 0;
}
.ppt-shape {
  position: absolute;
  overflow: hidden;
}
.ppt-shape-img {
  width: 100%;
  height: 100%;
  object-fit: contain;
}
.ppt-shape-text p {
  margin: 0 0 0.35em;
  line-height: 1.35;
  white-space: pre-wrap;
  word-break: break-word;
}
.ppt-table {
  border-collapse: collapse;
  width: 100%;
  /* ~13px on a 960px-wide slide, scaling with the slide like run text. */
  font-size: 1.35cqw;
}
.ppt-table td {
  border: 1px solid #d1d5db;
  padding: 0.4cqw 0.8cqw;
  white-space: pre-wrap;
  word-break: break-word;
}
.ppt-notes {
  width: min(100%, 1100px);
  font-size: 13px;
  white-space: pre-wrap;
}
.ppt-fidelity-note {
  font-size: 12px;
  color: var(--text-muted, #6b7280);
}
</style>
