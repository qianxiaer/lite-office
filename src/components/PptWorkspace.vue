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
const stageEl = ref<HTMLElement | null>(null);
const stageWidth = ref(960);

const slideRatio = computed(() =>
  props.data.slide_height_emu > 0
    ? props.data.slide_width_emu / props.data.slide_height_emu
    : 16 / 9
);

/** Reference slide width in points (EMU / 12700) for font scaling. */
const slideWidthPt = computed(() => props.data.slide_width_emu / 12700);

const currentSlide = computed(() => props.data.slides[current.value]);

function goTo(idx: number) {
  current.value = Math.min(Math.max(idx, 0), props.data.slides.length - 1);
}

function shapeStyle(shape: PptShape): Record<string, string> {
  return {
    left: `${shape.x * 100}%`,
    top: `${shape.y * 100}%`,
    width: `${shape.w * 100}%`,
    height: `${shape.h * 100}%`,
    background: shape.fill_color || "transparent",
  };
}

/** Scale run font size (pt on the original slide) to rendered pixels. */
function runStyle(run: { bold: boolean; italic: boolean; font_size?: number | null; color?: string | null }): Record<string, string> {
  const pt = run.font_size ?? 18;
  const px = (pt / slideWidthPt.value) * stageWidth.value;
  return {
    fontWeight: run.bold ? "700" : "400",
    fontStyle: run.italic ? "italic" : "normal",
    fontSize: `${Math.max(px, 6)}px`,
    color: run.color || "inherit",
  };
}

let resizeObserver: ResizeObserver | null = null;
onMounted(() => {
  if (stageEl.value) {
    stageWidth.value = stageEl.value.clientWidth || 960;
    resizeObserver = new ResizeObserver((entries) => {
      const w = entries[0]?.contentRect.width;
      if (w) stageWidth.value = w;
    });
    resizeObserver.observe(stageEl.value);
  }
  emitStats();
});
onBeforeUnmount(() => resizeObserver?.disconnect());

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
          v-for="(slide, idx) in data.slides"
          :key="idx"
          class="ppt-thumb"
          :class="{ active: idx === current }"
          @click="goTo(idx)"
        >
          <span class="ppt-thumb-num">{{ idx + 1 }}</span>
          <span class="ppt-thumb-text">
            {{
              slide.shapes
                .flatMap((s) => s.paragraphs.flatMap((p) => p.runs.map((r) => r.text)))
                .join(" ")
                .slice(0, 60) || "（无文字）"
            }}
          </span>
        </button>
      </aside>

      <!-- Screen stage: current slide only -->
      <div class="ppt-stage-wrap screen-only">
        <div
          ref="stageEl"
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
                  :style="{
                    textAlign: (para.align || 'left') as 'left' | 'center' | 'right' | 'justify',
                    paddingLeft: `${para.level * 1.2}em`,
                  }"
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

    <!-- Print surface: every slide, one per page -->
    <div class="ppt-print print-only" aria-hidden="true">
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
              :style="{
                textAlign: (para.align || 'left') as 'left' | 'center' | 'right' | 'justify',
                paddingLeft: `${para.level * 1.2}em`,
              }"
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
  font-size: 13px;
}
.ppt-table td {
  border: 1px solid #d1d5db;
  padding: 4px 8px;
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
