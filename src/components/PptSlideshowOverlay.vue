<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref } from "vue";
import {
  ChevronLeft,
  ChevronRight,
  CircleDot,
  Minimize2,
  Moon,
  StickyNote,
  Sun,
} from "lucide-vue-next";
import { windowSetFullscreen, type PptSlide } from "../api/office";
import PptSlideRenderer from "./PptSlideRenderer.vue";

const props = defineProps<{
  slides: PptSlide[];
  slideWidthEmu: number;
  slideHeightEmu: number;
  startIndex: number;
  title: string;
}>();

const emit = defineEmits<{
  (e: "exit"): void;
}>();

const currentIndex = ref(
  Math.min(Math.max(props.startIndex, 0), Math.max(props.slides.length - 1, 0))
);
const screenCurtain = ref<"none" | "black" | "white">("none");
const laserActive = ref(false);
const showNotes = ref(false);
const controlsVisible = ref(true);
const elapsedSec = ref(0);
const jumpBuffer = ref("");
const laserPos = ref({ x: 0, y: 0, inside: false });

let hideTimer: number | null = null;
let clockTimer: number | null = null;
let jumpClearTimer: number | null = null;
let lastWheelTs = 0;

const totalSlides = computed(() => props.slides.length);
const isEnded = computed(() => currentIndex.value >= totalSlides.value);
const currentSlide = computed(() => props.slides[currentIndex.value] ?? null);
const slideRatio = computed(() => {
  const ratio =
    props.slideHeightEmu > 0 ? props.slideWidthEmu / props.slideHeightEmu : 16 / 9;
  return Number.isFinite(ratio) ? Math.min(Math.max(ratio, 0.25), 4) : 16 / 9;
});

const stageBoxStyle = computed(() => ({
  width: `min(100vw, calc(100vh * ${slideRatio.value}))`,
  height: `min(100vh, calc(100vw / ${slideRatio.value}))`,
}));

const elapsedLabel = computed(() => {
  const m = Math.floor(elapsedSec.value / 60);
  const s = elapsedSec.value % 60;
  return `${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
});

function bumpControls() {
  controlsVisible.value = true;
  if (hideTimer !== null) window.clearTimeout(hideTimer);
  hideTimer = window.setTimeout(() => {
    controlsVisible.value = false;
  }, 2500);
}

function exitShow() {
  emit("exit");
}

function nextSlide() {
  bumpControls();
  if (screenCurtain.value !== "none") {
    screenCurtain.value = "none";
    return;
  }
  if (isEnded.value) {
    exitShow();
    return;
  }
  currentIndex.value = Math.min(currentIndex.value + 1, totalSlides.value);
}

function prevSlide() {
  bumpControls();
  if (screenCurtain.value !== "none") {
    screenCurtain.value = "none";
    return;
  }
  currentIndex.value = Math.max(currentIndex.value - 1, 0);
}

function goToSlide(idx: number) {
  bumpControls();
  screenCurtain.value = "none";
  currentIndex.value = Math.min(Math.max(idx, 0), Math.max(totalSlides.value - 1, 0));
}

function toggleCurtain(kind: "black" | "white") {
  bumpControls();
  screenCurtain.value = screenCurtain.value === kind ? "none" : kind;
}

function onStageMouseMove(e: MouseEvent) {
  bumpControls();
  laserPos.value = { x: e.clientX, y: e.clientY, inside: true };
}

function onWheel(e: WheelEvent) {
  const now = Date.now();
  if (now - lastWheelTs < 180) return;
  lastWheelTs = now;
  if (e.deltaY > 0) nextSlide();
  else if (e.deltaY < 0) prevSlide();
}

function onKeydownCapture(e: KeyboardEvent) {
  if (e.key === "Escape") {
    e.preventDefault();
    e.stopImmediatePropagation();
    exitShow();
    return;
  }
  if (e.key === "F5") {
    e.preventDefault();
    e.stopImmediatePropagation();
    return;
  }

  if (isEnded.value) {
    e.preventDefault();
    e.stopImmediatePropagation();
    if (e.key === "ArrowLeft" || e.key === "ArrowUp" || e.key === "PageUp") {
      currentIndex.value = Math.max(totalSlides.value - 1, 0);
    } else {
      exitShow();
    }
    return;
  }

  if (/^[0-9]$/.test(e.key) && !e.ctrlKey && !e.metaKey && !e.altKey) {
    e.preventDefault();
    e.stopImmediatePropagation();
    jumpBuffer.value = (jumpBuffer.value + e.key).slice(0, 4);
    if (jumpClearTimer !== null) window.clearTimeout(jumpClearTimer);
    jumpClearTimer = window.setTimeout(() => {
      jumpBuffer.value = "";
    }, 1800);
    return;
  }

  if (e.key === "Enter" && jumpBuffer.value.length > 0) {
    e.preventDefault();
    e.stopImmediatePropagation();
    const target = Number.parseInt(jumpBuffer.value, 10);
    jumpBuffer.value = "";
    if (Number.isFinite(target) && target >= 1) {
      goToSlide(target - 1);
    }
    return;
  }

  const lower = e.key.toLowerCase();
  if (lower === "b" || e.key === ".") {
    e.preventDefault();
    e.stopImmediatePropagation();
    toggleCurtain("black");
    return;
  }
  if (lower === "w" || e.key === ",") {
    e.preventDefault();
    e.stopImmediatePropagation();
    toggleCurtain("white");
    return;
  }
  if (lower === "l") {
    e.preventDefault();
    e.stopImmediatePropagation();
    laserActive.value = !laserActive.value;
    bumpControls();
    return;
  }
  if (lower === "n") {
    e.preventDefault();
    e.stopImmediatePropagation();
    showNotes.value = !showNotes.value;
    bumpControls();
    return;
  }

  if (
    e.key === "ArrowRight" ||
    e.key === "ArrowDown" ||
    e.key === "PageDown" ||
    e.key === " " ||
    e.key === "Enter"
  ) {
    e.preventDefault();
    e.stopImmediatePropagation();
    nextSlide();
  } else if (e.key === "ArrowLeft" || e.key === "ArrowUp" || e.key === "PageUp") {
    e.preventDefault();
    e.stopImmediatePropagation();
    prevSlide();
  } else if (e.key === "Home") {
    e.preventDefault();
    e.stopImmediatePropagation();
    goToSlide(0);
  } else if (e.key === "End") {
    e.preventDefault();
    e.stopImmediatePropagation();
    goToSlide(totalSlides.value - 1);
  }
}

onMounted(() => {
  void windowSetFullscreen(true);
  bumpControls();
  clockTimer = window.setInterval(() => {
    elapsedSec.value += 1;
  }, 1000);
  window.addEventListener("keydown", onKeydownCapture, true);
});

onBeforeUnmount(() => {
  window.removeEventListener("keydown", onKeydownCapture, true);
  if (hideTimer !== null) window.clearTimeout(hideTimer);
  if (clockTimer !== null) window.clearInterval(clockTimer);
  if (jumpClearTimer !== null) window.clearTimeout(jumpClearTimer);
  void windowSetFullscreen(false);
});
</script>

<template>
  <Teleport to="body">
    <div
      class="ppt-slideshow-overlay no-print"
      :class="{ 'laser-cursor': laserActive && screenCurtain === 'none' && !isEnded }"
      role="dialog"
      aria-modal="true"
      :aria-label="`幻灯片放映：${title}`"
      @mousemove="onStageMouseMove"
      @mouseleave="laserPos.inside = false"
      @wheel.prevent="onWheel"
      @click="nextSlide"
      @contextmenu.prevent="prevSlide"
    >
      <!-- Black / White pause curtain -->
      <div
        v-if="screenCurtain !== 'none'"
        class="curtain-screen"
        :class="screenCurtain"
      >
        <p class="curtain-hint">
          {{ screenCurtain === "black" ? "黑屏暂停中" : "白屏暂停中" }} · 按
          {{ screenCurtain === "black" ? "B" : "W" }} 或单击恢复放映
        </p>
      </div>

      <!-- End of show screen -->
      <div v-else-if="isEnded" class="end-screen">
        <div class="end-title">幻灯片放映已结束</div>
        <div class="end-sub">单击鼠标或按任意键退出放映 · 按 ← 返回最后一页</div>
      </div>

      <!-- Active slide stage -->
      <div v-else-if="currentSlide" class="slideshow-stage" :style="stageBoxStyle">
        <PptSlideRenderer
          :slide="currentSlide"
          :slide-width-emu="slideWidthEmu"
          :slide-height-emu="slideHeightEmu"
        />
      </div>

      <!-- Speaker notes floating card -->
      <div
        v-if="showNotes && !isEnded && screenCurtain === 'none'"
        class="slideshow-notes"
        @click.stop
      >
        <div class="slideshow-notes-title">演讲者备注（第 {{ currentIndex + 1 }} 页）</div>
        <div class="slideshow-notes-body">
          {{ currentSlide?.notes || "当前页面无演讲者备注。" }}
        </div>
      </div>

      <!-- Quick jump page badge -->
      <div v-if="jumpBuffer" class="jump-badge">
        跳转至第 {{ jumpBuffer }} 页（按 Enter 确认）
      </div>

      <!-- Laser pointer dot -->
      <div
        v-if="laserActive && laserPos.inside && screenCurtain === 'none' && !isEnded"
        class="laser-dot"
        :style="{ left: `${laserPos.x}px`, top: `${laserPos.y}px` }"
      />

      <!-- Bottom floating HUD -->
      <div
        class="slideshow-hud"
        :class="{ visible: controlsVisible }"
        @click.stop
        @mouseenter="bumpControls"
      >
        <button
          class="hud-btn"
          :disabled="currentIndex <= 0"
          title="上一页 (←)"
          @click="prevSlide"
        >
          <ChevronLeft :size="16" />
        </button>

        <span class="hud-page">
          {{ isEnded ? "结束" : `${currentIndex + 1} / ${totalSlides}` }}
        </span>

        <button class="hud-btn" title="下一页 (→ / Space)" @click="nextSlide">
          <ChevronRight :size="16" />
        </button>

        <div class="hud-sep" />

        <button
          class="hud-btn"
          :class="{ active: laserActive }"
          title="激光笔 (L)"
          @click="laserActive = !laserActive"
        >
          <CircleDot :size="15" />
          <span>激光笔</span>
        </button>

        <button
          class="hud-btn"
          :class="{ active: screenCurtain === 'black' }"
          title="黑屏暂停 (B)"
          @click="toggleCurtain('black')"
        >
          <Moon :size="15" />
          <span>黑屏</span>
        </button>

        <button
          class="hud-btn"
          :class="{ active: screenCurtain === 'white' }"
          title="白屏暂停 (W)"
          @click="toggleCurtain('white')"
        >
          <Sun :size="15" />
          <span>白屏</span>
        </button>

        <button
          class="hud-btn"
          :class="{ active: showNotes }"
          title="演讲者备注 (N)"
          @click="showNotes = !showNotes"
        >
          <StickyNote :size="15" />
          <span>备注</span>
        </button>

        <div class="hud-sep" />

        <span class="hud-timer" title="放映计时">{{ elapsedLabel }}</span>

        <button class="hud-btn hud-exit" title="退出放映 (Esc)" @click="exitShow">
          <Minimize2 :size="15" />
          <span>退出</span>
        </button>
      </div>
    </div>
  </Teleport>
</template>

<style scoped>
.ppt-slideshow-overlay {
  position: fixed;
  inset: 0;
  z-index: 9999;
  background: #000000;
  display: flex;
  align-items: center;
  justify-content: center;
  overflow: hidden;
  user-select: none;
}

.ppt-slideshow-overlay.laser-cursor {
  cursor: none;
}

.slideshow-stage {
  display: flex;
  align-items: center;
  justify-content: center;
  box-shadow: 0 0 40px rgba(0, 0, 0, 0.8);
}

.curtain-screen {
  position: fixed;
  inset: 0;
  display: flex;
  align-items: flex-end;
  justify-content: center;
  padding-bottom: 84px;
}

.curtain-screen.black {
  background: #000000;
  color: rgba(255, 255, 255, 0.35);
}

.curtain-screen.white {
  background: #ffffff;
  color: rgba(15, 23, 42, 0.4);
}

.curtain-hint {
  font-size: 13px;
  margin: 0;
}

.end-screen {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 12px;
  color: #e2e8f0;
  text-align: center;
}

.end-title {
  font-size: 22px;
  font-weight: 600;
}

.end-sub {
  font-size: 13.5px;
  color: #94a3b8;
}

.slideshow-notes {
  position: fixed;
  right: 24px;
  bottom: 76px;
  width: min(420px, calc(100vw - 48px));
  max-height: 32vh;
  overflow-y: auto;
  padding: 12px 14px;
  border-radius: 10px;
  background: rgba(15, 23, 42, 0.86);
  backdrop-filter: blur(10px);
  border: 1px solid rgba(255, 255, 255, 0.14);
  color: #f8fafc;
  z-index: 10001;
}

.slideshow-notes-title {
  font-size: 12px;
  font-weight: 600;
  color: #fdba74;
  margin-bottom: 6px;
}

.slideshow-notes-body {
  font-size: 13px;
  line-height: 1.55;
  white-space: pre-wrap;
}

.jump-badge {
  position: fixed;
  left: 24px;
  bottom: 76px;
  padding: 6px 12px;
  border-radius: 8px;
  background: rgba(15, 23, 42, 0.88);
  color: #f8fafc;
  font-size: 13px;
  border: 1px solid rgba(255, 255, 255, 0.16);
  z-index: 10001;
}

.laser-dot {
  position: fixed;
  width: 14px;
  height: 14px;
  border-radius: 50%;
  background: #ef4444;
  box-shadow: 0 0 0 4px rgba(239, 68, 68, 0.35), 0 0 14px rgba(239, 68, 68, 0.9);
  transform: translate(-50%, -50%);
  pointer-events: none;
  z-index: 10002;
}

.slideshow-hud {
  position: fixed;
  left: 50%;
  bottom: 20px;
  transform: translateX(-50%) translateY(8px);
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 6px 12px;
  border-radius: 999px;
  background: rgba(15, 23, 42, 0.82);
  backdrop-filter: blur(10px);
  border: 1px solid rgba(255, 255, 255, 0.15);
  color: #f8fafc;
  opacity: 0;
  pointer-events: none;
  transition: opacity 200ms ease, transform 200ms ease;
  z-index: 10001;
  cursor: default;
}

.slideshow-hud.visible {
  opacity: 1;
  transform: translateX(-50%) translateY(0);
  pointer-events: auto;
}

.hud-btn {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  height: 28px;
  padding: 0 8px;
  border: none;
  border-radius: 999px;
  background: transparent;
  color: #e2e8f0;
  font-size: 12px;
  cursor: pointer;
  transition: background 150ms ease, color 150ms ease;
}

.hud-btn:hover:not(:disabled) {
  background: rgba(255, 255, 255, 0.14);
  color: #ffffff;
}

.hud-btn.active {
  background: rgba(234, 88, 12, 0.85);
  color: #ffffff;
}

.hud-btn:disabled {
  opacity: 0.35;
  cursor: not-allowed;
}

.hud-exit:hover {
  background: rgba(220, 38, 38, 0.8);
}

.hud-page,
.hud-timer {
  font-variant-numeric: tabular-nums;
  font-size: 12px;
  padding: 0 4px;
  color: #cbd5e1;
}

.hud-sep {
  width: 1px;
  height: 16px;
  background: rgba(255, 255, 255, 0.18);
  margin: 0 2px;
}
</style>
