<script setup lang="ts">
import { computed, onBeforeUnmount, ref, watch } from "vue";
import { Printer, RefreshCw, X, CheckCircle2 } from "lucide-vue-next";
import type { PrintConfig, PrinterInfo } from "../api/office";
import { parsePageRange, type PrintPreviewPayload } from "../utils/printLayout";
import PrintPreviewCanvas from "./PrintPreviewCanvas.vue";

const props = defineProps<{
  open: boolean;
  docKind: "excel" | "word" | "markdown" | "ppt";
  docTitle?: string;
  printers: PrinterInfo[];
  loadingPrinters: boolean;
  printing?: boolean;
  rangeText?: string;
  previewPayload: PrintPreviewPayload | null;
  modelValue: PrintConfig;
}>();

const emit = defineEmits<{
  (e: "close"): void;
  (e: "update:modelValue", value: PrintConfig): void;
  (e: "refresh-printers"): void;
  (e: "confirm-print"): void;
  (e: "confirm-system-print"): void;
  (e: "excel-scale-resolved", scale: number): void;
  (e: "total-pages", total: number): void;
}>();

const localCfg = ref<PrintConfig>({ ...props.modelValue });
const previewTotalPages = ref(1);
const pageRangeMode = ref<"all" | "custom">(
  (props.modelValue.pageRange || "").trim() ? "custom" : "all"
);

watch(
  () => props.modelValue,
  (val) => {
    localCfg.value = { ...val };
    pageRangeMode.value = (val.pageRange || "").trim() ? "custom" : "all";
  },
  { deep: true }
);

function update<K extends keyof PrintConfig>(key: K, value: PrintConfig[K]) {
  localCfg.value = { ...localCfg.value, [key]: value };
  emit("update:modelValue", localCfg.value);
}

function onQuickUpdate(patch: Partial<PrintConfig>) {
  localCfg.value = { ...localCfg.value, ...patch };
  emit("update:modelValue", localCfg.value);
}

function setPageRangeMode(mode: "all" | "custom") {
  pageRangeMode.value = mode;
  if (mode === "all") {
    update("pageRange", "");
  }
}

const parsedRange = computed(() =>
  parsePageRange(
    pageRangeMode.value === "custom" ? localCfg.value.pageRange : "",
    previewTotalPages.value
  )
);

const selectedPrinter = computed(() => {
  const name = (localCfg.value.printerName || "").trim();
  if (name) {
    const exact = props.printers.find((p) => p.name === name);
    if (exact) return exact;
  }
  return props.printers.find((p) => p.is_default) || props.printers[0] || null;
});

const isPdfPrinter = computed(() => {
  const sp = selectedPrinter.value;
  if (!sp) return false;
  const n = sp.name.toLowerCase();
  const port = (sp.port_name || "").toUpperCase();
  return n.includes("print to pdf") || port === "PORTPROMPT:" || port === "FILE:";
});

function setCopies(raw: string | number) {
  const num = typeof raw === "number" ? raw : Number.parseInt(raw, 10);
  if (!Number.isFinite(num)) return;
  update("copies", Math.min(99, Math.max(1, Math.round(num))));
}

const isFlowEstimated = computed(() => {
  const p = props.previewPayload;
  if (!p) return false;
  if (p.kind === "excel" || p.kind === "markdown" || p.kind === "word_draft") return true;
  if (p.kind === "word_docx") {
    return previewTotalPages.value > Math.max(1, p.sectionHtmls.length);
  }
  return false;
});

const summaryText = computed(() => {
  const orientLabel = localCfg.value.orientation === "landscape" ? "横向" : "纵向";
  const marginLabel =
    localCfg.value.margin === "sheet"
      ? "原表边距"
      : localCfg.value.margin === "narrow"
        ? "窄边距"
        : localCfg.value.margin === "wide"
          ? "宽边距"
          : "标准边距";
  const pageCount =
    parsedRange.value.valid && parsedRange.value.pages
      ? `${parsedRange.value.pages.size} / ${previewTotalPages.value} 页`
      : `共 ${previewTotalPages.value} 页`;
  return `${localCfg.value.paperSize} ${orientLabel} · ${marginLabel} · ${pageCount}`;
});

const activeExcelScaleMode = computed(() => {
  return localCfg.value.excelScaleMode ?? (localCfg.value.fitWidth ? "fit-width" : "percent");
});

const sheetMarginLabel = computed(() => {
  const sm = localCfg.value.sheetMarginsMm;
  if (!sm) return "原表默认边距";
  return `原表边距（上下 ${sm.top}/${sm.bottom} · 左右 ${sm.left}/${sm.right} mm）`;
});

function setExcelScaleMode(mode: NonNullable<PrintConfig["excelScaleMode"]>) {
  onQuickUpdate({
    excelScaleMode: mode,
    fitWidth: mode === "fit-width" || mode === "fit-page",
    excelScalePercent: localCfg.value.excelScalePercent ?? 100,
  });
}

function setExcelScalePercent(raw: string) {
  const num = Number.parseInt(raw, 10);
  if (!Number.isFinite(num)) return;
  const clamped = Math.min(200, Math.max(30, num));
  onQuickUpdate({
    excelScaleMode: "percent",
    fitWidth: false,
    excelScalePercent: clamped,
  });
}

function stepExcelScalePercent(delta: number) {
  const cur = localCfg.value.excelScalePercent ?? 100;
  setExcelScalePercent(String(cur + delta));
}

function onModalKeydown(e: KeyboardEvent) {
  if (e.key === "Escape" && props.open && !props.printing) emit("close");
}
watch(
  () => props.open,
  (open) => {
    if (open) window.addEventListener("keydown", onModalKeydown);
    else window.removeEventListener("keydown", onModalKeydown);
  }
);
onBeforeUnmount(() => window.removeEventListener("keydown", onModalKeydown));

function handlePrint() {
  if (!parsedRange.value.valid || props.printing) return;
  emit("update:modelValue", localCfg.value);
  emit("confirm-print");
}

function handleSystemPrint() {
  if (!parsedRange.value.valid || props.printing) return;
  emit("update:modelValue", localCfg.value);
  emit("confirm-system-print");
}
</script>

<template>
  <div v-if="open" class="modal-backdrop no-print" @click.self="emit('close')">
    <div class="modal-panel preview-modal" role="dialog" aria-modal="true" aria-label="打印预览与设置">
      <div class="modal-head">
        <div class="modal-title">
          <Printer :size="17" />
          <span>打印预览与设置</span>
          <span v-if="docTitle" class="modal-subtitle">· {{ docTitle }}</span>
        </div>
        <button class="btn btn-icon" @click="emit('close')" title="关闭 (Esc)">
          <X :size="16" />
        </button>
      </div>

      <div class="modal-split">
        <!-- Left: WYSIWYG Simulated Paper Preview -->
        <PrintPreviewCanvas
          :payload="previewPayload"
          :config="localCfg"
          :doc-title="docTitle"
          @total-pages="previewTotalPages = $event; emit('total-pages', $event)"
          @quick-update="onQuickUpdate"
          @excel-scale-resolved="emit('excel-scale-resolved', $event)"
        />

        <!-- Right: Printers & Page Settings -->
        <aside class="settings-sidebar">
          <section class="setting-section">
            <div class="section-row">
              <label class="section-label">本机已连接打印机</label>
              <button
                class="btn btn-outline btn-xs"
                :disabled="loadingPrinters"
                @click="emit('refresh-printers')"
              >
                <RefreshCw :size="12" :class="{ spin: loadingPrinters }" />
                刷新
              </button>
            </div>
            <div v-if="printers.length === 0" class="printer-empty">
              未检测到本地打印机（可在下一步系统打印窗口中选择 Microsoft Print to PDF）。
            </div>
            <ul v-else class="printer-list">
              <li
                v-for="p in printers"
                :key="p.name"
                class="printer-item"
                :class="{ selected: selectedPrinter?.name === p.name }"
                role="button"
                tabindex="0"
                @click="update('printerName', p.name)"
                @keydown.enter.prevent="update('printerName', p.name)"
              >
                <div class="printer-info">
                  <div class="printer-name">
                    <span>{{ p.name }}</span>
                    <span v-if="p.is_default" class="default-tag">系统默认</span>
                  </div>
                  <div class="printer-meta">
                    <span
                      class="status-dot"
                      :class="{ offline: p.status === '脱机' || p.status.startsWith('未知') }"
                    ></span>
                    <span>{{ p.status }}</span>
                    <span v-if="p.port_name">· {{ p.port_name }}</span>
                  </div>
                </div>
                <CheckCircle2 v-if="selectedPrinter?.name === p.name" :size="16" class="check-icon" />
              </li>
            </ul>
            <p v-if="rangeText" class="hint-text">{{ rangeText }}</p>
          </section>

          <section class="setting-stack">
            <div class="field">
              <label>纸张尺寸</label>
              <select
                :value="localCfg.paperSize"
                @change="update('paperSize', ($event.target as HTMLSelectElement).value as PrintConfig['paperSize'])"
              >
                <option value="A4">A4 (210 × 297 mm)</option>
                <option value="A5">A5 (148 × 210 mm)</option>
                <option value="A3">A3 (297 × 420 mm)</option>
                <option value="Letter">Letter (216 × 279 mm)</option>
              </select>
            </div>

            <div class="field">
              <label>打印方向</label>
              <div class="seg-group">
                <button
                  type="button"
                  class="seg-btn"
                  :class="{ active: localCfg.orientation === 'portrait' }"
                  @click="update('orientation', 'portrait')"
                >
                  纵向
                </button>
                <button
                  type="button"
                  class="seg-btn"
                  :class="{ active: localCfg.orientation === 'landscape' }"
                  @click="update('orientation', 'landscape')"
                >
                  横向
                </button>
              </div>
            </div>

            <div class="field">
              <label>页边距</label>
              <select
                :value="localCfg.margin"
                @change="update('margin', ($event.target as HTMLSelectElement).value as PrintConfig['margin'])"
              >
                <option v-if="localCfg.sheetMarginsMm || localCfg.margin === 'sheet'" value="sheet">
                  {{ sheetMarginLabel }}
                </option>
                <option value="normal">标准 (14 mm)</option>
                <option value="narrow">窄边距 (6 mm)</option>
                <option value="wide">宽边距 (22 mm)</option>
              </select>
            </div>

            <div class="print-job-grid">
              <div class="field">
                <label for="print-copies-input">打印份数</label>
                <div class="copies-wrap">
                  <button
                    type="button"
                    class="btn btn-outline btn-xs scale-step-btn"
                    title="减少份数"
                    :disabled="(localCfg.copies ?? 1) <= 1"
                    @click="setCopies((localCfg.copies ?? 1) - 1)"
                  >
                    -
                  </button>
                  <input
                    id="print-copies-input"
                    type="number"
                    min="1"
                    max="99"
                    :value="localCfg.copies ?? 1"
                    @change="setCopies(($event.target as HTMLInputElement).value)"
                  />
                  <button
                    type="button"
                    class="btn btn-outline btn-xs scale-step-btn"
                    title="增加份数"
                    :disabled="(localCfg.copies ?? 1) >= 99"
                    @click="setCopies((localCfg.copies ?? 1) + 1)"
                  >
                    +
                  </button>
                </div>
              </div>
              <div class="field">
                <label for="print-color-select">色彩模式</label>
                <select
                  id="print-color-select"
                  :value="localCfg.colorMode || 'default'"
                  @change="update('colorMode', ($event.target as HTMLSelectElement).value as PrintConfig['colorMode'])"
                >
                  <option value="default">打印机默认</option>
                  <option value="color">彩色</option>
                  <option value="grayscale">黑白灰度</option>
                </select>
              </div>
            </div>

            <div class="field">
              <label for="print-duplex-select">双面打印</label>
              <select
                id="print-duplex-select"
                :value="localCfg.duplex || 'default'"
                @change="update('duplex', ($event.target as HTMLSelectElement).value as PrintConfig['duplex'])"
              >
                <option value="default">打印机默认</option>
                <option value="one_sided">单面打印</option>
                <option value="long_edge">双面打印（沿长边翻转）</option>
                <option value="short_edge">双面打印（沿短边翻转）</option>
              </select>
            </div>
          </section>

          <!-- Page range selector -->
          <section class="setting-card">
            <div class="section-label" style="margin-bottom: 6px">页码范围</div>
            <label class="radio-row">
              <input
                type="radio"
                name="pageRangeMode"
                :checked="pageRangeMode === 'all'"
                @change="setPageRangeMode('all')"
              />
              <span>全部页面（共 {{ previewTotalPages }} 页）</span>
            </label>
            <label class="radio-row">
              <input
                type="radio"
                name="pageRangeMode"
                :checked="pageRangeMode === 'custom'"
                @change="setPageRangeMode('custom')"
              />
              <span>自定义页码</span>
            </label>
            <input
              v-if="pageRangeMode === 'custom'"
              class="range-input"
              type="text"
              :value="localCfg.pageRange || ''"
              placeholder="例如: 1-3, 5"
              @input="update('pageRange', ($event.target as HTMLInputElement).value)"
            />
            <p v-if="pageRangeMode === 'custom' && parsedRange.error" class="range-error">
              {{ parsedRange.error }}
            </p>
            <p v-if="isFlowEstimated && pageRangeMode === 'custom'" class="hint-text">
              提示：流式文档（表格/Word/Markdown）为估算分页，如需打印指定页码建议同时在系统打印窗口核对最终页码。
            </p>
            <label class="checkbox-row" style="margin-top: 6px">
              <input
                type="checkbox"
                :checked="Boolean(localCfg.showPageNumbers)"
                @change="update('showPageNumbers', ($event.target as HTMLInputElement).checked)"
              />
              <span>页脚显示页码（第 X 页 / 共 Y 页）</span>
            </label>
          </section>

          <!-- Excel options -->
          <section v-if="docKind === 'excel'" class="setting-card">
            <div class="section-label" style="margin-bottom: 6px">表格打印选项</div>
            <label class="checkbox-row">
              <input
                type="checkbox"
                :checked="localCfg.showGrid"
                @change="update('showGrid', ($event.target as HTMLInputElement).checked)"
              />
              <span>打印表格网格线</span>
            </label>
            <label class="checkbox-row">
              <input
                type="checkbox"
                :checked="localCfg.showHeaders"
                @change="update('showHeaders', ($event.target as HTMLInputElement).checked)"
              />
              <span>打印行号与列标（A/B/C、1/2/3）</span>
            </label>
            <div class="field" style="margin-top: 2px">
              <label for="excel-scale-mode-select">缩放模式</label>
              <select
                id="excel-scale-mode-select"
                :value="activeExcelScaleMode"
                @change="
                  setExcelScaleMode(
                    ($event.target as HTMLSelectElement).value as NonNullable<
                      PrintConfig['excelScaleMode']
                    >
                  )
                "
              >
                <option value="fit-width">将所有列调整为一页（一页宽）</option>
                <option value="fit-page">将工作表调整为一页（1 页宽 × 1 页高）</option>
                <option value="fit-height">将所有行调整为一页（一页高）</option>
                <option value="percent">自定义缩放比例</option>
              </select>
            </div>
            <div v-if="activeExcelScaleMode === 'percent'" class="scale-percent-row">
              <span>缩放比例</span>
              <div class="scale-percent-input-wrap">
                <button
                  type="button"
                  class="btn btn-outline btn-xs scale-step-btn"
                  title="缩小 5%"
                  @click="stepExcelScalePercent(-5)"
                >
                  -
                </button>
                <input
                  type="number"
                  min="30"
                  max="200"
                  step="5"
                  :value="localCfg.excelScalePercent ?? 100"
                  aria-label="自定义缩放百分比"
                  @change="setExcelScalePercent(($event.target as HTMLInputElement).value)"
                />
                <span>%</span>
                <button
                  type="button"
                  class="btn btn-outline btn-xs scale-step-btn"
                  title="放大 5%"
                  @click="stepExcelScalePercent(5)"
                >
                  +
                </button>
              </div>
            </div>
            <div class="center-check-row">
              <label class="checkbox-row">
                <input
                  type="checkbox"
                  :checked="Boolean(localCfg.horizontalCentered)"
                  @change="update('horizontalCentered', ($event.target as HTMLInputElement).checked)"
                />
                <span>水平居中</span>
              </label>
              <label class="checkbox-row">
                <input
                  type="checkbox"
                  :checked="Boolean(localCfg.verticalCentered)"
                  @change="update('verticalCentered', ($event.target as HTMLInputElement).checked)"
                />
                <span>垂直居中</span>
              </label>
            </div>
            <label
              v-if="previewPayload?.kind === 'excel' && previewPayload.hasPrintArea"
              class="checkbox-row"
            >
              <input
                type="checkbox"
                :checked="Boolean(localCfg.ignorePrintArea)"
                @change="update('ignorePrintArea', ($event.target as HTMLInputElement).checked)"
              />
              <span>忽略打印区域（打印全部有内容区域）</span>
            </label>
            <p class="hint-text">提示：进入系统打印窗口后请保持“缩放：默认 / 100%”，以免与此处缩放叠加。</p>
          </section>

          <!-- PPT options -->
          <section v-if="docKind === 'ppt'" class="setting-card">
            <div class="section-label" style="margin-bottom: 6px">演示文稿选项</div>
            <label class="checkbox-row">
              <input
                type="checkbox"
                :checked="Boolean(localCfg.pptIncludeNotes)"
                @change="update('pptIncludeNotes', ($event.target as HTMLInputElement).checked)"
              />
              <span>附带演讲者备注打印</span>
            </label>
          </section>
        </aside>
      </div>

      <div class="modal-foot">
        <span class="foot-summary">{{ summaryText }}</span>
        <div class="foot-actions">
          <button class="btn btn-outline" :disabled="printing" @click="emit('close')">取消</button>
          <button
            class="btn btn-outline"
            :disabled="!parsedRange.valid || printing"
            title="唤起 Windows 系统打印对话窗以使用驱动高级属性"
            @click="handleSystemPrint"
          >
            系统打印窗口
          </button>
          <button
            class="btn btn-primary"
            :disabled="!parsedRange.valid || printing"
            @click="handlePrint"
          >
            <Printer :size="15" />
            <span>{{ printing ? "正在发送..." : isPdfPrinter ? "导出为 PDF" : "立即打印" }}</span>
          </button>
        </div>
      </div>
    </div>
  </div>
</template>

<style scoped>
.modal-backdrop {
  position: fixed;
  inset: 0;
  background: rgba(15, 23, 42, 0.45);
  display: flex;
  align-items: center;
  justify-content: center;
  z-index: 250;
  padding: 16px;
}

.modal-panel.preview-modal {
  width: min(94vw, 1320px);
  height: min(90vh, 860px);
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: var(--radius-lg);
  box-shadow: var(--shadow-md);
  display: flex;
  flex-direction: column;
  overflow: hidden;
}

.modal-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 11px 16px;
  border-bottom: 1px solid var(--border);
  flex-shrink: 0;
}

.modal-title {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  font-size: 14.5px;
  font-weight: 700;
  min-width: 0;
}

.modal-subtitle {
  font-weight: 500;
  font-size: 13px;
  color: var(--text-secondary);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.modal-split {
  flex: 1;
  min-height: 0;
  display: flex;
}

.settings-sidebar {
  width: 336px;
  flex-shrink: 0;
  border-left: 1px solid var(--border);
  background: var(--bg-surface);
  padding: 14px;
  overflow-y: auto;
  display: flex;
  flex-direction: column;
  gap: 14px;
}

.section-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-bottom: 8px;
}

.section-label {
  font-size: 12.5px;
  font-weight: 600;
  color: var(--text-primary);
}

.btn-xs {
  height: 24px;
  padding: 0 8px;
  font-size: 11.5px;
}

.printer-list {
  list-style: none;
  margin: 0;
  padding: 0;
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  overflow-y: auto;
  max-height: 132px;
}

.printer-item {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 8px 10px;
  background: var(--bg-surface);
  cursor: pointer;
  transition: background-color 120ms ease;
}

.printer-item:hover {
  background: var(--bg-subtle);
}

.printer-item + .printer-item {
  border-top: 1px solid var(--border);
}

.printer-item.selected {
  background: var(--accent-primary-soft);
}

.print-job-grid {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 8px;
}

.copies-wrap {
  display: inline-flex;
  align-items: center;
  gap: 4px;
}

.copies-wrap input {
  flex: 1;
  min-width: 0;
  height: 30px;
  padding: 0 6px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--bg-surface);
  font-size: 12.5px;
  text-align: center;
}

.printer-name {
  display: flex;
  align-items: center;
  gap: 6px;
  font-weight: 600;
  font-size: 12px;
}

.default-tag {
  font-size: 10px;
  padding: 1px 5px;
  border-radius: 4px;
  background: var(--accent-primary);
  color: #ffffff;
  font-weight: 500;
}

.printer-meta {
  display: flex;
  align-items: center;
  gap: 5px;
  margin-top: 2px;
  font-size: 11px;
  color: var(--text-secondary);
}

.check-icon {
  color: var(--accent-primary);
  flex-shrink: 0;
}

.printer-empty {
  padding: 10px;
  background: var(--bg-subtle);
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-md);
  color: var(--text-secondary);
  font-size: 11.5px;
}

.hint-text {
  margin: 6px 0 0;
  font-size: 11.5px;
  color: var(--text-muted);
}

.setting-stack {
  display: flex;
  flex-direction: column;
  gap: 10px;
}

.field {
  display: flex;
  flex-direction: column;
  gap: 4px;
}

.field label {
  font-size: 12px;
  font-weight: 600;
  color: var(--text-secondary);
}

.field select {
  height: 30px;
  padding: 0 8px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--bg-surface);
}

.seg-group {
  display: grid;
  grid-template-columns: 1fr 1fr;
  height: 30px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  overflow: hidden;
}

.seg-btn {
  border: none;
  background: var(--bg-surface);
  font-size: 12px;
  color: var(--text-secondary);
}

.seg-btn.active {
  background: var(--accent-primary-soft);
  color: var(--accent-primary);
  font-weight: 600;
}

.setting-card {
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: 10px 12px;
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
}

.checkbox-row,
.radio-row {
  display: flex;
  align-items: center;
  gap: 8px;
  font-size: 12.5px;
  cursor: pointer;
}

.range-input {
  height: 30px;
  padding: 0 8px;
  border: 1px solid var(--border-strong);
  border-radius: var(--radius-sm);
  background: var(--bg-surface);
  font-size: 12.5px;
}

.scale-percent-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  font-size: 12.5px;
}

.scale-percent-input-wrap {
  display: inline-flex;
  align-items: center;
  gap: 4px;
}

.scale-percent-input-wrap input {
  width: 58px;
  height: 26px;
  padding: 0 6px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--bg-surface);
  font-size: 12.5px;
  text-align: right;
}

.scale-step-btn {
  width: 24px;
  height: 26px;
  padding: 0;
  justify-content: center;
}

.center-check-row {
  display: flex;
  align-items: center;
  gap: 16px;
}

.range-input:focus {
  outline: none;
  border-color: var(--accent-primary);
}

.range-error {
  margin: 0;
  font-size: 11.5px;
  color: var(--accent-danger, #dc2626);
}

.modal-foot {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 11px 16px;
  border-top: 1px solid var(--border);
  background: var(--bg-subtle);
  flex-shrink: 0;
}

.foot-summary {
  font-size: 12px;
  color: var(--text-secondary);
}

.foot-actions {
  display: flex;
  align-items: center;
  gap: 8px;
}

@media (max-width: 860px) {
  .modal-split {
    flex-direction: column;
  }
  .settings-sidebar {
    width: 100%;
    max-height: 44%;
    border-left: none;
    border-top: 1px solid var(--border);
  }
}

@keyframes spin {
  to {
    transform: rotate(360deg);
  }
}

.spin {
  animation: spin 0.8s linear infinite;
}
</style>
