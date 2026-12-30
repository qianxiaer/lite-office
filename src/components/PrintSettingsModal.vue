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
  rangeText?: string;
  previewPayload: PrintPreviewPayload | null;
  modelValue: PrintConfig;
}>();

const emit = defineEmits<{
  (e: "close"): void;
  (e: "update:modelValue", value: PrintConfig): void;
  (e: "refresh-printers"): void;
  (e: "confirm-print"): void;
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

const isFlowEstimated = computed(() => {
  const k = props.previewPayload?.kind;
  return k === "excel" || k === "markdown" || k === "word_draft";
});

const summaryText = computed(() => {
  const orientLabel = localCfg.value.orientation === "landscape" ? "横向" : "纵向";
  const marginLabel =
    localCfg.value.margin === "narrow"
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

function onModalKeydown(e: KeyboardEvent) {
  if (e.key === "Escape" && props.open) emit("close");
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
  if (!parsedRange.value.valid) return;
  emit("update:modelValue", localCfg.value);
  emit("confirm-print");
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
          @total-pages="previewTotalPages = $event"
          @quick-update="onQuickUpdate"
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
                :class="{ default: p.is_default }"
              >
                <div class="printer-info">
                  <div class="printer-name">
                    <span>{{ p.name }}</span>
                    <span v-if="p.is_default" class="default-tag">默认</span>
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
                <CheckCircle2 v-if="p.is_default" :size="16" class="check-icon" />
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
                <option value="normal">标准 (14 mm)</option>
                <option value="narrow">窄边距 (6 mm)</option>
                <option value="wide">宽边距 (22 mm)</option>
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
              提示：表格/Markdown 为估算分页，建议同时在系统打印窗口核对最终页码。
            </p>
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
            <label class="checkbox-row">
              <input
                type="checkbox"
                :checked="localCfg.fitWidth"
                @change="update('fitWidth', ($event.target as HTMLInputElement).checked)"
              />
              <span>横向尽量适应一页宽</span>
            </label>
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
          <button class="btn btn-outline" @click="emit('close')">取消</button>
          <button
            class="btn btn-primary"
            :disabled="!parsedRange.valid"
            @click="handlePrint"
          >
            <Printer :size="15" />
            打开系统打印窗口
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
}

.printer-item + .printer-item {
  border-top: 1px solid var(--border);
}

.printer-item.default {
  background: var(--accent-primary-soft);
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
