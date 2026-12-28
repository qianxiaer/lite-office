<script setup lang="ts">
import { onBeforeUnmount, ref, watch } from "vue";
import { Printer, RefreshCw, X, CheckCircle2 } from "lucide-vue-next";
import type { PrintConfig, PrinterInfo } from "../api/office";

const props = defineProps<{
  open: boolean;
  docKind: "excel" | "word" | "markdown" | "ppt";
  printers: PrinterInfo[];
  loadingPrinters: boolean;
  rangeText?: string;
  modelValue: PrintConfig;
}>();

const emit = defineEmits<{
  (e: "close"): void;
  (e: "update:modelValue", value: PrintConfig): void;
  (e: "refresh-printers"): void;
  (e: "confirm-print"): void;
}>();

const localCfg = ref<PrintConfig>({ ...props.modelValue });

watch(
  () => props.modelValue,
  (val) => {
    localCfg.value = { ...val };
  },
  { deep: true }
);

function update<K extends keyof PrintConfig>(key: K, value: PrintConfig[K]) {
  localCfg.value = { ...localCfg.value, [key]: value };
  emit("update:modelValue", localCfg.value);
}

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
  emit("update:modelValue", localCfg.value);
  emit("confirm-print");
}
</script>

<template>
  <div v-if="open" class="modal-backdrop no-print" @click.self="emit('close')">
    <div class="modal-panel" role="dialog" aria-modal="true" aria-label="打印设置">
      <div class="modal-head">
        <div class="modal-title">
          <Printer :size="17" />
          打印与打印机设置
        </div>
        <button class="btn btn-icon" @click="emit('close')" title="关闭">
          <X :size="16" />
        </button>
      </div>

      <div class="modal-body">
        <section class="setting-section">
          <div class="section-row">
            <label class="section-label">本机已连接打印机</label>
            <button
              class="btn btn-outline btn-xs"
              :disabled="loadingPrinters"
              @click="emit('refresh-printers')"
            >
              <RefreshCw :size="12" :class="{ spin: loadingPrinters }" />
              刷新列表
            </button>
          </div>
          <div v-if="printers.length === 0" class="printer-empty">
            未检测到本地打印机（也可在下一步系统打印窗口中选择 Microsoft Print to PDF）。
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
          <p class="hint-text">
            点击下方“打开系统打印窗口”后，可直接切换任意打印机、份数与页码范围。
          </p>
          <p v-if="rangeText" class="hint-text">{{ rangeText }}</p>
        </section>

        <section class="setting-grid">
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

        <section v-if="docKind === 'excel'" class="excel-print-opts">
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
      </div>

      <div class="modal-foot">
        <button class="btn btn-outline" @click="emit('close')">取消</button>
        <button class="btn btn-primary" @click="handlePrint">
          <Printer :size="15" />
          打开系统打印窗口
        </button>
      </div>
    </div>
  </div>
</template>

<style scoped>
.modal-backdrop {
  position: fixed;
  inset: 0;
  background: rgba(15, 23, 42, 0.35);
  display: flex;
  align-items: center;
  justify-content: center;
  z-index: 250;
  padding: 20px;
}

.modal-panel {
  width: 100%;
  max-width: 520px;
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
  padding: 13px 16px;
  border-bottom: 1px solid var(--border);
}

.modal-title {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  font-size: 14.5px;
  font-weight: 700;
}

.modal-body {
  padding: 16px;
  display: flex;
  flex-direction: column;
  gap: 16px;
  max-height: 70vh;
  overflow-y: auto;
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
  overflow: hidden;
  max-height: 156px;
  overflow-y: auto;
}

.printer-item {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 9px 12px;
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
  font-size: 12.5px;
}

.default-tag {
  font-size: 10.5px;
  padding: 1px 6px;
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
  font-size: 11.5px;
  color: var(--text-secondary);
}

.check-icon {
  color: var(--accent-primary);
  flex-shrink: 0;
}

.printer-empty {
  padding: 12px;
  background: var(--bg-subtle);
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-md);
  color: var(--text-secondary);
  font-size: 12px;
}

.hint-text {
  margin: 6px 0 0;
  font-size: 11.5px;
  color: var(--text-muted);
}

.setting-grid {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 10px;
}

.field {
  display: flex;
  flex-direction: column;
  gap: 5px;
}

.field label {
  font-size: 12px;
  font-weight: 600;
  color: var(--text-secondary);
}

.field select {
  height: 32px;
  padding: 0 8px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--bg-surface);
}

.seg-group {
  display: grid;
  grid-template-columns: 1fr 1fr;
  height: 32px;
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

.excel-print-opts {
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 10px 12px;
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
}

.checkbox-row {
  display: flex;
  align-items: center;
  gap: 8px;
  font-size: 12.5px;
  cursor: pointer;
}

.modal-foot {
  display: flex;
  align-items: center;
  justify-content: flex-end;
  gap: 8px;
  padding: 12px 16px;
  border-top: 1px solid var(--border);
  background: var(--bg-subtle);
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
