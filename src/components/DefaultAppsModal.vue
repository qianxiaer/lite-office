<script setup lang="ts">
import { onBeforeUnmount, watch } from "vue";
import { AppWindow, ExternalLink, RefreshCw, ShieldCheck, Trash2, X } from "lucide-vue-next";
import type { AssociationSummary } from "../api/office";
import FileTypeIcon from "./FileTypeIcon.vue";

function extBadgeClass(ext: string): string {
  const e = ext.toLowerCase();
  if (e === ".csv") return "csv";
  if (e === ".xlsx" || e === ".xls" || e === ".xlsm") return "excel";
  if (e === ".pptx" || e === ".ppt") return "ppt";
  if (e === ".md") return "markdown";
  return "word";
}

const props = defineProps<{
  open: boolean;
  loading: boolean;
  busy: boolean;
  summary: AssociationSummary | null;
}>();

const emit = defineEmits<{
  (e: "close"): void;
  (e: "refresh"): void;
  (e: "register-and-open"): void;
  (e: "open-settings"): void;
  (e: "unregister"): void;
}>();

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
</script>

<template>
  <div v-if="open" class="modal-backdrop no-print" @click.self="emit('close')">
    <div class="modal-panel" role="dialog" aria-modal="true" aria-label="设置默认打开软件">
      <div class="modal-head">
        <div class="modal-title">
          <AppWindow :size="17" />
          设置默认打开软件
        </div>
        <button class="btn btn-icon" @click="emit('close')" title="关闭">
          <X :size="16" />
        </button>
      </div>

      <div class="modal-body">
        <section class="intro-box">
          <ShieldCheck :size="16" class="intro-icon" />
          <div>
            <div class="intro-title">免管理员权限，仅注册当前用户（HKCU）</div>
            <div class="intro-desc">
              点击下方注册后，右键文件「打开方式」会立即出现 <strong>LiteOffice</strong>；随后在弹出的 Windows「默认应用」页面手动勾选所需格式即可双击直开。
            </div>
          </div>
        </section>

        <section class="status-section">
          <div class="section-row">
            <span class="section-label">支持的文件格式</span>
            <button class="btn btn-outline btn-xs" :disabled="loading || busy" @click="emit('refresh')">
              <RefreshCw :size="12" :class="{ spin: loading }" />
              刷新状态
            </button>
          </div>

          <ul v-if="summary" class="assoc-list">
            <li v-for="item in summary.items" :key="item.ext" class="assoc-item">
              <div class="assoc-left">
                <FileTypeIcon :ext="item.ext" :size="24" />
                <span class="ext-badge" :class="extBadgeClass(item.ext)">
                  {{ item.ext }}
                </span>
                <div class="assoc-meta">
                  <div class="assoc-label">{{ item.label }}</div>
                  <div v-if="item.current_default_prog_id" class="assoc-cur">
                    当前默认：{{ item.current_default_prog_id }}
                  </div>
                </div>
              </div>
              <div class="assoc-badges">
                <span v-if="item.is_default" class="pill pill-success">已设默认</span>
                <span v-else-if="item.registered_to_current" class="pill pill-info">已注册</span>
                <span v-else class="pill pill-muted">未注册</span>
              </div>
            </li>
          </ul>
          <div v-else class="assoc-empty">正在读取当前关联状态...</div>

          <div v-if="summary?.exe_path" class="exe-path-row" :title="summary.exe_path">
            程序路径：{{ summary.exe_path }}
          </div>
          <p class="hint-text">
            提示：绿色单文件若日后移动到其他目录，请在新位置打开 LiteOffice 再点击一次注册以更新路径。
          </p>
        </section>
      </div>

      <div class="modal-foot">
        <button
          class="btn btn-outline btn-danger-ghost"
          :disabled="busy || !summary?.app_registered"
          @click="emit('unregister')"
        >
          <Trash2 :size="14" />
          取消注册
        </button>
        <div class="foot-right">
          <button class="btn btn-outline" :disabled="busy" @click="emit('open-settings')">
            <ExternalLink :size="14" />
            仅打开系统设置
          </button>
          <button class="btn btn-primary" :disabled="busy" @click="emit('register-and-open')">
            <AppWindow :size="14" />
            {{ busy ? "正在处理..." : "注册并打开默认应用设置" }}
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
  background: rgba(15, 23, 42, 0.35);
  display: flex;
  align-items: center;
  justify-content: center;
  z-index: 260;
  padding: 20px;
}

.modal-panel {
  width: 100%;
  max-width: 560px;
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
  gap: 14px;
  max-height: 70vh;
  overflow-y: auto;
}

.intro-box {
  display: flex;
  align-items: flex-start;
  gap: 10px;
  padding: 10px 12px;
  background: var(--accent-primary-soft);
  border: 1px solid #bfdbfe;
  border-radius: var(--radius-md);
  color: #1e3a8a;
  font-size: 12px;
  line-height: 1.55;
}

.intro-icon {
  flex-shrink: 0;
  margin-top: 2px;
  color: var(--accent-primary);
}

.intro-title {
  font-weight: 600;
  margin-bottom: 2px;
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

.assoc-list {
  list-style: none;
  margin: 0;
  padding: 0;
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  overflow: hidden;
}

.assoc-item {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  padding: 9px 12px;
  background: var(--bg-surface);
}

.assoc-item + .assoc-item {
  border-top: 1px solid var(--border);
}

.assoc-left {
  display: flex;
  align-items: center;
  gap: 10px;
  min-width: 0;
}

.ext-badge {
  min-width: 48px;
  text-align: center;
  padding: 2px 6px;
  border-radius: 5px;
  font-family: var(--font-mono);
  font-size: 11.5px;
  font-weight: 700;
}

.ext-badge.excel {
  background: var(--accent-excel-soft);
  color: var(--accent-excel);
  border: 1px solid #bbf7d0;
}

.ext-badge.csv {
  background: #f0fdfa;
  color: #0d9488;
  border: 1px solid #99f6e4;
}

.ext-badge.word {
  background: var(--accent-word-soft);
  color: var(--accent-word);
  border: 1px solid #bfdbfe;
}

.ext-badge.ppt {
  background: var(--accent-ppt-soft);
  color: var(--accent-ppt);
  border: 1px solid #fed7aa;
}

.ext-badge.markdown {
  background: #f1f5f9;
  color: #334155;
  border: 1px solid #cbd5e1;
}

.assoc-meta {
  min-width: 0;
}

.assoc-label {
  font-size: 12.5px;
  font-weight: 600;
  color: var(--text-primary);
}

.assoc-cur {
  font-size: 11px;
  color: var(--text-muted);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  max-width: 300px;
}

.pill {
  font-size: 11px;
  font-weight: 600;
  padding: 2px 8px;
  border-radius: 99px;
  white-space: nowrap;
}

.pill-success {
  background: #dcfce7;
  color: #166534;
}

.pill-info {
  background: #dbeafe;
  color: #1e40af;
}

.pill-muted {
  background: var(--bg-hover);
  color: var(--text-muted);
}

.assoc-empty {
  padding: 18px;
  text-align: center;
  color: var(--text-muted);
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-md);
}

.exe-path-row {
  margin-top: 8px;
  padding: 6px 9px;
  background: var(--bg-subtle);
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  font-family: var(--font-mono);
  font-size: 11px;
  color: var(--text-secondary);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.hint-text {
  margin: 6px 0 0;
  font-size: 11.5px;
  color: var(--text-muted);
}

.modal-foot {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding: 12px 16px;
  border-top: 1px solid var(--border);
  background: var(--bg-subtle);
}

.foot-right {
  display: flex;
  align-items: center;
  gap: 8px;
}

.btn-danger-ghost:hover:not(:disabled) {
  color: var(--accent-danger);
  border-color: #fecaca;
  background: var(--accent-danger-soft);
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
