<script setup lang="ts">
import { computed, onBeforeUnmount, watch } from "vue";
import { Marked } from "marked";
import DOMPurify from "dompurify";
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  Download,
  RefreshCw,
  RotateCcw,
  ShieldCheck,
  X,
} from "lucide-vue-next";
import type {
  DownloadedUpdateInfo,
  UpdateCheckResult,
  UpdateProgressEvent,
} from "../api/office";

const props = defineProps<{
  open: boolean;
  currentVersion: string;
  checking: boolean;
  downloading: boolean;
  applying: boolean;
  error: string | null;
  checkResult: UpdateCheckResult | null;
  progress: UpdateProgressEvent | null;
  stagedUpdate: DownloadedUpdateInfo | null;
}>();

const emit = defineEmits<{
  (e: "close"): void;
  (e: "recheck"): void;
  (e: "start-update"): void;
  (e: "cancel-download"): void;
}>();

const mdParser = new Marked({
  gfm: true,
  breaks: true,
});

const selectedAsset = computed(() => {
  const res = props.checkResult;
  if (!res) return null;
  if (res.can_hot_swap && res.preferred_asset) return res.preferred_asset;
  return res.fallback_installer || res.preferred_asset || null;
});

const hasMatchingStaged = computed(() => {
  return Boolean(
    props.stagedUpdate &&
      props.checkResult?.has_update &&
      props.stagedUpdate.target_version === props.checkResult.latest_version
  );
});

const canStartUpdate = computed(() => {
  const res = props.checkResult;
  if (!res || !res.has_update) return false;
  if (props.downloading || props.applying || props.checking) return false;
  if (hasMatchingStaged.value) return true;
  return Boolean(selectedAsset.value && res.sha256sums_url);
});

const notesHtml = computed(() => {
  const rawNotes = (props.checkResult?.notes || "").trim();
  if (!rawNotes) return "";
  const raw = mdParser.parse(rawNotes) as string;
  return DOMPurify.sanitize(raw, {
    USE_PROFILES: { html: true },
    FORBID_TAGS: ["script", "style", "iframe", "object", "embed", "form", "img"],
    FORBID_ATTR: ["onerror", "onload", "onclick", "onmouseover"],
  });
});

function formatBytes(bytes: number): string {
  if (!bytes || bytes <= 0) return "0 B";
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatDate(iso?: string | null): string {
  if (!iso) return "";
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  const pad = (n: number) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

const stageLabel = computed(() => {
  const st = props.progress?.stage;
  if (st === "fetching_sums") return "正在获取 SHA256 校验清单...";
  if (st === "downloading") return "正在下载更新包...";
  if (st === "verifying") return "正在校验 SHA-256 与文件签名信息...";
  if (st === "ready") return "校验通过，准备重启更新";
  return "正在准备更新...";
});

const progressPercent = computed(() => {
  const p = props.progress?.percent ?? 0;
  return Math.max(0, Math.min(100, Math.round(p)));
});

function onBackdropClick() {
  if (!props.downloading && !props.applying) {
    emit("close");
  }
}

function onModalKeydown(e: KeyboardEvent) {
  if (e.key === "Escape" && props.open && !props.downloading && !props.applying) {
    emit("close");
  }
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
  <div v-if="open" class="modal-backdrop no-print" @click.self="onBackdropClick">
    <div class="modal-panel" role="dialog" aria-modal="true" aria-label="检查更新">
      <div class="modal-head">
        <div class="modal-title">
          <Download :size="17" />
          软件更新
          <span class="ver-chip">v{{ currentVersion }}</span>
        </div>
        <button
          class="btn btn-icon"
          :disabled="downloading || applying"
          @click="emit('close')"
          title="关闭"
        >
          <X :size="16" />
        </button>
      </div>

      <div class="modal-body">
        <!-- Checking -->
        <div v-if="checking && !checkResult" class="state-box">
          <RefreshCw :size="20" class="spin state-icon info" />
          <div class="state-title">正在检查新版本...</div>
          <div class="state-desc">正在安全连接只读分发源验证最新版本</div>
        </div>

        <!-- Error -->
        <div v-else-if="error && !downloading" class="alert-box alert-error">
          <AlertTriangle :size="16" class="alert-icon" />
          <div class="alert-content">
            <div class="alert-title">更新操作未完成</div>
            <div class="alert-desc">{{ error }}</div>
          </div>
        </div>

        <!-- Up to date -->
        <div
          v-else-if="checkResult && !checkResult.has_update"
          class="state-box state-ok"
        >
          <CheckCircle2 :size="24" class="state-icon ok" />
          <div class="state-title">当前已是最新版本</div>
          <div class="state-desc">
            LiteOffice v{{ checkResult.current_version }}
            <template v-if="checkResult.latest_version !== checkResult.current_version">
              （分发源最新：v{{ checkResult.latest_version }}）
            </template>
          </div>
        </div>

        <!-- New version available -->
        <template v-if="checkResult && checkResult.has_update">
          <section class="version-banner">
            <div class="ver-compare">
              <span class="ver-old">v{{ checkResult.current_version }}</span>
              <ArrowRight :size="15" class="ver-arrow" />
              <span class="ver-new">v{{ checkResult.latest_version }}</span>
            </div>
            <div class="ver-meta">
              <span v-if="selectedAsset" class="mode-pill">
                {{
                  selectedAsset.kind === "portable_exe"
                    ? "绿色单文件热替换"
                    : "安装程序更新"
                }}
                · {{ formatBytes(selectedAsset.size) }}
              </span>
              <span v-if="checkResult.published_at" class="meta-date">
                {{ formatDate(checkResult.published_at) }}
              </span>
            </div>
          </section>

          <div
            v-if="!checkResult.can_hot_swap && checkResult.writable_reason"
            class="alert-box alert-warn"
          >
            <AlertTriangle :size="15" class="alert-icon" />
            <div class="alert-content">
              <div class="alert-desc">{{ checkResult.writable_reason }}</div>
            </div>
          </div>

          <div v-if="checkResult.is_dev_build" class="alert-box alert-warn">
            <AlertTriangle :size="15" class="alert-icon" />
            <div class="alert-content">
              <div class="alert-desc">
                当前为开发调试构建，支持完整下载与校验，但会拦截原地替换重启以保护调试文件。
              </div>
            </div>
          </div>

          <section v-if="notesHtml" class="notes-card">
            <div class="notes-head">更新内容</div>
            <div class="notes-body" v-html="notesHtml"></div>
          </section>
          <section v-else class="notes-card notes-empty">
            <div class="notes-head">更新内容</div>
            <div class="notes-body muted">暂无详细更新说明。</div>
          </section>

          <div class="security-row">
            <ShieldCheck :size="14" class="sec-icon" />
            <span>
              免令牌 HTTPS 分发 · 下载后强制校验 SHA-256 与 Windows PE 版本信息
            </span>
          </div>

          <!-- Progress -->
          <section v-if="downloading || applying" class="progress-card">
            <div class="progress-head">
              <span>{{ applying ? "正在替换并重启 LiteOffice..." : stageLabel }}</span>
              <span class="progress-pct">
                {{ progress?.stage === "downloading" ? `${progressPercent}%` : "" }}
              </span>
            </div>
            <div class="progress-track">
              <div
                class="progress-bar"
                :class="{
                  indeterminate:
                    applying || !progress || progress.stage !== 'downloading' || progress.total === 0,
                }"
                :style="
                  progress?.stage === 'downloading' && progress.total > 0
                    ? { width: `${progressPercent}%` }
                    : undefined
                "
              ></div>
            </div>
            <div v-if="progress && progress.stage === 'downloading'" class="progress-meta">
              <span>
                {{ formatBytes(progress.downloaded) }}
                <template v-if="progress.total > 0">
                  / {{ formatBytes(progress.total) }}
                </template>
              </span>
              <span v-if="progress.speed_bps > 0">
                {{ formatBytes(progress.speed_bps) }}/s
              </span>
            </div>
          </section>

          <div v-else-if="hasMatchingStaged" class="alert-box alert-ok">
            <CheckCircle2 :size="15" class="alert-icon" />
            <div class="alert-content">
              <div class="alert-desc">
                v{{ stagedUpdate?.target_version }} 更新包已下载并通过全部校验，点击下方按钮即可重启完成更新。
              </div>
            </div>
          </div>
        </template>
      </div>

      <div class="modal-foot">
        <button
          class="btn btn-outline"
          :disabled="checking || downloading || applying"
          @click="emit('recheck')"
        >
          <RefreshCw :size="14" :class="{ spin: checking }" />
          重新检查
        </button>

        <div class="foot-right">
          <button
            v-if="downloading"
            class="btn btn-outline"
            @click="emit('cancel-download')"
          >
            取消下载
          </button>
          <button
            v-else
            class="btn btn-outline"
            :disabled="applying"
            @click="emit('close')"
          >
            关闭
          </button>

          <button
            v-if="checkResult?.has_update"
            class="btn btn-primary"
            :disabled="!canStartUpdate"
            @click="emit('start-update')"
          >
            <RotateCcw v-if="hasMatchingStaged" :size="14" />
            <Download v-else :size="14" />
            <template v-if="applying">正在重启...</template>
            <template v-else-if="downloading">正在下载...</template>
            <template v-else-if="hasMatchingStaged">立即重启完成更新</template>
            <template v-else-if="selectedAsset?.kind === 'installer'">
              下载并运行安装程序
            </template>
            <template v-else>一键下载并重启更新</template>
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
  z-index: 270;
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

.ver-chip {
  font-family: var(--font-mono);
  font-size: 11px;
  font-weight: 600;
  padding: 1px 7px;
  border-radius: 99px;
  background: var(--bg-hover);
  color: var(--text-secondary);
}

.modal-body {
  padding: 16px;
  display: flex;
  flex-direction: column;
  gap: 12px;
  max-height: 68vh;
  overflow-y: auto;
}

.state-box {
  padding: 26px 16px;
  text-align: center;
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--bg-subtle);
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
}

.state-icon.info {
  color: var(--accent-primary);
}

.state-icon.ok {
  color: #16a34a;
}

.state-title {
  font-size: 14px;
  font-weight: 700;
  color: var(--text-primary);
}

.state-desc {
  font-size: 12px;
  color: var(--text-secondary);
}

.version-banner {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  flex-wrap: wrap;
  padding: 12px 14px;
  border-radius: var(--radius-md);
  background: var(--accent-primary-soft);
  border: 1px solid #bfdbfe;
}

.ver-compare {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  font-family: var(--font-mono);
  font-size: 14px;
}

.ver-old {
  color: var(--text-secondary);
  font-weight: 600;
}

.ver-arrow {
  color: var(--accent-primary);
}

.ver-new {
  color: var(--accent-primary);
  font-weight: 700;
}

.ver-meta {
  display: flex;
  flex-direction: column;
  align-items: flex-end;
  gap: 3px;
}

.mode-pill {
  font-size: 11px;
  font-weight: 600;
  color: #1e40af;
  background: #dbeafe;
  padding: 2px 8px;
  border-radius: 99px;
}

.meta-date {
  font-size: 11px;
  color: var(--text-muted);
}

.notes-card {
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  overflow: hidden;
}

.notes-head {
  padding: 7px 12px;
  font-size: 12px;
  font-weight: 600;
  color: var(--text-secondary);
  background: var(--bg-subtle);
  border-bottom: 1px solid var(--border);
}

.notes-body {
  padding: 10px 12px;
  font-size: 12.5px;
  line-height: 1.6;
  color: var(--text-primary);
  max-height: 200px;
  overflow-y: auto;
}

.notes-body :deep(h1),
.notes-body :deep(h2),
.notes-body :deep(h3) {
  font-size: 13px;
  margin: 8px 0 4px;
}

.notes-body :deep(ul),
.notes-body :deep(ol) {
  margin: 4px 0 8px;
  padding-left: 20px;
}

.notes-body :deep(p) {
  margin: 4px 0;
}

.notes-body :deep(code) {
  font-family: var(--font-mono);
  font-size: 11.5px;
  background: var(--bg-hover);
  padding: 1px 4px;
  border-radius: 4px;
}

.notes-body.muted {
  color: var(--text-muted);
}

.security-row {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 11.5px;
  color: var(--text-muted);
}

.sec-icon {
  color: #16a34a;
  flex-shrink: 0;
}

.alert-box {
  display: flex;
  align-items: flex-start;
  gap: 9px;
  padding: 9px 12px;
  border-radius: var(--radius-md);
  font-size: 12px;
  line-height: 1.5;
}

.alert-icon {
  flex-shrink: 0;
  margin-top: 2px;
}

.alert-title {
  font-weight: 600;
  margin-bottom: 2px;
}

.alert-error {
  background: var(--accent-danger-soft);
  border: 1px solid #fecaca;
  color: #991b1b;
}

.alert-warn {
  background: var(--accent-warn-soft);
  border: 1px solid var(--accent-warn-border);
  color: var(--accent-warn);
}

.alert-ok {
  background: #f0fdf4;
  border: 1px solid #bbf7d0;
  color: #166534;
}

.progress-card {
  padding: 10px 12px;
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--bg-subtle);
  display: flex;
  flex-direction: column;
  gap: 7px;
}

.progress-head,
.progress-meta {
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-size: 12px;
}

.progress-pct {
  font-family: var(--font-mono);
  font-weight: 700;
  color: var(--accent-primary);
}

.progress-meta {
  font-family: var(--font-mono);
  font-size: 11px;
  color: var(--text-muted);
}

.progress-track {
  height: 7px;
  border-radius: 99px;
  background: var(--bg-active);
  overflow: hidden;
}

.progress-bar {
  height: 100%;
  border-radius: 99px;
  background: var(--accent-primary);
  transition: width 150ms linear;
}

.progress-bar.indeterminate {
  width: 38%;
  animation: slide 1.1s ease-in-out infinite;
}

@keyframes slide {
  0% {
    transform: translateX(-100%);
  }
  100% {
    transform: translateX(300%);
  }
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

@keyframes spin {
  to {
    transform: rotate(360deg);
  }
}

.spin {
  animation: spin 0.8s linear infinite;
}
</style>
