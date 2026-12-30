<script setup lang="ts">
import { computed, nextTick, onMounted, ref, watch } from "vue";
import { renderAsync } from "docx-preview";
import {
  Eye,
  Edit3,
  Plus,
  Trash2,
  ZoomIn,
  ZoomOut,
  Search,
  Check,
  Info,
  RotateCcw,
} from "lucide-vue-next";
import type { DocxBlock, WordDocumentData } from "../api/office";
import type { PrintPreviewPayload } from "../utils/printLayout";

const props = defineProps<{
  data: WordDocumentData;
}>();

const emit = defineEmits<{
  (e: "dirty", dirty: boolean): void;
  (e: "update-stats", stats: string): void;
  (e: "apply-patch", updates: { id: number; text: string }[]): void;
  (e: "notice", text: string): void;
}>();

const hasPreview = computed(() => Boolean(props.data.docx_base64));
/** Existing docx / converted doc: safe in-place edit, with or without a
 *  preview payload (large files skip the preview to save memory). */
const isSafeEdit = computed(
  () =>
    Boolean(props.data.working_docx_path) &&
    (props.data.mode === "docx_native" || props.data.mode === "doc_converted")
);
const activeMode = ref<"preview" | "edit">(hasPreview.value ? "preview" : "edit");
const zoom = ref(100);
const previewHost = ref<HTMLElement | null>(null);
const filterText = ref("");
const renderError = ref<string | null>(null);

// Editable copy of blocks
const draftBlocks = ref<DocxBlock[]>([]);
const originalMap = ref<Map<number, string>>(new Map());
const originalStyleMap = ref<Map<number, string>>(new Map());

const stateError = computed<string | null>(() => {
  const d = props.data;
  if (d.mode === "docx_native" || d.mode === "doc_converted") {
    if (!d.working_docx_path) {
      return "文档状态不一致：缺少工作文件路径，已禁用编辑与保存，请重新打开该文件。";
    }
  }
  if (d.mode === "new_doc" && d.working_docx_path) {
    return "文档状态不一致：新建文档不应有工作文件路径，已禁用保存，请新建文档后重试。";
  }
  const ids = new Set<number>();
  for (const b of d.blocks) {
    if (ids.has(b.id)) return "文档状态不一致：段落编号重复，已禁用编辑与保存。";
    ids.add(b.id);
  }
  return null;
});

function currentDirty(): boolean {
  if (isSafeEdit.value) return changedUpdates.value.length > 0;
  // Freeform: dirty when draft differs from the last synced original.
  if (draftBlocks.value.length !== originalMap.value.size) return true;
  return draftBlocks.value.some(
    (b) =>
      originalMap.value.get(b.id) !== b.text ||
      (originalStyleMap.value.get(b.id) || "") !== (b.style_hint || "")
  );
}

function syncDraftFromProps() {
  // Merge instead of blindly replacing: edits made while a save was in
  // flight must survive the save-result refresh.
  const oldOriginal = originalMap.value;
  const oldDraft = new Map(draftBlocks.value.map((b) => [b.id, b]));
  const merged: DocxBlock[] = props.data.blocks.map((b) => {
    const draft = oldDraft.get(b.id);
    const wasEdited =
      draft !== undefined &&
      oldOriginal.get(b.id) !== undefined &&
      draft.text !== oldOriginal.get(b.id);
    if (wasEdited && draft.text !== b.text) {
      return { ...b, text: draft.text, style_hint: draft.style_hint };
    }
    if (
      draft !== undefined &&
      (originalStyleMap.value.get(b.id) || "") !== (draft.style_hint || "")
    ) {
      return { ...b, style_hint: draft.style_hint };
    }
    return { ...b };
  });
  // Keep freeform blocks added during the save (unknown to the result).
  if (!isSafeEdit.value) {
    for (const b of draftBlocks.value) {
      if (!props.data.blocks.some((x) => x.id === b.id) && !oldOriginal.has(b.id)) {
        merged.push({ ...b });
      }
    }
  }
  draftBlocks.value = merged;
  const map = new Map<number, string>();
  const styleMap = new Map<number, string>();
  for (const b of props.data.blocks) {
    map.set(b.id, b.text);
    styleMap.set(b.id, b.style_hint || "");
  }
  originalMap.value = map;
  originalStyleMap.value = styleMap;
  emit("dirty", currentDirty());
}

watch(
  () => props.data,
  async () => {
    syncDraftFromProps();
    if (!hasPreview.value) {
      activeMode.value = "edit";
    }
    await nextTick();
    if (hasPreview.value) {
      await renderDocxPreview();
    }
  },
  { deep: false }
);

function base64ToArrayBuffer(b64: string): ArrayBuffer {
  const binary = atob(b64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) bytes[i] = binary.charCodeAt(i);
  return bytes.buffer;
}

let renderToken = 0;
let renderedForB64: string | null = null;
let renderInFlight: Promise<void> | null = null;

function sanitizePreviewDom(root: HTMLElement) {
  root
    .querySelectorAll("script, iframe, object, embed, form, link, meta, base")
    .forEach((el) => el.remove());
  root.querySelectorAll("*").forEach((el) => {
    for (const attr of Array.from(el.attributes)) {
      const name = attr.name.toLowerCase();
      const value = attr.value.trim().toLowerCase();
      if (
        name.startsWith("on") ||
        ((name === "href" || name === "src" || name === "xlink:href") &&
          (value.startsWith("javascript:") || value.startsWith("vbscript:")))
      ) {
        el.removeAttribute(attr.name);
      }
    }
  });
  root.querySelectorAll("a").forEach((a) => {
    a.removeAttribute("target");
    a.setAttribute("rel", "noopener noreferrer");
  });
}

async function renderDocxPreview(force = false) {
  if (!props.data.docx_base64 || !previewHost.value) return;
  const b64 = props.data.docx_base64;
  // Already showing exactly this payload (tab switch back, print prep,
  // double render after save): re-rendering would reset scroll and burn
  // seconds on a large document for identical output.
  if (!force && renderedForB64 === b64 && previewHost.value.childElementCount > 0) {
    return;
  }
  if (renderInFlight) {
    // Serialize: concurrent renders append into the same host and
    // interleave duplicate pages.
    await renderInFlight;
    return renderDocxPreview(force);
  }
  const token = ++renderToken;
  renderError.value = null;
  const run = (async () => {
    if (!previewHost.value) return;
    previewHost.value.innerHTML = "";
    try {
      const buf = base64ToArrayBuffer(b64);
      await renderAsync(buf, previewHost.value, undefined, {
        className: "docx",
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        ignoreFonts: false,
        breakPages: true,
        useBase64URL: true,
        // Embedded HTML chunks are untrusted markup; never render them.
        renderAltChunks: false,
      } as Parameters<typeof renderAsync>[3]);
      if (token !== renderToken) return;
      renderedForB64 = b64;
      if (previewHost.value) sanitizePreviewDom(previewHost.value);
    } catch (err) {
      if (token !== renderToken) return;
      renderedForB64 = null;
      renderError.value = err instanceof Error ? err.message : String(err);
    }
  })();
  renderInFlight = run;
  try {
    await run;
  } finally {
    if (renderInFlight === run) renderInFlight = null;
  }
  // Data changed while rendering: render the latest payload once.
  if (props.data.docx_base64 && props.data.docx_base64 !== renderedForB64 && !renderError.value) {
    await renderDocxPreview();
  }
}

function onPreviewClick(e: MouseEvent) {
  const anchor = (e.target as HTMLElement).closest("a");
  if (!anchor) return;
  e.preventDefault();
  const href = anchor.getAttribute("href") || "";
  if (/^(https?:|mailto:)/i.test(href)) {
    emit("notice", `文档内链接未自动打开（安全原因）：${href}`);
  } else if (href) {
    emit("notice", "已拦截文档内的不安全链接。");
  }
}

onMounted(async () => {
  syncDraftFromProps();
  await nextTick();
  if (hasPreview.value) {
    await renderDocxPreview();
  }
});

const changedUpdates = computed(() => {
  const list: { id: number; text: string }[] = [];
  for (const b of draftBlocks.value) {
    const orig = originalMap.value.get(b.id);
    if (orig !== undefined && orig !== b.text) {
      list.push({ id: b.id, text: b.text });
    }
  }
  return list;
});

const totalChars = computed(() => {
  return draftBlocks.value.reduce((sum, b) => sum + b.text.replace(/\s+/g, "").length, 0);
});

watch(
  [totalChars, () => draftBlocks.value.length, () => props.data.mode],
  () => {
    const modeLabel =
      props.data.mode === "docx_native"
        ? "DOCX 原格式模式"
        : props.data.mode === "doc_converted"
          ? "DOC 已转换"
          : props.data.mode === "doc_fallback"
            ? "DOC 文本提取模式"
            : "新建 DOCX";
    emit("update-stats", `${modeLabel} · ${draftBlocks.value.length} 段 · ${totalChars.value} 字`);
  },
  { immediate: true }
);

function onBlockInput() {
  emit("dirty", currentDirty());
}

function resetBlock(b: DocxBlock) {
  const orig = originalMap.value.get(b.id);
  if (orig !== undefined) {
    b.text = orig;
    onBlockInput();
  }
}

function isBlockModified(b: DocxBlock): boolean {
  const orig = originalMap.value.get(b.id);
  return orig !== undefined && orig !== b.text;
}

const filteredBlocks = computed(() => {
  const q = filterText.value.trim().toLowerCase();
  return draftBlocks.value.filter((b) => {
    if (!q) return true;
    return b.text.toLowerCase().includes(q);
  });
});

// Rendering 20000 textareas at once freezes the tab; page them in.
const blockRenderLimit = ref(500);
watch(filterText, () => {
  blockRenderLimit.value = 500;
});
const visibleBlocks = computed(() => filteredBlocks.value.slice(0, blockRenderLimit.value));
const visibleFreeBlocks = computed(() =>
  draftBlocks.value.slice(0, blockRenderLimit.value)
);

function addFreeBlock(isHeading = false) {
  const nextId = draftBlocks.value.reduce((m, b) => Math.max(m, b.id), -1) + 1;
  blockRenderLimit.value = Math.max(blockRenderLimit.value, draftBlocks.value.length + 1);
  draftBlocks.value.push({
    id: nextId,
    kind: "paragraph",
    text: "",
    style_hint: isHeading ? "Heading1" : "Normal",
  });
  emit("dirty", currentDirty());
}

function removeFreeBlock(idx: number) {
  const block = draftBlocks.value[idx];
  if (
    block &&
    block.text.trim() !== "" &&
    !window.confirm("确定删除这一段吗？删除后无法撤销。")
  ) {
    return;
  }
  draftBlocks.value.splice(idx, 1);
  emit("dirty", currentDirty());
}

function toggleHeading(b: DocxBlock) {
  b.style_hint = isHeading(b) ? "Normal" : "Heading1";
  emit("dirty", currentDirty());
}

function isHeading(b: DocxBlock): boolean {
  return (b.style_hint || "").toLowerCase().includes("heading") || (b.style_hint || "").toLowerCase().includes("title");
}

function getPendingUpdates() {
  return changedUpdates.value;
}

function getFreeformBlocks() {
  return draftBlocks.value.map((b) => ({
    text: b.text,
    is_heading: isHeading(b),
  }));
}

async function switchToPreview() {
  activeMode.value = "preview";
  await nextTick();
  await renderDocxPreview();
}

/** Draft text must print when there are unsaved safe-edit changes (the
 *  docx preview still shows the old wording). */
const printUsesDraft = computed(
  () => isSafeEdit.value && (!hasPreview.value || changedUpdates.value.length > 0)
);

async function prepareForPrint(): Promise<void> {
  if (hasPreview.value && !printUsesDraft.value) {
    await switchToPreview();
  }
  await nextTick();
}

async function getPrintPreviewData(): Promise<PrintPreviewPayload> {
  if (hasPreview.value && !printUsesDraft.value) {
    await renderDocxPreview();
    await nextTick();
    const host = previewHost.value;
    if (host) {
      const stylesCss = Array.from(host.querySelectorAll("style"))
        .map((s) => s.textContent || "")
        .join("\n");
      const sectionHtmls = Array.from(
        host.querySelectorAll(".docx-wrapper > section.docx")
      ).map((sec) => sec.outerHTML);
      if (sectionHtmls.length > 0) {
        return { kind: "word_docx", stylesCss, sectionHtmls };
      }
    }
  }
  return {
    kind: "word_draft",
    blocks: draftBlocks.value
      .filter((b) => b.text.trim() !== "")
      .map((b) => ({ text: b.text, isHeading: isHeading(b) })),
  };
}

function applyPrintPageFilter(selectedPages: Set<number> | null) {
  const host = previewHost.value;
  if (!host) return;
  const sections = host.querySelectorAll(".docx-wrapper > section.docx");
  sections.forEach((sec, idx) => {
    if (selectedPages && !selectedPages.has(idx + 1)) {
      sec.classList.add("print-page-excluded");
    } else {
      sec.classList.remove("print-page-excluded");
    }
  });
}

defineExpose({
  getPendingUpdates,
  getFreeformBlocks,
  hasPreview,
  switchToPreview,
  prepareForPrint,
  getPrintPreviewData,
  applyPrintPageFilter,
  printUsesDraft,
  stateError,
});
</script>

<template>
  <div class="word-workspace">
    <div v-if="data.notice" class="notice-banner no-print">
      <Info :size="14" />
      <span>{{ data.notice }}</span>
    </div>
    <div
      v-for="(warning, wi) in data.warnings || []"
      :key="wi"
      class="notice-banner notice-warn no-print"
      role="alert"
    >
      <Info :size="14" />
      <span>{{ warning }}</span>
    </div>
    <div v-if="stateError" class="notice-banner notice-error no-print" role="alert">
      <Info :size="14" />
      <span>{{ stateError }}</span>
    </div>

    <!-- Word subbar -->
    <div class="word-subbar no-print">
      <div v-if="isSafeEdit" class="mode-switch">
        <button
          class="mode-btn"
          :class="{ active: activeMode === 'preview' }"
          :disabled="!hasPreview"
          :title="hasPreview ? '' : '文档较大，已跳过分页预览'"
          @click="switchToPreview"
        >
          <Eye :size="14" />
          阅读 & 打印视图
        </button>
        <button
          class="mode-btn"
          :class="{ active: activeMode === 'edit' }"
          @click="activeMode = 'edit'"
        >
          <Edit3 :size="14" />
          安全改字
          <span v-if="changedUpdates.length > 0" class="mod-badge">{{ changedUpdates.length }}</span>
        </button>
      </div>
      <div v-else class="free-mode-label">
        <Edit3 :size="14" />
        <span>{{ data.mode === "new_doc" ? "新建文档编辑" : "DOC 文本编辑（另存为 .docx）" }}</span>
      </div>

      <div class="spacer"></div>

      <template v-if="isSafeEdit && hasPreview && activeMode === 'preview'">
        <button class="btn btn-icon" @click="zoom = Math.max(60, zoom - 10)" title="缩小">
          <ZoomOut :size="14" />
        </button>
        <span class="zoom-label">{{ zoom }}%</span>
        <button class="btn btn-icon" @click="zoom = Math.min(180, zoom + 10)" title="放大">
          <ZoomIn :size="14" />
        </button>
      </template>

      <template v-else-if="isSafeEdit && activeMode === 'edit'">
        <div class="block-search">
          <Search :size="13" />
          <input v-model="filterText" placeholder="筛选段落或表格文字..." />
        </div>
        <button
          class="btn btn-primary btn-xs"
          :disabled="changedUpdates.length === 0 || Boolean(stateError)"
          @click="emit('apply-patch', changedUpdates)"
        >
          <Check :size="13" />
          应用修改并保存 ({{ changedUpdates.length }})
        </button>
      </template>

      <template v-else>
        <button class="btn btn-outline btn-xs" @click="addFreeBlock(true)">
          <Plus :size="12" />添加标题
        </button>
        <button class="btn btn-outline btn-xs" @click="addFreeBlock(false)">
          <Plus :size="12" />添加段落
        </button>
      </template>
    </div>

    <!-- High-fidelity docx preview & print surface -->
    <div
      v-show="hasPreview && activeMode === 'preview'"
      class="word-preview-scroll"
      :class="{ 'print-suppressed': printUsesDraft }"
      @click="onPreviewClick"
    >
      <div v-if="renderError" class="render-error no-print">
        渲染预览失败：{{ renderError }}（仍可切换到“安全改字”查看文字）
      </div>
      <div class="docx-zoom-frame" :style="{ zoom: `${zoom}%` }">
        <div ref="previewHost"></div>
      </div>
    </div>

    <!-- Print surface for unsaved safe-edit changes -->
    <div v-if="printUsesDraft || !isSafeEdit" class="word-draft-print print-only" aria-hidden="true">
      <template v-for="b in draftBlocks" :key="`print-${b.id}`">
        <h1 v-if="isHeading(b) && b.text.trim()">{{ b.text }}</h1>
        <p v-else-if="b.text.trim()">{{ b.text }}</p>
      </template>
    </div>

    <!-- Safe in-place XML block editor (for existing docx / converted doc) -->
    <div
      v-if="isSafeEdit && activeMode === 'edit'"
      class="word-blocks-scroll no-print"
    >
      <div class="blocks-container">
        <div class="blocks-tip">
          安全改字模式仅原位替换文字节点，尽量保留原文档的页眉页脚、字体样式、表格边框与图片；页眉页脚等部件的文字不在此处显示。
        </div>

        <div
          v-for="b in visibleBlocks"
          :key="b.id"
          class="block-card"
          :class="{ modified: isBlockModified(b), empty: b.text.trim() === '' }"
        >
          <div class="block-meta">
            <span class="block-tag" :class="{ table: b.kind === 'table_cell' }">
              {{
                b.kind === "table_cell"
                  ? `表格${b.table_index} · 第${b.row_index}行第${b.col_index}列`
                  : isHeading(b)
                    ? "标题段落"
                    : `段落 #${b.id + 1}`
              }}
            </span>
            <button
              v-if="isBlockModified(b)"
              class="btn-reset"
              title="还原为原文"
              @click="resetBlock(b)"
            >
              <RotateCcw :size="12" />还原
            </button>
          </div>
          <textarea
            v-model="b.text"
            class="block-textarea"
            :rows="Math.max(1, Math.min(6, Math.ceil((b.text.length + 1) / 48)))"
            placeholder="（空段落）"
            :disabled="Boolean(stateError)"
            :aria-label="`段落 ${b.id + 1} 编辑`"
            @input="onBlockInput"
          ></textarea>
        </div>

        <div v-if="filteredBlocks.length === 0" class="empty-filter">
          未找到包含“{{ filterText }}”的段落。
        </div>
        <button
          v-if="filteredBlocks.length > visibleBlocks.length"
          class="btn btn-outline"
          @click="blockRenderLimit += 500"
        >
          加载更多段落（已显示 {{ visibleBlocks.length }} / {{ filteredBlocks.length }}）
        </button>
      </div>
    </div>

    <!-- Freeform paper editor (for new_doc & .doc zero-dependency fallback) -->
    <div v-if="!isSafeEdit" class="word-preview-scroll print-suppressed">
      <div class="word-paper-editor">
        <div
          v-for="(b, idx) in visibleFreeBlocks"
          :key="b.id"
          class="paper-block-row"
        >
          <textarea
            v-model="b.text"
            class="paper-textarea"
            :class="{ heading: isHeading(b) }"
            :rows="Math.max(1, Math.ceil((b.text.length + 1) / (isHeading(b) ? 28 : 44)))"
            :placeholder="isHeading(b) ? '输入标题...' : '输入正文内容...'"
            @input="onBlockInput"
          ></textarea>
          <div class="paper-block-tools no-print">
            <button
              class="mini-tool"
              :title="isHeading(b) ? '转为正文' : '转为标题'"
              @click="toggleHeading(b)"
            >
              {{ isHeading(b) ? "正文" : "标题" }}
            </button>
            <button
              class="mini-tool danger"
              title="删除此段"
              @click="removeFreeBlock(idx)"
            >
              <Trash2 :size="12" />
            </button>
          </div>
        </div>
        <button
          v-if="draftBlocks.length > visibleFreeBlocks.length"
          class="add-paper-line no-print"
          @click="blockRenderLimit += 500"
        >
          加载更多段落（已显示 {{ visibleFreeBlocks.length }} / {{ draftBlocks.length }}）
        </button>
        <button class="add-paper-line no-print" @click="addFreeBlock(false)">
          <Plus :size="14" /> 添加新段落
        </button>
      </div>
    </div>
  </div>
</template>

<style scoped>
.word-workspace {
  flex: 1;
  min-height: 0;
  display: flex;
  flex-direction: column;
}

.word-subbar {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 6px 12px;
  background: var(--bg-surface);
  border-bottom: 1px solid var(--border);
  flex-shrink: 0;
}

.mode-switch {
  display: inline-flex;
  padding: 2px;
  border-radius: var(--radius-sm);
  background: var(--bg-hover);
  gap: 2px;
}

.mode-btn {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  height: 26px;
  padding: 0 11px;
  border: none;
  border-radius: 4px;
  background: transparent;
  color: var(--text-secondary);
  font-size: 12px;
  font-weight: 500;
}

.mode-btn.active {
  background: var(--bg-surface);
  color: var(--accent-word);
  font-weight: 600;
  box-shadow: var(--shadow-sm);
}

.mod-badge {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 17px;
  height: 17px;
  padding: 0 4px;
  border-radius: 99px;
  background: var(--accent-warn);
  color: #ffffff;
  font-size: 10.5px;
  font-weight: 700;
}

.free-mode-label {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 12.5px;
  font-weight: 600;
  color: var(--accent-word);
}

.spacer {
  flex: 1;
}

.zoom-label {
  min-width: 40px;
  text-align: center;
  font-size: 12px;
  color: var(--text-secondary);
  font-family: var(--font-mono);
}

.block-search {
  display: flex;
  align-items: center;
  gap: 5px;
  height: 26px;
  padding: 0 8px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--bg-subtle);
  color: var(--text-muted);
}

.block-search input {
  border: none;
  outline: none;
  background: transparent;
  width: 165px;
  font-size: 12px;
}

.btn-xs {
  height: 26px;
  padding: 0 10px;
  font-size: 12px;
}

.word-preview-scroll {
  flex: 1;
  min-height: 0;
  overflow: auto;
  padding: 20px 16px 40px;
  background: #e9edf3;
}

.docx-zoom-frame {
  width: max-content;
  min-width: 100%;
  margin: 0 auto;
  display: flex;
  justify-content: center;
}

.notice-warn {
  background: #fffbeb;
  color: #92400e;
  border-bottom-color: #fde68a;
}

.notice-error {
  background: var(--accent-danger-soft);
  color: var(--accent-danger);
  border-bottom-color: #fecaca;
}

.word-draft-print {
  font-size: 12pt;
  line-height: 1.7;
  color: #000;
}

.word-draft-print h1 {
  font-size: 18pt;
  margin: 0.6em 0 0.4em;
  white-space: pre-wrap;
}

.word-draft-print p {
  margin: 0.35em 0;
  white-space: pre-wrap;
}

.word-preview-scroll :deep(.docx-wrapper) {
  background: transparent;
  padding: 0;
}

.word-preview-scroll :deep(.docx-wrapper > section.docx) {
  box-shadow: var(--shadow-paper);
  margin-bottom: 18px;
  background: #ffffff;
}

.render-error {
  max-width: 680px;
  margin: 0 auto 14px;
  padding: 10px 14px;
  background: var(--accent-danger-soft);
  color: var(--accent-danger);
  border: 1px solid #fecaca;
  border-radius: var(--radius-md);
  font-size: 12.5px;
}

/* Safe block editor */
.word-blocks-scroll {
  flex: 1;
  min-height: 0;
  overflow: auto;
  padding: 18px 20px 40px;
  background: var(--bg-app);
}

.blocks-container {
  max-width: 820px;
  margin: 0 auto;
  display: flex;
  flex-direction: column;
  gap: 10px;
}

.blocks-tip {
  padding: 9px 12px;
  background: var(--accent-word-soft);
  border: 1px solid #bfdbfe;
  border-radius: var(--radius-md);
  color: #1e40af;
  font-size: 12px;
}

.block-card {
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  padding: 8px 10px;
  transition: border-color var(--transition-fast);
}

.block-card.modified {
  border-color: #f59e0b;
  background: #fffdf5;
}

.block-card.empty {
  opacity: 0.72;
}

.block-meta {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-bottom: 5px;
}

.block-tag {
  font-size: 11px;
  font-weight: 600;
  color: var(--text-muted);
  background: var(--bg-subtle);
  padding: 1px 7px;
  border-radius: 4px;
}

.block-tag.table {
  color: var(--accent-excel);
  background: var(--accent-excel-soft);
}

.btn-reset {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  border: none;
  background: transparent;
  color: var(--accent-warn);
  font-size: 11.5px;
  padding: 1px 6px;
  border-radius: 4px;
}

.btn-reset:hover {
  background: var(--accent-warn-soft);
}

.block-textarea {
  width: 100%;
  border: 1px solid transparent;
  border-radius: 4px;
  padding: 5px 7px;
  background: transparent;
  resize: vertical;
  font-size: 13.5px;
  line-height: 1.6;
  outline: none;
}

.block-textarea:focus {
  border-color: var(--accent-word);
  background: #ffffff;
}

.empty-filter {
  text-align: center;
  padding: 36px;
  color: var(--text-muted);
}

/* Paper editor */
.word-paper-editor {
  max-width: 794px; /* ~A4 at 96dpi */
  min-height: 1000px;
  margin: 0 auto;
  background: #ffffff;
  box-shadow: var(--shadow-paper);
  padding: 58px 66px;
  display: flex;
  flex-direction: column;
  gap: 10px;
}

.paper-block-row {
  position: relative;
  display: flex;
  align-items: flex-start;
  gap: 8px;
}

.paper-textarea {
  flex: 1;
  border: 1px solid transparent;
  border-radius: 4px;
  padding: 4px 6px;
  background: transparent;
  resize: none;
  font-size: 14px;
  line-height: 1.75;
  color: #0f172a;
  outline: none;
}

.paper-textarea.heading {
  font-size: 21px;
  font-weight: 700;
  line-height: 1.4;
  margin-top: 8px;
}

.paper-textarea:focus {
  border-color: #bfdbfe;
  background: #f8fbff;
}

.paper-block-tools {
  display: flex;
  align-items: center;
  gap: 3px;
  opacity: 0;
  transition: opacity var(--transition-fast);
  padding-top: 4px;
}

.paper-block-row:hover .paper-block-tools,
.paper-block-row:focus-within .paper-block-tools {
  opacity: 1;
}

.mini-tool {
  height: 22px;
  padding: 0 6px;
  border: 1px solid var(--border);
  border-radius: 4px;
  background: var(--bg-surface);
  color: var(--text-secondary);
  font-size: 11px;
}

.mini-tool.danger:hover {
  color: var(--accent-danger);
  border-color: #fecaca;
}

.add-paper-line {
  margin-top: 10px;
  display: inline-flex;
  align-items: center;
  gap: 5px;
  align-self: flex-start;
  height: 30px;
  padding: 0 12px;
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-sm);
  background: transparent;
  color: var(--text-muted);
  font-size: 12px;
}

.add-paper-line:hover {
  border-color: var(--accent-word);
  color: var(--accent-word);
  background: var(--accent-word-soft);
}
</style>
