<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, watch } from "vue";
import { Marked } from "marked";
import DOMPurify from "dompurify";
import {
  Bold,
  Code2,
  Columns2,
  Edit3,
  Eye,
  Heading2,
  Italic,
  List,
  ListOrdered,
  ListTree,
  Quote,
  Search,
  Table2,
  ZoomIn,
  ZoomOut,
  Info,
} from "lucide-vue-next";
import type { MarkdownDocumentData } from "../api/office";
import type { MarkdownPrintPreviewPayload } from "../utils/printLayout";
import ContextMenu, { type ContextMenuItem } from "./ContextMenu.vue";

const props = defineProps<{
  data: MarkdownDocumentData;
}>();

const emit = defineEmits<{
  (e: "dirty", dirty: boolean): void;
  (e: "update-stats", stats: string): void;
  (e: "notice", text: string): void;
  (e: "request-print"): void;
}>();

interface TocItem {
  id: string;
  slug: string;
  level: number;
  text: string;
}

const activeMode = ref<"preview" | "split" | "edit">(props.data.path ? "preview" : "edit");
const draftContent = ref(props.data.content);
const savedContent = ref(props.data.content);
const zoom = ref(100);
const showToc = ref(true);
const searchOpen = ref(false);
const searchQuery = ref("");
const searchInputEl = ref<HTMLInputElement | null>(null);
const editorEl = ref<HTMLTextAreaElement | null>(null);
const previewScrollEl = ref<HTMLElement | null>(null);
const previewPaperEl = ref<HTMLElement | null>(null);
const renderedHtml = ref("");
const tocItems = ref<TocItem[]>([]);
let previewDirty = false;

const mdParser = new Marked({
  gfm: true,
  breaks: true,
});

function baseSlugOf(text: string): string {
  return text
    .toLowerCase()
    .trim()
    .replace(/[^\p{L}\p{N}\s-]/gu, "")
    .replace(/\s+/g, "-")
    .slice(0, 48);
}

function slugify(base: string, idx: number): string {
  return base ? `md-${base}-${idx}` : `md-heading-${idx}`;
}

function rebuildPreview() {
  const raw = mdParser.parse(draftContent.value) as string;
  const clean = DOMPurify.sanitize(raw, {
    USE_PROFILES: { html: true },
    FORBID_TAGS: ["script", "style", "iframe", "object", "embed", "form"],
    FORBID_ATTR: ["onerror", "onload", "onclick", "onmouseover"],
  });

  // Assign deterministic heading IDs and collect TOC in a detached container.
  const tpl = document.createElement("template");
  tpl.innerHTML = clean;
  const headings: TocItem[] = [];
  let hIdx = 0;
  tpl.content.querySelectorAll("h1, h2, h3, h4").forEach((el) => {
    const text = (el.textContent || "").trim();
    if (!text) return;
    const baseSlug = baseSlugOf(text);
    const id = slugify(baseSlug, ++hIdx);
    el.id = id;
    headings.push({
      id,
      slug: baseSlug,
      level: Number(el.tagName.slice(1)),
      text,
    });
  });

  // Add safe rel metadata to links; clicks are intercepted by onPreviewClick.
  tpl.content.querySelectorAll("a[href]").forEach((a) => {
    const href = (a.getAttribute("href") || "").trim();
    if (/^javascript:/i.test(href) || /^vbscript:/i.test(href) || /^data:/i.test(href)) {
      a.removeAttribute("href");
      return;
    }
    a.setAttribute("rel", "noopener noreferrer");
    a.setAttribute("title", href);
  });

  renderedHtml.value = tpl.innerHTML;
  tocItems.value = headings;
}

watch(
  () => props.data,
  (val) => {
    draftContent.value = val.content;
    savedContent.value = val.content;
    activeMode.value = val.path ? "preview" : "edit";
    rebuildPreview();
    emit("dirty", false);
  },
  { immediate: true, deep: false }
);

let renderTimer: number | null = null;
watch(draftContent, () => {
  if (activeMode.value === "edit") {
    previewDirty = true;
    return;
  }
  if (renderTimer !== null) window.clearTimeout(renderTimer);
  renderTimer = window.setTimeout(() => {
    renderTimer = null;
    previewDirty = false;
    rebuildPreview();
  }, 60);
});

watch(activeMode, (mode) => {
  if (mode !== "edit" && previewDirty) {
    previewDirty = false;
    rebuildPreview();
  }
});

onBeforeUnmount(() => {
  if (renderTimer !== null) {
    window.clearTimeout(renderTimer);
    renderTimer = null;
  }
});

const lineCount = computed(() => {
  if (!draftContent.value) return 0;
  return draftContent.value.split("\n").length;
});

const charCount = computed(() => {
  return draftContent.value.replace(/\s+/g, "").length;
});

watch(
  [lineCount, charCount, () => props.data.encoding, () => props.data.line_ending],
  () => {
    emit(
      "update-stats",
      `MD · ${props.data.encoding} · ${props.data.line_ending} · ${lineCount.value} 行 · ${charCount.value} 字`
    );
  },
  { immediate: true }
);

function onInput() {
  emit("dirty", draftContent.value !== savedContent.value);
}

function insertSnippet(before: string, after = "", placeholder = "") {
  const ta = editorEl.value;
  if (!ta) {
    draftContent.value += `${before}${placeholder}${after}`;
    onInput();
    return;
  }
  const start = ta.selectionStart;
  const end = ta.selectionEnd;
  const selected = draftContent.value.slice(start, end) || placeholder;
  const next =
    draftContent.value.slice(0, start) +
    before +
    selected +
    after +
    draftContent.value.slice(end);
  draftContent.value = next;
  onInput();
  nextTick(() => {
    ta.focus();
    ta.setSelectionRange(start + before.length, start + before.length + selected.length);
  });
}

function onEditorKeydown(e: KeyboardEvent) {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
    e.preventDefault();
    searchOpen.value = true;
    nextTick(() => searchInputEl.value?.focus());
    return;
  }
  if (e.key === "Tab") {
    e.preventDefault();
    insertSnippet("  ");
  }
}

function findNextInSource() {
  const q = searchQuery.value;
  const ta = editorEl.value;
  if (!q || !ta) return;
  const haystack = draftContent.value.toLowerCase();
  const needle = q.toLowerCase();
  let idx = haystack.indexOf(needle, ta.selectionEnd);
  if (idx < 0) idx = haystack.indexOf(needle, 0);
  if (idx < 0) {
    emit("notice", `未找到“${q}”`);
    return;
  }
  ta.focus();
  ta.setSelectionRange(idx, idx + q.length);
}

function jumpToHeading(id: string) {
  const container = previewPaperEl.value;
  const scroller = previewScrollEl.value;
  if (!container || !scroller) return;
  const target = container.querySelector<HTMLElement>(`#${CSS.escape(id)}`);
  if (!target) return;
  target.scrollIntoView({ behavior: "smooth", block: "start" });
}

async function onPreviewClick(e: MouseEvent) {
  const anchor = (e.target as HTMLElement | null)?.closest("a[href]") as HTMLAnchorElement | null;
  if (!anchor) return;
  e.preventDefault();
  const href = anchor.getAttribute("href") || "";
  if (href.startsWith("#")) {
    const rawId = href.slice(1);
    let decoded = rawId;
    try {
      decoded = decodeURIComponent(rawId);
    } catch {
      decoded = rawId;
    }
    const decodedLower = decoded.toLowerCase();
    const hit = tocItems.value.find(
      (t) =>
        t.id === rawId ||
        t.id === decoded ||
        t.slug === decodedLower ||
        t.text === decoded
    );
    if (hit) jumpToHeading(hit.id);
    return;
  }
  try {
    await navigator.clipboard.writeText(href);
    emit("notice", `已拦截外部跳转并复制链接：${href}`);
  } catch {
    emit("notice", `外部链接：${href}`);
  }
}

function getContent(): string {
  return draftContent.value;
}

function markSaved(content: string) {
  savedContent.value = content;
  if (draftContent.value === content) {
    emit("dirty", false);
  }
}

function flushPreviewForPrint() {
  if (renderTimer !== null) {
    window.clearTimeout(renderTimer);
    renderTimer = null;
  }
  previewDirty = false;
  rebuildPreview();
}

function getPrintPreviewData(): MarkdownPrintPreviewPayload {
  flushPreviewForPrint();
  return {
    kind: "markdown",
    html: renderedHtml.value,
  };
}

const mdCtxMenu = ref<{ open: boolean; x: number; y: number; items: ContextMenuItem[] }>({
  open: false,
  x: 0,
  y: 0,
  items: [],
});

async function copyMdText(text: string) {
  try {
    await navigator.clipboard.writeText(text);
    emit("notice", "已复制到剪贴板");
  } catch {
    emit("notice", "无法写入系统剪贴板");
  }
}

async function copyOrCutMdSelection(isCut: boolean) {
  const ta = editorEl.value;
  if (!ta) return;
  const start = ta.selectionStart;
  const end = ta.selectionEnd;
  if (end <= start) return;
  const selected = draftContent.value.slice(start, end);
  await copyMdText(selected);
  if (isCut) {
    draftContent.value = draftContent.value.slice(0, start) + draftContent.value.slice(end);
    onInput();
    await nextTick();
    ta.focus();
    ta.setSelectionRange(start, start);
  }
}

async function pasteIntoMdEditor() {
  const ta = editorEl.value;
  if (!ta) return;
  try {
    const clip = await navigator.clipboard.readText();
    if (!clip) return;
    const start = ta.selectionStart;
    const end = ta.selectionEnd;
    draftContent.value = draftContent.value.slice(0, start) + clip + draftContent.value.slice(end);
    onInput();
    await nextTick();
    ta.focus();
    const pos = start + clip.length;
    ta.setSelectionRange(pos, pos);
  } catch {
    emit("notice", "浏览器限制读取剪贴板，请直接使用 Ctrl+V 粘贴");
  }
}

function onEditorContextMenu(e: MouseEvent) {
  e.preventDefault();
  const ta = editorEl.value;
  const hasSel = Boolean(ta && ta.selectionEnd > ta.selectionStart);
  const items: ContextMenuItem[] = [
    {
      id: "md-ed-copy",
      label: "复制",
      shortcut: "Ctrl+C",
      disabled: !hasSel,
      action: () => void copyOrCutMdSelection(false),
    },
    {
      id: "md-ed-cut",
      label: "剪切",
      shortcut: "Ctrl+X",
      disabled: !hasSel,
      action: () => void copyOrCutMdSelection(true),
    },
    {
      id: "md-ed-paste",
      label: "粘贴",
      shortcut: "Ctrl+V",
      action: () => void pasteIntoMdEditor(),
    },
    { kind: "divider" },
    {
      id: "md-ed-insert-sub",
      label: "快捷插入",
      children: [
        { id: "md-ins-h2", label: "二级标题", action: () => insertSnippet("\n## ", "\n", "小节标题") },
        { id: "md-ins-bold", label: "粗体", action: () => insertSnippet("**", "**", "加粗文本") },
        { id: "md-ins-italic", label: "斜体", action: () => insertSnippet("*", "*", "斜体文本") },
        { id: "md-ins-quote", label: "引用块", action: () => insertSnippet("\n> ", "\n", "引用内容") },
        { id: "md-ins-code", label: "代码块", action: () => insertSnippet("\n```text\n", "\n```\n", "代码内容") },
        {
          id: "md-ins-tbl",
          label: "表格",
          action: () => insertSnippet("\n| 列一 | 列二 |\n| :--- | :--- |\n| 内容 | 内容 |\n"),
        },
        { id: "md-ins-hr", label: "分割线", action: () => insertSnippet("\n---\n") },
      ],
    },
    {
      id: "md-ed-find",
      label: "查找",
      shortcut: "Ctrl+F",
      action: () => {
        searchOpen.value = true;
        void nextTick(() => searchInputEl.value?.focus());
      },
    },
    { kind: "divider" },
    {
      id: "md-ed-mode-sub",
      label: "视图模式",
      children: [
        {
          id: "md-m-prev",
          label: "阅读 & 打印",
          checked: activeMode.value === "preview",
          action: () => {
            activeMode.value = "preview";
          },
        },
        {
          id: "md-m-split",
          label: "分栏编辑",
          checked: activeMode.value === "split",
          action: () => {
            activeMode.value = "split";
          },
        },
        {
          id: "md-m-edit",
          label: "源码编辑",
          checked: activeMode.value === "edit",
          action: () => {
            activeMode.value = "edit";
          },
        },
      ],
    },
    {
      id: "md-ed-print",
      label: "打印预览...",
      shortcut: "Ctrl+P",
      action: () => emit("request-print"),
    },
  ];
  mdCtxMenu.value = { open: true, x: e.clientX, y: e.clientY, items };
}

function onPreviewContextMenu(e: MouseEvent) {
  e.preventDefault();
  const selText = (window.getSelection()?.toString() || "").trim();
  const items: ContextMenuItem[] = [
    selText
      ? {
          id: "md-pv-copy-sel",
          label: "复制选中文字",
          shortcut: "Ctrl+C",
          action: () => void copyMdText(selText),
        }
      : {
          id: "md-pv-copy-all",
          label: "复制全文 Markdown",
          action: () => void copyMdText(draftContent.value),
        },
    { kind: "divider" },
    {
      id: "md-pv-toc",
      label: "显示目录大纲",
      checked: showToc.value && tocItems.value.length > 0,
      disabled: tocItems.value.length === 0,
      action: () => {
        showToc.value = !showToc.value;
      },
    },
    {
      id: "md-pv-mode-sub",
      label: "视图模式",
      children: [
        {
          id: "md-pv-m-prev",
          label: "阅读 & 打印",
          checked: activeMode.value === "preview",
          action: () => {
            activeMode.value = "preview";
          },
        },
        {
          id: "md-pv-m-split",
          label: "分栏编辑",
          checked: activeMode.value === "split",
          action: () => {
            activeMode.value = "split";
          },
        },
        {
          id: "md-pv-m-edit",
          label: "源码编辑",
          checked: activeMode.value === "edit",
          action: () => {
            activeMode.value = "edit";
          },
        },
      ],
    },
    {
      id: "md-pv-zoom-sub",
      label: `页面缩放 (${zoom.value}%)`,
      children: [
        {
          id: "md-z-in",
          label: "放大 +10%",
          action: () => {
            zoom.value = Math.min(160, zoom.value + 10);
          },
        },
        {
          id: "md-z-out",
          label: "缩小 -10%",
          action: () => {
            zoom.value = Math.max(70, zoom.value - 10);
          },
        },
        {
          id: "md-z-reset",
          label: "恢复默认 (100%)",
          action: () => {
            zoom.value = 100;
          },
        },
      ],
    },
    { kind: "divider" },
    {
      id: "md-pv-print",
      label: "打印预览...",
      shortcut: "Ctrl+P",
      action: () => emit("request-print"),
    },
  ];
  mdCtxMenu.value = { open: true, x: e.clientX, y: e.clientY, items };
}

defineExpose({
  getContent,
  markSaved,
  flushPreviewForPrint,
  getPrintPreviewData,
});
</script>

<template>
  <div class="md-workspace">
    <div
      v-for="(w, i) in data.warnings || []"
      :key="i"
      class="notice-banner no-print"
      role="alert"
    >
      <Info :size="14" />
      <span>{{ w }}</span>
    </div>

    <div class="md-subbar no-print">
      <div class="mode-switch">
        <button
          class="mode-btn"
          :class="{ active: activeMode === 'preview' }"
          @click="activeMode = 'preview'"
        >
          <Eye :size="14" />
          阅读 & 打印
        </button>
        <button
          class="mode-btn"
          :class="{ active: activeMode === 'split' }"
          @click="activeMode = 'split'"
        >
          <Columns2 :size="14" />
          分栏编辑
        </button>
        <button
          class="mode-btn"
          :class="{ active: activeMode === 'edit' }"
          @click="activeMode = 'edit'"
        >
          <Edit3 :size="14" />
          源码编辑
        </button>
      </div>

      <template v-if="activeMode !== 'preview'">
        <div class="toolbar-divider"></div>
        <button class="btn btn-icon" title="插入二级标题" @click="insertSnippet('\n## ', '\n', '小节标题')">
          <Heading2 :size="14" />
        </button>
        <button class="btn btn-icon" title="粗体" @click="insertSnippet('**', '**', '加粗文本')">
          <Bold :size="14" />
        </button>
        <button class="btn btn-icon" title="斜体" @click="insertSnippet('*', '*', '斜体文本')">
          <Italic :size="14" />
        </button>
        <button class="btn btn-icon" title="引用" @click="insertSnippet('\n> ', '\n', '引用内容')">
          <Quote :size="14" />
        </button>
        <button class="btn btn-icon" title="无序列表" @click="insertSnippet('\n- ', '\n', '列表项')">
          <List :size="14" />
        </button>
        <button class="btn btn-icon" title="有序列表" @click="insertSnippet('\n1. ', '\n', '列表项')">
          <ListOrdered :size="14" />
        </button>
        <button class="btn btn-icon" title="代码块" @click="insertSnippet('\n```text\n', '\n```\n', '代码内容')">
          <Code2 :size="14" />
        </button>
        <button
          class="btn btn-icon"
          title="插入表格"
          @click="insertSnippet('\n| 列一 | 列二 |\n| :--- | :--- |\n| 内容 | 内容 |\n')"
        >
          <Table2 :size="14" />
        </button>
      </template>

      <div class="spacer"></div>

      <template v-if="activeMode !== 'preview'">
        <div v-if="searchOpen" class="md-search-box">
          <input
            ref="searchInputEl"
            v-model="searchQuery"
            class="md-search-input"
            placeholder="查找并回车跳转"
            @keydown.enter="findNextInSource"
            @keydown.esc="searchOpen = false"
          />
          <button class="btn btn-xs" @click="findNextInSource">下一个</button>
          <button class="btn btn-xs" @click="searchOpen = false">关</button>
        </div>
        <button v-else class="btn btn-outline btn-xs" title="查找 (Ctrl+F)" @click="searchOpen = true">
          <Search :size="12" />查找
        </button>
      </template>

      <template v-if="activeMode !== 'edit'">
        <button
          class="btn btn-icon"
          :class="{ active: showToc && tocItems.length > 0 }"
          :disabled="tocItems.length === 0"
          title="显示/隐藏目录大纲"
          @click="showToc = !showToc"
        >
          <ListTree :size="14" />
        </button>
        <button class="btn btn-icon" title="缩小" @click="zoom = Math.max(70, zoom - 10)">
          <ZoomOut :size="14" />
        </button>
        <span class="zoom-label">{{ zoom }}%</span>
        <button class="btn btn-icon" title="放大" @click="zoom = Math.min(160, zoom + 10)">
          <ZoomIn :size="14" />
        </button>
      </template>
    </div>

    <div class="md-body" :class="`mode-${activeMode}`">
      <!-- Source editor pane -->
      <div v-show="activeMode === 'edit' || activeMode === 'split'" class="md-editor-pane no-print">
        <textarea
          ref="editorEl"
          v-model="draftContent"
          class="md-textarea"
          spellcheck="false"
          placeholder="在此输入 Markdown 内容（支持标题、列表、表格、任务清单与代码块）..."
          @input="onInput"
          @keydown="onEditorKeydown"
          @contextmenu="onEditorContextMenu"
        ></textarea>
      </div>

      <!-- Preview / print surface (always in DOM so Ctrl+P works from any mode) -->
      <div
        ref="previewScrollEl"
        class="md-preview-scroll"
        :class="{ 'print-only': activeMode === 'edit' }"
        @contextmenu="onPreviewContextMenu"
      >
        <div
          class="md-zoom-frame"
          :style="{ zoom: `${zoom}%` }"
        >
          <article
            ref="previewPaperEl"
            class="md-paper"
            v-html="renderedHtml"
            @click="onPreviewClick"
          ></article>
        </div>
      </div>

      <!-- Outline TOC -->
      <aside
        v-if="showToc && tocItems.length > 0 && activeMode !== 'edit'"
        class="md-toc-pane no-print"
        aria-label="文档目录"
      >
        <div class="md-toc-title">目录大纲</div>
        <button
          v-for="item in tocItems"
          :key="item.id"
          class="md-toc-item"
          :style="{ paddingLeft: `${8 + (item.level - 1) * 12}px` }"
          :title="item.text"
          @click="jumpToHeading(item.id)"
        >
          {{ item.text }}
        </button>
      </aside>
    </div>

    <ContextMenu
      :open="mdCtxMenu.open"
      :x="mdCtxMenu.x"
      :y="mdCtxMenu.y"
      :items="mdCtxMenu.items"
      @close="mdCtxMenu.open = false"
    />
  </div>
</template>

<style scoped>
.md-workspace {
  flex: 1;
  min-height: 0;
  display: flex;
  flex-direction: column;
}

.md-subbar {
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 6px 12px;
  background: var(--bg-surface);
  border-bottom: 1px solid var(--border);
  flex-shrink: 0;
  overflow-x: auto;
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
  gap: 5px;
  height: 26px;
  padding: 0 10px;
  border: none;
  border-radius: 4px;
  background: transparent;
  color: var(--text-secondary);
  font-size: 12px;
  font-weight: 500;
  white-space: nowrap;
}

.mode-btn.active {
  background: var(--bg-surface);
  color: var(--accent-md);
  font-weight: 600;
  box-shadow: var(--shadow-sm);
}

.spacer {
  flex: 1;
}

.btn-xs {
  height: 26px;
  padding: 0 8px;
  font-size: 11.5px;
}

.zoom-label {
  min-width: 38px;
  text-align: center;
  font-size: 12px;
  color: var(--text-secondary);
  font-family: var(--font-mono);
}

.md-search-box {
  display: flex;
  align-items: center;
  gap: 4px;
}

.md-search-input {
  height: 26px;
  width: 150px;
  padding: 0 8px;
  border: 1px solid var(--border-strong);
  border-radius: var(--radius-sm);
  font-size: 12px;
}

.md-body {
  flex: 1;
  min-height: 0;
  display: flex;
  overflow: hidden;
}

.md-editor-pane {
  flex: 1;
  min-width: 0;
  display: flex;
  background: #ffffff;
  border-right: 1px solid var(--border);
}

.md-body.mode-edit .md-editor-pane {
  border-right: none;
}

.md-textarea {
  flex: 1;
  width: 100%;
  height: 100%;
  border: none;
  outline: none;
  resize: none;
  padding: 20px 24px;
  font-family: var(--font-mono);
  font-size: 13.5px;
  line-height: 1.75;
  color: var(--text-primary);
  background: #ffffff;
}

.md-preview-scroll {
  flex: 1;
  min-width: 0;
  overflow: auto;
  padding: 22px 18px 44px;
  background: #e9edf3;
}

.md-body.mode-split .md-preview-scroll {
  background: #f5f7fa;
}

.md-zoom-frame {
  width: 100%;
  display: flex;
  justify-content: center;
}

.md-paper {
  width: 100%;
  max-width: 820px;
  min-width: 0;
  min-height: 920px;
  background: #ffffff;
  box-shadow: var(--shadow-paper);
  padding: 44px 48px;
  color: #1e293b;
  font-size: 14.5px;
  line-height: 1.75;
  word-break: break-word;
}

@media (max-width: 1060px) {
  .md-toc-pane {
    width: 176px;
  }
  .md-paper {
    padding: 32px 30px;
  }
}

.md-paper :deep(h1),
.md-paper :deep(h2),
.md-paper :deep(h3),
.md-paper :deep(h4) {
  color: #0f172a;
  font-weight: 700;
  line-height: 1.35;
  margin: 1.4em 0 0.6em;
  scroll-margin-top: 18px;
}

.md-paper :deep(h1) {
  font-size: 1.9em;
  margin-top: 0;
  padding-bottom: 0.35em;
  border-bottom: 1px solid #e2e8f0;
}

.md-paper :deep(h2) {
  font-size: 1.45em;
  padding-bottom: 0.25em;
  border-bottom: 1px solid #eef2f7;
}

.md-paper :deep(h3) {
  font-size: 1.2em;
}

.md-paper :deep(p) {
  margin: 0.7em 0;
}

.md-paper :deep(a) {
  color: var(--accent-md);
  text-decoration: none;
  border-bottom: 1px solid rgba(15, 118, 110, 0.35);
}

.md-paper :deep(a:hover) {
  border-bottom-color: var(--accent-md);
}

.md-paper :deep(ul),
.md-paper :deep(ol) {
  margin: 0.6em 0;
  padding-left: 1.6em;
}

.md-paper :deep(li) {
  margin: 0.25em 0;
}

.md-paper :deep(blockquote) {
  margin: 0.9em 0;
  padding: 0.5em 1em;
  border-left: 3px solid var(--accent-md);
  background: #f0fdfa;
  color: #334155;
  border-radius: 0 4px 4px 0;
}

.md-paper :deep(code) {
  font-family: var(--font-mono);
  font-size: 0.9em;
  padding: 1px 5px;
  border-radius: 4px;
  background: #f1f5f9;
  color: #0f172a;
}

.md-paper :deep(pre) {
  margin: 0.9em 0;
  padding: 12px 14px;
  border-radius: 6px;
  background: #f8fafc;
  border: 1px solid #e2e8f0;
  overflow-x: auto;
  line-height: 1.55;
}

.md-paper :deep(pre code) {
  padding: 0;
  background: transparent;
  font-size: 12.5px;
}

.md-paper :deep(table) {
  width: 100%;
  border-collapse: collapse;
  margin: 1em 0;
  font-size: 13.5px;
}

.md-paper :deep(th),
.md-paper :deep(td) {
  border: 1px solid #cbd5e1;
  padding: 6px 10px;
  text-align: left;
}

.md-paper :deep(th) {
  background: #f8fafc;
  font-weight: 600;
}

.md-paper :deep(hr) {
  border: none;
  border-top: 1px solid #e2e8f0;
  margin: 1.4em 0;
}

.md-paper :deep(img) {
  max-width: 100%;
  height: auto;
  border-radius: 4px;
}

.md-toc-pane {
  width: 210px;
  flex-shrink: 0;
  background: var(--bg-surface);
  border-left: 1px solid var(--border);
  overflow-y: auto;
  padding: 12px 8px;
  display: flex;
  flex-direction: column;
  gap: 2px;
}

.md-toc-title {
  font-size: 11.5px;
  font-weight: 700;
  color: var(--text-muted);
  padding: 0 8px 6px;
  border-bottom: 1px solid var(--border);
  margin-bottom: 4px;
}

.md-toc-item {
  border: none;
  background: transparent;
  text-align: left;
  padding: 5px 8px;
  border-radius: 4px;
  font-size: 12px;
  color: var(--text-secondary);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.md-toc-item:hover {
  background: var(--accent-md-soft);
  color: var(--accent-md);
}
</style>
