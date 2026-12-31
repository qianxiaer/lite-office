<script setup lang="ts">
import { ref } from "vue";
import { AppWindow, FolderOpen, Clock, Trash2, Upload } from "lucide-vue-next";
import FileTypeIcon from "./FileTypeIcon.vue";
import ContextMenu, { type ContextMenuItem } from "./ContextMenu.vue";

export interface RecentFileItem {
  path: string;
  name: string;
  kind: "excel" | "word" | "markdown" | "ppt";
  openedAt: number;
}

const props = defineProps<{
  recentFiles: RecentFileItem[];
}>();

const emit = defineEmits<{
  (e: "open-dialog"): void;
  (e: "new-excel"): void;
  (e: "new-word"): void;
  (e: "new-ppt"): void;
  (e: "new-markdown"): void;
  (e: "open-recent", path: string): void;
  (e: "remove-recent", path: string): void;
  (e: "clear-recent"): void;
  (e: "open-default-apps"): void;
  (e: "notice", text: string): void;
}>();

const ctxMenu = ref<{ open: boolean; x: number; y: number; items: ContextMenuItem[] }>({
  open: false,
  x: 0,
  y: 0,
  items: [],
});

async function copyRecentPath(path: string) {
  try {
    await navigator.clipboard.writeText(path);
    emit("notice", "已复制文件路径");
  } catch {
    emit("notice", "复制路径失败，请检查系统剪贴板权限");
  }
}

function onRecentContextMenu(item: RecentFileItem, e: MouseEvent) {
  ctxMenu.value = {
    open: true,
    x: e.clientX,
    y: e.clientY,
    items: [
      {
        id: "welcome-recent-open",
        label: "打开文件",
        action: () => emit("open-recent", item.path),
      },
      {
        id: "welcome-recent-copy",
        label: "复制完整路径",
        action: () => void copyRecentPath(item.path),
      },
      { kind: "divider" },
      {
        id: "welcome-recent-remove",
        label: "从此列表移除",
        action: () => emit("remove-recent", item.path),
      },
      {
        id: "welcome-recent-clear",
        label: "清空全部最近记录",
        danger: true,
        action: () => emit("clear-recent"),
      },
    ],
  };
}

function onWelcomeContextMenu(e: MouseEvent) {
  const items: ContextMenuItem[] = [
    {
      id: "welcome-open",
      label: "打开本地文件...",
      shortcut: "Ctrl+O",
      action: () => emit("open-dialog"),
    },
    {
      id: "welcome-new-group",
      label: "新建文档",
      children: [
        {
          id: "welcome-new-excel",
          label: "电子表格 (.xlsx)",
          action: () => emit("new-excel"),
        },
        {
          id: "welcome-new-word",
          label: "Word 文档 (.docx)",
          action: () => emit("new-word"),
        },
        {
          id: "welcome-new-ppt",
          label: "演示文稿 (.pptx)",
          action: () => emit("new-ppt"),
        },
        {
          id: "welcome-new-markdown",
          label: "Markdown (.md)",
          action: () => emit("new-markdown"),
        },
      ],
    },
    { kind: "divider" },
    {
      id: "welcome-default-apps",
      label: "设为默认打开软件...",
      action: () => emit("open-default-apps"),
    },
  ];

  if (props.recentFiles.length > 0) {
    items.push(
      { kind: "divider" },
      {
        id: "welcome-clear-recent",
        label: "清空最近打开记录",
        danger: true,
        action: () => emit("clear-recent"),
      }
    );
  }

  ctxMenu.value = {
    open: true,
    x: e.clientX,
    y: e.clientY,
    items,
  };
}

function formatTime(ts: number): string {
  const d = new Date(ts);
  const pad = (n: number) => String(n).padStart(2, "0");
  return `${d.getMonth() + 1}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
</script>

<template>
  <div class="welcome-wrap" @contextmenu.prevent="onWelcomeContextMenu">
    <div class="welcome-inner">
      <div class="welcome-header">
        <div class="welcome-head-row">
          <div>
            <h1>LiteOffice</h1>
            <p>本地运行的日常办公工具，专注打开、轻改与直接打印。</p>
          </div>
          <button class="btn btn-outline" @click="emit('open-default-apps')">
            <AppWindow :size="15" />
            设为默认打开软件
          </button>
        </div>
      </div>

      <div class="drop-zone" role="button" tabindex="0" aria-label="打开文件" @click="emit('open-dialog')" @keydown.enter="emit('open-dialog')" @keydown.space.prevent="emit('open-dialog')">
        <Upload :size="26" class="drop-icon" />
        <div class="drop-title">拖入文件到窗口，或点击选择文件</div>
        <div class="drop-formats">
          <span class="fmt-pill excel">.xlsx</span>
          <span class="fmt-pill excel">.xls</span>
          <span class="fmt-pill excel">.csv</span>
          <span class="fmt-pill word">.docx</span>
          <span class="fmt-pill word">.doc</span>
          <span class="fmt-pill ppt">.pptx</span>
          <span class="fmt-pill ppt">.ppt</span>
          <span class="fmt-pill markdown">.md</span>
        </div>
      </div>

      <div class="quick-grid">
        <button class="quick-card quick-card-wide" @click="emit('open-dialog')">
          <div class="quick-icon neutral">
            <FolderOpen :size="20" />
          </div>
          <div class="quick-body">
            <div class="quick-title">打开本地文件</div>
            <div class="quick-desc">Ctrl+O 快速浏览并打开（表格 / Word / PPT / Markdown）</div>
          </div>
        </button>

        <button class="quick-card" @click="emit('new-excel')">
          <div class="quick-icon excel">
            <FileTypeIcon kind="excel" :size="24" />
          </div>
          <div class="quick-body">
            <div class="quick-title">新建电子表格</div>
            <div class="quick-desc">空白 .xlsx 工作簿</div>
          </div>
        </button>

        <button class="quick-card" @click="emit('new-word')">
          <div class="quick-icon word">
            <FileTypeIcon kind="word" :size="24" />
          </div>
          <div class="quick-body">
            <div class="quick-title">新建 Word 文档</div>
            <div class="quick-desc">空白 .docx 标准 A4 文档</div>
          </div>
        </button>

        <button class="quick-card" @click="emit('new-ppt')">
          <div class="quick-icon ppt">
            <FileTypeIcon kind="ppt" :size="24" />
          </div>
          <div class="quick-body">
            <div class="quick-title">新建演示文稿</div>
            <div class="quick-desc">空白 .pptx 16:9 幻灯片</div>
          </div>
        </button>

        <button class="quick-card" @click="emit('new-markdown')">
          <div class="quick-icon markdown">
            <FileTypeIcon kind="markdown" :size="24" />
          </div>
          <div class="quick-body">
            <div class="quick-title">新建 Markdown</div>
            <div class="quick-desc">空白 .md 笔记与打印预览</div>
          </div>
        </button>
      </div>

      <div v-if="recentFiles.length > 0" class="recent-card">
        <div class="recent-head">
          <span class="recent-head-title">
            <Clock :size="14" />
            最近打开
          </span>
          <button class="btn-link" @click="emit('clear-recent')">
            <Trash2 :size="13" />
            清空记录
          </button>
        </div>
        <ul class="recent-list">
          <li v-for="item in recentFiles" :key="item.path">
            <button
              class="recent-row"
              @click="emit('open-recent', item.path)"
              @contextmenu.prevent.stop="onRecentContextMenu(item, $event)"
            >
              <FileTypeIcon :kind="item.kind" :ext="item.name" :size="20" />
              <div class="recent-meta">
                <div class="recent-name">{{ item.name }}</div>
                <div class="recent-path">{{ item.path }}</div>
              </div>
              <span class="recent-time">{{ formatTime(item.openedAt) }}</span>
            </button>
          </li>
        </ul>
      </div>
    </div>

    <ContextMenu
      :open="ctxMenu.open"
      :x="ctxMenu.x"
      :y="ctxMenu.y"
      :items="ctxMenu.items"
      @close="ctxMenu.open = false"
    />
  </div>
</template>

<style scoped>
.welcome-wrap {
  flex: 1;
  overflow-y: auto;
  padding: 40px 24px;
  display: flex;
  justify-content: center;
  align-items: flex-start;
}

.welcome-inner {
  width: 100%;
  max-width: 780px;
  display: flex;
  flex-direction: column;
  gap: 20px;
}

.welcome-head-row {
  display: flex;
  align-items: flex-end;
  justify-content: space-between;
  gap: 16px;
  flex-wrap: wrap;
}

.welcome-header h1 {
  margin: 0;
  font-size: 26px;
  font-weight: 700;
  color: var(--text-primary);
  letter-spacing: -0.02em;
}

.welcome-header p {
  margin: 6px 0 0;
  color: var(--text-secondary);
  font-size: 13.5px;
}

.drop-zone {
  background: var(--bg-surface);
  border: 1.5px dashed var(--border-strong);
  border-radius: var(--radius-lg);
  padding: 34px 20px;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 10px;
  cursor: pointer;
  transition: border-color var(--transition-fast), background var(--transition-fast);
}

.drop-zone:hover {
  border-color: var(--accent-primary);
  background: var(--accent-primary-soft);
}

.drop-icon {
  color: var(--accent-primary);
}

.drop-title {
  font-size: 14.5px;
  font-weight: 600;
  color: var(--text-primary);
}

.drop-formats {
  display: flex;
  align-items: center;
  gap: 6px;
  flex-wrap: wrap;
}

.fmt-pill {
  padding: 2px 9px;
  border-radius: 99px;
  font-size: 11.5px;
  font-weight: 600;
  font-family: var(--font-mono);
}

.fmt-pill.excel {
  background: var(--accent-excel-soft);
  color: var(--accent-excel);
  border: 1px solid #bbf7d0;
}

.fmt-pill.word {
  background: var(--accent-word-soft);
  color: var(--accent-word);
  border: 1px solid #bfdbfe;
}

.fmt-pill.ppt {
  background: var(--accent-ppt-soft);
  color: var(--accent-ppt);
  border: 1px solid #fed7aa;
}

.fmt-pill.markdown {
  background: var(--accent-md-soft);
  color: var(--accent-md);
  border: 1px solid #99f6e4;
}

.quick-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 12px;
}

.quick-card-wide {
  grid-column: 1 / -1;
}

.quick-card {
  display: flex;
  align-items: center;
  gap: 12px;
  padding: 14px 16px;
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  text-align: left;
  transition: border-color var(--transition-fast), box-shadow var(--transition-fast), transform var(--transition-fast);
}

.quick-card:hover {
  border-color: var(--border-strong);
  box-shadow: var(--shadow-sm);
  transform: translateY(-1px);
}

.quick-icon {
  width: 38px;
  height: 38px;
  border-radius: 9px;
  display: flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
}

.quick-icon.neutral {
  background: var(--bg-hover);
  color: var(--text-primary);
}

.quick-icon.excel {
  background: var(--accent-excel-soft);
  color: var(--accent-excel);
}

.quick-icon.word {
  background: var(--accent-word-soft);
  color: var(--accent-word);
}

.quick-icon.ppt {
  background: var(--accent-ppt-soft);
  color: var(--accent-ppt);
}

.quick-icon.markdown {
  background: var(--accent-md-soft);
  color: var(--accent-md);
}

.quick-title {
  font-weight: 600;
  font-size: 13.5px;
  color: var(--text-primary);
}

.quick-desc {
  margin-top: 2px;
  font-size: 11.5px;
  color: var(--text-muted);
}

.recent-card {
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  overflow: hidden;
}

.recent-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 10px 14px;
  border-bottom: 1px solid var(--border);
  background: var(--bg-subtle);
}

.recent-head-title {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 12px;
  font-weight: 600;
  color: var(--text-secondary);
}

.btn-link {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  border: none;
  background: transparent;
  color: var(--text-muted);
  font-size: 11.5px;
  padding: 2px 6px;
  border-radius: 4px;
}

.btn-link:hover {
  background: var(--bg-hover);
  color: var(--accent-danger);
}

.recent-list {
  list-style: none;
  margin: 0;
  padding: 0;
}

.recent-list li + li {
  border-top: 1px solid var(--border);
}

.recent-row {
  width: 100%;
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 10px 14px;
  border: none;
  background: transparent;
  text-align: left;
  transition: background var(--transition-fast);
}

.recent-row:hover {
  background: var(--bg-subtle);
}

.icon-excel {
  color: var(--accent-excel);
  flex-shrink: 0;
}

.icon-word {
  color: var(--accent-word);
  flex-shrink: 0;
}

.icon-ppt {
  color: var(--accent-ppt);
  flex-shrink: 0;
}

.icon-md {
  color: var(--accent-md);
  flex-shrink: 0;
}

.recent-meta {
  flex: 1;
  min-width: 0;
}

.recent-name {
  font-size: 13px;
  font-weight: 500;
  color: var(--text-primary);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.recent-path {
  font-size: 11.5px;
  color: var(--text-muted);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.recent-time {
  font-size: 11.5px;
  color: var(--text-muted);
  flex-shrink: 0;
}

@media (max-width: 720px) {
  .quick-grid {
    grid-template-columns: 1fr;
  }
}
</style>
