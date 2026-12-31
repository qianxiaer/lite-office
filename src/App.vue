<script setup lang="ts">
import {
  computed,
  defineAsyncComponent,
  nextTick,
  onBeforeUnmount,
  onErrorCaptured,
  onMounted,
  ref,
  watch,
} from "vue";
import {
  AppWindow,
  Copy,
  FolderOpen,
  FileCode2,
  FileSpreadsheet,
  FileText,
  Minus,
  Presentation,
  Save,
  SaveAll,
  Square,
  Printer,
  X,
  Upload,
} from "lucide-vue-next";
import WelcomeView, { type RecentFileItem } from "./components/WelcomeView.vue";
import FileTypeIcon from "./components/FileTypeIcon.vue";
// Heavy editors/modals load lazily; tabs stay mounted (v-show) once opened
// so drafts, selection and scroll state survive tab switches.
const ExcelEditor = defineAsyncComponent(() => import("./components/ExcelEditor.vue"));
const WordWorkspace = defineAsyncComponent(() => import("./components/WordWorkspace.vue"));
const PptWorkspace = defineAsyncComponent(() => import("./components/PptWorkspace.vue"));
const MarkdownWorkspace = defineAsyncComponent(
  () => import("./components/MarkdownWorkspace.vue")
);
const PrintSettingsModal = defineAsyncComponent(
  () => import("./components/PrintSettingsModal.vue")
);
const DefaultAppsModal = defineAsyncComponent(
  () => import("./components/DefaultAppsModal.vue")
);
const UpdateModal = defineAsyncComponent(
  () => import("./components/UpdateModal.vue")
);
type PatchBlockUpdate = import("./api/office").PatchBlockUpdate;
type WordWorkspaceInstance = InstanceType<typeof WordWorkspace>;
type ExcelEditorInstance = InstanceType<typeof ExcelEditor>;
type MarkdownWorkspaceInstance = InstanceType<typeof MarkdownWorkspace>;
type PptWorkspaceInstance = InstanceType<typeof PptWorkspace>;
import {
  applyUpdateAndRestart,
  cancelUpdateDownload,
  checkForUpdates,
  createBlankSpreadsheet,
  createDocx,
  downloadUpdate,
  filterExistingPaths,
  getAppVersion,
  getAssociationStatus,
  getLaunchFiles,
  isTauriRuntime,
  listPrinters,
  onWindowResized,
  openDefaultAppsSettings,
  openMarkdown,
  openPpt,
  openSpreadsheet,
  openWord,
  patchDocxBlocks,
  pickOpenFile,
  pickSaveFile,
  printCurrentWebview,
  registerFileAssociations,
  saveMarkdown,
  savePptx,
  saveSpreadsheet,
  subscribeCloseRequested,
  subscribeFileDrop,
  subscribeUpdateProgress,
  unregisterFileAssociations,
  windowClose,
  windowIsMaximized,
  windowMinimize,
  windowToggleMaximize,
  type AssociationSummary,
  type DownloadedUpdateInfo,
  type MarkdownDocumentData,
  type PptDocumentData,
  type PrintConfig,
  type PrinterInfo,
  type SpreadsheetData,
  type UpdateCheckResult,
  type UpdateProgressEvent,
  type WordDocumentData,
} from "./api/office";
import { parsePageRange, type PrintPreviewPayload } from "./utils/printLayout";

interface OfficeTab {
  id: string;
  kind: "excel" | "word" | "markdown" | "ppt";
  title: string;
  path: string | null;
  dirty: boolean;
  /** Bumped on every edit; a save only clears dirty for its snapshot. */
  version: number;
  stats: string;
  excel?: SpreadsheetData;
  word?: WordDocumentData;
  markdown?: MarkdownDocumentData;
  ppt?: PptDocumentData;
}

const RECENT_KEY = "liteoffice_recent_files_v1";

const tabs = ref<OfficeTab[]>([]);
const activeTabId = ref<string | null>(null);
const recentFiles = ref<RecentFileItem[]>([]);
const printers = ref<PrinterInfo[]>([]);
const loadingPrinters = ref(false);
const printModalOpen = ref(false);
const defaultAppsModalOpen = ref(false);
const updateModalOpen = ref(false);
const appVersion = ref("0.1.0");
const updateChecking = ref(false);
const updateDownloading = ref(false);
const updateApplying = ref(false);
const updateError = ref<string | null>(null);
const updateCheckResult = ref<UpdateCheckResult | null>(null);
const updateProgress = ref<UpdateProgressEvent | null>(null);
const stagedUpdate = ref<DownloadedUpdateInfo | null>(null);
const assocSummary = ref<AssociationSummary | null>(null);
const loadingAssoc = ref(false);
const busyAssoc = ref(false);
const isMaximized = ref(false);
const isDragging = ref(false);
const busyMsg = ref<string | null>(null);
const wordRefs = new Map<string, WordWorkspaceInstance>();
const excelRefs = new Map<string, ExcelEditorInstance>();
const markdownRefs = new Map<string, MarkdownWorkspaceInstance>();
const pptRefs = new Map<string, PptWorkspaceInstance>();
const savingTabs = ref<Set<string>>(new Set());
const printArmedTabId = ref<string | null>(null);

function setWordRef(id: string, el: unknown) {
  if (el) wordRefs.set(id, el as WordWorkspaceInstance);
  else wordRefs.delete(id);
}
function setExcelRef(id: string, el: unknown) {
  if (el) excelRefs.set(id, el as ExcelEditorInstance);
  else excelRefs.delete(id);
}
function setMarkdownRef(id: string, el: unknown) {
  if (el) markdownRefs.set(id, el as MarkdownWorkspaceInstance);
  else markdownRefs.delete(id);
}
function setPptRef(id: string, el: unknown) {
  if (el) pptRefs.set(id, el as PptWorkspaceInstance);
  else pptRefs.delete(id);
}

// A ref (not reactive) so the modal's v-model replacement actually applies.
const printConfig = ref<PrintConfig>({
  paperSize: "A4",
  orientation: "portrait",
  margin: "normal",
  fitWidth: true,
  excelScaleMode: "fit-width",
  excelScalePercent: 100,
  sheetMarginsMm: null,
  showGrid: true,
  showHeaders: false,
  horizontalCentered: false,
  verticalCentered: false,
  showPageNumbers: false,
  pageRange: "",
  pptIncludeNotes: false,
  ignorePrintArea: false,
  printerName: "",
  copies: 1,
  colorMode: "default",
  duplex: "default",
});
const printPreviewPayload = ref<PrintPreviewPayload | null>(null);
const printPreviewTotalPages = ref(1);
const resolvedExcelPrintScale = ref<number | undefined>(undefined);
const directPrinting = ref(false);

interface ToastItem {
  id: number;
  text: string;
  kind: "info" | "success" | "error";
}
const toasts = ref<ToastItem[]>([]);
let toastSeq = 0;

function dismissToast(id: number) {
  toasts.value = toasts.value.filter((t) => t.id !== id);
}

function toast(text: string, kind: ToastItem["kind"] = "info") {
  const id = ++toastSeq;
  toasts.value.push({ id, text, kind });
  // Errors stay longer and can be copied by clicking them.
  setTimeout(() => dismissToast(id), kind === "error" ? 12000 : 3400);
}

async function copyToast(t: ToastItem) {
  try {
    await navigator.clipboard.writeText(t.text);
    toast("已复制到剪贴板", "success");
  } catch {
    // Clipboard unavailable; leave the toast up for manual reading.
  }
}

const activeTab = computed(() => tabs.value.find((t) => t.id === activeTabId.value) || null);

interface ConfirmState {
  title: string;
  message: string;
  saveLabel: string;
  resolve: (choice: "save" | "discard" | "cancel") => void;
}
const confirmState = ref<ConfirmState | null>(null);

function askSaveDiscardCancel(
  title: string,
  message: string,
  saveLabel = "保存并关闭"
): Promise<"save" | "discard" | "cancel"> {
  // A second confirm (double-clicked close, Alt+F4 over an open dialog)
  // must not overwrite the first one's resolver and hang it forever.
  if (confirmState.value) return Promise.resolve("cancel");
  return new Promise((resolve) => {
    confirmState.value = { title, message, saveLabel, resolve };
  });
}

function pathKey(path: string): string {
  return path.replace(/\\/g, "/").replace(/\/+$/, "").toLowerCase();
}

/** Saving onto a file that is open in another tab would leave that tab
 *  stale and able to overwrite this save later. */
function targetOpenInOtherTab(tab: OfficeTab, targetPath: string): boolean {
  return tabs.value.some(
    (t) => t.id !== tab.id && t.path && pathKey(t.path) === pathKey(targetPath)
  );
}

function answerConfirm(choice: "save" | "discard" | "cancel") {
  const state = confirmState.value;
  confirmState.value = null;
  state?.resolve(choice);
}

watch(activeTabId, (_nextId, prevId) => {
  if (prevId) {
    const prevPpt = pptRefs.get(prevId);
    if (prevPpt?.isSlideshowActive()) {
      prevPpt.exitSlideshow();
    }
  }
});

// Dynamic window title follows the active tab.
watch(
  [activeTab, () => activeTab.value?.dirty, () => activeTab.value?.title],
  () => {
    const tab = activeTab.value;
    document.title = tab
      ? `${tab.dirty ? "● " : ""}${tab.title} - LiteOffice`
      : "LiteOffice - 轻量办公工具";
  },
  { immediate: true }
);

onErrorCaptured((err) => {
  toast(`界面出错：${err instanceof Error ? err.message : String(err)}`, "error");
  return false;
});
const defaultPrinter = computed(
  () => printers.value.find((p) => p.is_default) || printers.value[0] || null
);

function loadRecent() {
  try {
    const raw = localStorage.getItem(RECENT_KEY);
    if (!raw) return;
    const parsed = JSON.parse(raw) as unknown;
    if (!Array.isArray(parsed)) return;
    recentFiles.value = parsed
      .filter(
        (item): item is RecentFileItem =>
          typeof item === "object" &&
          item !== null &&
          typeof (item as RecentFileItem).path === "string" &&
          typeof (item as RecentFileItem).name === "string" &&
          ((item as RecentFileItem).kind === "excel" ||
            (item as RecentFileItem).kind === "word" ||
            (item as RecentFileItem).kind === "markdown" ||
            (item as RecentFileItem).kind === "ppt") &&
          detectFileKind((item as RecentFileItem).path) !== null
      )
      .slice(0, 12);
  } catch {
    recentFiles.value = [];
  }
}

function removeRecent(path: string) {
  const key = pathKey(path);
  recentFiles.value = recentFiles.value.filter((x) => pathKey(x.path) !== key);
  try {
    if (recentFiles.value.length === 0) {
      localStorage.removeItem(RECENT_KEY);
    } else {
      localStorage.setItem(RECENT_KEY, JSON.stringify(recentFiles.value));
    }
  } catch {
    // ignore storage errors
  }
}

let pruningRecent = false;
async function pruneMissingRecentFiles() {
  if (pruningRecent || recentFiles.value.length === 0) return;
  pruningRecent = true;
  try {
    const paths = recentFiles.value.map((x) => x.path);
    const checkedKeys = new Set(paths.map(pathKey));
    const existing = await filterExistingPaths(paths);
    const existingKeys = new Set(existing.map(pathKey));
    const next = recentFiles.value.filter(
      (item) => existingKeys.has(pathKey(item.path)) || !checkedKeys.has(pathKey(item.path))
    );
    if (next.length !== recentFiles.value.length) {
      recentFiles.value = next;
      try {
        if (next.length === 0) {
          localStorage.removeItem(RECENT_KEY);
        } else {
          localStorage.setItem(RECENT_KEY, JSON.stringify(next));
        }
      } catch {
        // ignore storage errors
      }
    }
  } catch {
    // non-fatal cleanup failure
  } finally {
    pruningRecent = false;
  }
}

function recordRecent(path: string, name: string, kind: "excel" | "word" | "markdown" | "ppt") {
  const key = pathKey(path);
  const list = recentFiles.value.filter((x) => pathKey(x.path) !== key);
  list.unshift({ path, name, kind, openedAt: Date.now() });
  recentFiles.value = list.slice(0, 12);
  try {
    localStorage.setItem(RECENT_KEY, JSON.stringify(recentFiles.value));
  } catch {
    // ignore storage errors
  }
}

function clearRecent() {
  if (recentFiles.value.length === 0) return;
  if (!window.confirm("确定清空最近打开记录吗？")) return;
  recentFiles.value = [];
  localStorage.removeItem(RECENT_KEY);
}

async function refreshPrinters(showError = false) {
  loadingPrinters.value = true;
  try {
    printers.value = await listPrinters();
    const cur = (printConfig.value.printerName || "").trim();
    if (!cur || !printers.value.some((p) => p.name === cur)) {
      const def = printers.value.find((p) => p.is_default) || printers.value[0];
      if (def) {
        printConfig.value = { ...printConfig.value, printerName: def.name };
      }
    }
  } catch (err) {
    printers.value = [];
    if (showError) {
      toast(err instanceof Error ? err.message : String(err), "error");
    }
  } finally {
    loadingPrinters.value = false;
  }
}

function detectFileKind(path: string): "excel" | "word" | "markdown" | "ppt" | null {
  const ext = path.split(".").pop()?.toLowerCase() || "";
  if (["xlsx", "xlsm", "xls", "csv"].includes(ext)) return "excel";
  if (["docx", "doc"].includes(ext)) return "word";
  if (["pptx", "ppt"].includes(ext)) return "ppt";
  if (["md", "markdown"].includes(ext)) return "markdown";
  return null;
}

let openQueue: Promise<void> = Promise.resolve();
const openingPaths = new Set<string>();

function openFileByPath(path: string): Promise<void> {
  const key = pathKey(path);
  if (openingPaths.has(key)) {
    const existing = tabs.value.find((t) => t.path && pathKey(t.path) === key);
    if (existing) activeTabId.value = existing.id;
    return Promise.resolve();
  }
  openingPaths.add(key);
  // Multiple files (drag-drop / launch args) open strictly one at a time.
  openQueue = openQueue.then(async () => {
    try {
      await openFileByPathNow(path);
    } finally {
      openingPaths.delete(key);
    }
  });
  return openQueue;
}

async function openFileByPathNow(path: string) {
  const existing = tabs.value.find((t) => t.path && pathKey(t.path) === pathKey(path));
  if (existing) {
    activeTabId.value = existing.id;
    return;
  }

  const kind = detectFileKind(path);
  if (!kind) {
    toast("仅支持打开 .xlsx / .xls / .csv / .docx / .doc / .pptx / .ppt / .md 文件", "error");
    removeRecent(path);
    return;
  }

  busyMsg.value = "正在打开文件...";
  try {
    if (kind === "excel") {
      const data = await openSpreadsheet(path);
      const id = `tab-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      tabs.value.push({
        id,
        kind: "excel",
        title: data.file_name,
        path: data.path,
        dirty: false,
        version: 0,
        stats: "",
        excel: data,
      });
      activeTabId.value = id;
      recordRecent(path, data.file_name, "excel");
      for (const warning of data.warnings || []) toast(warning, "info");
    } else if (kind === "ppt") {
      const data = await openPpt(path);
      const id = `tab-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      tabs.value.push({
        id,
        kind: "ppt",
        title: data.file_name,
        path: data.path,
        dirty: false,
        version: 0,
        stats: "",
        ppt: data,
      });
      activeTabId.value = id;
      recordRecent(path, data.file_name, "ppt");
      for (const warning of data.warnings || []) toast(warning, "info");
    } else if (kind === "markdown") {
      const data = await openMarkdown(path);
      const id = `tab-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      tabs.value.push({
        id,
        kind: "markdown",
        title: data.file_name,
        path: data.path,
        dirty: false,
        version: 0,
        stats: "",
        markdown: data,
      });
      activeTabId.value = id;
      recordRecent(path, data.file_name, "markdown");
      for (const warning of data.warnings || []) toast(warning, "info");
    } else {
      const data = await openWord(path);
      const id = `tab-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      tabs.value.push({
        id,
        kind: "word",
        title: data.file_name,
        path: data.path,
        dirty: false,
        version: 0,
        stats: "",
        word: data,
      });
      activeTabId.value = id;
      recordRecent(path, data.file_name, "word");
      for (const warning of data.warnings || []) toast(warning, "info");
    }
  } catch (err) {
    const msg = errText(err);
    if (
      /os error 2\b|os error 3\b|系统找不到指定的文件|系统找不到指定的路径|no such file/i.test(
        msg
      )
    ) {
      removeRecent(path);
      toast("文件已移动或删除，已自动从最近打开列表移除", "info");
    } else {
      toast(msg, "error");
    }
  } finally {
    busyMsg.value = null;
  }
}

async function handleOpenDialog() {
  const path = await pickOpenFile();
  if (path) await openFileByPath(path);
}

function uniqueNewTitle(base: string, ext: string): string {
  const titles = new Set(tabs.value.map((t) => t.title.toLowerCase()));
  let candidate = `${base}.${ext}`;
  let n = 2;
  while (titles.has(candidate.toLowerCase())) {
    candidate = `${base} (${n}).${ext}`;
    n++;
  }
  return candidate;
}

async function handleNewExcel() {
  try {
    const data = await createBlankSpreadsheet();
    data.file_name = uniqueNewTitle("新建表格", "xlsx");
    const id = `tab-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
    tabs.value.push({
      id,
      kind: "excel",
      title: data.file_name,
      path: null,
      dirty: false,
      version: 0,
      stats: "",
      excel: data,
    });
    activeTabId.value = id;
  } catch (err) {
    toast(err instanceof Error ? err.message : String(err), "error");
  }
}

function handleNewWord() {
  const data: WordDocumentData = {
    path: null,
    file_name: uniqueNewTitle("新建文档", "docx"),
    source_format: "docx",
    mode: "new_doc",
    docx_base64: null,
    // Start with one clean blank Normal paragraph like Word/WPS.
    blocks: [
      { id: 0, kind: "paragraph", text: "", style_hint: "Normal", outline_level: null },
    ],
    working_docx_path: null,
  };
  const id = `tab-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
  tabs.value.push({
    id,
    kind: "word",
    title: data.file_name,
    path: null,
    dirty: false,
    version: 0,
    stats: "",
    word: data,
  });
  activeTabId.value = id;
}

function handleNewMarkdown() {
  const data: MarkdownDocumentData = {
    path: null,
    file_name: uniqueNewTitle("新建笔记", "md"),
    content: "# 新建笔记\n\n在此输入 Markdown 内容...\n",
    encoding: "UTF-8",
    line_ending: "LF",
    file_modified_ms: null,
    warnings: [],
  };
  const id = `tab-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
  tabs.value.push({
    id,
    kind: "markdown",
    title: data.file_name,
    path: null,
    dirty: false,
    version: 0,
    stats: "",
    markdown: data,
  });
  activeTabId.value = id;
}

function handleNewPpt() {
  const data: PptDocumentData = {
    path: null,
    file_name: uniqueNewTitle("新建演示文稿", "pptx"),
    source_format: "pptx",
    mode: "new_ppt",
    notice: null,
    slide_width_emu: 12_192_000,
    slide_height_emu: 6_858_000,
    is_liteoffice_native: true,
    has_unsupported_features: false,
    load_truncated: false,
    slides: [
      {
        background_color: null,
        notes: null,
        shapes: [
          {
            kind: "text",
            x: 0.08,
            y: 0.28,
            w: 0.84,
            h: 0.2,
            fill_color: null,
            border_color: null,
            border_width_pt: null,
            shape_preset: "rect",
            wrap_none: false,
            anchor: "middle",
            inset_l: 0.01,
            inset_t: 0.01,
            inset_r: 0.01,
            inset_b: 0.01,
            table_rows: [],
            image_data_uri: null,
            paragraphs: [
              {
                align: "center",
                level: 0,
                line_spacing: 1.25,
                space_before_pt: 0,
                space_after_pt: 6,
                runs: [
                  {
                    text: "双击输入演示文稿标题",
                    bold: true,
                    italic: false,
                    underline: false,
                    font_size: 40,
                    color: "#0F172A",
                    latin_font: "Arial",
                    east_asian_font: "Microsoft YaHei",
                  },
                ],
              },
            ],
          },
          {
            kind: "text",
            x: 0.14,
            y: 0.52,
            w: 0.72,
            h: 0.12,
            fill_color: null,
            border_color: null,
            border_width_pt: null,
            shape_preset: "rect",
            wrap_none: false,
            anchor: "middle",
            inset_l: 0.01,
            inset_t: 0.01,
            inset_r: 0.01,
            inset_b: 0.01,
            table_rows: [],
            image_data_uri: null,
            paragraphs: [
              {
                align: "center",
                level: 0,
                line_spacing: 1.25,
                space_before_pt: 0,
                space_after_pt: 0,
                runs: [
                  {
                    text: "副标题或汇报人信息",
                    bold: false,
                    italic: false,
                    underline: false,
                    font_size: 20,
                    color: "#475569",
                    latin_font: "Arial",
                    east_asian_font: "Microsoft YaHei",
                  },
                ],
              },
            ],
          },
        ],
      },
    ],
    file_modified_ms: null,
    warnings: [],
  };
  const id = `tab-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
  tabs.value.push({
    id,
    kind: "ppt",
    title: data.file_name,
    path: null,
    dirty: false,
    version: 0,
    stats: "",
    ppt: data,
  });
  activeTabId.value = id;
}

function markTabDirty(tab: OfficeTab, dirty: boolean) {
  if (dirty) tab.version++;
  tab.dirty = dirty;
}

function errText(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

/** Save one tab. Re-entrancy guarded; dirty is only cleared when no edits
 *  happened after the snapshot that was written. Returns success. */
async function saveTab(tab: OfficeTab, forceSaveAs = false): Promise<boolean> {
  if (savingTabs.value.has(tab.id)) return false;
  savingTabs.value.add(tab.id);
  savingTabs.value = new Set(savingTabs.value);
  try {
    if (tab.kind === "ppt" && tab.ppt) {
      const pptView = pptRefs.get(tab.id);
      if (!pptView) {
        toast("演示文稿编辑器尚未就绪，请稍后再保存", "error");
        return false;
      }
      const snapshotVersion = tab.version;
      const payload = pptView.getSavePayload();

      let needSaveAs = forceSaveAs || !tab.path || tab.ppt.source_format === "ppt";
      if (
        !needSaveAs &&
        tab.path &&
        (tab.ppt.has_unsupported_features || tab.ppt.load_truncated)
      ) {
        const preferSaveAs = window.confirm(
          "该演示文稿来自外部程序（可能包含未建模的母版、动画、图表或截断内容）。为避免覆盖破坏原稿高级特性，建议另存为新 .pptx 文件。\n\n确定 = 另存为新文件（推荐）\n取消 = 进入覆盖确认"
        );
        if (preferSaveAs) {
          needSaveAs = true;
        } else {
          const confirmOverwrite = window.confirm(
            "确定要直接覆盖原文件吗？（原文件中未建模的高级特效与母版将被移除）"
          );
          if (!confirmOverwrite) return false;
        }
      }

      let targetPath = tab.path;
      if (needSaveAs) {
        const defaultBase = tab.title.replace(/\.(pptx|ppt)$/i, "");
        const picked = await pickSaveFile(`${defaultBase}.pptx`, "pptx");
        if (!picked) return false;
        targetPath = picked;
      }
      if (!targetPath) return false;
      if (needSaveAs && targetOpenInOtherTab(tab, targetPath)) {
        toast("该文件已在另一个标签页打开，请先关闭那个标签再另存为覆盖它。", "error");
        return false;
      }

      const expectedModified = needSaveAs ? null : tab.ppt.file_modified_ms ?? null;
      busyMsg.value = "正在保存演示文稿...";
      const doSavePpt = (forceOverwrite: boolean) =>
        savePptx({
          target_path: targetPath as string,
          slide_width_emu: payload.slide_width_emu,
          slide_height_emu: payload.slide_height_emu,
          slides: payload.slides,
          expected_modified_ms: expectedModified,
          force_overwrite: forceOverwrite || needSaveAs,
        });

      let result;
      try {
        result = await doSavePpt(false);
      } catch (err) {
        if (
          errText(err).startsWith("EXTERNAL_MODIFIED") &&
          window.confirm(
            "该文件在打开后已被其他程序修改（或已删除/移动），继续保存会覆盖那些修改。确定继续吗？"
          )
        ) {
          result = await doSavePpt(true);
        } else {
          throw err;
        }
      }

      const savedPath = result.path || targetPath;
      const fileName = savedPath.split(/[\\/]/).pop() || tab.title;
      tab.path = savedPath;
      tab.title = fileName;
      tab.ppt.path = savedPath;
      tab.ppt.file_name = fileName;
      tab.ppt.source_format = "pptx";
      tab.ppt.mode = "pptx_native";
      tab.ppt.notice = null;
      tab.ppt.is_liteoffice_native = true;
      tab.ppt.has_unsupported_features = false;
      tab.ppt.load_truncated = false;
      tab.ppt.file_modified_ms = result.file_modified_ms ?? null;
      pptView.markSaved();
      if (tab.version === snapshotVersion) tab.dirty = false;
      recordRecent(savedPath, fileName, "ppt");
      for (const warning of result.warnings || []) toast(warning, "info");
      toast(`已保存：${fileName}`, "success");
      return true;
    }
    if (tab.kind === "excel" && tab.excel) {
      excelRefs.get(tab.id)?.finishPendingEdit();
      const needSaveAs = forceSaveAs || !tab.path || tab.excel.read_only_original;
      let targetPath = tab.path;
      let targetFormat: "xlsx" | "csv" = tab.excel.format === "csv" ? "csv" : "xlsx";

      if (needSaveAs) {
        const defaultBase = tab.title.replace(/\.(xls|xlsx|xlsm|csv)$/i, "");
        const picked = await pickSaveFile(`${defaultBase}.${targetFormat}`, targetFormat);
        if (!picked) return false;
        targetPath = picked;
        targetFormat = picked.toLowerCase().endsWith(".csv") ? "csv" : "xlsx";
      }
      if (!targetPath) return false;
      if (needSaveAs && targetOpenInOtherTab(tab, targetPath)) {
        toast("该文件已在另一个标签页打开，请先关闭那个标签再另存为覆盖它。", "error");
        return false;
      }

      const preserve =
        !forceSaveAs &&
        tab.excel.format === "xlsx" &&
        tab.path === targetPath &&
        !tab.excel.read_only_original;

      const truncated =
        tab.excel.sheets.some((sh) => sh.truncated || sh.truncated_cols) ||
        Boolean(tab.excel.load_incomplete);
      let allowTruncated = false;
      if (truncated && !(preserve && targetFormat === "xlsx")) {
        if (
          !window.confirm(
            "该表格打开时只加载了部分内容（行/列或工作表），这样保存会丢弃未加载的内容。确定继续吗？"
          )
        ) {
          return false;
        }
        allowTruncated = true;
      }
      let allowMultiSheetCsv = false;
      if (targetFormat === "csv" && tab.excel.sheets.length > 1) {
        if (
          !window.confirm(
            `CSV 只能保存一个工作表，当前共有 ${tab.excel.sheets.length} 个，其余工作表内容不会写入。确定继续吗？`
          )
        ) {
          return false;
        }
        allowMultiSheetCsv = true;
      }

      const snapshotVersion = tab.version;
      const snapshotSheets = JSON.parse(JSON.stringify(tab.excel.sheets));
      const expectedModified = needSaveAs ? null : tab.excel.file_modified_ms ?? null;
      busyMsg.value = "正在保存表格...";
      let forceOverwrite = needSaveAs;
      const doSave = () =>
        saveSpreadsheet({
          target_path: targetPath as string,
          source_path: tab.excel?.path ?? null,
          format: targetFormat,
          encoding: tab.excel?.encoding,
          sheets: snapshotSheets,
          preserve_original: preserve,
          allow_truncated: allowTruncated,
          allow_multi_sheet_csv: allowMultiSheetCsv,
          expected_modified_ms: expectedModified,
          force_overwrite: forceOverwrite,
          load_incomplete: Boolean(tab.excel?.load_incomplete),
          default_font_family: tab.excel?.default_font_family ?? null,
          default_font_size: tab.excel?.default_font_size ?? null,
          col_width_mdw: tab.excel?.col_width_mdw ?? null,
        });
      // Backend confirm gates: each may be confirmed and retried at most
      // once, so a persistent gate error surfaces instead of looping.
      let result;
      const confirmedGates = new Set<string>();
      for (;;) {
        try {
          result = await doSave();
          break;
        } catch (err) {
          const msg = errText(err);
          const gate = ["EXTERNAL_MODIFIED", "TRUNCATED_CONFIRM", "MULTI_SHEET_CSV_CONFIRM"].find(
            (g) => msg.startsWith(g)
          );
          if (!gate || confirmedGates.has(gate)) throw err;
          confirmedGates.add(gate);
          const prompt =
            gate === "EXTERNAL_MODIFIED"
              ? "该文件在打开后已被其他程序修改（或已删除/移动），继续保存会覆盖那些修改。确定继续吗？"
              : gate === "TRUNCATED_CONFIRM"
                ? "该表格打开时只加载了部分内容，这样保存会丢弃未加载的内容。确定继续吗？"
                : "CSV 只能保存一个工作表，其余工作表内容不会写入。确定继续吗？";
          if (!window.confirm(prompt)) return false;
          if (gate === "EXTERNAL_MODIFIED") forceOverwrite = true;
          if (gate === "TRUNCATED_CONFIRM") allowTruncated = true;
          if (gate === "MULTI_SHEET_CSV_CONFIRM") allowMultiSheetCsv = true;
        }
      }

      const savedPath = result.path || targetPath;
      const fileName = savedPath.split(/[\\/]/).pop() || tab.title;
      tab.path = savedPath;
      tab.title = fileName;
      if (tab.version === snapshotVersion) tab.dirty = false;
      tab.excel.path = savedPath;
      tab.excel.file_name = fileName;
      tab.excel.format = targetFormat;
      tab.excel.encoding = targetFormat === "csv" ? tab.excel.encoding || "UTF-8" : null;
      tab.excel.read_only_original = false;
      tab.excel.notice = null;
      tab.excel.file_modified_ms = result.file_modified_ms ?? null;
      if (!preserve) {
        // The written file now matches the loaded view; truncation flags
        // and open-time warnings (macros, skipped sheets) no longer apply.
        for (const sh of tab.excel.sheets) {
          sh.truncated = false;
          sh.truncated_cols = false;
          sh.cells_incomplete = false;
          sh.merges_incomplete = false;
        }
        tab.excel.load_incomplete = false;
        tab.excel.warnings = [];
      }
      recordRecent(savedPath, fileName, "excel");
      for (const warning of result.warnings || []) toast(warning, "info");
      toast(`已保存：${fileName}`, "success");
      return true;
    }

    if (tab.kind === "word" && tab.word) {
      const word = wordRefs.get(tab.id);
      if (!word) {
        toast("文档编辑器尚未就绪，请稍后再保存", "error");
        return false;
      }
      if (word.stateError) {
        toast(word.stateError, "error");
        return false;
      }
      const snapshotVersion = tab.version;
      word.commitInlineEdit();
      if (tab.word.working_docx_path) {
        const updates = word.getPendingUpdates();
        let targetPath = tab.path;
        const needSaveAs = forceSaveAs || !targetPath || tab.word.source_format === "doc";
        if (needSaveAs) {
          const defaultBase = tab.title.replace(/\.(doc|docx)$/i, "");
          const picked = await pickSaveFile(`${defaultBase}.docx`, "docx");
          if (!picked) return false;
          targetPath = picked;
        }
        if (!targetPath) return false;
        if (needSaveAs && targetOpenInOtherTab(tab, targetPath)) {
          toast("该文件已在另一个标签页打开，请先关闭那个标签再另存为覆盖它。", "error");
          return false;
        }
        busyMsg.value = "正在保存文档...";
        const doPatch = (forceOverwrite: boolean) =>
          patchDocxBlocks({
            source_docx_path: tab.word?.working_docx_path as string,
            target_path: targetPath as string,
            updates,
            expected_modified_ms: needSaveAs ? null : tab.word?.file_modified_ms ?? null,
            force_overwrite: forceOverwrite || needSaveAs,
          });
        let updated;
        try {
          updated = await doPatch(false);
        } catch (err) {
          if (
            errText(err).startsWith("EXTERNAL_MODIFIED") &&
            window.confirm("该文件在打开后已被其他程序修改（或已删除/移动），继续保存会覆盖那些修改。确定继续吗？")
          ) {
            updated = await doPatch(true);
          } else {
            throw err;
          }
        }
        tab.word = updated;
        tab.path = updated.path;
        tab.title = updated.file_name;
        if (tab.version === snapshotVersion) tab.dirty = false;
        if (updated.path) recordRecent(updated.path, updated.file_name, "word");
        for (const warning of updated.warnings || []) toast(warning, "info");
        toast(`已保存：${updated.file_name}`, "success");
        return true;
      }

      // Freeform new_doc or .doc fallback -> save as new .docx. Direct
      // save reuses the known path when there is one.
      let targetPath =
        !forceSaveAs && tab.path?.toLowerCase().endsWith(".docx") ? tab.path : null;
      if (!targetPath) {
        const defaultBase = tab.title.replace(/\.(doc|docx)$/i, "");
        const picked = await pickSaveFile(`${defaultBase}.docx`, "docx");
        if (!picked) return false;
        if (targetOpenInOtherTab(tab, picked)) {
          toast("该文件已在另一个标签页打开，请先关闭那个标签再另存为覆盖它。", "error");
          return false;
        }
        targetPath = picked;
      }
      const freeBlocks = word.getFreeformBlocks();
      busyMsg.value = "正在生成 .docx...";
      const created = await createDocx({
        target_path: targetPath,
        blocks: freeBlocks,
        force_overwrite: true,
      });
      tab.word = created;
      tab.path = created.path;
      tab.title = created.file_name;
      if (tab.version === snapshotVersion) tab.dirty = false;
      if (created.path) recordRecent(created.path, created.file_name, "word");
      toast(`已保存为：${created.file_name}`, "success");
      return true;
    }

    if (tab.kind === "markdown" && tab.markdown) {
      const mdView = markdownRefs.get(tab.id);
      if (!mdView) {
        toast("Markdown 编辑器尚未就绪，请稍后再保存", "error");
        return false;
      }
      const needSaveAs = forceSaveAs || !tab.path;
      let targetPath = tab.path;
      if (needSaveAs) {
        const defaultBase = tab.title.replace(/\.(md|markdown)$/i, "");
        const picked = await pickSaveFile(`${defaultBase}.md`, "md");
        if (!picked) return false;
        targetPath = picked;
      }
      if (!targetPath) return false;
      if (needSaveAs && targetOpenInOtherTab(tab, targetPath)) {
        toast("该文件已在另一个标签页打开，请先关闭那个标签再另存为覆盖它。", "error");
        return false;
      }

      const snapshotVersion = tab.version;
      const snapshotContent = mdView.getContent();
      const expectedModified = needSaveAs ? null : tab.markdown.file_modified_ms ?? null;
      busyMsg.value = "正在保存 Markdown...";
      const doSaveMd = (forceOverwrite: boolean) =>
        saveMarkdown({
          target_path: targetPath as string,
          content: snapshotContent,
          encoding: tab.markdown?.encoding ?? "UTF-8",
          line_ending: tab.markdown?.line_ending ?? "LF",
          expected_modified_ms: expectedModified,
          force_overwrite: forceOverwrite || needSaveAs,
        });
      let result;
      try {
        result = await doSaveMd(false);
      } catch (err) {
        if (
          errText(err).startsWith("EXTERNAL_MODIFIED") &&
          window.confirm(
            "该文件在打开后已被其他程序修改（或已删除/移动），继续保存会覆盖那些修改。确定继续吗？"
          )
        ) {
          result = await doSaveMd(true);
        } else {
          throw err;
        }
      }
      const savedPath = result.path || targetPath;
      const fileName = savedPath.split(/[\\/]/).pop() || tab.title;
      tab.path = savedPath;
      tab.title = fileName;
      tab.markdown.path = savedPath;
      tab.markdown.file_name = fileName;
      tab.markdown.content = snapshotContent;
      tab.markdown.file_modified_ms = result.file_modified_ms ?? null;
      mdView.markSaved(snapshotContent);
      if (tab.version === snapshotVersion) tab.dirty = false;
      recordRecent(savedPath, fileName, "markdown");
      for (const warning of result.warnings || []) toast(warning, "info");
      toast(`已保存：${fileName}`, "success");
      return true;
    }
    return false;
  } catch (err) {
    toast(errText(err), "error");
    return false;
  } finally {
    busyMsg.value = null;
    savingTabs.value.delete(tab.id);
    savingTabs.value = new Set(savingTabs.value);
  }
}

async function saveActiveTab(forceSaveAs = false) {
  const tab = activeTab.value;
  if (!tab) return;
  await saveTab(tab, forceSaveAs);
}

async function handleWordApplyPatch(tab: OfficeTab, updates: PatchBlockUpdate[]) {
  if (tab.kind !== "word" || !tab.word?.working_docx_path) return;
  if (savingTabs.value.has(tab.id)) return;
  wordRefs.get(tab.id)?.commitInlineEdit();
  savingTabs.value.add(tab.id);
  savingTabs.value = new Set(savingTabs.value);
  const snapshotVersion = tab.version;
  try {
    let targetPath = tab.path;
    const needSaveAs = !targetPath || tab.word.source_format === "doc";
    if (needSaveAs) {
      const defaultBase = tab.title.replace(/\.(doc|docx)$/i, "");
      const picked = await pickSaveFile(`${defaultBase}.docx`, "docx");
      if (!picked) return;
      targetPath = picked;
    }
    if (!targetPath) return;
    if (needSaveAs && targetOpenInOtherTab(tab, targetPath)) {
      toast("该文件已在另一个标签页打开，请先关闭那个标签再另存为覆盖它。", "error");
      return;
    }
    busyMsg.value = "正在保存修改并刷新预览...";
    const doPatch = (forceOverwrite: boolean) =>
      patchDocxBlocks({
        source_docx_path: tab.word?.working_docx_path as string,
        target_path: targetPath as string,
        updates,
        expected_modified_ms: needSaveAs ? null : tab.word?.file_modified_ms ?? null,
        force_overwrite: forceOverwrite || needSaveAs,
      });
    let updated;
    try {
      updated = await doPatch(false);
    } catch (err) {
      if (
        errText(err).startsWith("EXTERNAL_MODIFIED") &&
        window.confirm(
          "该文件在打开后已被其他程序修改（或已删除/移动），继续保存会覆盖那些修改。确定继续吗？"
        )
      ) {
        updated = await doPatch(true);
      } else {
        throw err;
      }
    }
    tab.word = updated;
    tab.path = updated.path;
    tab.title = updated.file_name;
    if (tab.version === snapshotVersion) tab.dirty = false;
    if (updated.path) recordRecent(updated.path, updated.file_name, "word");
    await wordRefs.get(tab.id)?.switchToPreview();
    for (const warning of updated.warnings || []) toast(warning, "info");
    toast("修改已保存并刷新预览", "success");
  } catch (err) {
    toast(errText(err), "error");
  } finally {
    busyMsg.value = null;
    savingTabs.value.delete(tab.id);
    savingTabs.value = new Set(savingTabs.value);
  }
}

async function closeTab(id: string) {
  const idx = tabs.value.findIndex((t) => t.id === id);
  if (idx < 0) return;
  const tab = tabs.value[idx];
  if (tab.dirty) {
    const choice = await askSaveDiscardCancel(
      "未保存的修改",
      `「${tab.title}」有未保存修改。要保存后关闭，还是放弃修改？`
    );
    if (choice === "cancel") return;
    if (choice === "save") {
      const saved = await saveTab(tab, false);
      if (!saved || tab.dirty) return; // save failed/cancelled: keep tab
    }
  }
  const currentIdx = tabs.value.findIndex((t) => t.id === id);
  if (currentIdx < 0) return;
  tabs.value.splice(currentIdx, 1);
  wordRefs.delete(id);
  excelRefs.delete(id);
  markdownRefs.delete(id);
  if (activeTabId.value === id) {
    activeTabId.value =
      tabs.value[Math.min(currentIdx, tabs.value.length - 1)]?.id || null;
  }
}

async function openPrintModal() {
  const tab = activeTab.value;
  if (!tab) {
    toast("请先打开一个表格或文档后再打印", "info");
    return;
  }
  resolvedExcelPrintScale.value = undefined;
  printPreviewTotalPages.value = 1;
  if (!printConfig.value.printerName && defaultPrinter.value) {
    printConfig.value = { ...printConfig.value, printerName: defaultPrinter.value.name };
  }
  if (tab.kind === "excel") {
    const ps = excelRefs.get(tab.id)?.getSheetPageSetup() ?? null;
    const hasMargins = Boolean(
      ps &&
        (ps.margin_top_mm != null ||
          ps.margin_right_mm != null ||
          ps.margin_bottom_mm != null ||
          ps.margin_left_mm != null)
    );
    const sheetMarginsMm = hasMargins
      ? {
          top: ps?.margin_top_mm ?? 14,
          right: ps?.margin_right_mm ?? 14,
          bottom: ps?.margin_bottom_mm ?? 14,
          left: ps?.margin_left_mm ?? 14,
        }
      : null;

    let excelScaleMode: NonNullable<PrintConfig["excelScaleMode"]> = "fit-width";
    let excelScalePercent = 100;
    let fitWidth = true;
    if (ps?.fit_to_page) {
      const fw = ps.fit_to_width ?? 1;
      const fh = ps.fit_to_height ?? 1;
      if (fw > 0 && fh === 0) {
        excelScaleMode = "fit-width";
        fitWidth = true;
      } else if (fh > 0 && fw === 0) {
        excelScaleMode = "fit-height";
        fitWidth = false;
      } else {
        excelScaleMode = "fit-page";
        fitWidth = true;
      }
    } else if (ps?.scale != null && ps.scale > 0) {
      excelScaleMode = "percent";
      excelScalePercent = Math.min(200, Math.max(30, ps.scale));
      fitWidth = false;
    }

    printConfig.value = {
      ...printConfig.value,
      paperSize: ps?.paper_size || "A4",
      orientation: ps?.orientation || "portrait",
      margin: sheetMarginsMm ? "sheet" : "normal",
      sheetMarginsMm,
      excelScaleMode,
      excelScalePercent,
      fitWidth,
      showGrid: ps?.grid_lines ?? printConfig.value.showGrid,
      showHeaders: ps?.headings ?? printConfig.value.showHeaders,
      horizontalCentered: Boolean(ps?.horizontal_centered),
      verticalCentered: Boolean(ps?.vertical_centered),
      pageRange: "",
      ignorePrintArea: false,
    };
  } else {
    // Reset per-open pageRange & Excel-specific fields when switching docs.
    printConfig.value = {
      ...printConfig.value,
      margin: printConfig.value.margin === "sheet" ? "normal" : printConfig.value.margin,
      sheetMarginsMm: null,
      pageRange: "",
      ignorePrintArea: false,
    };
  }
  await nextTick();
  try {
    if (tab.kind === "excel") {
      printPreviewPayload.value = excelRefs.get(tab.id)?.getPrintPreviewData(false) ?? null;
    } else if (tab.kind === "word") {
      const w = wordRefs.get(tab.id);
      if (w) {
        await w.prepareForPrint();
        printPreviewPayload.value = await w.getPrintPreviewData();
      } else {
        printPreviewPayload.value = null;
      }
    } else if (tab.kind === "markdown") {
      printPreviewPayload.value = markdownRefs.get(tab.id)?.getPrintPreviewData() ?? null;
    } else if (tab.kind === "ppt") {
      printPreviewPayload.value = pptRefs.get(tab.id)?.getPrintPreviewData() ?? null;
    }
  } catch (err) {
    toast(`生成打印预览失败：${errText(err)}`, "error");
    printPreviewPayload.value = null;
  }
  printModalOpen.value = true;
  refreshPrinters(true);
}

watch(
  () => printConfig.value.ignorePrintArea,
  (ignore) => {
    const tab = activeTab.value;
    if (!printModalOpen.value || !tab || tab.kind !== "excel") return;
    printPreviewPayload.value =
      excelRefs.get(tab.id)?.getPrintPreviewData(Boolean(ignore)) ?? null;
  },
  { flush: "post" }
);

const printRangeText = computed(() => {
  const tab = activeTab.value;
  if (!tab) return "";
  if (tab.kind === "excel") {
    void printModalOpen.value;
    void printPreviewPayload.value;
    const ignore = Boolean(printConfig.value.ignorePrintArea);
    const info = excelRefs.get(tab.id)?.getPrintInfo(ignore);
    if (info?.usingPrintArea && info.printAreaLabel) {
      return `打印范围：已设打印区域 ${info.printAreaLabel}（${info.rows} 行 × ${info.cols} 列）。其他工作表不会打印。`;
    }
    if (info?.hasPrintArea && info.printAreaLabel) {
      return `打印范围：已临时忽略打印区域（${info.printAreaLabel}），将打印全部有内容区域（约 ${info.rows} 行 × ${info.cols} 列）。`;
    }
    return info
      ? `打印范围：当前工作表有内容的区域（约 ${info.rows} 行 × ${info.cols} 列）。其他工作表不会打印。`
      : "打印范围：当前工作表有内容的区域。其他工作表不会打印。";
  }
  if (tab.kind === "markdown") {
    return "打印内容：按排版渲染后的完整 Markdown 文档。";
  }
  if (tab.kind === "ppt") {
    const count =
      printPreviewPayload.value?.kind === "ppt"
        ? printPreviewPayload.value.slides.length
        : pptRefs.get(tab.id)?.getSlideCount() ?? tab.ppt?.slides.length ?? 0;
    return `打印内容：全部 ${count} 页幻灯片，每页一张纸（按当前最新内容）。`;
  }
  const word = wordRefs.get(tab.id);
  return word?.printUsesDraft
    ? "打印内容：按段落排版打印当前文字（包含尚未保存的修改，不含原文档图片与复杂排版）。"
    : "打印内容：文档预览的全部页面。";
});

function resolvePrintMarginsMm(): {
  top: number;
  right: number;
  bottom: number;
  left: number;
} {
  const cfg = printConfig.value;
  if (cfg.margin === "sheet" && cfg.sheetMarginsMm) {
    return cfg.sheetMarginsMm;
  }
  const mm = cfg.margin === "narrow" ? 6 : cfg.margin === "wide" ? 22 : 14;
  return { top: mm, right: mm, bottom: mm, left: mm };
}

function applyDynamicPrintStyle() {
  let styleEl = document.getElementById("dynamic-print-style") as HTMLStyleElement | null;
  if (!styleEl) {
    styleEl = document.createElement("style");
    styleEl.id = "dynamic-print-style";
    document.head.appendChild(styleEl);
  }
  const cfg = printConfig.value;
  const mm = resolvePrintMarginsMm();
  const m = `${mm.top}mm ${mm.right}mm ${mm.bottom}mm ${mm.left}mm`;
  const pageFooterCss = cfg.showPageNumbers
    ? `@bottom-center { content: "第 " counter(page) " 页 / 共 " counter(pages) " 页"; font-size: 9pt; color: #475569; }`
    : "";
  styleEl.textContent = `@media print { @page { size: ${cfg.paperSize} ${cfg.orientation}; margin: ${m}; ${pageFooterCss} } }`;
}

async function prepareTabPrintSurface(tab: OfficeTab): Promise<{
  ok: boolean;
  domAlreadyFiltered: boolean;
}> {
  if (tab.kind === "excel") {
    excelRefs.get(tab.id)?.finishPendingEdit();
    const info = excelRefs.get(tab.id)?.getPrintInfo(Boolean(printConfig.value.ignorePrintArea));
    if (info && info.cells > 60000) {
      const ok = window.confirm(
        `打印范围较大（约 ${info.rows} 行 × ${info.cols} 列），生成打印内容可能较慢且页数很多。确定继续吗？`
      );
      if (!ok) return { ok: false, domAlreadyFiltered: false };
    }
  }
  applyDynamicPrintStyle();
  let domAlreadyFiltered = false;
  if (tab.kind === "word") {
    await wordRefs.get(tab.id)?.prepareForPrint();
    const sectionCount =
      printPreviewPayload.value?.kind === "word_docx"
        ? printPreviewPayload.value.sectionHtmls.length
        : 1;
    const canFilterBySection =
      sectionCount > 1 && sectionCount === printPreviewTotalPages.value;
    const parsed = parsePageRange(printConfig.value.pageRange, sectionCount);
    const applyFilter = canFilterBySection && parsed.valid ? parsed.pages : null;
    wordRefs.get(tab.id)?.applyPrintPageFilter(applyFilter);
    domAlreadyFiltered = Boolean(applyFilter);
  } else if (tab.kind === "markdown") {
    markdownRefs.get(tab.id)?.flushPreviewForPrint();
  } else if (tab.kind === "ppt") {
    pptRefs.get(tab.id)?.prepareForPrint();
    domAlreadyFiltered = Boolean((printConfig.value.pageRange || "").trim());
  }
  return { ok: true, domAlreadyFiltered };
}

async function executeSystemPrint() {
  const tab = activeTab.value;
  if (!tab) return;
  const prep = await prepareTabPrintSurface(tab);
  if (!prep.ok) return;
  printModalOpen.value = false;
  printArmedTabId.value = tab.id;
  await nextTick();
  await new Promise((resolve) => requestAnimationFrame(() => resolve(null)));
  const disarm = () => {
    printArmedTabId.value = null;
    if (tab.kind === "word") {
      wordRefs.get(tab.id)?.applyPrintPageFilter(null);
    }
    window.removeEventListener("afterprint", disarm);
  };
  window.addEventListener("afterprint", disarm);
  setTimeout(disarm, 10 * 60 * 1000);
  window.print();
}

async function executeDirectPrint() {
  const tab = activeTab.value;
  if (!tab || directPrinting.value) return;
  if (!isTauriRuntime()) {
    await executeSystemPrint();
    return;
  }

  const chosenName =
    (printConfig.value.printerName || "").trim() || defaultPrinter.value?.name || "";
  const chosenObj =
    printers.value.find((p) => p.name === chosenName) || defaultPrinter.value || null;
  const isPdf = Boolean(
    chosenObj &&
      (chosenObj.name.toLowerCase().includes("print to pdf") ||
        (chosenObj.port_name || "").toUpperCase() === "PORTPROMPT:" ||
        (chosenObj.port_name || "").toUpperCase() === "FILE:")
  );

  let pdfOutputPath: string | null = null;
  if (isPdf) {
    const base = tab.title.replace(/\.[^.]+$/, "") || "文档";
    pdfOutputPath = await pickSaveFile(`${base}.pdf`, "pdf");
    if (!pdfOutputPath) return;
  }

  const prep = await prepareTabPrintSurface(tab);
  if (!prep.ok) return;

  directPrinting.value = true;
  printArmedTabId.value = tab.id;
  try {
    await nextTick();
    await new Promise((resolve) =>
      requestAnimationFrame(() => requestAnimationFrame(() => resolve(null)))
    );
    const mm = resolvePrintMarginsMm();
    const res = await printCurrentWebview({
      printer_name: chosenName || null,
      pdf_output_path: pdfOutputPath,
      paper_size: printConfig.value.paperSize,
      orientation: printConfig.value.orientation,
      margin_top_mm: mm.top,
      margin_right_mm: mm.right,
      margin_bottom_mm: mm.bottom,
      margin_left_mm: mm.left,
      copies: printConfig.value.copies ?? 1,
      page_ranges: prep.domAlreadyFiltered ? null : printConfig.value.pageRange || null,
      color_mode: printConfig.value.colorMode || "default",
      duplex: printConfig.value.duplex || "default",
    });
    printModalOpen.value = false;
    if (res.mode === "pdf") {
      toast(`已导出 PDF：${res.target}`, "success");
    } else {
      toast(`已发送至 ${res.target}（${res.copies} 份）`, "success");
    }
  } catch (err) {
    toast(errText(err), "error");
  } finally {
    directPrinting.value = false;
    printArmedTabId.value = null;
    if (tab.kind === "word") {
      wordRefs.get(tab.id)?.applyPrintPageFilter(null);
    }
  }
}

function onGlobalKeydown(e: KeyboardEvent) {
  if (activeTab.value?.kind === "ppt" && pptRefs.get(activeTab.value.id)?.isSlideshowActive()) {
    return;
  }
  if (e.key === "Escape") {
    if (confirmState.value) answerConfirm("cancel");
    else if (printModalOpen.value) printModalOpen.value = false;
    else if (defaultAppsModalOpen.value) defaultAppsModalOpen.value = false;
    else if (updateModalOpen.value && !updateDownloading.value && !updateApplying.value) {
      updateModalOpen.value = false;
    }
    return;
  }
  if (confirmState.value || printModalOpen.value || defaultAppsModalOpen.value || updateModalOpen.value) return;
  if (e.key === "F5" && activeTab.value?.kind === "ppt") {
    e.preventDefault();
    pptRefs.get(activeTab.value.id)?.startSlideshow(e.shiftKey);
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "a" && activeTab.value?.kind === "excel") {
    const t = e.target as HTMLElement | null;
    if (
      !(
        t instanceof HTMLInputElement ||
        t instanceof HTMLTextAreaElement ||
        t instanceof HTMLSelectElement ||
        t?.isContentEditable
      )
    ) {
      e.preventDefault();
      window.getSelection()?.removeAllRanges();
      excelRefs.get(activeTab.value.id)?.selectAllCells();
    }
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "o") {
    e.preventDefault();
    handleOpenDialog();
  } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === "s") {
    e.preventDefault();
    saveActiveTab(true);
  } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
    e.preventDefault();
    saveActiveTab(false);
  } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "p") {
    e.preventDefault();
    openPrintModal();
  } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f" && activeTab.value?.kind === "word") {
    e.preventDefault();
    wordRefs.get(activeTab.value.id)?.openNavSearch(false);
  } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "h" && activeTab.value?.kind === "word") {
    e.preventDefault();
    wordRefs.get(activeTab.value.id)?.openNavSearch(true);
  }
}

async function refreshAssocStatus() {
  loadingAssoc.value = true;
  try {
    assocSummary.value = await getAssociationStatus();
  } catch (err) {
    toast(err instanceof Error ? err.message : String(err), "error");
  } finally {
    loadingAssoc.value = false;
  }
}

function openDefaultAppsModal() {
  defaultAppsModalOpen.value = true;
  refreshAssocStatus();
}

async function runUpdateCheck(silent = false) {
  if (updateChecking.value || updateDownloading.value || updateApplying.value) return;
  updateChecking.value = true;
  if (!silent) updateError.value = null;
  try {
    const res = await checkForUpdates();
    updateCheckResult.value = res;
    appVersion.value = res.current_version;
    if (stagedUpdate.value && stagedUpdate.value.target_version !== res.latest_version) {
      stagedUpdate.value = null;
    }
    if (!silent) updateError.value = null;
  } catch (err) {
    if (!silent) {
      updateError.value = errText(err);
    }
  } finally {
    updateChecking.value = false;
  }
}

function openUpdateModal() {
  updateModalOpen.value = true;
  if (!updateDownloading.value && !updateApplying.value) {
    void runUpdateCheck(false);
  }
}

async function handleCancelUpdateDownload() {
  try {
    await cancelUpdateDownload();
  } catch (err) {
    toast(errText(err), "error");
  }
}

async function handleStartUpdate() {
  const res = updateCheckResult.value;
  if (!res || !res.has_update) return;
  if (updateDownloading.value || updateApplying.value) return;
  updateError.value = null;

  let staged =
    stagedUpdate.value && stagedUpdate.value.target_version === res.latest_version
      ? stagedUpdate.value
      : null;

  if (!staged) {
    const asset =
      res.can_hot_swap && res.preferred_asset
        ? res.preferred_asset
        : res.fallback_installer || res.preferred_asset;
    if (!asset || !res.sha256sums_url) {
      updateError.value = "更新清单缺少可用的下载资产或 SHA256SUMS.txt 校验文件。";
      return;
    }
    updateDownloading.value = true;
    updateProgress.value = {
      stage: "fetching_sums",
      downloaded: 0,
      total: asset.size,
      percent: 0,
      speed_bps: 0,
    };
    try {
      staged = await downloadUpdate({
        target_version: res.latest_version,
        asset_name: asset.name,
        asset_kind: asset.kind,
        download_url: asset.download_url,
        expected_sha256: asset.sha256 ?? null,
        sha256sums_url: res.sha256sums_url,
        expected_size: asset.size,
      });
      stagedUpdate.value = staged;
    } catch (err) {
      const msg = errText(err);
      if (msg.includes("已取消")) {
        toast("已取消下载更新", "info");
      } else {
        updateError.value = msg;
      }
      return;
    } finally {
      updateDownloading.value = false;
    }
  }

  // 下载校验通过后，先保护未保存文档再执行替换重启
  const ok = await confirmWindowClose();
  if (!ok) {
    toast("更新包已就绪，保存文档后可随时点击「立即重启完成更新」。", "info");
    return;
  }

  const reopenFiles = tabs.value
    .filter((t) => Boolean(t.path))
    .map((t) => t.path as string);

  updateApplying.value = true;
  closeApproved = true;
  try {
    await applyUpdateAndRestart({
      session_id: staged.session_id,
      reopen_files: reopenFiles,
    });
  } catch (err) {
    closeApproved = false;
    updateError.value = errText(err);
  } finally {
    updateApplying.value = false;
  }
}

async function handleRegisterAndOpen() {
  busyAssoc.value = true;
  try {
    assocSummary.value = await registerFileAssociations();
    toast("已注册到当前用户「打开方式」，正在打开系统默认应用设置...", "success");
    await openDefaultAppsSettings();
  } catch (err) {
    toast(err instanceof Error ? err.message : String(err), "error");
  } finally {
    busyAssoc.value = false;
  }
}

async function handleOpenDefaultSettingsOnly() {
  try {
    await openDefaultAppsSettings();
  } catch (err) {
    toast(err instanceof Error ? err.message : String(err), "error");
  }
}

async function handleUnregisterAssoc() {
  const ok = window.confirm("确定取消 LiteOffice 的文件关联注册吗？");
  if (!ok) return;
  busyAssoc.value = true;
  try {
    assocSummary.value = await unregisterFileAssociations();
    for (const warning of assocSummary.value.warnings || []) toast(warning, "info");
    toast("已清理 LiteOffice 文件关联注册", "info");
  } catch (err) {
    toast(err instanceof Error ? err.message : String(err), "error");
  } finally {
    busyAssoc.value = false;
  }
}

async function handleMinimize() {
  try {
    await windowMinimize();
  } catch (err) {
    toast(errText(err), "error");
  }
}

async function handleToggleMaximize() {
  try {
    await windowToggleMaximize();
    isMaximized.value = await windowIsMaximized();
  } catch (err) {
    toast(errText(err), "error");
  }
}

/** Returns true when the window may close. Shared by the titlebar button
 *  and the OS close request (Alt+F4 / taskbar). */
async function confirmWindowClose(): Promise<boolean> {
  const dirtyTabs = tabs.value.filter((t) => t.dirty);
  if (dirtyTabs.length === 0) return true;
  const names = dirtyTabs.map((t) => `「${t.title}」`).join("、");
  const choice = await askSaveDiscardCancel(
    "未保存的修改",
    `${names} 有未保存修改。要全部保存后退出，还是放弃修改？`,
    "全部保存并退出"
  );
  if (choice === "cancel") return false;
  if (choice === "save") {
    for (const tab of dirtyTabs) {
      const saved = await saveTab(tab, false);
      if (!saved || tab.dirty) return false;
    }
  }
  return true;
}

let closeApproved = false;
async function handleCloseWindow() {
  if (await confirmWindowClose()) {
    // windowClose() re-triggers onCloseRequested; without this flag a
    // "discard" choice would prompt a second time.
    closeApproved = true;
    try {
      await windowClose();
    } catch (err) {
      closeApproved = false;
      toast(errText(err), "error");
    }
  }
}

let unlistenDrop: (() => void) | null = null;
let unlistenResize: (() => void) | null = null;
let unlistenClose: (() => void) | null = null;
let unlistenUpdateProgress: (() => void) | null = null;
let silentUpdateTimer: number | null = null;

function onWindowDragOver(e: DragEvent) {
  e.preventDefault();
  isDragging.value = true;
}

function onWindowDragLeave(e: DragEvent) {
  if (e.relatedTarget === null) {
    isDragging.value = false;
  }
}

function onWindowDrop(e: DragEvent) {
  e.preventDefault();
  isDragging.value = false;
}

function onGlobalContextMenu(e: MouseEvent) {
  if (e.defaultPrevented) return;
  const target = e.target as HTMLElement | null;
  if (
    target?.closest(
      "input, textarea, [contenteditable=''], [contenteditable='true'], [contenteditable='plaintext-only']"
    )
  ) {
    return;
  }
  e.preventDefault();
}

function onWindowFocus() {
  if (!activeTab.value) {
    void pruneMissingRecentFiles();
  }
}

watch(activeTab, (tab) => {
  if (!tab) {
    void pruneMissingRecentFiles();
  }
});

onMounted(async () => {
  loadRecent();
  void pruneMissingRecentFiles();
  refreshPrinters();
  window.addEventListener("keydown", onGlobalKeydown);
  window.addEventListener("contextmenu", onGlobalContextMenu);
  window.addEventListener("focus", onWindowFocus);
  window.addEventListener("dragover", onWindowDragOver);
  window.addEventListener("dragleave", onWindowDragLeave);
  window.addEventListener("drop", onWindowDrop);

  // Each subscription is independent: one failing (e.g. a missing
  // capability) must not take down close interception or launch files.
  try {
    unlistenDrop = await subscribeFileDrop((paths) => {
      isDragging.value = false;
      for (const p of paths) {
        void openFileByPath(p); // queue serialises multi-file drops
      }
    });
  } catch (err) {
    toast(`文件拖放不可用：${errText(err)}`, "error");
  }

  try {
    unlistenClose = await subscribeCloseRequested(async () => {
      if (closeApproved) {
        closeApproved = false;
        return true;
      }
      return confirmWindowClose();
    });
  } catch (err) {
    toast(`关闭拦截不可用：${errText(err)}`, "error");
  }

  try {
    isMaximized.value = await windowIsMaximized();
    unlistenResize = await onWindowResized(async () => {
      isMaximized.value = await windowIsMaximized();
    });
  } catch {
    // Maximised-state icon only; non-fatal.
  }

  try {
    appVersion.value = await getAppVersion();
  } catch {
    // Non-fatal fallback to default version label.
  }

  try {
    unlistenUpdateProgress = await subscribeUpdateProgress((ev) => {
      updateProgress.value = ev;
    });
  } catch {
    // Progress event only; non-fatal.
  }

  silentUpdateTimer = window.setTimeout(() => {
    void runUpdateCheck(true);
  }, 3000);

  const launchFiles = await getLaunchFiles();
  for (const p of launchFiles) {
    await openFileByPath(p);
  }
});

onBeforeUnmount(() => {
  window.removeEventListener("keydown", onGlobalKeydown);
  window.removeEventListener("contextmenu", onGlobalContextMenu);
  window.removeEventListener("focus", onWindowFocus);
  window.removeEventListener("dragover", onWindowDragOver);
  window.removeEventListener("dragleave", onWindowDragLeave);
  window.removeEventListener("drop", onWindowDrop);
  if (unlistenDrop) unlistenDrop();
  if (unlistenResize) unlistenResize();
  if (unlistenClose) unlistenClose();
  if (unlistenUpdateProgress) unlistenUpdateProgress();
  if (silentUpdateTimer !== null) {
    window.clearTimeout(silentUpdateTimer);
    silentUpdateTimer = null;
  }
});
</script>

<template>
  <div class="app-shell" :class="{ framed: !isMaximized }">
    <!-- Frameless integrated titlebar / toolbar -->
    <header class="top-toolbar no-print" data-tauri-drag-region>
      <div class="brand-group" data-tauri-drag-region @dblclick="handleToggleMaximize">
        <div class="brand-badge" data-tauri-drag-region aria-hidden="true">
          <svg viewBox="0 0 32 32" width="24" height="24" fill="none">
            <rect
              x="4"
              y="6"
              width="13"
              height="19"
              rx="2.6"
              transform="rotate(-12 10.5 15.5)"
              fill="#16A34A"
            />
            <rect
              x="15"
              y="6"
              width="13"
              height="19"
              rx="2.6"
              transform="rotate(12 21.5 15.5)"
              fill="#EA580C"
            />
            <rect
              x="8.5"
              y="6"
              width="15"
              height="21"
              rx="2.8"
              fill="#FFFFFF"
              fill-opacity="0.93"
              stroke="#CBD5E1"
              stroke-width="0.9"
            />
            <rect x="11.2" y="9.4" width="9.6" height="3.2" rx="1.1" fill="#1D4ED8" />
            <rect x="11.2" y="15.1" width="9.2" height="1.6" rx="0.8" fill="#94A3B8" />
            <rect x="11.2" y="18.7" width="6.5" height="1.6" rx="0.8" fill="#94A3B8" />
          </svg>
        </div>
        <span class="brand-name" data-tauri-drag-region>LiteOffice</span>
      </div>

      <nav class="toolbar-actions">
        <button class="btn btn-outline" @click="handleOpenDialog" title="打开文件 (Ctrl+O)">
          <FolderOpen :size="15" />
          打开
        </button>
        <button class="btn" @click="handleNewExcel" title="新建 Excel 表格">
          <FileSpreadsheet :size="15" style="color: var(--accent-excel)" />
          表格
        </button>
        <button class="btn" @click="handleNewWord" title="新建 Word 文档">
          <FileText :size="15" style="color: var(--accent-word)" />
          文档
        </button>
        <button class="btn" @click="handleNewPpt" title="新建 PowerPoint 演示文稿">
          <Presentation :size="15" style="color: var(--accent-ppt)" />
          演示
        </button>
        <button class="btn" @click="handleNewMarkdown" title="新建 Markdown 笔记">
          <FileCode2 :size="15" style="color: var(--accent-md)" />
          MD
        </button>

        <div class="toolbar-divider"></div>

        <button
          class="btn"
          :disabled="!activeTab || savingTabs.has(activeTab.id)"
          @click="saveActiveTab(false)"
          title="保存 (Ctrl+S)"
        >
          <Save :size="15" />
          保存
        </button>
        <button
          class="btn"
          :disabled="!activeTab || savingTabs.has(activeTab.id)"
          @click="saveActiveTab(true)"
          title="另存为 (Ctrl+Shift+S)"
        >
          <SaveAll :size="15" />
          另存为
        </button>

        <div class="toolbar-divider"></div>

        <button
          class="btn btn-primary"
          :disabled="!activeTab"
          @click="openPrintModal"
          title="连接打印机打印 (Ctrl+P)"
        >
          <Printer :size="15" />
          打印
        </button>

        <button
          class="btn btn-outline"
          @click="openDefaultAppsModal"
          title="将 LiteOffice 设为默认打开软件"
        >
          <AppWindow :size="15" />
          设为默认
        </button>
      </nav>

      <div class="titlebar-drag-spacer" data-tauri-drag-region @dblclick="handleToggleMaximize">
        <div v-if="busyMsg" class="busy-pill">{{ busyMsg }}</div>
      </div>

      <div class="win-controls">
        <button class="win-btn" title="最小化" @click="handleMinimize">
          <Minus :size="15" />
        </button>
        <button
          class="win-btn"
          :title="isMaximized ? '向下还原' : '最大化'"
          @click="handleToggleMaximize"
        >
          <Copy v-if="isMaximized" :size="12" />
          <Square v-else :size="12" />
        </button>
        <button class="win-btn close" title="关闭" @click="handleCloseWindow">
          <X :size="15" />
        </button>
      </div>
    </header>

    <!-- Document Tabs -->
    <div v-if="tabs.length > 0" class="tab-bar no-print" role="tablist" aria-label="已打开的文档">
      <div
        v-for="tab in tabs"
        :key="tab.id"
        class="doc-tab"
        :class="{ active: tab.id === activeTabId }"
        role="tab"
        :aria-selected="tab.id === activeTabId"
        tabindex="0"
        @click="activeTabId = tab.id"
        @keydown.enter="activeTabId = tab.id"
        @keydown.space.prevent="activeTabId = tab.id"
      >
        <FileTypeIcon
          :kind="tab.kind"
          :ext="tab.path || tab.title"
          :size="16"
          class="tab-file-icon"
        />
        <span class="doc-tab-title" :title="tab.path || tab.title">{{ tab.title }}</span>
        <span v-if="tab.dirty" class="dirty-dot" title="有未保存更改"></span>
        <button
          class="tab-close"
          :aria-label="`关闭 ${tab.title}`"
          @click.stop="closeTab(tab.id)"
          title="关闭标签页"
        >
          <X :size="12" />
        </button>
      </div>
    </div>

    <!-- Main Workspace -->
    <main class="workspace-main">
      <WelcomeView
        v-if="!activeTab"
        :recent-files="recentFiles"
        @open-dialog="handleOpenDialog"
        @new-excel="handleNewExcel"
        @new-word="handleNewWord"
        @new-ppt="handleNewPpt"
        @new-markdown="handleNewMarkdown"
        @open-recent="openFileByPath"
        @remove-recent="removeRecent"
        @clear-recent="clearRecent"
        @open-default-apps="openDefaultAppsModal"
        @notice="toast($event, 'info')"
      />

      <template v-for="tab in tabs" :key="tab.id">
        <div v-show="tab.id === activeTabId" class="tab-pane">
          <ExcelEditor
            v-if="tab.kind === 'excel' && tab.excel"
            :ref="(el: unknown) => setExcelRef(tab.id, el)"
            :data="tab.excel"
            :print-config="printConfig"
            :print-armed="printArmedTabId === tab.id"
            :resolved-print-scale="tab.id === activeTabId ? resolvedExcelPrintScale : undefined"
            @dirty="markTabDirty(tab, true)"
            @notice="toast($event, 'info')"
            @update-stats="tab.stats = $event"
            @request-print="openPrintModal"
          />
          <WordWorkspace
            v-else-if="tab.kind === 'word' && tab.word"
            :ref="(el: unknown) => setWordRef(tab.id, el)"
            :data="tab.word"
            @dirty="markTabDirty(tab, $event)"
            @update-stats="tab.stats = $event"
            @apply-patch="handleWordApplyPatch(tab, $event)"
            @notice="toast($event, 'info')"
            @request-print="openPrintModal"
          />
          <PptWorkspace
            v-else-if="tab.kind === 'ppt' && tab.ppt"
            :ref="(el: unknown) => setPptRef(tab.id, el)"
            :data="tab.ppt"
            :print-config="printConfig"
            @dirty="markTabDirty(tab, $event)"
            @update-stats="tab.stats = $event"
            @notice="toast($event, 'info')"
            @request-print="openPrintModal"
          />
          <MarkdownWorkspace
            v-else-if="tab.kind === 'markdown' && tab.markdown"
            :ref="(el: unknown) => setMarkdownRef(tab.id, el)"
            :data="tab.markdown"
            @dirty="markTabDirty(tab, $event)"
            @update-stats="tab.stats = $event"
            @notice="toast($event, 'info')"
            @request-print="openPrintModal"
          />
        </div>
      </template>
    </main>

    <!-- Status Bar -->
    <footer class="status-bar no-print">
      <div class="status-left">
        <span v-if="activeTab" class="status-path" :title="activeTab.path || '尚未保存'">
          {{ activeTab.path || "未保存到磁盘" }}
        </span>
        <span v-else>就绪 · 支持 .xlsx / .xls / .csv / .docx / .doc / .pptx / .ppt / .md</span>
      </div>
      <div class="status-right">
        <span v-if="activeTab?.stats">{{ activeTab.stats }}</span>
        <button class="status-printer-btn" @click="openPrintModal" title="查看打印机与打印设置">
          <span
            class="status-dot"
            :class="{
              offline:
                !defaultPrinter ||
                defaultPrinter.status === '脱机' ||
                defaultPrinter.status.startsWith('未知'),
            }"
          ></span>
          <Printer :size="12" />
          <span>{{ defaultPrinter ? defaultPrinter.name : "未检测到打印机" }}</span>
        </button>
        <button
          class="status-update-btn"
          :class="{ 'has-update': updateCheckResult?.has_update }"
          @click="openUpdateModal"
          :title="
            updateCheckResult?.has_update
              ? `发现新版本 v${updateCheckResult.latest_version}，点击更新`
              : '点击检查更新'
          "
        >
          <span v-if="updateCheckResult?.has_update" class="status-update-dot"></span>
          <span v-if="updateCheckResult?.has_update">
            发现新版 v{{ updateCheckResult.latest_version }}
          </span>
          <span v-else>v{{ appVersion }}</span>
        </button>
      </div>
    </footer>

    <!-- Print Settings Modal -->
    <PrintSettingsModal
      :open="printModalOpen"
      :doc-kind="activeTab?.kind || 'word'"
      :doc-title="activeTab?.title"
      :printers="printers"
      :loading-printers="loadingPrinters"
      :printing="directPrinting"
      :range-text="printRangeText"
      :preview-payload="printPreviewPayload"
      v-model="printConfig"
      @close="printModalOpen = false"
      @refresh-printers="refreshPrinters(true)"
      @confirm-print="executeDirectPrint"
      @confirm-system-print="executeSystemPrint"
      @excel-scale-resolved="resolvedExcelPrintScale = $event"
      @total-pages="printPreviewTotalPages = $event"
    />

    <!-- Default Apps Modal -->
    <DefaultAppsModal
      :open="defaultAppsModalOpen"
      :loading="loadingAssoc"
      :busy="busyAssoc"
      :summary="assocSummary"
      @close="defaultAppsModalOpen = false"
      @refresh="refreshAssocStatus"
      @register-and-open="handleRegisterAndOpen"
      @open-settings="handleOpenDefaultSettingsOnly"
      @unregister="handleUnregisterAssoc"
    />

    <!-- Update Modal -->
    <UpdateModal
      :open="updateModalOpen"
      :current-version="appVersion"
      :checking="updateChecking"
      :downloading="updateDownloading"
      :applying="updateApplying"
      :error="updateError"
      :check-result="updateCheckResult"
      :progress="updateProgress"
      :staged-update="stagedUpdate"
      @close="updateModalOpen = false"
      @recheck="runUpdateCheck(false)"
      @start-update="handleStartUpdate"
      @cancel-download="handleCancelUpdateDownload"
    />

    <!-- Drag Overlay -->
    <div v-if="isDragging" class="drag-overlay no-print">
      <Upload :size="36" />
      <div style="font-size: 16px; font-weight: 700">松开即可打开文件</div>
      <div style="font-size: 12.5px">支持 .xlsx / .xls / .csv / .docx / .doc / .md</div>
    </div>

    <!-- Save / discard / cancel confirmation -->
    <div v-if="confirmState" class="modal-backdrop no-print" @click.self="answerConfirm('cancel')">
      <div class="confirm-panel" role="alertdialog" aria-modal="true" :aria-label="confirmState.title">
        <div class="confirm-title">{{ confirmState.title }}</div>
        <p class="confirm-message">{{ confirmState.message }}</p>
        <div class="confirm-actions">
          <button class="btn btn-outline" @click="answerConfirm('cancel')">取消</button>
          <button class="btn btn-outline btn-danger-ghost" @click="answerConfirm('discard')">
            放弃修改
          </button>
          <button class="btn btn-primary" @click="answerConfirm('save')">
            {{ confirmState.saveLabel }}
          </button>
        </div>
      </div>
    </div>

    <!-- Toasts -->
    <div class="toast-container no-print" aria-live="polite">
      <div
        v-for="t in toasts"
        :key="t.id"
        class="toast"
        :class="t.kind"
        :title="t.kind === 'error' ? '点击复制错误信息' : undefined"
        @click="t.kind === 'error' ? copyToast(t) : undefined"
      >
        <span class="toast-text">{{ t.text }}</span>
        <button
          class="toast-close"
          aria-label="关闭通知"
          @click.stop="dismissToast(t.id)"
        >
          <X :size="12" />
        </button>
      </div>
    </div>
  </div>
</template>

<style scoped>
.tab-pane {
  flex: 1;
  min-height: 0;
  display: flex;
  flex-direction: column;
}

.modal-backdrop {
  position: fixed;
  inset: 0;
  background: rgba(15, 23, 42, 0.35);
  display: flex;
  align-items: center;
  justify-content: center;
  z-index: 300;
  padding: 20px;
}

.confirm-panel {
  width: 100%;
  max-width: 420px;
  background: var(--bg-surface);
  border: 1px solid var(--border);
  border-radius: var(--radius-lg);
  box-shadow: var(--shadow-md);
  padding: 18px;
}

.confirm-title {
  font-size: 14.5px;
  font-weight: 700;
  margin-bottom: 8px;
}

.confirm-message {
  margin: 0 0 16px;
  font-size: 13px;
  line-height: 1.6;
  color: var(--text-secondary);
}

.confirm-actions {
  display: flex;
  justify-content: flex-end;
  gap: 8px;
  flex-wrap: wrap;
}

.btn-danger-ghost:hover {
  color: var(--accent-danger);
  border-color: #fecaca;
  background: var(--accent-danger-soft);
}

.toast {
  display: flex;
  align-items: flex-start;
  gap: 8px;
}

.toast-text {
  flex: 1;
  word-break: break-word;
}

.toast-close {
  border: none;
  background: transparent;
  color: inherit;
  opacity: 0.7;
  padding: 0;
  display: inline-flex;
}

.toast-close:hover {
  opacity: 1;
}

.busy-pill {
  font-size: 11.5px;
  color: var(--accent-primary);
  background: var(--accent-primary-soft);
  border: 1px solid #bfdbfe;
  padding: 2px 10px;
  border-radius: 99px;
  white-space: nowrap;
}
</style>
