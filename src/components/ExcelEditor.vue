<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue";
import {
  Bold,
  Italic,
  AlignLeft,
  AlignCenter,
  AlignRight,
  WrapText,
  Grid2x2,
  Grid3x3,
  ChevronDown,
  Plus,
  Trash2,
  Search,
  Undo2,
  Redo2,
  Info,
} from "lucide-vue-next";
import type {
  BorderLineStyle,
  CellBorderSide,
  CellBorders,
  CellEntry,
  CellStyle,
  MergeRange,
  PrintConfig,
  SheetData,
  SpreadsheetData,
} from "../api/office";
import type { ExcelPrintCell, ExcelPrintPreviewPayload } from "../utils/printLayout";

const props = withDefaults(
  defineProps<{
    data: SpreadsheetData;
    printConfig: PrintConfig;
    /** Print table is only mounted right before printing. */
    printArmed?: boolean;
  }>(),
  { printArmed: false }
);

const emit = defineEmits<{
  (e: "dirty"): void;
  (e: "update-stats", stats: string): void;
  (e: "notice", text: string): void;
}>();

const activeSheetIdx = ref(0);
const selectedRow = ref(0);
const selectedCol = ref(0);
const selEndRow = ref(0);
const selEndCol = ref(0);
const isSelecting = ref(false);
const showGridlines = ref(true);
const borderMenuOpen = ref(false);
const borderMenuWrapEl = ref<HTMLElement | null>(null);
const borderPopoverEl = ref<HTMLElement | null>(null);
const borderLineStyle = ref<BorderLineStyle>("thin");
const borderColor = ref("#000000");
const editingCell = ref<{ row: number; col: number } | null>(null);
const editBuffer = ref("");
const searchOpen = ref(false);
const searchQuery = ref("");
const searchInputEl = ref<HTMLInputElement | null>(null);
const inlineInputEl = ref<HTMLInputElement | HTMLTextAreaElement | null>(null);

function setInlineInputRef(el: unknown) {
  inlineInputEl.value =
    el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement ? el : null;
}
const pageSize = 120;
const currentPage = ref(0);

// Undo/Redo: single-cell actions plus whole-sheet snapshots for
// structural operations (insert/delete row/column, add sheet).
interface CellUndoAction {
  kind: "cell";
  sheetIdx: number;
  row: number;
  col: number;
  prev: CellEntry | null;
  next: CellEntry | null;
}
interface SheetUndoAction {
  kind: "sheet";
  sheetIdx: number;
  prev: SheetData | null; // null = sheet did not exist (add-sheet)
  next: SheetData | null;
}
type UndoAction = CellUndoAction | SheetUndoAction;

function cloneSheet(sheet: SheetData): SheetData {
  return JSON.parse(JSON.stringify(sheet)) as SheetData;
}
const undoStack = ref<UndoAction[]>([]);
const redoStack = ref<UndoAction[]>([]);

const activeSheet = computed<SheetData>(() => {
  return props.data.sheets[activeSheetIdx.value] || props.data.sheets[0];
});

function colLabel(col: number): string {
  let n = col + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function parseColLetters(letters: string): number {
  let col = 0;
  for (const ch of letters.toUpperCase()) {
    col = col * 26 + (ch.charCodeAt(0) - 64);
  }
  return col - 1;
}

const cellMap = computed(() => {
  const map = new Map<string, CellEntry>();
  for (const c of activeSheet.value.cells) {
    map.set(`${c.row}:${c.col}`, c);
  }
  return map;
});

function getCell(r: number, c: number): CellEntry | undefined {
  return cellMap.value.get(`${r}:${c}`);
}

const mergeInfoMap = computed(() => {
  const rootMap = new Map<string, { rowSpan: number; colSpan: number }>();
  // hidden cell -> merge root row, so a merge whose root is on another
  // 120-row page does not leave missing <td>s (broken table layout) here.
  const hiddenRootRow = new Map<string, number>();
  for (const m of activeSheet.value.merges) {
    rootMap.set(`${m.start_row}:${m.start_col}`, {
      rowSpan: m.end_row - m.start_row + 1,
      colSpan: m.end_col - m.start_col + 1,
    });
    for (let r = m.start_row; r <= m.end_row; r++) {
      for (let c = m.start_col; c <= m.end_col; c++) {
        if (r !== m.start_row || c !== m.start_col) {
          hiddenRootRow.set(`${r}:${c}`, m.start_row);
        }
      }
    }
  }
  return { rootMap, hiddenRootRow };
});

function isHiddenByMerge(r: number, c: number, forPrint = false): boolean {
  const rootRow = mergeInfoMap.value.hiddenRootRow.get(`${r}:${c}`);
  if (rootRow === undefined) return false;
  // Print table renders every row, so hiding is always correct there;
  // the screen grid is paged and only hides within the root's page.
  return forPrint || Math.floor(rootRow / pageSize) === Math.floor(r / pageSize);
}

function getMergeSpan(r: number, c: number): { rowSpan: number; colSpan: number } | undefined {
  return mergeInfoMap.value.rootMap.get(`${r}:${c}`);
}

// Safe formula evaluator: SUM/AVERAGE/COUNT/MIN/MAX over sparse ranges,
// arithmetic with cell refs, chained formula cells and cycle detection.
// No eval/Function (blocked by CSP and unsafe).
const MAX_FORMULA_RANGE_CELLS = 1_000_000;
const MAX_FORMULA_DEPTH = 32;

interface CellRefPos {
  row: number;
  col: number;
}

function parseCellRef(ref: string): CellRefPos | null {
  const m = ref.trim().match(/^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/);
  if (!m) return null;
  const row = parseInt(m[2], 10) - 1;
  const col = parseColLetters(m[1]);
  if (row < 0 || row >= 1048576 || col < 0 || col >= 16384) return null;
  return { row, col };
}

function sheetCellMap(sheet: SheetData): Map<string, CellEntry> {
  const map = new Map<string, CellEntry>();
  for (const c of sheet.cells) map.set(`${c.row}:${c.col}`, c);
  return map;
}

/** Numeric value of a cell, resolving formula chains. Returns an error
 *  string ("#DIV/0!" etc.) or null for empty/text. */
function evalCellNumeric(
  sheet: SheetData,
  map: Map<string, CellEntry>,
  row: number,
  col: number,
  visiting: Set<string>,
  depth: number
): number | string | null {
  const entry = map.get(`${row}:${col}`);
  if (!entry) return null;
  if (entry.formula) {
    const key = `${row}:${col}`;
    if (visiting.has(key)) return "#循环引用!";
    if (depth > MAX_FORMULA_DEPTH) return "#公式过深!";
    visiting.add(key);
    const result = evalFormula(entry.formula, sheet, map, visiting, depth + 1);
    visiting.delete(key);
    if (result === null) {
      // Unsupported formula: fall back to the cached value from the file.
      const cached = Number(entry.value);
      return entry.value.trim() !== "" && Number.isFinite(cached) ? cached : "#不支持的公式";
    }
    if (typeof result === "string" && result.startsWith("#")) return result;
    const n = Number(result);
    return Number.isFinite(n) ? n : "#VALUE!";
  }
  if (entry.value.trim() === "") return null;
  const n = Number(entry.value);
  return Number.isFinite(n) ? n : null;
}

function collectRangeNumbers(
  sheet: SheetData,
  map: Map<string, CellEntry>,
  rangeStr: string,
  visiting: Set<string>,
  depth: number,
  ignoreErrors = false
): number[] | string | null {
  const parts = rangeStr.trim().split(":");
  // Whole-column/row refs (SUM(B:B)) and sheet-qualified refs are valid
  // Excel but unsupported here: return null so the cached value shows
  // instead of a bogus #REF!.
  const refShape = /^\$?[A-Za-z]{1,3}\$?\d{1,7}$/;
  if (!refShape.test(parts[0].trim()) || (parts[1] && !refShape.test(parts[1].trim()))) {
    return null;
  }
  const a = parseCellRef(parts[0]);
  if (!a) return "#REF!";
  const b = parts[1] ? parseCellRef(parts[1]) : a;
  if (!b) return "#REF!";
  const r0 = Math.min(a.row, b.row);
  const r1 = Math.max(a.row, b.row);
  const c0 = Math.min(a.col, b.col);
  const c1 = Math.max(a.col, b.col);
  const area = (r1 - r0 + 1) * (c1 - c0 + 1);
  if (!Number.isFinite(area) || area > MAX_FORMULA_RANGE_CELLS) return "#范围过大!";
  const nums: number[] = [];
  const take = (row: number, col: number): string | null => {
    const v = evalCellNumeric(sheet, map, row, col, visiting, depth);
    if (typeof v === "string") return ignoreErrors ? null : v;
    if (typeof v === "number") nums.push(v);
    return null;
  };
  if (area < sheet.cells.length) {
    // Small range in a big sheet: coordinate lookups beat scanning every
    // cell for every visible formula cell on each render.
    for (let r = r0; r <= r1; r++) {
      for (let c = c0; c <= c1; c++) {
        if (!map.has(`${r}:${c}`)) continue;
        const err = take(r, c);
        if (err) return err;
      }
    }
  } else {
    for (const entry of sheet.cells) {
      if (entry.row < r0 || entry.row > r1 || entry.col < c0 || entry.col > c1) continue;
      const err = take(entry.row, entry.col);
      if (err) return err;
    }
  }
  return nums;
}

/** Recursive-descent arithmetic parser (+ - * / % parentheses, cell refs). */
function evalArithmetic(
  expr: string,
  sheet: SheetData,
  map: Map<string, CellEntry>,
  visiting: Set<string>,
  depth: number
): number | string | null {
  let pos = 0;
  const peek = () => expr[pos];
  const skipWs = () => {
    while (pos < expr.length && expr[pos] === " ") pos++;
  };
  function parseExpr(): number | string | null {
    let left = parseTerm();
    if (typeof left !== "number") return left;
    for (;;) {
      skipWs();
      const op = peek();
      if (op !== "+" && op !== "-") return left;
      pos++;
      const right = parseTerm();
      if (typeof right !== "number") return right;
      left = op === "+" ? left + right : left - right;
    }
  }
  function parseTerm(): number | string | null {
    let left = parsePower();
    if (typeof left !== "number") return left;
    for (;;) {
      skipWs();
      const op = peek();
      if (op !== "*" && op !== "/") return left;
      pos++;
      const right = parsePower();
      if (typeof right !== "number") return right;
      if (op === "/" && right === 0) return "#DIV/0!";
      left = op === "*" ? left * right : left / right;
    }
  }
  function parsePower(): number | string | null {
    let base = parseFactor();
    if (typeof base !== "number") return base;
    for (;;) {
      skipWs();
      if (peek() !== "^") return base;
      pos++;
      const exponent = parseFactor();
      if (typeof exponent !== "number") return exponent;
      base = Math.pow(base, exponent); // Excel ^ is left-associative
    }
  }
  function parseFactor(): number | string | null {
    const value = parsePrimary();
    if (typeof value !== "number") return value;
    // Postfix percent: 50% means 0.5 in Excel (not modulo).
    let result = value;
    for (;;) {
      skipWs();
      if (peek() !== "%") return result;
      pos++;
      result = result / 100;
    }
  }
  function parsePrimary(): number | string | null {
    skipWs();
    const ch = peek();
    if (ch === undefined) return null;
    if (ch === "-") {
      pos++;
      const v = parseFactor();
      return typeof v === "number" ? -v : v;
    }
    if (ch === "+") {
      pos++;
      return parseFactor();
    }
    if (ch === "(") {
      pos++;
      const v = parseExpr();
      skipWs();
      if (peek() !== ")") return null;
      pos++;
      return v;
    }
    const rest = expr.slice(pos);
    const numMatch = rest.match(/^(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?/);
    if (numMatch && /[\d.]/.test(ch)) {
      pos += numMatch[0].length;
      return Number(numMatch[0]);
    }
    const refMatch = rest.match(/^\$?[A-Za-z]{1,3}\$?\d{1,7}/);
    if (refMatch) {
      const ref = parseCellRef(refMatch[0]);
      if (!ref) return "#REF!";
      pos += refMatch[0].length;
      const v = evalCellNumeric(sheet, map, ref.row, ref.col, visiting, depth);
      if (typeof v === "string") return v;
      return v === null ? 0 : v;
    }
    return null;
  }
  const result = parseExpr();
  skipWs();
  if (pos !== expr.length) return null;
  return result;
}

function formatFormulaNumber(res: number): string {
  if (!Number.isFinite(res)) return "#NUM!";
  if (Number.isInteger(res)) return String(res);
  // 10 significant digits: keeps money/small values intact (the string is
  // also written as the cached result) without 0.30000000000000004 noise.
  return String(Number(res.toPrecision(10)));
}

/** Returns display string, an error string starting with '#', or null when
 *  the formula uses features this evaluator does not support. */
function evalFormula(
  formula: string,
  sheet: SheetData,
  map: Map<string, CellEntry>,
  visiting: Set<string>,
  depth: number
): string | null {
  if (depth > MAX_FORMULA_DEPTH || !formula.startsWith("=")) return null;
  const expr = formula.slice(1).trim();

  const fnMatch = expr.match(/^(SUM|AVERAGE|AVG|COUNT|MIN|MAX)\s*\((.*)\)$/i);
  if (fnMatch) {
    const fn = fnMatch[1].toUpperCase();
    const args = fnMatch[2].split(",");
    const nums: number[] = [];
    for (const arg of args) {
      const trimmed = arg.trim();
      if (/^\$?[A-Za-z]{1,3}(\$?\d{1,7})?(:\$?[A-Za-z]{1,3}(\$?\d{1,7})?)?$/.test(trimmed) && /\d|:/.test(trimmed)) {
        const collected = collectRangeNumbers(
          sheet,
          map,
          trimmed,
          visiting,
          depth,
          fn === "COUNT" // Excel COUNT ignores errors in a range
        );
        if (collected === null) return null;
        if (typeof collected === "string") return collected;
        nums.push(...collected);
      } else if (/^-?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/.test(trimmed)) {
        nums.push(Number(trimmed));
      } else {
        return null; // unsupported argument shape
      }
    }
    if (fn === "COUNT") return String(nums.length);
    if (nums.length === 0) {
      // Match Excel: AVERAGE of nothing is #DIV/0!, SUM/MIN/MAX are 0.
      return fn === "AVERAGE" || fn === "AVG" ? "#DIV/0!" : "0";
    }
    let res = 0;
    if (fn === "SUM") {
      for (const n of nums) res += n;
    } else if (fn === "AVERAGE" || fn === "AVG") {
      for (const n of nums) res += n;
      res = res / nums.length;
    } else if (fn === "MIN") {
      res = nums[0];
      for (const n of nums) if (n < res) res = n;
    } else if (fn === "MAX") {
      res = nums[0];
      for (const n of nums) if (n > res) res = n;
    }
    return formatFormulaNumber(res);
  }

  if (/^[A-Za-z]+\s*\(/.test(expr)) return null; // other functions unsupported
  const arith = evalArithmetic(expr, sheet, map, visiting, depth);
  if (arith === null) return null;
  if (typeof arith === "string") return arith;
  return formatFormulaNumber(arith);
}

function evalSimpleFormula(formula: string, sheet: SheetData): string | null {
  return evalFormula(formula, sheet, sheetCellMap(sheet), new Set(), 0);
}

function getDisplayValue(r: number, c: number): string {
  const entry = getCell(r, c);
  if (!entry) return "";
  if (entry.formula) {
    const computedVal = evalFormula(
      entry.formula,
      activeSheet.value,
      cellMap.value,
      new Set(),
      0
    );
    if (computedVal !== null) return computedVal;
    // Unsupported formula: show the file's cached value when there is one,
    // otherwise mark it instead of pretending the formula text is a value.
    if (entry.value && entry.value !== entry.formula) return entry.value;
    return "#不支持的公式";
  }
  return entry.value;
}

const selectionRect = computed(() => {
  const r0 = Math.min(selectedRow.value, selEndRow.value);
  const r1 = Math.max(selectedRow.value, selEndRow.value);
  const c0 = Math.min(selectedCol.value, selEndCol.value);
  const c1 = Math.max(selectedCol.value, selEndCol.value);
  // Expand selection bounds to fully cover any partially overlapped merge.
  let nr0 = r0;
  let nr1 = r1;
  let nc0 = c0;
  let nc1 = c1;
  for (const m of activeSheet.value.merges) {
    if (m.start_row <= nr1 && m.end_row >= nr0 && m.start_col <= nc1 && m.end_col >= nc0) {
      nr0 = Math.min(nr0, m.start_row);
      nr1 = Math.max(nr1, m.end_row);
      nc0 = Math.min(nc0, m.start_col);
      nc1 = Math.max(nc1, m.end_col);
    }
  }
  return { r0: nr0, r1: nr1, c0: nc0, c1: nc1 };
});

function isCellInSelection(r: number, c: number): boolean {
  const rect = selectionRect.value;
  const span = getMergeSpan(r, c);
  const er = r + (span ? span.rowSpan - 1 : 0);
  const ec = c + (span ? span.colSpan - 1 : 0);
  return er >= rect.r0 && r <= rect.r1 && ec >= rect.c0 && c <= rect.c1;
}

const currentCellRef = computed(() => {
  const rect = selectionRect.value;
  const span = getMergeSpan(rect.r0, rect.c0);
  const singleMerge =
    span &&
    rect.r0 + span.rowSpan - 1 === rect.r1 &&
    rect.c0 + span.colSpan - 1 === rect.c1;
  if ((rect.r0 === rect.r1 && rect.c0 === rect.c1) || singleMerge) {
    return `${colLabel(rect.c0)}${rect.r0 + 1}`;
  }
  return `${colLabel(rect.c0)}${rect.r0 + 1}:${colLabel(rect.c1)}${rect.r1 + 1}`;
});
const currentCell = computed(() => getCell(selectedRow.value, selectedCol.value));
const currentStyle = computed<CellStyle>(() => {
  return currentCell.value?.style || { bold: false, italic: false };
});

const formulaBarValue = ref("");
const formulaBarFocused = ref(false);
let formulaBarSynced = "";
// The cell the formula bar is editing. Committing on blur must target
// this cell, not whatever cell a mousedown just selected.
let formulaBarCell = { row: 0, col: 0, sheetIdx: 0 };
watch(
  [selectedRow, selectedCol, activeSheetIdx, currentCell],
  () => {
    if (formulaBarFocused.value) return; // never clobber typing
    const c = currentCell.value;
    formulaBarValue.value = c ? c.formula || c.value : "";
    formulaBarSynced = formulaBarValue.value;
    formulaBarCell = {
      row: selectedRow.value,
      col: selectedCol.value,
      sheetIdx: activeSheetIdx.value,
    };
  },
  { immediate: true }
);

const totalPages = computed(() => Math.max(1, Math.ceil(activeSheet.value.rows / pageSize)));
watch(totalPages, (pages) => {
  if (currentPage.value > pages - 1) currentPage.value = pages - 1;
  if (currentPage.value < 0) currentPage.value = 0;
});

// Per-sheet view state so switching sheet tabs keeps place/selection.
const sheetViewState = new Map<number, { page: number; row: number; col: number }>();
function switchSheet(idx: number) {
  if (idx === activeSheetIdx.value) return;
  if (editingCell.value) finishEdit(true);
  sheetViewState.set(activeSheetIdx.value, {
    page: currentPage.value,
    row: selectedRow.value,
    col: selectedCol.value,
  });
  activeSheetIdx.value = idx;
  const saved = sheetViewState.get(idx);
  currentPage.value = saved?.page ?? 0;
  selectedRow.value = saved?.row ?? 0;
  selectedCol.value = saved?.col ?? 0;
  selEndRow.value = selectedRow.value;
  selEndCol.value = selectedCol.value;
  borderMenuOpen.value = false;
}
const visibleRowIndices = computed(() => {
  const start = currentPage.value * pageSize;
  const end = Math.min(activeSheet.value.rows, start + pageSize);
  const arr: number[] = [];
  for (let r = start; r < end; r++) arr.push(r);
  return arr;
});

const visibleColIndices = computed(() => {
  const arr: number[] = [];
  for (let c = 0; c < activeSheet.value.cols; c++) arr.push(c);
  return arr;
});

const printBounds = computed(() => {
  let maxR = 0;
  let maxC = 0;
  for (const c of activeSheet.value.cells) {
    const b = c.style?.borders;
    const hasVisualStyle = Boolean(c.style?.bg_color || (b && (b.top || b.right || b.bottom || b.left)));
    if (c.value.trim() !== "" || c.formula || hasVisualStyle) {
      if (c.row > maxR) maxR = c.row;
      if (c.col > maxC) maxC = c.col;
    }
  }
  for (const m of activeSheet.value.merges) {
    if (m.end_row > maxR) maxR = m.end_row;
    if (m.end_col > maxC) maxC = m.end_col;
  }
  return { rows: maxR + 1, cols: maxC + 1 };
});

watch(
  [activeSheetIdx, () => activeSheet.value.cells.length, () => activeSheet.value.rows, () => activeSheet.value.cols],
  () => {
    const filled = activeSheet.value.cells.filter((c) => c.value !== "" || c.formula).length;
    const fmt = props.data.format.toUpperCase();
    const enc = props.data.encoding ? ` · ${props.data.encoding}` : "";
    emit(
      "update-stats",
      `${fmt}${enc} · ${activeSheet.value.rows} 行 × ${activeSheet.value.cols} 列 · ${filled} 个非空单元格`
    );
  },
  { immediate: true }
);

function cloneBorders(b?: CellBorders | null): CellBorders | null {
  if (!b) return null;
  const out: CellBorders = {};
  if (b.top) out.top = { ...b.top };
  if (b.right) out.right = { ...b.right };
  if (b.bottom) out.bottom = { ...b.bottom };
  if (b.left) out.left = { ...b.left };
  return out.top || out.right || out.bottom || out.left ? out : null;
}

function cloneEntry(entry: CellEntry | undefined): CellEntry | null {
  if (!entry) return null;
  return {
    ...entry,
    style: entry.style
      ? {
          ...entry.style,
          borders: cloneBorders(entry.style.borders),
        }
      : null,
    num_fmt: entry.num_fmt ?? null,
  };
}

function entriesEqual(a: CellEntry | null, b: CellEntry | null): boolean {
  if (a === null || b === null) return a === b;
  return (
    a.value === b.value &&
    (a.formula || null) === (b.formula || null) &&
    (a.num_fmt || null) === (b.num_fmt || null) &&
    JSON.stringify(a.style || null) === JSON.stringify(b.style || null)
  );
}

function isDefaultStyle(st: CellStyle): boolean {
  const b = st.borders;
  const hasBorders = Boolean(b && (b.top || b.right || b.bottom || b.left));
  return (
    !st.bold &&
    !st.italic &&
    !st.align &&
    !st.v_align &&
    !st.wrap_text &&
    st.font_size == null &&
    !st.color &&
    !st.bg_color &&
    !hasBorders
  );
}

function setCellEntry(r: number, c: number, next: CellEntry | null, recordUndo = true) {
  const sheet = activeSheet.value;
  const idx = sheet.cells.findIndex((x) => x.row === r && x.col === c);
  const prev = idx >= 0 ? cloneEntry(sheet.cells[idx]) : null;
  if (next?.style && isDefaultStyle(next.style)) {
    next = { ...next, style: null };
  }
  const effectiveNext =
    next === null || (next.value === "" && !next.formula && !next.style && !next.num_fmt)
      ? null
      : next;
  if (recordUndo && entriesEqual(prev, effectiveNext)) return; // no-op: no dirty, no undo

  if (next === null || (next.value === "" && !next.formula && !next.style && !next.num_fmt)) {
    if (idx >= 0) sheet.cells.splice(idx, 1);
  } else if (idx >= 0) {
    sheet.cells[idx] = next;
  } else {
    sheet.cells.push(next);
  }

  if (recordUndo) {
    undoStack.value.push({
      kind: "cell",
      sheetIdx: activeSheetIdx.value,
      row: r,
      col: c,
      prev,
      next: effectiveNext ? cloneEntry(effectiveNext) : null,
    });
    if (undoStack.value.length > 200) undoStack.value.shift();
    redoStack.value = [];
  }
  emit("dirty");
}

function commitCellValue(r: number, c: number, raw: string) {
  const existing = getCell(r, c);
  const isFormula = raw.startsWith("=") && raw.length > 1;
  let value = raw;
  let formula: string | null = null;
  if (isFormula) {
    formula = raw;
    const res = evalSimpleFormula(raw, activeSheet.value);
    // Empty cached value: display shows #不支持的公式, but the marker text
    // itself must not be written into the file as the formula result.
    value = res ?? "";
  }
  const style = existing?.style
    ? { ...existing.style, borders: cloneBorders(existing.style.borders) }
    : null;
  const numFmt = existing?.num_fmt ?? null;
  if (value === "" && !formula && !style && !numFmt) {
    setCellEntry(r, c, null);
  } else {
    setCellEntry(r, c, { row: r, col: c, value, formula, style, num_fmt: numFmt });
  }
}

function startEdit(r: number, c: number, initialChar?: string) {
  const root = mergeRootFor(r, c);
  r = root.row;
  c = root.col;
  const existing = getCell(r, c);
  selectedRow.value = r;
  selectedCol.value = c;
  selEndRow.value = r;
  selEndCol.value = c;
  editingCell.value = { row: r, col: c };
  editBuffer.value =
    initialChar !== undefined ? initialChar : existing ? existing.formula || existing.value : "";
  nextTick(() => {
    const input = inlineInputEl.value;
    if (input) {
      input.focus();
      if (initialChar === undefined) input.select();
    }
  });
}

function finishEdit(save = true) {
  if (!editingCell.value) return;
  const { row, col } = editingCell.value;
  if (save) {
    commitCellValue(row, col, editBuffer.value);
  }
  editingCell.value = null;
}

function mergeRootFor(r: number, c: number): { row: number; col: number } {
  for (const m of activeSheet.value.merges) {
    if (r >= m.start_row && r <= m.end_row && c >= m.start_col && c <= m.end_col) {
      return { row: m.start_row, col: m.start_col };
    }
  }
  return { row: r, col: c };
}

function selectCell(r: number, c: number, extendSelection = false) {
  const sheet = activeSheet.value;
  r = Math.max(0, Math.min(sheet.rows - 1, r));
  c = Math.max(0, Math.min(sheet.cols - 1, c));
  const root = mergeRootFor(r, c);
  r = root.row;
  c = root.col;
  if (editingCell.value && (editingCell.value.row !== r || editingCell.value.col !== c)) {
    finishEdit(true);
  }
  if (!extendSelection) {
    selectedRow.value = r;
    selectedCol.value = c;
  }
  selEndRow.value = r;
  selEndCol.value = c;
  const targetPage = Math.floor(r / pageSize);
  if (targetPage !== currentPage.value) {
    currentPage.value = targetPage;
  }
}

function onCellMouseDown(r: number, c: number, e: MouseEvent) {
  if (e.button !== 0) return;
  if (
    editingCell.value &&
    editingCell.value.row === r &&
    editingCell.value.col === c &&
    (e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement)
  ) {
    return;
  }
  borderMenuOpen.value = false;
  if (e.shiftKey) {
    selectCell(r, c, true);
  } else {
    selectCell(r, c, false);
    isSelecting.value = true;
  }
}

function onCellMouseEnter(r: number, c: number) {
  if (!isSelecting.value) return;
  const root = mergeRootFor(r, c);
  selEndRow.value = root.row;
  selEndCol.value = root.col;
}

function stopDragSelect() {
  isSelecting.value = false;
}

function onFormulaBarEnter() {
  if (formulaBarValue.value === formulaBarSynced) return; // unchanged: no dirty/undo
  if (formulaBarCell.sheetIdx !== activeSheetIdx.value) {
    // Sheet switched mid-edit (switchSheet commits inline edits, and the
    // blur commit lands here): apply to the original sheet by switching
    // back is disruptive, so commit via a temporary selection restore.
    const keep = activeSheetIdx.value;
    activeSheetIdx.value = formulaBarCell.sheetIdx;
    commitCellValue(formulaBarCell.row, formulaBarCell.col, formulaBarValue.value);
    activeSheetIdx.value = keep;
  } else {
    commitCellValue(formulaBarCell.row, formulaBarCell.col, formulaBarValue.value);
  }
  formulaBarSynced = formulaBarValue.value;
}

function ensureStyleObj(st?: CellStyle | null): CellStyle {
  return st
    ? { ...st, borders: cloneBorders(st.borders) }
    : { bold: false, italic: false };
}

function applySelectionMutation(
  mutator: (
    sheet: SheetData,
    byCoord: Map<string, CellEntry>,
    rect: { r0: number; r1: number; c0: number; c1: number }
  ) => void
) {
  const sheet = activeSheet.value;
  const rect = selectionRect.value;
  const isSingleCell = rect.r0 === rect.r1 && rect.c0 === rect.c1;

  if (isSingleCell) {
    const map = new Map<string, CellEntry>();
    const cur = getCell(rect.r0, rect.c0);
    if (cur) {
      const cloned = cloneEntry(cur);
      if (cloned) map.set(`${rect.r0}:${rect.c0}`, cloned);
    }
    const scratchSheet: SheetData = { ...sheet, cells: Array.from(map.values()) };
    mutator(scratchSheet, map, rect);
    const updated = map.get(`${rect.r0}:${rect.c0}`) || null;
    if (updated?.style && isDefaultStyle(updated.style)) {
      updated.style = null;
    }
    setCellEntry(rect.r0, rect.c0, updated, true);
    return;
  }

  const prev = cloneSheet(sheet);
  const byCoord = new Map<string, CellEntry>();
  for (const cell of sheet.cells) {
    byCoord.set(`${cell.row}:${cell.col}`, cell);
  }
  mutator(sheet, byCoord, rect);
  sheet.cells = Array.from(byCoord.values()).filter((cell) => {
    if (cell.style && isDefaultStyle(cell.style)) {
      cell.style = null;
    }
    return cell.value !== "" || Boolean(cell.formula) || Boolean(cell.style) || Boolean(cell.num_fmt);
  });
  pushSheetUndo(activeSheetIdx.value, prev, cloneSheet(sheet));
  emit("dirty");
}

function getOrCreateCell(
  byCoord: Map<string, CellEntry>,
  r: number,
  c: number
): CellEntry {
  const key = `${r}:${c}`;
  let cell = byCoord.get(key);
  if (!cell) {
    cell = { row: r, col: c, value: "", formula: null, style: null, num_fmt: null };
    byCoord.set(key, cell);
  }
  return cell;
}

function toggleStyle(key: "bold" | "italic") {
  const targetVal = !currentStyle.value[key];
  applySelectionMutation((_sheet, byCoord, rect) => {
    for (let r = rect.r0; r <= rect.r1; r++) {
      for (let c = rect.c0; c <= rect.c1; c++) {
        if (isHiddenByMerge(r, c, true)) continue;
        const cell = getOrCreateCell(byCoord, r, c);
        const st = ensureStyleObj(cell.style);
        st[key] = targetVal;
        cell.style = st;
      }
    }
  });
}

function setAlign(align: "left" | "center" | "right") {
  applySelectionMutation((_sheet, byCoord, rect) => {
    for (let r = rect.r0; r <= rect.r1; r++) {
      for (let c = rect.c0; c <= rect.c1; c++) {
        if (isHiddenByMerge(r, c, true)) continue;
        const cell = getOrCreateCell(byCoord, r, c);
        const st = ensureStyleObj(cell.style);
        st.align = align;
        cell.style = st;
      }
    }
  });
}

function toggleWrapText() {
  const nextWrap = !currentStyle.value.wrap_text;
  applySelectionMutation((_sheet, byCoord, rect) => {
    for (let r = rect.r0; r <= rect.r1; r++) {
      for (let c = rect.c0; c <= rect.c1; c++) {
        if (isHiddenByMerge(r, c, true)) continue;
        const cell = getOrCreateCell(byCoord, r, c);
        const st = ensureStyleObj(cell.style);
        st.wrap_text = nextWrap;
        cell.style = st;
      }
    }
  });
}

function normalizeColorInput(hex: string): string | null {
  const m = hex.trim().match(/^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/);
  if (!m) return null;
  let h = m[1];
  if (h.length === 3) h = h.split("").map((ch) => ch + ch).join("");
  return `#${h.toUpperCase()}`;
}

function setColor(kind: "color" | "bg_color", hex: string) {
  const normalized = hex ? normalizeColorInput(hex) : null;
  if (hex && !normalized) return;
  applySelectionMutation((_sheet, byCoord, rect) => {
    for (let r = rect.r0; r <= rect.r1; r++) {
      for (let c = rect.c0; c <= rect.c1; c++) {
        if (isHiddenByMerge(r, c, true)) continue;
        const cell = getOrCreateCell(byCoord, r, c);
        const st = ensureStyleObj(cell.style);
        st[kind] = normalized;
        cell.style = st;
      }
    }
  });
}

type BorderPreset =
  | "all"
  | "outer"
  | "thick-outer"
  | "inner"
  | "top"
  | "bottom"
  | "left"
  | "right"
  | "none";

const BORDER_PRESETS: Array<{ id: BorderPreset; label: string }> = [
  { id: "all", label: "所有框线" },
  { id: "outer", label: "外侧框线" },
  { id: "thick-outer", label: "粗外侧框线" },
  { id: "inner", label: "内部框线" },
  { id: "top", label: "上框线" },
  { id: "bottom", label: "下框线" },
  { id: "left", label: "左框线" },
  { id: "right", label: "右框线" },
  { id: "none", label: "无框线" },
];

const BORDER_STYLES: Array<{ id: BorderLineStyle; label: string }> = [
  { id: "thin", label: "细实线" },
  { id: "medium", label: "中等线" },
  { id: "thick", label: "粗实线" },
  { id: "dashed", label: "虚线" },
  { id: "dotted", label: "点线" },
  { id: "double", label: "双线" },
];

const BORDER_QUICK_COLORS = ["#000000", "#475569", "#1D4ED8", "#15803D", "#DC2626"];

const borderPopoverPos = ref({ top: 0, left: 0 });
function toggleBorderMenu() {
  if (!borderMenuOpen.value && borderMenuWrapEl.value) {
    const rect = borderMenuWrapEl.value.getBoundingClientRect();
    borderPopoverPos.value = {
      top: Math.round(rect.bottom + 4),
      left: Math.round(Math.max(8, Math.min(window.innerWidth - 264, rect.left))),
    };
  }
  borderMenuOpen.value = !borderMenuOpen.value;
}

function applyBorderPreset(preset: BorderPreset) {
  const side: CellBorderSide = {
    style: preset === "thick-outer" ? "thick" : borderLineStyle.value,
    color: normalizeColorInput(borderColor.value) || "#000000",
  };
  const makeSide = (): CellBorderSide => ({ ...side });

  const sheet = activeSheet.value;
  const rect = selectionRect.value;
  const prev = cloneSheet(sheet);
  const byCoord = new Map<string, CellEntry>();
  for (const cell of sheet.cells) {
    byCoord.set(`${cell.row}:${cell.col}`, cell);
  }

  for (let r = rect.r0; r <= rect.r1; r++) {
    for (let c = rect.c0; c <= rect.c1; c++) {
      if (isHiddenByMerge(r, c, true)) continue;
      const span = getMergeSpan(r, c);
      const er = r + (span ? span.rowSpan - 1 : 0);
      const ec = c + (span ? span.colSpan - 1 : 0);
      const atTop = r === rect.r0;
      const atBottom = er >= rect.r1;
      const atLeft = c === rect.c0;
      const atRight = ec >= rect.c1;

      const cell = getOrCreateCell(byCoord, r, c);
      const st = ensureStyleObj(cell.style);
      const b: CellBorders = st.borders ? { ...st.borders } : {};

      if (preset === "none") {
        st.borders = null;
      } else {
        if (preset === "all") {
          b.top = makeSide();
          b.right = makeSide();
          b.bottom = makeSide();
          b.left = makeSide();
        } else if (preset === "outer" || preset === "thick-outer") {
          if (atTop) b.top = makeSide();
          if (atBottom) b.bottom = makeSide();
          if (atLeft) b.left = makeSide();
          if (atRight) b.right = makeSide();
        } else if (preset === "inner") {
          if (!atTop) b.top = makeSide();
          if (!atBottom) b.bottom = makeSide();
          if (!atLeft) b.left = makeSide();
          if (!atRight) b.right = makeSide();
        } else if (preset === "top" && atTop) {
          b.top = makeSide();
        } else if (preset === "bottom" && atBottom) {
          b.bottom = makeSide();
        } else if (preset === "left" && atLeft) {
          b.left = makeSide();
        } else if (preset === "right" && atRight) {
          b.right = makeSide();
        }
        st.borders = b.top || b.right || b.bottom || b.left ? b : null;
      }
      cell.style = st;
    }
  }

  // When clearing borders, also clear touching opposite sides on immediate
  // neighbor cells so shared grid seams disappear cleanly.
  if (preset === "none") {
    const clearNeighborSide = (
      nr: number,
      nc: number,
      sideKey: "top" | "right" | "bottom" | "left"
    ) => {
      if (nr < 0 || nc < 0 || nr >= sheet.rows || nc >= sheet.cols) return;
      const root = mergeRootFor(nr, nc);
      if (
        root.row >= rect.r0 &&
        root.row <= rect.r1 &&
        root.col >= rect.c0 &&
        root.col <= rect.c1
      ) {
        return;
      }
      const nCell = byCoord.get(`${root.row}:${root.col}`);
      if (!nCell?.style?.borders?.[sideKey]) return;
      const st = ensureStyleObj(nCell.style);
      if (st.borders) {
        delete st.borders[sideKey];
        if (!st.borders.top && !st.borders.right && !st.borders.bottom && !st.borders.left) {
          st.borders = null;
        }
      }
      nCell.style = st;
    };
    for (let c = rect.c0; c <= rect.c1; c++) {
      clearNeighborSide(rect.r0 - 1, c, "bottom");
      clearNeighborSide(rect.r1 + 1, c, "top");
    }
    for (let r = rect.r0; r <= rect.r1; r++) {
      clearNeighborSide(r, rect.c0 - 1, "right");
      clearNeighborSide(r, rect.c1 + 1, "left");
    }
  }

  sheet.cells = Array.from(byCoord.values()).filter((cell) => {
    if (cell.style && isDefaultStyle(cell.style)) {
      cell.style = null;
    }
    return cell.value !== "" || Boolean(cell.formula) || Boolean(cell.style) || Boolean(cell.num_fmt);
  });
  pushSheetUndo(activeSheetIdx.value, prev, cloneSheet(sheet));
  emit("dirty");
  borderMenuOpen.value = false;
}

/** Shift a formula's cell references for an insert/delete on one axis.
 *  References to a deleted row/column become #REF!, except range
 *  endpoints, which shrink the range like Excel. String literals and
 *  sheet-qualified refs (other sheets) are left alone. */
function adjustFormulaRefs(
  formula: string,
  axis: "row" | "col",
  at: number,
  delta: 1 | -1
): string {
  // Protect string literals ("..." with "" escapes) from rewriting.
  const literals: string[] = [];
  const masked = formula.replace(/"(?:[^"]|"")*"/g, (lit) => {
    literals.push(lit);
    return `\u0001${literals.length - 1}\u0002`;
  });
  const shiftOne = (
    colLetters: string,
    rowStr: string
  ): { col: number; row: number } | null => {
    const col = parseColLetters(colLetters);
    const row = parseInt(rowStr, 10) - 1;
    if (axis === "row") {
      if (delta === -1 && row === at) return null;
      return { col, row: row > at || (delta === 1 && row >= at) ? row + delta : row };
    }
    if (delta === -1 && col === at) return null;
    return { col: col > at || (delta === 1 && col >= at) ? col + delta : col, row };
  };
  // Ranges first: deleting an endpoint row/column shrinks the range.
  let out = masked.replace(
    /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}):(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/g,
    (whole, cd1, cl1, rd1, r1, cd2, cl2, rd2, r2, offset: number, full: string) => {
      const before = full[offset - 1];
      if (before && /[A-Za-z0-9_!.'"]/.test(before)) return whole;
      const a = { col: parseColLetters(cl1), row: parseInt(r1, 10) - 1 };
      const b = { col: parseColLetters(cl2), row: parseInt(r2, 10) - 1 };
      const rows =
        axis === "row"
          ? adjustInterval(Math.min(a.row, b.row), Math.max(a.row, b.row), at, delta)
          : ([a.row, b.row] as [number, number]);
      const cols =
        axis === "col"
          ? adjustInterval(Math.min(a.col, b.col), Math.max(a.col, b.col), at, delta)
          : ([a.col, b.col] as [number, number]);
      if (!rows || !cols) return "#REF!";
      // A range collapsed by deleting its only row/column is #REF! when
      // it was a single line on the deleted axis.
      if (delta === -1 && axis === "row" && a.row === b.row && a.row === at) return "#REF!";
      if (delta === -1 && axis === "col" && a.col === b.col && a.col === at) return "#REF!";
      return `${cd1}${colLabel(cols[0])}${rd1}${rows[0] + 1}:${cd2}${colLabel(cols[1])}${rd2}${rows[1] + 1}`;
    }
  );
  out = out.replace(
    /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/g,
    (whole, colDollar: string, colLetters: string, rowDollar: string, rowStr: string, offset: number, full: string) => {
      const before = full[offset - 1];
      if (before && /[A-Za-z0-9_!.'":]/.test(before)) return whole;
      const after = full[offset + whole.length];
      if (after === "(" || after === "!" || after === ":") return whole;
      const shifted = shiftOne(colLetters, rowStr);
      if (!shifted || shifted.row < 0 || shifted.col < 0) return "#REF!";
      return `${colDollar}${colLabel(shifted.col)}${rowDollar}${shifted.row + 1}`;
    }
  );
  return out.replace(/\u0001(\d+)\u0002/g, (_m, i) => literals[Number(i)] ?? "");
}

/** Adjust a [start,end] interval for insert (delta=1, new line at `at`) or
 *  delete (delta=-1, line `at` removed). Returns null when it collapses. */
function adjustInterval(
  start: number,
  end: number,
  at: number,
  delta: 1 | -1
): [number, number] | null {
  if (delta === 1) {
    if (at <= start) return [start + 1, end + 1];
    if (at <= end) return [start, end + 1];
    return [start, end];
  }
  if (at < start) return [start - 1, end - 1];
  if (at <= end) {
    if (start === end) return null;
    return [start, end - 1];
  }
  return [start, end];
}

function pushSheetUndo(sheetIdx: number, prev: SheetData | null, next: SheetData | null) {
  undoStack.value.push({ kind: "sheet", sheetIdx, prev, next });
  // Whole-sheet snapshots of a large sheet are megabytes each; keep fewer
  // of them so tab-resident undo history cannot balloon memory.
  const cellCount = Math.max(prev?.cells.length ?? 0, next?.cells.length ?? 0);
  const maxSheetActions = cellCount > 20000 ? 10 : 50;
  let sheetActions = undoStack.value.filter((a) => a.kind === "sheet").length;
  while (sheetActions > maxSheetActions) {
    const idx = undoStack.value.findIndex((a) => a.kind === "sheet");
    if (idx < 0) break;
    undoStack.value.splice(idx, 1);
    sheetActions--;
  }
  if (undoStack.value.length > 200) undoStack.value.shift();
  redoStack.value = [];
}

/** Apply a structural mutation with undo snapshot + formula/merge fixups. */
function structuralChange(
  axis: "row" | "col",
  at: number,
  delta: 1 | -1,
  mutate: (sheet: SheetData) => void
) {
  const sheet = activeSheet.value;
  const prev = cloneSheet(sheet);
  mutate(sheet);
  const map = sheetCellMap(sheet);
  for (const cell of sheet.cells) {
    if (cell.formula) {
      const adjusted = adjustFormulaRefs(cell.formula, axis, at, delta);
      if (adjusted !== cell.formula) {
        cell.formula = adjusted;
        const res = evalFormula(adjusted, sheet, map, new Set(), 0);
        if (res !== null) cell.value = res;
      }
    }
  }
  sheet.merges = sheet.merges
    .map((m) => {
      const rows = axis === "row" ? adjustInterval(m.start_row, m.end_row, at, delta) : [m.start_row, m.end_row] as [number, number];
      const cols = axis === "col" ? adjustInterval(m.start_col, m.end_col, at, delta) : [m.start_col, m.end_col] as [number, number];
      if (!rows || !cols) return null;
      // A merge shrunk to a single cell is no longer a merge.
      if (rows[0] === rows[1] && cols[0] === cols[1]) return null;
      return { start_row: rows[0], end_row: rows[1], start_col: cols[0], end_col: cols[1] };
    })
    .filter((m): m is MergeRange => m !== null);
  pushSheetUndo(activeSheetIdx.value, prev, cloneSheet(sheet));
  emit("dirty");
}

function structuralBlocked(axis: "row" | "col", delta: 1 | -1): boolean {
  const sheet = activeSheet.value;
  if (sheet.truncated || sheet.truncated_cols || sheet.cells_incomplete) {
    emit(
      "notice",
      "该表格只加载了部分内容，插行/删行/插列/删列会与未加载部分错位，已阻止；请先另存为完整文件后再操作。"
    );
    return true;
  }
  if (delta === 1 && axis === "row" && sheet.rows >= 5000) {
    emit("notice", "已达到可编辑行数上限（5000 行），无法再插行。");
    return true;
  }
  if (delta === 1 && axis === "col" && sheet.cols >= 200) {
    emit("notice", "已达到可编辑列数上限（200 列），无法再插列。");
    return true;
  }
  return false;
}

function insertRowBelow() {
  if (structuralBlocked("row", 1)) return;
  const at = selectedRow.value + 1;
  structuralChange("row", at, 1, (sheet) => {
    for (const c of sheet.cells) if (c.row >= at) c.row += 1;
    if (sheet.row_heights && sheet.row_heights.length > 0) {
      while (sheet.row_heights.length < at) sheet.row_heights.push(0);
      sheet.row_heights.splice(at, 0, 0);
    }
    sheet.rows += 1;
    if (sheet.total_rows > 0) sheet.total_rows += 1;
  });
}

function deleteSelectedRow() {
  if (structuralBlocked("row", -1)) return;
  const at = selectedRow.value;
  const sheet = activeSheet.value;
  if (sheet.rows <= 1) return;
  const hasData = sheet.cells.some(
    (c) => c.row === at && (c.value !== "" || c.formula)
  );
  if (hasData && !window.confirm(`第 ${at + 1} 行有数据，确定删除整行吗？（可用撤销恢复）`)) {
    return;
  }
  structuralChange("row", at, -1, (sh) => {
    sh.cells = sh.cells
      .filter((c) => c.row !== at)
      .map((c) => (c.row > at ? { ...c, row: c.row - 1 } : c));
    if (sh.row_heights && at < sh.row_heights.length) {
      sh.row_heights.splice(at, 1);
    }
    sh.rows -= 1;
    if (sh.total_rows > 0) sh.total_rows -= 1;
  });
  if (selectedRow.value >= sheet.rows) selectedRow.value = sheet.rows - 1;
  selEndRow.value = Math.min(selEndRow.value, sheet.rows - 1);
}

function insertColRight() {
  if (structuralBlocked("col", 1)) return;
  const at = selectedCol.value + 1;
  structuralChange("col", at, 1, (sheet) => {
    for (const c of sheet.cells) if (c.col >= at) c.col += 1;
    ensureColWidths(sheet);
    sheet.col_widths.splice(at, 0, 108);
    sheet.cols += 1;
    if (sheet.total_cols) sheet.total_cols += 1;
  });
}

function deleteSelectedCol() {
  if (structuralBlocked("col", -1)) return;
  const at = selectedCol.value;
  const sheet = activeSheet.value;
  if (sheet.cols <= 1) return;
  const hasData = sheet.cells.some(
    (c) => c.col === at && (c.value !== "" || c.formula)
  );
  if (
    hasData &&
    !window.confirm(`${colLabel(at)} 列有数据，确定删除整列吗？（可用撤销恢复）`)
  ) {
    return;
  }
  structuralChange("col", at, -1, (sh) => {
    sh.cells = sh.cells
      .filter((c) => c.col !== at)
      .map((c) => (c.col > at ? { ...c, col: c.col - 1 } : c));
    ensureColWidths(sh);
    sh.col_widths.splice(at, 1);
    sh.cols -= 1;
    if (sh.total_cols) sh.total_cols -= 1;
  });
  if (selectedCol.value >= sheet.cols) selectedCol.value = sheet.cols - 1;
}

function addSheet() {
  if (props.data.sheets.length >= 64) {
    emit("notice", "已达到工作表数量上限（64 个），无法再新增。");
    return;
  }
  const existing = new Set(props.data.sheets.map((sh) => sh.name.toLowerCase()));
  let n = props.data.sheets.length + 1;
  while (existing.has(`sheet${n}`)) n++;
  const sheet: SheetData = {
    name: `Sheet${n}`,
    rows: 30,
    cols: 12,
    col_widths: Array(12).fill(108),
    cells: [],
    merges: [],
    total_rows: 0,
    truncated: false,
    total_cols: 0,
    truncated_cols: false,
    cells_incomplete: false,
    merges_incomplete: false,
  };
  props.data.sheets.push(sheet);
  pushSheetUndo(props.data.sheets.length - 1, null, cloneSheet(sheet));
  activeSheetIdx.value = props.data.sheets.length - 1;
  currentPage.value = 0;
  selectedRow.value = 0;
  selectedCol.value = 0;
  emit("dirty");
}

function applyUndoAction(act: UndoAction, direction: "undo" | "redo") {
  if (act.kind === "cell") {
    activeSheetIdx.value = act.sheetIdx;
    const entry = direction === "undo" ? act.prev : act.next;
    setCellEntry(act.row, act.col, entry ? cloneEntry(entry) : null, false);
    return;
  }
  const snapshot = direction === "undo" ? act.prev : act.next;
  if (snapshot === null) {
    // Undo of add-sheet / redo of delete: remove the sheet.
    if (props.data.sheets.length > 1) props.data.sheets.splice(act.sheetIdx, 1);
    activeSheetIdx.value = Math.max(
      0,
      Math.min(activeSheetIdx.value, props.data.sheets.length - 1)
    );
  } else if (act.sheetIdx < props.data.sheets.length && (direction === "redo" ? act.prev !== null : true)) {
    props.data.sheets[act.sheetIdx] = cloneSheet(snapshot);
    activeSheetIdx.value = act.sheetIdx;
  } else {
    props.data.sheets.splice(act.sheetIdx, 0, cloneSheet(snapshot));
    activeSheetIdx.value = act.sheetIdx;
  }
  emit("dirty");
}

function undo() {
  const act = undoStack.value.pop();
  if (!act) return;
  applyUndoAction(act, "undo");
  redoStack.value.push(act);
}

function redo() {
  const act = redoStack.value.pop();
  if (!act) return;
  applyUndoAction(act, "redo");
  undoStack.value.push(act);
}

const searchStatus = ref("");
function findNext() {
  const q = searchQuery.value.trim().toLowerCase();
  if (!q) {
    searchStatus.value = "";
    return;
  }
  const matches = activeSheet.value.cells
    .filter((c) => c.value.toLowerCase().includes(q) || (c.formula || "").toLowerCase().includes(q))
    .sort((a, b) => a.row - b.row || a.col - b.col);
  if (matches.length === 0) {
    searchStatus.value = "未找到";
    return;
  }
  searchStatus.value = `共 ${matches.length} 处`;
  const after = matches.find(
    (c) => c.row > selectedRow.value || (c.row === selectedRow.value && c.col > selectedCol.value)
  );
  const target = after || matches[0];
  selectCell(target.row, target.col);
}

function onGridKeydown(e: KeyboardEvent) {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
    e.preventDefault();
    searchOpen.value = true;
    nextTick(() => searchInputEl.value?.focus());
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z") {
    e.preventDefault();
    if (e.shiftKey) redo();
    else undo();
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "y") {
    e.preventDefault();
    redo();
    return;
  }
  if (e.key === "Escape" && borderMenuOpen.value) {
    borderMenuOpen.value = false;
    return;
  }
  if (editingCell.value) return;
  if (e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement) return;

  const s = activeSheet.value;
  // Moving out of a merged cell jumps past the whole merged span.
  const span = getMergeSpan(selectedRow.value, selectedCol.value);
  const stepDown = span ? span.rowSpan : 1;
  const stepRight = span ? span.colSpan : 1;
  if ((e.ctrlKey || e.metaKey) && e.key === "Home") {
    e.preventDefault();
    selectCell(0, 0);
  } else if ((e.ctrlKey || e.metaKey) && e.key === "End") {
    e.preventDefault();
    selectCell(printBounds.value.rows - 1, printBounds.value.cols - 1);
  } else if (e.key === "ArrowDown" || (e.key === "Enter" && !e.shiftKey)) {
    e.preventDefault();
    selectCell(selectedRow.value + stepDown, selectedCol.value);
  } else if (e.key === "ArrowUp" || (e.key === "Enter" && e.shiftKey)) {
    e.preventDefault();
    selectCell(selectedRow.value - 1, selectedCol.value);
  } else if (e.key === "ArrowRight" || (e.key === "Tab" && !e.shiftKey)) {
    e.preventDefault();
    if (selectedCol.value + stepRight >= s.cols && e.key === "Tab") {
      selectCell(selectedRow.value + 1, 0);
    } else {
      selectCell(selectedRow.value, selectedCol.value + stepRight);
    }
  } else if (e.key === "ArrowLeft" || (e.key === "Tab" && e.shiftKey)) {
    e.preventDefault();
    if (selectedCol.value === 0 && e.key === "Tab") {
      selectCell(selectedRow.value - 1, s.cols - 1);
    } else {
      selectCell(selectedRow.value, selectedCol.value - 1);
    }
  } else if (e.key === "PageDown") {
    e.preventDefault();
    selectCell(selectedRow.value + pageSize, selectedCol.value);
  } else if (e.key === "PageUp") {
    e.preventDefault();
    selectCell(selectedRow.value - pageSize, selectedCol.value);
  } else if (e.key === "Home") {
    e.preventDefault();
    selectCell(selectedRow.value, 0);
  } else if (e.key === "End") {
    e.preventDefault();
    selectCell(selectedRow.value, s.cols - 1);
  } else if (e.key === "Delete" || e.key === "Backspace") {
    e.preventDefault();
    applySelectionMutation((_sheet, byCoord, rect) => {
      for (let r = rect.r0; r <= rect.r1; r++) {
        for (let c = rect.c0; c <= rect.c1; c++) {
          if (isHiddenByMerge(r, c, true)) continue;
          const cur = byCoord.get(`${r}:${c}`);
          if (cur) {
            cur.value = "";
            cur.formula = null;
          }
        }
      }
    });
  } else if (e.key === "F2") {
    e.preventDefault();
    startEdit(selectedRow.value, selectedCol.value);
  } else if (!e.ctrlKey && !e.metaKey && !e.altKey && e.key.length === 1) {
    e.preventDefault();
    startEdit(selectedRow.value, selectedCol.value, e.key);
  }
}

// Column width resize drag
const DEFAULT_COL_WIDTH = 108;
const ROW_HEADER_WIDTH = 46;
const resizingCol = ref(-1);
let resizeStartX = 0;
let resizeStartW = 0;
let resizeChanged = false;
let prevBodyCursor = "";
let prevBodyUserSelect = "";

function ensureColWidths(sheet: SheetData) {
  while (sheet.col_widths.length < sheet.cols) {
    sheet.col_widths.push(DEFAULT_COL_WIDTH);
  }
}

function getColWidth(col: number): number {
  const w = activeSheet.value.col_widths[col];
  return typeof w === "number" && Number.isFinite(w) && w > 0 ? w : DEFAULT_COL_WIDTH;
}

const tableTotalWidth = computed(() => {
  return (
    ROW_HEADER_WIDTH +
    visibleColIndices.value.reduce((sum, c) => sum + getColWidth(c), 0)
  );
});

function startResize(col: number, e: PointerEvent) {
  e.preventDefault();
  e.stopPropagation();
  ensureColWidths(activeSheet.value);
  resizingCol.value = col;
  resizeStartX = e.clientX;
  resizeStartW = getColWidth(col);
  resizeChanged = false;
  prevBodyCursor = document.body.style.cursor;
  prevBodyUserSelect = document.body.style.userSelect;
  document.body.style.cursor = "col-resize";
  document.body.style.userSelect = "none";
  window.addEventListener("pointermove", onResizeMove);
  window.addEventListener("pointerup", onResizeEnd);
  window.addEventListener("pointercancel", onResizeEnd);
}

function onResizeMove(e: PointerEvent) {
  if (resizingCol.value < 0) return;
  const delta = e.clientX - resizeStartX;
  const nextW = Math.round(Math.max(48, Math.min(800, resizeStartW + delta)));
  const sheet = activeSheet.value;
  if (sheet.col_widths[resizingCol.value] !== nextW) {
    sheet.col_widths[resizingCol.value] = nextW;
    resizeChanged = true;
  }
}

function onResizeEnd() {
  if (resizingCol.value >= 0 && resizeChanged) {
    emit("dirty");
  }
  resizingCol.value = -1;
  resizeChanged = false;
  document.body.style.cursor = prevBodyCursor;
  document.body.style.userSelect = prevBodyUserSelect;
  window.removeEventListener("pointermove", onResizeMove);
  window.removeEventListener("pointerup", onResizeEnd);
  window.removeEventListener("pointercancel", onResizeEnd);
}

function autoFitColumn(col: number) {
  const sheet = activeSheet.value;
  ensureColWidths(sheet);
  let maxUnits = 4;
  for (const cell of sheet.cells) {
    if (cell.col !== col) continue;
    const text = getDisplayValue(cell.row, cell.col);
    if (!text) continue;
    let units = 0;
    for (const ch of text) {
      units += ch.charCodeAt(0) > 127 ? 1.85 : 1;
    }
    if (units > maxUnits) maxUnits = units;
  }
  const nextW = Math.round(Math.max(64, Math.min(420, maxUnits * 7.8 + 20)));
  if (sheet.col_widths[col] !== nextW) {
    sheet.col_widths[col] = nextW;
    emit("dirty");
  }
}

function onGlobalPointerDown(e: PointerEvent) {
  if (!borderMenuOpen.value) return;
  const target = e.target as Node | null;
  if (
    target &&
    (borderMenuWrapEl.value?.contains(target) || borderPopoverEl.value?.contains(target))
  ) {
    return;
  }
  borderMenuOpen.value = false;
}

onMounted(() => {
  window.addEventListener("mouseup", stopDragSelect);
  window.addEventListener("pointerdown", onGlobalPointerDown);
});

onBeforeUnmount(() => {
  window.removeEventListener("mouseup", stopDragSelect);
  window.removeEventListener("pointerdown", onGlobalPointerDown);
  if (resizingCol.value >= 0) {
    onResizeEnd();
  }
});

function finishPendingEdit() {
  if (resizingCol.value >= 0) onResizeEnd();
  if (editingCell.value) finishEdit(true);
  // Formula-bar typing is a pending edit too; saving/printing/closing
  // without committing it would silently lose it.
  onFormulaBarEnter();
}

function getPrintInfo(): { rows: number; cols: number; cells: number } {
  const b = printBounds.value;
  return { rows: b.rows, cols: b.cols, cells: b.rows * b.cols };
}

function getPrintPreviewData(): ExcelPrintPreviewPayload {
  finishPendingEdit();
  const sheet = activeSheet.value;
  ensureColWidths(sheet);
  const b = printBounds.value;
  const cols = Math.max(1, b.cols);
  const maxPreviewRows = Math.max(20, Math.floor(20_000 / cols));
  const truncatedPreview = b.rows * cols > 20_000;
  const rows = truncatedPreview ? Math.min(b.rows, maxPreviewRows) : b.rows;
  const colWidths: number[] = [];
  for (let c = 0; c < cols; c++) {
    colWidths.push(sheet.col_widths[c] ?? 108);
  }
  const cells: ExcelPrintCell[][] = [];
  for (let r = 0; r < rows; r++) {
    const rowCells: ExcelPrintCell[] = [];
    for (let c = 0; c < cols; c++) {
      const hidden = isHiddenByMerge(r, c, true);
      const span = getMergeSpan(r, c);
      rowCells.push({
        text: hidden ? "" : getDisplayValue(r, c),
        hidden,
        rowSpan: span?.rowSpan,
        colSpan: span?.colSpan,
        style: hidden ? {} : cellInlineStyle(r, c, true),
      });
    }
    cells.push(rowCells);
  }
  return {
    kind: "excel",
    sheetName: sheet.name,
    rows,
    cols,
    totalRows: b.rows,
    truncatedPreview,
    colWidths,
    cells,
  };
}

defineExpose({ finishPendingEdit, getPrintInfo, getPrintPreviewData });

function rowInlineStyle(r: number) {
  const h = activeSheet.value.row_heights?.[r];
  if (typeof h === "number" && Number.isFinite(h) && h > 0) {
    return { height: `${Math.round(h)}px` };
  }
  return {};
}

function isWrapCell(r: number, c: number): boolean {
  const st = getCell(r, c)?.style;
  if (st?.wrap_text) return true;
  return getDisplayValue(r, c).includes("\n");
}

function borderSideToCss(side?: CellBorderSide | null): string | undefined {
  if (!side) return undefined;
  const color = side.color || "#000000";
  switch (side.style) {
    case "medium":
      return `2px solid ${color}`;
    case "thick":
      return `3px solid ${color}`;
    case "dashed":
      return `1px dashed ${color}`;
    case "dotted":
      return `1px dotted ${color}`;
    case "double":
      return `3px double ${color}`;
    case "thin":
    default:
      return `1px solid ${color}`;
  }
}

function cellInlineStyle(r: number, c: number, forPrint = false) {
  const st = getCell(r, c)?.style;
  const wrap = Boolean(st?.wrap_text) || getDisplayValue(r, c).includes("\n");
  const borders = st?.borders;

  let borderTop: string | undefined;
  let borderRight: string | undefined;
  let borderBottom: string | undefined;
  let borderLeft: string | undefined;

  if (forPrint) {
    if (borders) {
      borderTop = borderSideToCss(borders.top);
      borderRight = borderSideToCss(borders.right);
      borderBottom = borderSideToCss(borders.bottom);
      borderLeft = borderSideToCss(borders.left);
    }
  } else {
    // Screen table uses border-collapse: separate to preserve sticky headers.
    // Avoid double-thick seams between adjacent bordered cells by letting
    // top/left yield when the touching neighbor already draws bottom/right.
    if (borders) {
      borderRight = borderSideToCss(borders.right);
      borderBottom = borderSideToCss(borders.bottom);
      if (borders.top) {
        let prevHasBottom = false;
        if (r > 0) {
          const aboveRoot = mergeRootFor(r - 1, c);
          if (aboveRoot.row !== r || aboveRoot.col !== c) {
            prevHasBottom = Boolean(getCell(aboveRoot.row, aboveRoot.col)?.style?.borders?.bottom);
          }
        }
        if (!prevHasBottom) {
          borderTop = borderSideToCss(borders.top);
        }
      }
      if (borders.left) {
        let leftHasRight = false;
        if (c > 0) {
          const leftRoot = mergeRootFor(r, c - 1);
          if (leftRoot.row !== r || leftRoot.col !== c) {
            leftHasRight = Boolean(getCell(leftRoot.row, leftRoot.col)?.style?.borders?.right);
          }
        }
        if (!leftHasRight) {
          borderLeft = borderSideToCss(borders.left);
        }
      }
    }
  }

  return {
    fontWeight: st?.bold ? "700" : undefined,
    fontStyle: st?.italic ? "italic" : undefined,
    textAlign: st?.align || undefined,
    verticalAlign: st?.v_align || "middle",
    whiteSpace: wrap ? ("pre-wrap" as const) : undefined,
    wordBreak: wrap ? ("break-word" as const) : undefined,
    fontSize: st?.font_size ? `${st.font_size}px` : undefined,
    color: st?.color || undefined,
    backgroundColor: st?.bg_color || undefined,
    borderTop,
    borderRight,
    borderBottom,
    borderLeft,
  };
}
</script>

<template>
  <div class="excel-workspace" tabindex="0" role="grid" aria-label="电子表格编辑区" @keydown="onGridKeydown">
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

    <!-- Formatting bar -->
    <div class="excel-toolbar no-print">
      <button class="btn btn-icon" :disabled="undoStack.length === 0" @click="undo" title="撤销 (Ctrl+Z)">
        <Undo2 :size="15" />
      </button>
      <button class="btn btn-icon" :disabled="redoStack.length === 0" @click="redo" title="重做 (Ctrl+Y)">
        <Redo2 :size="15" />
      </button>
      <div class="toolbar-divider"></div>
      <button
        class="btn btn-icon"
        :class="{ active: currentStyle.bold }"
        @click="toggleStyle('bold')"
        title="加粗"
      >
        <Bold :size="15" />
      </button>
      <button
        class="btn btn-icon"
        :class="{ active: currentStyle.italic }"
        @click="toggleStyle('italic')"
        title="斜体"
      >
        <Italic :size="15" />
      </button>
      <div class="toolbar-divider"></div>
      <button
        class="btn btn-icon"
        :class="{ active: currentStyle.align === 'left' }"
        @click="setAlign('left')"
        title="左对齐"
      >
        <AlignLeft :size="15" />
      </button>
      <button
        class="btn btn-icon"
        :class="{ active: currentStyle.align === 'center' }"
        @click="setAlign('center')"
        title="居中对齐"
      >
        <AlignCenter :size="15" />
      </button>
      <button
        class="btn btn-icon"
        :class="{ active: currentStyle.align === 'right' }"
        @click="setAlign('right')"
        title="右对齐"
      >
        <AlignRight :size="15" />
      </button>
      <button
        class="btn btn-icon"
        :class="{ active: currentStyle.wrap_text }"
        @click="toggleWrapText"
        title="自动换行"
      >
        <WrapText :size="15" />
      </button>
      <div ref="borderMenuWrapEl" class="border-menu-wrap">
        <button
          class="btn btn-outline btn-xs border-trigger-btn"
          :class="{ active: borderMenuOpen }"
          @click.stop="toggleBorderMenu"
          title="单元格框线"
        >
          <Grid2x2 :size="13" />
          <span>框线</span>
          <ChevronDown :size="12" />
        </button>
      </div>
      <div class="toolbar-divider"></div>
      <label class="color-picker" title="文字颜色">
        <span>字</span>
        <input
          type="color"
          :value="normalizeColorInput(currentStyle.color || '') || '#0f172a'"
          @change="setColor('color', ($event.target as HTMLInputElement).value)"
        />
      </label>
      <label class="color-picker" title="填充底色">
        <span>底</span>
        <input
          type="color"
          :value="normalizeColorInput(currentStyle.bg_color || '') || '#ffffff'"
          @change="setColor('bg_color', ($event.target as HTMLInputElement).value)"
        />
      </label>
      <div class="toolbar-divider"></div>
      <button
        class="btn btn-outline btn-xs"
        :class="{ active: showGridlines }"
        @click="showGridlines = !showGridlines"
        title="显示/隐藏屏幕参考网格线"
      >
        <Grid3x3 :size="12" />网格线
      </button>
      <div class="toolbar-divider"></div>
      <button class="btn btn-outline btn-xs" @click="insertRowBelow">
        <Plus :size="12" />插行
      </button>
      <button class="btn btn-outline btn-xs" @click="deleteSelectedRow">
        <Trash2 :size="12" />删行
      </button>
      <button class="btn btn-outline btn-xs" @click="insertColRight">
        <Plus :size="12" />插列
      </button>
      <button class="btn btn-outline btn-xs" @click="deleteSelectedCol">
        <Trash2 :size="12" />删列
      </button>

      <div class="spacer"></div>

      <div v-if="searchOpen" class="search-box">
        <input
          ref="searchInputEl"
          v-model="searchQuery"
          class="excel-search-input"
          placeholder="查找内容，回车下一个"
          @keydown.enter="findNext"
          @keydown.esc="searchOpen = false"
        />
        <span v-if="searchStatus" class="search-status" aria-live="polite">{{ searchStatus }}</span>
        <button class="btn btn-xs" @click="findNext">查找</button>
        <button class="btn btn-xs" @click="searchOpen = false">关</button>
      </div>
      <button v-else class="btn btn-outline btn-xs" @click="searchOpen = true" title="Ctrl+F">
        <Search :size="12" />查找
      </button>
    </div>

    <!-- Formula bar -->
    <div class="excel-formula-bar no-print">
      <div class="cell-coord-box">{{ currentCellRef }}</div>
      <div class="fx-label">fx</div>
      <input
        v-model="formulaBarValue"
        class="formula-input"
        placeholder="输入文本、数字或简单公式（如 =SUM(B2:B5)）"
        aria-label="公式栏"
        @keydown.enter="onFormulaBarEnter"
        @focus="formulaBarFocused = true"
        @blur="
          formulaBarFocused = false;
          onFormulaBarEnter();
        "
      />
    </div>

    <!-- Screen interactive grid -->
    <div class="excel-grid-scroll screen-only">
      <table
        class="excel-grid"
        :class="{ 'hide-gridlines': !showGridlines }"
        :style="{ width: `${tableTotalWidth}px` }"
      >
        <colgroup>
          <col :style="{ width: `${ROW_HEADER_WIDTH}px` }" />
          <col
            v-for="c in visibleColIndices"
            :key="c"
            :style="{ width: `${getColWidth(c)}px` }"
          />
        </colgroup>
        <thead>
          <tr>
            <th class="corner-header"></th>
            <th
              v-for="c in visibleColIndices"
              :key="c"
              class="col-header"
              :class="{ selected: c >= selectionRect.c0 && c <= selectionRect.c1 }"
              :style="{ width: `${getColWidth(c)}px` }"
            >
              <span>{{ colLabel(c) }}</span>
              <span
                class="col-resizer"
                :class="{ resizing: resizingCol === c }"
                title="拖动调整列宽，双击自适应"
                @pointerdown="startResize(c, $event)"
                @dblclick.stop="autoFitColumn(c)"
              ></span>
            </th>
          </tr>
        </thead>
        <tbody>
          <tr v-for="r in visibleRowIndices" :key="r" :style="rowInlineStyle(r)">
            <th
              class="row-header"
              :class="{ selected: r >= selectionRect.r0 && r <= selectionRect.r1 }"
            >
              {{ r + 1 }}
            </th>
            <template v-for="c in visibleColIndices" :key="c">
              <td
                v-if="!isHiddenByMerge(r, c)"
                class="grid-cell"
                :class="{
                  selected: r === selectedRow && c === selectedCol,
                  'in-selection':
                    isCellInSelection(r, c) && !(r === selectedRow && c === selectedCol),
                  editing: editingCell?.row === r && editingCell?.col === c,
                  'wrap-cell': isWrapCell(r, c),
                }"
                :rowspan="getMergeSpan(r, c)?.rowSpan"
                :colspan="getMergeSpan(r, c)?.colSpan"
                :style="cellInlineStyle(r, c, false)"
                @mousedown="onCellMouseDown(r, c, $event)"
                @mouseenter="onCellMouseEnter(r, c)"
                @dblclick="startEdit(r, c)"
              >
                <template v-if="editingCell?.row === r && editingCell?.col === c">
                  <textarea
                    v-if="isWrapCell(r, c) || editBuffer.includes('\n')"
                    :ref="setInlineInputRef"
                    v-model="editBuffer"
                    class="cell-inline-textarea"
                    rows="2"
                    @keydown.enter="
                      (ev: KeyboardEvent) => {
                        if (ev.altKey) {
                          return;
                        }
                        ev.preventDefault();
                        finishEdit(true);
                        selectCell(Math.min(activeSheet.rows - 1, r + 1), c);
                      }
                    "
                    @keydown.tab.prevent="
                      finishEdit(true);
                      selectCell(r, Math.min(activeSheet.cols - 1, c + 1));
                    "
                    @keydown.esc.prevent="finishEdit(false)"
                    @blur="finishEdit(true)"
                  />
                  <input
                    v-else
                    :ref="setInlineInputRef"
                    v-model="editBuffer"
                    class="cell-inline-input"
                    @keydown.enter.prevent="
                      finishEdit(true);
                      selectCell(Math.min(activeSheet.rows - 1, r + 1), c);
                    "
                    @keydown.tab.prevent="
                      finishEdit(true);
                      selectCell(r, Math.min(activeSheet.cols - 1, c + 1));
                    "
                    @keydown.esc.prevent="finishEdit(false)"
                    @blur="finishEdit(true)"
                  />
                </template>
                <span v-else class="cell-text">{{ getDisplayValue(r, c) }}</span>
              </td>
            </template>
          </tr>
        </tbody>
      </table>
    </div>

    <!-- Border dropdown popover (fixed to avoid toolbar overflow clipping) -->
    <div
      v-if="borderMenuOpen"
      ref="borderPopoverEl"
      class="border-popover no-print"
      :style="{ top: `${borderPopoverPos.top}px`, left: `${borderPopoverPos.left}px` }"
      role="dialog"
      aria-label="单元格框线设置"
      @mousedown.stop
    >
      <div class="border-popover-title">框线预设（作用于 {{ currentCellRef }}）</div>
      <div class="border-preset-grid">
        <button
          v-for="p in BORDER_PRESETS"
          :key="p.id"
          class="border-preset-btn"
          @click="applyBorderPreset(p.id)"
        >
          <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
            <rect x="2" y="2" width="12" height="12" stroke="#cbd5e1" stroke-width="1" stroke-dasharray="2 1.5" />
            <line x1="8" y1="2" x2="8" y2="14" stroke="#cbd5e1" stroke-width="1" stroke-dasharray="2 1.5" />
            <line x1="2" y1="8" x2="14" y2="8" stroke="#cbd5e1" stroke-width="1" stroke-dasharray="2 1.5" />
            <template v-if="p.id === 'all'">
              <rect x="2" y="2" width="12" height="12" stroke="#0f172a" stroke-width="1.3" />
              <line x1="8" y1="2" x2="8" y2="14" stroke="#0f172a" stroke-width="1.1" />
              <line x1="2" y1="8" x2="14" y2="8" stroke="#0f172a" stroke-width="1.1" />
            </template>
            <rect
              v-else-if="p.id === 'outer'"
              x="2"
              y="2"
              width="12"
              height="12"
              stroke="#0f172a"
              stroke-width="1.3"
            />
            <rect
              v-else-if="p.id === 'thick-outer'"
              x="2"
              y="2"
              width="12"
              height="12"
              stroke="#0f172a"
              stroke-width="2.2"
            />
            <template v-else-if="p.id === 'inner'">
              <line x1="8" y1="2" x2="8" y2="14" stroke="#0f172a" stroke-width="1.4" />
              <line x1="2" y1="8" x2="14" y2="8" stroke="#0f172a" stroke-width="1.4" />
            </template>
            <line v-else-if="p.id === 'top'" x1="2" y1="2" x2="14" y2="2" stroke="#0f172a" stroke-width="1.8" />
            <line v-else-if="p.id === 'bottom'" x1="2" y1="14" x2="14" y2="14" stroke="#0f172a" stroke-width="1.8" />
            <line v-else-if="p.id === 'left'" x1="2" y1="2" x2="2" y2="14" stroke="#0f172a" stroke-width="1.8" />
            <line v-else-if="p.id === 'right'" x1="14" y1="2" x2="14" y2="14" stroke="#0f172a" stroke-width="1.8" />
          </svg>
          <span>{{ p.label }}</span>
        </button>
      </div>
      <div class="border-popover-sep"></div>
      <div class="border-option-row">
        <span class="border-option-label">线型</span>
        <select v-model="borderLineStyle" class="border-style-select" aria-label="框线线型">
          <option v-for="s in BORDER_STYLES" :key="s.id" :value="s.id">{{ s.label }}</option>
        </select>
      </div>
      <div class="border-option-row">
        <span class="border-option-label">颜色</span>
        <div class="border-color-swatches">
          <button
            v-for="sw in BORDER_QUICK_COLORS"
            :key="sw"
            class="border-swatch"
            :class="{ active: borderColor.toUpperCase() === sw }"
            :style="{ backgroundColor: sw }"
            :title="sw"
            @click="borderColor = sw"
          ></button>
          <input
            v-model="borderColor"
            type="color"
            class="border-color-input"
            title="自定义框线颜色"
          />
        </div>
      </div>
    </div>

    <!-- Print-only table: mounted only right before printing -->
    <div v-if="printArmed" class="print-only">
      <table class="excel-print-table" :class="{ 'show-grid': printConfig.showGrid }">
        <thead v-if="printConfig.showHeaders">
          <tr>
            <th></th>
            <th v-for="c in printBounds.cols" :key="c">{{ colLabel(c - 1) }}</th>
          </tr>
        </thead>
        <tbody>
          <tr v-for="r in printBounds.rows" :key="r" :style="rowInlineStyle(r - 1)">
            <th v-if="printConfig.showHeaders">{{ r }}</th>
            <template v-for="c in printBounds.cols" :key="c">
              <td
                v-if="!isHiddenByMerge(r - 1, c - 1, true)"
                :rowspan="getMergeSpan(r - 1, c - 1)?.rowSpan"
                :colspan="getMergeSpan(r - 1, c - 1)?.colSpan"
                :style="cellInlineStyle(r - 1, c - 1, true)"
              >
                {{ getDisplayValue(r - 1, c - 1) }}
              </td>
            </template>
          </tr>
        </tbody>
      </table>
    </div>

    <!-- Sheet tabs & pagination bar -->
    <div class="excel-sheet-tabs no-print">
      <div class="sheet-tab-list">
        <button
          v-for="(sh, idx) in data.sheets"
          :key="`${sh.name}-${idx}`"
          class="sheet-tab"
          :class="{ active: idx === activeSheetIdx }"
          :aria-selected="idx === activeSheetIdx"
          role="tab"
          @click="switchSheet(idx)"
        >
          {{ sh.name }}
        </button>
        <button
          v-if="data.format !== 'csv'"
          class="sheet-add-btn"
          title="新增工作表"
          @click="addSheet"
        >
          <Plus :size="14" />
        </button>
      </div>

      <div v-if="totalPages > 1" class="sheet-pager">
        <button class="btn btn-xs" :disabled="currentPage === 0" @click="currentPage--">上一页</button>
        <span>第 {{ currentPage + 1 }} / {{ totalPages }} 页</span>
        <button class="btn btn-xs" :disabled="currentPage >= totalPages - 1" @click="currentPage++">下一页</button>
      </div>
    </div>
  </div>
</template>

<style scoped>
.excel-workspace {
  flex: 1;
  min-height: 0;
  display: flex;
  flex-direction: column;
  outline: none;
}

.excel-toolbar {
  display: flex;
  align-items: center;
  gap: 4px;
  padding: 5px 10px;
  background: var(--bg-surface);
  border-bottom: 1px solid var(--border);
  flex-shrink: 0;
  overflow-x: auto;
}

.btn-xs {
  height: 26px;
  padding: 0 7px;
  font-size: 11.5px;
}

.color-picker {
  display: inline-flex;
  align-items: center;
  gap: 3px;
  height: 26px;
  padding: 0 5px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--bg-surface);
  cursor: pointer;
  font-size: 11.5px;
  color: var(--text-secondary);
}

.color-picker input {
  width: 18px;
  height: 18px;
  padding: 0;
  border: none;
  background: transparent;
  cursor: pointer;
}

.spacer {
  flex: 1;
}

.search-status {
  font-size: 11.5px;
  color: var(--text-secondary);
  white-space: nowrap;
}

.notice-warn {
  background: #fffbeb;
  color: #92400e;
  border-bottom-color: #fde68a;
}

.search-box {
  display: flex;
  align-items: center;
  gap: 4px;
}

.excel-search-input {
  height: 26px;
  width: 180px;
  padding: 0 8px;
  border: 1px solid var(--border-strong);
  border-radius: var(--radius-sm);
  font-size: 12px;
}

.excel-formula-bar {
  display: flex;
  align-items: center;
  height: 30px;
  background: var(--bg-subtle);
  border-bottom: 1px solid var(--border);
  flex-shrink: 0;
}

.cell-coord-box {
  width: 64px;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  border-right: 1px solid var(--border);
  font-family: var(--font-mono);
  font-size: 12px;
  font-weight: 600;
  color: var(--text-primary);
  background: var(--bg-surface);
}

.fx-label {
  width: 30px;
  text-align: center;
  font-style: italic;
  font-weight: 600;
  color: var(--text-muted);
  border-right: 1px solid var(--border);
}

.formula-input {
  flex: 1;
  height: 100%;
  border: none;
  background: var(--bg-surface);
  padding: 0 10px;
  font-size: 12.5px;
  outline: none;
}

.excel-grid-scroll {
  flex: 1;
  min-height: 0;
  overflow: auto;
  background: #ffffff;
}

.excel-grid {
  border-collapse: separate;
  border-spacing: 0;
  table-layout: fixed;
  font-size: 12.5px;
}

.corner-header,
.col-header,
.row-header {
  background: #f8fafc;
  color: var(--text-secondary);
  font-weight: 500;
  font-size: 11.5px;
  user-select: none;
}

.excel-grid thead {
  position: sticky;
  top: 0;
  z-index: 4;
  background: #f8fafc;
}

.corner-header {
  position: sticky;
  left: 0;
  z-index: 8;
  height: 25px;
  border-right: 1px solid #cbd5e1;
  border-bottom: 1px solid #cbd5e1;
  box-shadow: 0 -1px 0 #f8fafc;
}

.col-header {
  position: relative;
  height: 25px;
  text-align: center;
  padding: 0 4px;
  overflow: visible;
  background: #f8fafc;
  border-right: 1px solid #e2e8f0;
  border-bottom: 1px solid #cbd5e1;
  box-shadow: 0 -1px 0 #f8fafc;
}

.col-header.selected,
.row-header.selected {
  background: #dcfce7;
  color: var(--accent-excel);
  font-weight: 700;
}

.col-resizer {
  position: absolute;
  right: -4px;
  top: 0;
  width: 9px;
  height: 100%;
  cursor: col-resize;
  z-index: 6;
  touch-action: none;
}

.col-resizer::after {
  content: "";
  position: absolute;
  left: 50%;
  top: 0;
  width: 2px;
  height: 100%;
  transform: translateX(-50%);
  background: transparent;
  transition: background var(--transition-fast);
}

.col-resizer:hover::after,
.col-resizer.resizing::after {
  background: var(--accent-excel);
}

.row-header {
  position: sticky;
  left: 0;
  z-index: 2;
  text-align: center;
  height: 24px;
  background: #f8fafc;
  border-right: 1px solid #cbd5e1;
  border-bottom: 1px solid #e2e8f0;
}

.grid-cell {
  border-right: 1px solid #e2e8f0;
  border-bottom: 1px solid #e2e8f0;
  padding: 2px 6px;
  height: 24px;
  overflow: hidden;
  white-space: nowrap;
  text-overflow: ellipsis;
  cursor: cell;
  position: relative;
  background: #ffffff;
  user-select: none;
}

.excel-grid.hide-gridlines .grid-cell {
  border-right-color: transparent;
  border-bottom-color: transparent;
}

.grid-cell.wrap-cell {
  height: auto;
  white-space: pre-wrap;
  word-break: break-word;
  overflow: visible;
  line-height: 1.42;
  padding: 4px 6px;
}

.grid-cell.in-selection::after {
  content: "";
  position: absolute;
  inset: 0;
  background: rgba(21, 128, 61, 0.08);
  pointer-events: none;
}

.grid-cell.selected {
  box-shadow: inset 0 0 0 2px var(--accent-excel);
  z-index: 1;
}

.grid-cell.editing {
  padding: 0;
  user-select: text;
}

.cell-text {
  display: block;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.grid-cell.wrap-cell .cell-text {
  white-space: pre-wrap;
  word-break: break-word;
  overflow: visible;
  text-overflow: clip;
}

.cell-inline-input,
.cell-inline-textarea {
  width: 100%;
  height: 100%;
  border: none;
  outline: none;
  padding: 2px 5px;
  font-size: 12.5px;
  font-family: inherit;
  background: #ffffff;
}

.cell-inline-textarea {
  resize: none;
  min-height: 40px;
  line-height: 1.42;
}

.border-menu-wrap {
  display: inline-flex;
  align-items: center;
}

.border-trigger-btn {
  display: inline-flex;
  align-items: center;
  gap: 3px;
}

.border-trigger-btn.active,
.btn-xs.active {
  background: var(--accent-excel-soft);
  border-color: var(--accent-excel);
  color: var(--accent-excel);
}

.border-popover {
  position: fixed;
  z-index: 260;
  width: 256px;
  background: var(--bg-surface);
  border: 1px solid var(--border-strong);
  border-radius: var(--radius-md);
  box-shadow: var(--shadow-md);
  padding: 10px;
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.border-popover-title {
  font-size: 11.5px;
  font-weight: 600;
  color: var(--text-secondary);
}

.border-preset-grid {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 5px;
}

.border-preset-btn {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 3px;
  padding: 6px 4px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--bg-subtle);
  color: var(--text-primary);
  font-size: 11px;
  cursor: pointer;
}

.border-preset-btn:hover {
  background: var(--accent-excel-soft);
  border-color: var(--accent-excel);
  color: var(--accent-excel);
}

.border-popover-sep {
  height: 1px;
  background: var(--border);
}

.border-option-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
}

.border-option-label {
  font-size: 11.5px;
  color: var(--text-secondary);
}

.border-style-select {
  height: 24px;
  padding: 0 6px;
  border: 1px solid var(--border-strong);
  border-radius: var(--radius-sm);
  background: var(--bg-surface);
  font-size: 11.5px;
  color: var(--text-primary);
}

.border-color-swatches {
  display: flex;
  align-items: center;
  gap: 5px;
}

.border-swatch {
  width: 16px;
  height: 16px;
  border-radius: 3px;
  border: 1px solid #cbd5e1;
  padding: 0;
  cursor: pointer;
}

.border-swatch.active {
  outline: 2px solid var(--accent-excel);
  outline-offset: 1px;
}

.border-color-input {
  width: 22px;
  height: 20px;
  padding: 0;
  border: none;
  background: transparent;
  cursor: pointer;
}

.excel-sheet-tabs {
  display: flex;
  align-items: center;
  justify-content: space-between;
  height: 30px;
  padding: 0 8px;
  background: var(--bg-subtle);
  border-top: 1px solid var(--border);
  flex-shrink: 0;
  user-select: none;
}

.sheet-tab-list {
  display: flex;
  align-items: center;
  gap: 2px;
  overflow-x: auto;
}

.sheet-tab {
  height: 24px;
  padding: 0 12px;
  border: 1px solid transparent;
  border-radius: 4px;
  background: transparent;
  color: var(--text-secondary);
  font-size: 12px;
}

.sheet-tab:hover {
  background: var(--bg-hover);
}

.sheet-tab.active {
  background: var(--bg-surface);
  color: var(--accent-excel);
  border-color: var(--border);
  font-weight: 600;
}

.sheet-add-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 24px;
  height: 24px;
  border: none;
  border-radius: 4px;
  background: transparent;
  color: var(--text-secondary);
}

.sheet-add-btn:hover {
  background: var(--bg-hover);
  color: var(--text-primary);
}

.sheet-pager {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 11.5px;
  color: var(--text-secondary);
}
</style>
