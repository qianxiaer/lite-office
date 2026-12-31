import { ref } from "vue";
import { listSystemFonts, type SystemFontItem } from "../api/office";

export interface FontOptionItem {
  label: string;
  family: string;
  cssFamily: string;
}

export const PINNED_OFFICE_FONTS: FontOptionItem[] = [
  { label: "宋体", family: "宋体", cssFamily: '"宋体", "SimSun", serif' },
  { label: "等线", family: "等线", cssFamily: '"等线", "DengXian", "Microsoft YaHei", sans-serif' },
  { label: "微软雅黑", family: "微软雅黑", cssFamily: '"微软雅黑", "Microsoft YaHei", sans-serif' },
  { label: "黑体", family: "黑体", cssFamily: '"黑体", "SimHei", sans-serif' },
  { label: "楷体", family: "楷体", cssFamily: '"楷体", "KaiTi", "STKaiti", serif' },
  { label: "仿宋", family: "仿宋", cssFamily: '"仿宋", "FangSong", "SimSun", serif' },
  { label: "Calibri", family: "Calibri", cssFamily: '"Calibri", "Segoe UI", sans-serif' },
  { label: "Arial", family: "Arial", cssFamily: '"Arial", sans-serif' },
  { label: "Times New Roman", family: "Times New Roman", cssFamily: '"Times New Roman", "SimSun", serif' },
  { label: "Consolas", family: "Consolas", cssFamily: '"Consolas", monospace' },
  { label: "Georgia", family: "Georgia", cssFamily: '"Georgia", serif' },
];

export const EXCEL_FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 36, 48];
export const WORD_FONT_SIZES = [9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 28, 36];
export const PPT_FONT_SIZES = [12, 14, 16, 18, 20, 24, 28, 32, 36, 44, 54, 64];

const FONT_ALIAS_CANONICAL: Record<string, string> = {
  simsun: "宋体",
  nsimsun: "新宋体",
  "新宋体": "新宋体",
  dengxian: "等线",
  "dengxian light": "等线 Light",
  "microsoft yahei": "微软雅黑",
  "microsoft yahei ui": "微软雅黑",
  simhei: "黑体",
  kaiti: "楷体",
  "kaiti_gb2312": "楷体",
  fangsong: "仿宋",
  "fangsong_gb2312": "仿宋",
};

const PINNED_BY_KEY = new Map<string, FontOptionItem>();
for (const item of PINNED_OFFICE_FONTS) {
  PINNED_BY_KEY.set(item.family.toLowerCase(), item);
}
for (const [alias, canon] of Object.entries(FONT_ALIAS_CANONICAL)) {
  const match = PINNED_BY_KEY.get(canon.toLowerCase());
  if (match) PINNED_BY_KEY.set(alias, match);
}

export function canonicalFontFamily(name?: string | null): string {
  const raw = (name || "").trim();
  if (!raw) return "";
  return FONT_ALIAS_CANONICAL[raw.toLowerCase()] ?? raw;
}

export function fontFamilyToCss(name?: string | null): string | undefined {
  const raw = (name || "").trim();
  if (!raw) return undefined;
  const known = PINNED_BY_KEY.get(raw.toLowerCase());
  if (known) return known.cssFamily;
  const lower = raw.toLowerCase();
  const escaped = raw.replace(/"/g, "");
  if (raw.includes("仿宋") || lower.includes("fangsong")) {
    return `"${escaped}", "仿宋", "FangSong", "SimSun", serif`;
  }
  if (raw.includes("楷") || lower.includes("kaiti")) {
    return `"${escaped}", "楷体", "KaiTi", serif`;
  }
  if (raw.includes("宋") || lower.includes("song")) {
    return `"${escaped}", "宋体", "SimSun", serif`;
  }
  if (raw.includes("黑") || lower.includes("hei")) {
    return `"${escaped}", "微软雅黑", "SimHei", sans-serif`;
  }
  return `"${escaped}", "Microsoft YaHei", "Segoe UI", sans-serif`;
}

const installedFontsRef = ref<FontOptionItem[]>([]);
let fontsLoaded = false;
let fontsPromise: Promise<FontOptionItem[]> | null = null;

function buildInstalledList(raw: SystemFontItem[]): FontOptionItem[] {
  const pinnedNames = new Set(PINNED_OFFICE_FONTS.map((f) => f.family.toLowerCase()));
  const seen = new Set<string>();
  const out: FontOptionItem[] = [];
  for (const item of raw) {
    const label = (item.label || item.family || "").trim();
    if (!label) continue;
    const canon = canonicalFontFamily(label);
    const key = canon.toLowerCase();
    if (pinnedNames.has(key) || seen.has(key)) continue;
    seen.add(key);
    out.push({
      label,
      family: label,
      cssFamily: item.css_family || fontFamilyToCss(label) || `"${label}", sans-serif`,
    });
  }
  return out;
}

export function loadSystemFonts(): Promise<FontOptionItem[]> {
  if (fontsLoaded) return Promise.resolve(installedFontsRef.value);
  if (fontsPromise) return fontsPromise;
  fontsPromise = listSystemFonts()
    .then((list) => {
      installedFontsRef.value = buildInstalledList(list);
      fontsLoaded = true;
      return installedFontsRef.value;
    })
    .catch(() => {
      installedFontsRef.value = [];
      fontsLoaded = true;
      return [];
    })
    .finally(() => {
      fontsPromise = null;
    });
  return fontsPromise;
}

export function useSystemFonts() {
  void loadSystemFonts();
  return {
    pinnedFonts: PINNED_OFFICE_FONTS,
    installedFonts: installedFontsRef,
  };
}
