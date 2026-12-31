<script setup lang="ts">
import { computed } from "vue";

type DocKind = "excel" | "csv" | "word" | "ppt" | "markdown";

const props = withDefaults(
  defineProps<{
    ext?: string | null;
    kind?: DocKind | null;
    size?: number;
  }>(),
  {
    ext: null,
    kind: null,
    size: 18,
  }
);

const resolvedKind = computed<DocKind>(() => {
  const rawExt = (props.ext || "").trim().toLowerCase();
  const dotIdx = rawExt.lastIndexOf(".");
  const suffix = dotIdx >= 0 ? rawExt.slice(dotIdx) : rawExt.startsWith(".") ? rawExt : "";
  if (suffix === ".csv") return "csv";
  if (suffix === ".xlsx" || suffix === ".xlsm" || suffix === ".xls") return "excel";
  if (suffix === ".docx" || suffix === ".doc") return "word";
  if (suffix === ".pptx" || suffix === ".ppt") return "ppt";
  if (suffix === ".md" || suffix === ".markdown") return "markdown";
  return props.kind || "word";
});

const palette = computed(() => {
  switch (resolvedKind.value) {
    case "excel":
      return { primary: "#15803d", soft: "#dcfce7", fold: "#bbf7d0", badge: "X", fontSize: 7.4 };
    case "csv":
      return { primary: "#0d9488", soft: "#ccfbf1", fold: "#99f6e4", badge: "CSV", fontSize: 5.5 };
    case "ppt":
      return { primary: "#c2410c", soft: "#ffedd5", fold: "#fed7aa", badge: "P", fontSize: 7.4 };
    case "markdown":
      return { primary: "#334155", soft: "#e2e8f0", fold: "#cbd5e1", badge: "MD", fontSize: 6.2 };
    case "word":
    default:
      return { primary: "#1d4ed8", soft: "#dbeafe", fold: "#bfdbfe", badge: "W", fontSize: 7.2 };
  }
});
</script>

<template>
  <svg
    :width="size"
    :height="size"
    viewBox="0 0 24 24"
    fill="none"
    xmlns="http://www.w3.org/2000/svg"
    class="file-type-icon"
    aria-hidden="true"
  >
    <!-- Folded paper sheet -->
    <path
      d="M4.5 2.5C4.5 1.95 4.95 1.5 5.5 1.5H14.2L19.5 6.8V21.5C19.5 22.05 19.05 22.5 18.5 22.5H5.5C4.95 22.5 4.5 22.05 4.5 21.5V2.5Z"
      fill="#ffffff"
      stroke="#94a3b8"
      stroke-width="1.2"
    />
    <!-- Folded corner -->
    <path d="M14.2 1.5V6.8H19.5Z" :fill="palette.fold" stroke="#94a3b8" stroke-width="1" stroke-linejoin="round" />

    <!-- Type-specific upper motif -->
    <template v-if="resolvedKind === 'excel'">
      <rect x="6.6" y="4.5" width="6.2" height="5.2" rx="0.6" :fill="palette.soft" :stroke="palette.primary" stroke-width="0.9" />
      <line x1="9.7" y1="4.5" x2="9.7" y2="9.7" :stroke="palette.primary" stroke-width="0.8" />
      <line x1="6.6" y1="7.1" x2="12.8" y2="7.1" :stroke="palette.primary" stroke-width="0.8" />
    </template>
    <template v-else-if="resolvedKind === 'csv'">
      <rect x="6.6" y="4.6" width="6.2" height="1.4" rx="0.4" :fill="palette.primary" />
      <rect x="6.6" y="6.8" width="6.2" height="1.2" rx="0.4" :fill="palette.primary" opacity="0.65" />
      <rect x="6.6" y="8.8" width="4.8" height="1.2" rx="0.4" :fill="palette.primary" opacity="0.45" />
    </template>
    <template v-else-if="resolvedKind === 'ppt'">
      <rect x="6.6" y="4.5" width="6.4" height="5.2" rx="0.8" :fill="palette.soft" :stroke="palette.primary" stroke-width="0.9" />
      <rect x="7.8" y="6.7" width="1.1" height="2.2" :fill="palette.primary" />
      <rect x="9.4" y="5.6" width="1.1" height="3.3" :fill="palette.primary" />
      <rect x="11.0" y="7.3" width="1.1" height="1.6" :fill="palette.primary" />
    </template>
    <template v-else-if="resolvedKind === 'markdown'">
      <rect x="6.6" y="4.7" width="5.2" height="1.4" rx="0.5" fill="#0f766e" />
      <rect x="6.6" y="7.1" width="6.8" height="1.1" rx="0.4" fill="#64748b" />
      <rect x="6.6" y="9.0" width="5.6" height="1.1" rx="0.4" fill="#64748b" />
    </template>
    <template v-else>
      <rect x="6.6" y="4.6" width="5.4" height="1.4" rx="0.4" :fill="palette.primary" />
      <rect x="6.6" y="6.9" width="6.8" height="1.1" rx="0.4" fill="#64748b" />
      <rect x="6.6" y="8.8" width="6.0" height="1.1" rx="0.4" fill="#64748b" />
    </template>

    <!-- Bottom colored format badge -->
    <rect x="5.4" y="12.2" width="13.2" height="8.6" rx="1.8" :fill="palette.primary" />
    <text
      x="12"
      y="18.6"
      text-anchor="middle"
      fill="#ffffff"
      font-family="Arial, sans-serif"
      font-weight="800"
      :font-size="palette.fontSize"
      letter-spacing="-0.2"
    >
      {{ palette.badge }}
    </text>
  </svg>
</template>

<style scoped>
.file-type-icon {
  flex-shrink: 0;
  display: inline-block;
  vertical-align: middle;
}
</style>
