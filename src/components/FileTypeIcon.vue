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
      return { primary: "#15803d", fold: "#e2e8f0", badge: "X", fontSize: 7.4, dy: 2.6 };
    case "csv":
      return { primary: "#0d9488", fold: "#e2e8f0", badge: "CSV", fontSize: 4.7, dy: 1.7 };
    case "ppt":
      return { primary: "#ea580c", fold: "#e2e8f0", badge: "P", fontSize: 7.4, dy: 2.6 };
    case "markdown":
      return { primary: "#1e293b", fold: "#e2e8f0", badge: "MD", fontSize: 5.7, dy: 2.0 };
    case "word":
    default:
      return { primary: "#2563eb", fold: "#e2e8f0", badge: "W", fontSize: 7.1, dy: 2.5 };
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
    <!-- Folded Fluent paper sheet (shifted right so left floating badge overlaps cleanly) -->
    <path
      d="M7 1.8H16.4L21.8 7.2V21.2C21.8 21.8 21.3 22.2 20.7 22.2H7C6.4 22.2 5.9 21.8 5.9 21.2V2.8C5.9 2.2 6.4 1.8 7 1.8Z"
      fill="#ffffff"
      stroke="#cbd5e1"
      stroke-width="1"
    />
    <!-- Folded corner -->
    <path
      d="M16.4 1.8V7.2H21.8Z"
      :fill="palette.fold"
      stroke="#cbd5e1"
      stroke-width="0.9"
      stroke-linejoin="round"
    />

    <!-- Right-side document content motif -->
    <template v-if="resolvedKind === 'excel'">
      <rect x="13.4" y="8.6" width="2.8" height="2.2" rx="0.5" fill="#86efac" />
      <rect x="16.9" y="8.6" width="2.8" height="2.2" rx="0.5" fill="#86efac" />
      <rect x="13.4" y="11.6" width="2.8" height="2.2" rx="0.5" fill="#bbf7d0" />
      <rect x="16.9" y="11.6" width="2.8" height="2.2" rx="0.5" fill="#bbf7d0" />
      <rect x="13.4" y="14.6" width="2.8" height="2.2" rx="0.5" fill="#dcfce7" />
      <rect x="16.9" y="14.6" width="2.8" height="2.2" rx="0.5" fill="#dcfce7" />
    </template>
    <template v-else-if="resolvedKind === 'csv'">
      <rect x="13.5" y="8.9" width="2.8" height="1.6" rx="0.8" fill="#5eead4" />
      <rect x="17.0" y="8.9" width="2.8" height="1.6" rx="0.8" fill="#5eead4" />
      <rect x="13.5" y="11.8" width="2.8" height="1.6" rx="0.8" fill="#99f6e4" />
      <rect x="17.0" y="11.8" width="2.8" height="1.6" rx="0.8" fill="#99f6e4" />
      <rect x="13.5" y="14.7" width="2.8" height="1.6" rx="0.8" fill="#ccfbf1" />
      <rect x="17.0" y="14.7" width="2.8" height="1.6" rx="0.8" fill="#ccfbf1" />
    </template>
    <template v-else-if="resolvedKind === 'ppt'">
      <rect x="13.3" y="8.8" width="6.5" height="6.8" rx="1.1" fill="#ffedd5" />
      <rect x="14.2" y="12.2" width="1.2" height="2.4" rx="0.3" fill="#fb923c" />
      <rect x="15.9" y="10.4" width="1.2" height="4.2" rx="0.3" fill="#ea580c" />
      <rect x="17.6" y="11.3" width="1.2" height="3.3" rx="0.3" fill="#fb923c" />
    </template>
    <template v-else-if="resolvedKind === 'markdown'">
      <rect x="13.4" y="8.7" width="5.2" height="1.7" rx="0.6" fill="#14b8a6" />
      <rect x="13.4" y="11.6" width="6.4" height="1.3" rx="0.5" fill="#cbd5e1" />
      <rect x="13.4" y="13.9" width="6.4" height="1.3" rx="0.5" fill="#cbd5e1" />
      <rect x="13.4" y="16.2" width="4.5" height="1.3" rx="0.5" fill="#cbd5e1" />
    </template>
    <template v-else>
      <rect x="13.4" y="8.8" width="6.4" height="1.4" rx="0.5" fill="#94a3b8" />
      <rect x="13.4" y="11.4" width="6.4" height="1.4" rx="0.5" fill="#cbd5e1" />
      <rect x="13.4" y="14.0" width="6.4" height="1.4" rx="0.5" fill="#cbd5e1" />
      <rect x="13.4" y="16.6" width="4.8" height="1.4" rx="0.5" fill="#cbd5e1" />
    </template>

    <!-- Soft floating shadow + rounded left brand badge -->
    <rect x="1.8" y="7.4" width="11.6" height="10.8" rx="2.5" fill="rgba(15, 23, 42, 0.16)" />
    <rect x="1.2" y="6.6" width="11.6" height="10.8" rx="2.5" :fill="palette.primary" />
    <text
      x="7.0"
      :y="12.0 + palette.dy"
      text-anchor="middle"
      fill="#ffffff"
      font-family="Segoe UI, Arial, sans-serif"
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
