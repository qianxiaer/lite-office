<script setup lang="ts">
import { nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue";
import { Check, ChevronRight } from "lucide-vue-next";

export type ContextMenuItem =
  | { kind: "divider" }
  | {
      kind?: "item";
      id: string;
      label: string;
      shortcut?: string;
      checked?: boolean;
      disabled?: boolean;
      danger?: boolean;
      children?: ContextMenuItem[];
      action?: () => void;
    };

const props = defineProps<{
  open: boolean;
  x: number;
  y: number;
  items: ContextMenuItem[];
}>();

const emit = defineEmits<{
  (e: "close"): void;
}>();

const menuEl = ref<HTMLElement | null>(null);
const adjustedPos = ref({ left: 0, top: 0 });
const activeSubmenuId = ref<string | null>(null);
const submenuFlipLeft = ref(false);
const submenuOffsetTop = ref(0);

function clampPosition() {
  const pad = 8;
  const vw = window.innerWidth;
  const vh = window.innerHeight;
  const rect = menuEl.value?.getBoundingClientRect();
  const w = rect?.width ?? 200;
  const h = rect?.height ?? 260;

  let left = props.x;
  let top = props.y;
  if (left + w > vw - pad) {
    left = Math.max(pad, props.x - w);
  }
  if (left < pad) left = pad;
  if (top + h > vh - pad) {
    top = Math.max(pad, props.y - h);
  }
  if (top < pad) top = pad;
  adjustedPos.value = { left: Math.round(left), top: Math.round(top) };
}

watch(
  [() => props.open, () => props.x, () => props.y, () => props.items],
  async ([isOpen]) => {
    activeSubmenuId.value = null;
    if (!isOpen) return;
    adjustedPos.value = { left: Math.round(props.x), top: Math.round(props.y) };
    await nextTick();
    clampPosition();
  },
  { immediate: true }
);

async function onItemEnter(item: Extract<ContextMenuItem, { kind?: "item" }>, ev: MouseEvent) {
  if (!item.children || item.children.length === 0 || item.disabled) {
    activeSubmenuId.value = null;
    return;
  }
  const hoveredId = item.id;
  activeSubmenuId.value = hoveredId;
  const rowEl = ev.currentTarget as HTMLElement | null;
  const parentRect = menuEl.value?.getBoundingClientRect();
  const rowRect = rowEl?.getBoundingClientRect();
  if (!parentRect || !rowRect || !rowEl) {
    submenuFlipLeft.value = false;
    submenuOffsetTop.value = -4;
    return;
  }
  submenuFlipLeft.value = parentRect.right + 176 > window.innerWidth - 8;
  submenuOffsetTop.value = -4;
  await nextTick();
  if (activeSubmenuId.value !== hoveredId) return;
  const subEl = rowEl.querySelector<HTMLElement>(".lite-ctx-submenu");
  if (!subEl) return;
  const subRect = subEl.getBoundingClientRect();
  if (!submenuFlipLeft.value && subRect.right > window.innerWidth - 8) {
    submenuFlipLeft.value = true;
  }
  let targetTop = rowRect.top - 4;
  if (targetTop + subRect.height > window.innerHeight - 8) {
    targetTop = Math.max(8, window.innerHeight - 8 - subRect.height);
  }
  submenuOffsetTop.value = Math.round(targetTop - rowRect.top);
}

function triggerItem(item: Extract<ContextMenuItem, { kind?: "item" }>) {
  if (item.disabled) return;
  if (item.children && item.children.length > 0) return;
  emit("close");
  item.action?.();
}

function onGlobalPointerDown(e: PointerEvent) {
  if (!props.open) return;
  const target = e.target as Node | null;
  if (target && menuEl.value?.contains(target)) return;
  emit("close");
}

function onGlobalKeydown(e: KeyboardEvent) {
  if (!props.open) return;
  if (e.key === "Escape") {
    e.preventDefault();
    e.stopPropagation();
    emit("close");
  }
}

function onGlobalDismiss() {
  if (props.open) emit("close");
}

onMounted(() => {
  window.addEventListener("pointerdown", onGlobalPointerDown, true);
  window.addEventListener("keydown", onGlobalKeydown, true);
  window.addEventListener("resize", onGlobalDismiss);
  window.addEventListener("blur", onGlobalDismiss);
});

onBeforeUnmount(() => {
  window.removeEventListener("pointerdown", onGlobalPointerDown, true);
  window.removeEventListener("keydown", onGlobalKeydown, true);
  window.removeEventListener("resize", onGlobalDismiss);
  window.removeEventListener("blur", onGlobalDismiss);
});
</script>

<template>
  <Teleport to="body">
    <div
      v-if="open && items.length > 0"
      ref="menuEl"
      class="lite-ctx-menu no-print"
      role="menu"
      :style="{ left: `${adjustedPos.left}px`, top: `${adjustedPos.top}px` }"
      @contextmenu.prevent
    >
      <template v-for="(entry, idx) in items" :key="entry.kind === 'divider' ? `div-${idx}` : entry.id">
        <div v-if="entry.kind === 'divider'" class="lite-ctx-divider" role="separator"></div>
        <div
          v-else
          class="lite-ctx-item-wrap"
          @mouseenter="onItemEnter(entry, $event)"
          @mouseleave="activeSubmenuId === entry.id && (activeSubmenuId = null)"
        >
          <button
            type="button"
            class="lite-ctx-item"
            :class="{
              disabled: entry.disabled,
              danger: entry.danger && !entry.disabled,
              'has-children': Boolean(entry.children?.length),
            }"
            :disabled="entry.disabled"
            role="menuitem"
            @click.stop="triggerItem(entry)"
          >
            <span class="lite-ctx-check">
              <Check v-if="entry.checked" :size="13" />
            </span>
            <span class="lite-ctx-label">{{ entry.label }}</span>
            <span v-if="entry.shortcut" class="lite-ctx-shortcut">{{ entry.shortcut }}</span>
            <ChevronRight v-if="entry.children?.length" :size="13" class="lite-ctx-arrow" />
          </button>

          <!-- Level-1 Submenu -->
          <div
            v-if="entry.children?.length && activeSubmenuId === entry.id && !entry.disabled"
            class="lite-ctx-submenu"
            :class="{ 'flip-left': submenuFlipLeft }"
            :style="{ top: `${submenuOffsetTop}px` }"
            role="menu"
          >
            <template
              v-for="(sub, sIdx) in entry.children"
              :key="sub.kind === 'divider' ? `sdiv-${sIdx}` : sub.id"
            >
              <div v-if="sub.kind === 'divider'" class="lite-ctx-divider" role="separator"></div>
              <button
                v-else
                type="button"
                class="lite-ctx-item"
                :class="{ disabled: sub.disabled, danger: sub.danger && !sub.disabled }"
                :disabled="sub.disabled"
                role="menuitem"
                @click.stop="triggerItem(sub)"
              >
                <span class="lite-ctx-check">
                  <Check v-if="sub.checked" :size="13" />
                </span>
                <span class="lite-ctx-label">{{ sub.label }}</span>
                <span v-if="sub.shortcut" class="lite-ctx-shortcut">{{ sub.shortcut }}</span>
              </button>
            </template>
          </div>
        </div>
      </template>
    </div>
  </Teleport>
</template>

<style scoped>
.lite-ctx-menu,
.lite-ctx-submenu {
  min-width: 184px;
  max-width: 280px;
  background: var(--bg-surface, #ffffff);
  border: 1px solid var(--border-strong, #cbd5e1);
  border-radius: var(--radius-md, 8px);
  box-shadow: 0 10px 28px rgba(15, 23, 42, 0.14), 0 2px 6px rgba(15, 23, 42, 0.06);
  padding: 5px;
  display: flex;
  flex-direction: column;
  gap: 1px;
  user-select: none;
  font-size: 12.5px;
}

.lite-ctx-menu {
  position: fixed;
  z-index: 420;
}

.lite-ctx-item-wrap {
  position: relative;
}

.lite-ctx-submenu {
  position: absolute;
  left: calc(100% + 2px);
  min-width: 160px;
  z-index: 425;
}

.lite-ctx-submenu.flip-left {
  left: auto;
  right: calc(100% + 2px);
}

.lite-ctx-divider {
  height: 1px;
  background: var(--border, #e2e8f0);
  margin: 4px 6px;
}

.lite-ctx-item {
  width: 100%;
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 6px 8px;
  border: none;
  border-radius: var(--radius-sm, 5px);
  background: transparent;
  color: var(--text-primary, #0f172a);
  font-size: 12.5px;
  text-align: left;
  cursor: pointer;
  transition: background 110ms ease, color 110ms ease;
}

.lite-ctx-item:hover:not(:disabled) {
  background: var(--bg-hover, #eef2f7);
}

.lite-ctx-item.danger:hover:not(:disabled) {
  background: var(--accent-danger-soft, #fef2f2);
  color: var(--accent-danger, #dc2626);
}

.lite-ctx-item.disabled {
  color: var(--text-muted, #94a3b8);
  cursor: not-allowed;
  opacity: 0.65;
}

.lite-ctx-check {
  width: 14px;
  height: 14px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
  color: var(--accent-primary, #1d4ed8);
}

.lite-ctx-label {
  flex: 1;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.lite-ctx-shortcut {
  font-family: var(--font-mono, monospace);
  font-size: 11px;
  color: var(--text-muted, #64748b);
  margin-left: 10px;
  flex-shrink: 0;
}

.lite-ctx-arrow {
  color: var(--text-muted, #64748b);
  flex-shrink: 0;
}
</style>
