<script lang="ts" setup>
import { ref, computed, onMounted, onBeforeUnmount } from 'vue'
import type { TreeNode } from 'primevue/treenode'
import type { NamedFilter } from '@/services/excel'
import * as Api from '@/services/api'

const props = defineProps<{
  filter: NamedFilter
  modelValue?: string
}>()

const emit = defineEmits<{
  (e: 'update:modelValue', value: string): void
}>()

const isOpen = ref(false)
const loading = ref(false)
const treeNodes = ref<TreeNode[]>([])
const wrapperRef = ref<HTMLElement>()

// Build nested PrimeVue TreeNode hierarchy from flat list using parentId
const buildFromParentId = (flat: any[], parentId: any = null): TreeNode[] => {
  return flat
    .filter(m => (m.parentId ?? null) === parentId)
    .map(m => {
      const kids = buildFromParentId(flat, m.id)
      return {
        key: String(m.id),
        label: m.name ?? m.caption ?? String(m.id),
        data: m,
        leaf: m.isLeaf ?? kids.length === 0,
        children: kids.length ? kids : undefined,
      } as TreeNode
    })
}

const fetchFromApi = async () => {
  loading.value = true
  try {
    const res = await Api.getUnaDimensionMembers(props.filter.dimension) as any
    let rawMembers: any[] = []
    if (Array.isArray(res)) rawMembers = res
    else if (Array.isArray(res?.response)) rawMembers = res.response
    else if (Array.isArray(res?.members)) rawMembers = res.members

    if (rawMembers.length > 0) {
      treeNodes.value = buildFromParentId(rawMembers)
    }
  } catch (e) {
    console.warn('[FilterDropdownPanel] fetch failed:', e)
    // Fallback: stored flat members as leaves (must be an array — strings would iterate by character)
    const stored = props.filter.members as unknown
    const arr = Array.isArray(stored)
      ? stored
      : typeof stored === 'string'
        ? (() => {
            try {
              const p = JSON.parse(stored) as unknown
              return Array.isArray(p) ? p : []
            } catch {
              return []
            }
          })()
        : []
    treeNodes.value = arr.map(m => ({
      key: String(m.id ?? m.key ?? m.name),
      label: m.name,
      data: m,
      leaf: true,
    } as TreeNode))
  } finally {
    loading.value = false
  }
}

const open = (e: Event) => {
  e.stopPropagation()
  if (isOpen.value) { isOpen.value = false; return }
  isOpen.value = true
  fetchFromApi()
}

// Close on outside click
const onDocumentClick = (e: MouseEvent) => {
  if (wrapperRef.value && !wrapperRef.value.contains(e.target as Node)) {
    isOpen.value = false
  }
}
onMounted(() => document.addEventListener('click', onDocumentClick))
onBeforeUnmount(() => document.removeEventListener('click', onDocumentClick))

// PrimeVue Tree selection keys
const selectionKeys = computed<Record<string, boolean>>(() => {
  const val = props.modelValue
  if (!val) return {}
  const findKey = (nodes: TreeNode[]): string | null => {
    for (const n of nodes) {
      if (n.label === val) return String(n.key)
      if (n.children?.length) {
        const found = findKey(n.children as TreeNode[])
        if (found) return found
      }
    }
    return null
  }
  const key = findKey(treeNodes.value)
  return key ? { [key]: true } : {}
})

const onNodeSelect = (node: TreeNode) => {
  emit('update:modelValue', node.label || '')
  isOpen.value = false
}
</script>

<template>
  <div ref="wrapperRef" class="filter-dropdown-wrapper">
    <label class="text-[11px] font-semibold text-surface-500 mb-0.5 block">
      {{ filter.name }}
    </label>

    <!-- Trigger -->
    <div class="filter-trigger" @click="open">
      <span class="filter-trigger__value">{{ modelValue || '(no selection)' }}</span>
      <i
        class="pi"
        :class="isOpen ? 'pi-chevron-up' : 'pi-chevron-down'"
        style="font-size:10px; flex-shrink:0; color:var(--p-surface-400)"
      />
    </div>

    <!-- Dropdown panel -->
    <div v-if="isOpen" class="filter-panel" @click.stop>
      <div v-if="loading" class="filter-panel__loading">
        <i class="pi pi-spin pi-spinner" /> Loading…
      </div>
      <Tree
        v-else
        :value="treeNodes"
        :selection-keys="selectionKeys"
        selection-mode="single"
        @node-select="onNodeSelect"
      />
    </div>
  </div>
</template>

<style scoped>
.filter-dropdown-wrapper {
  position: relative;
}
.filter-trigger {
  display: flex;
  align-items: center;
  justify-content: space-between;
  border: 1px solid var(--p-surface-300, #d1d5db);
  border-radius: 6px;
  padding: 0.4rem 0.65rem;
  cursor: pointer;
  background: white;
  gap: 6px;
  transition: border-color 0.15s;
  user-select: none;
}
.filter-trigger:hover {
  border-color: var(--p-primary-400, #f59e0b);
}
.filter-trigger__value {
  flex: 1;
  font-size: 13px;
  font-weight: 500;
  color: var(--p-surface-800, #1e293b);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.filter-panel {
  position: absolute;
  left: 0;
  right: 0;
  top: calc(100% + 2px);
  z-index: 9999;
  background: white;
  border: 1px solid var(--p-surface-200, #e2e8f0);
  border-radius: 6px;
  box-shadow: 0 4px 16px rgba(0,0,0,0.12);
  max-height: 280px;
  overflow-y: auto;
}
.filter-panel__loading {
  padding: 12px;
  color: var(--p-surface-400);
  font-size: 13px;
  text-align: center;
}
:deep(.p-tree) {
  border: none !important;
  background: transparent !important;
  padding: 4px !important;
  font-size: 13px !important;
}
:deep(.p-tree-node-content) {
  padding: 4px 6px !important;
}
:deep(.p-tree-node-label) {
  font-size: 13px;
}
:deep(.p-tree-node-selected > .p-tree-node-content) {
  background: var(--p-primary-50, #fef7f5) !important;
  color: var(--p-primary-700, #c2410c) !important;
  font-weight: 600;
}
</style>
