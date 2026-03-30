<script setup lang="ts">
import { ref, onMounted, onUnmounted, computed } from 'vue'
import { usePivotStore } from '../composables/usePivotStore'
import { useUnaApi } from '../composables/useUnaApi'
import * as ExcelService from '../services/excel'

const { state, showToast } = usePivotStore()
const { onModelChange, linkCellMapData, deleteCellLink, restoreMapping } = useUnaApi()

const isSavedMapping = ref(false)
const cellRegion = ref<'data' | 'colHeader' | 'rowHeader' | null>(null)

const modelOptions = computed(() => {
  return (state.unaModels || []).map((m: any) => {
    const name = m.model?.name || m.name || ''
    return { label: name, value: name }
  })
})

const dimName = (dim: any) => {
  return dim?.dimension?.name || dim?.name || ''
}

const dimLabel = (dim: any) => {
  let name = dimName(dim)
  if (name.startsWith('@')) {
    name = name.substring(1)
  }
  return name
}

const onModelSelect = () => {
  onModelChange(state.unaMapping.selectedModel)
}

const linkData = async () => {
  try {
    await (linkCellMapData as any)()
    isSavedMapping.value = true
    showToast('success', '', 'Cell linked successfully')
  } catch {
    showToast('error', '', 'Failed to link cell')
  }
}

const deleteLink = async () => {
  try {
    await (deleteCellLink as any)()
    isSavedMapping.value = false
  } catch {
    showToast('error', '', 'Failed to delete link')
  }
}

// Get the display value for a dimension member
const memberDisplay = (dim: any) => {
  const name = dimName(dim)
  const member = state.unaMapping.dimensions[name]
  if (!member) return '—'
  if (typeof member === 'string') return member
  return (member as any).caption || (member as any).name || (member as any).key || '—'
}

// Categorize dimensions based on actual placement from the grid (drag-and-drop)
const filterDimensions = computed(() => {
  const dims = state.unaSelectedModelDimensions || []
  return dims.filter((d: any) => {
    const name = dimName(d)
    return state.unaDimensionPlacement[name] === 'filter'
  })
})

const columnDimensions = computed(() => {
  const dims = state.unaSelectedModelDimensions || []
  return dims.filter((d: any) => {
    const name = dimName(d)
    return state.unaDimensionPlacement[name] === 'column'
  })
})

const rowDimensions = computed(() => {
  const dims = state.unaSelectedModelDimensions || []
  return dims.filter((d: any) => {
    const name = dimName(d)
    return state.unaDimensionPlacement[name] === 'row'
  })
})

// Cell selection change listener with reentrancy guard
let selectionVersion = 0

const onSelectionChange = async () => {
  const myVersion = ++selectionVersion
  try {
    const cellInfo = await ExcelService.getActiveCellAddress()
    if (myVersion !== selectionVersion) return // newer click occurred
    const cellRef = cellInfo.cellRef
    console.log('[UnaCellMap] onSelectionChange — cellRef:', cellRef)

    const sheetInfo = await ExcelService.getActiveWorksheetInfo()
    if (myVersion !== selectionVersion) return
    const sheetName = sheetInfo.worksheetName
    console.log('[UnaCellMap] sheetName:', sheetName, 'worksheetId:', state.worksheetId)

    const mqMatch = await ExcelService.findModelQueryForCell(sheetName, cellRef)
    if (myVersion !== selectionVersion) return
    console.log('[UnaCellMap] findModelQueryForCell result:', mqMatch ? 'FOUND' : 'NOT FOUND', mqMatch)

    if (mqMatch) {
      // Track which region was clicked
      cellRegion.value = mqMatch.cellRegion
      isSavedMapping.value = true
      const restoreData: any = {
        queries: { [cellRef]: mqMatch.query },
        _mqName: mqMatch.name,
      }
      // Pass relevant offsets so restoreMapping can resolve the correct member at position:
      // - data: both offsets (resolve exact row + column member)
      // - rowHeader: only row offset (resolve which row, e.g., "Sales")
      // - colHeader: only col offset (resolve which column, e.g., "Jan-25")
      if (mqMatch.cellRegion === 'data' || mqMatch.cellRegion === 'rowHeader') {
        restoreData._cellRowOffset = mqMatch.cellRowOffset
      }
      if (mqMatch.cellRegion === 'data' || mqMatch.cellRegion === 'colHeader') {
        restoreData._cellColOffset = mqMatch.cellColOffset
      }
      console.log('[UnaCellMap] Calling restoreMapping — region:', mqMatch.cellRegion, 'offsets:', restoreData._cellRowOffset, restoreData._cellColOffset)
      await (restoreMapping as any)(restoreData)
      if (myVersion !== selectionVersion) return
      console.log('[UnaCellMap] After restoreMapping — selectedModel:', state.unaMapping.selectedModel)
      console.log('[UnaCellMap] After restoreMapping — placement:', JSON.stringify(state.unaDimensionPlacement))
      console.log('[UnaCellMap] After restoreMapping — dims:', state.unaSelectedModelDimensions?.length, 'entries')
    } else {
      const linkData = await ExcelService.getLinkForCell(state.worksheetId, cellRef) as any
      if (myVersion !== selectionVersion) return
      console.log('[UnaCellMap] getLinkForCell result:', linkData ? 'FOUND' : 'NOT FOUND', linkData)
      if (linkData && (linkData.una_model || linkData.queries)) {
        isSavedMapping.value = true
        cellRegion.value = 'data'
        await (restoreMapping as any)(linkData)
        if (myVersion !== selectionVersion) return
        console.log('[UnaCellMap] After restoreMapping (linkData) — selectedModel:', state.unaMapping.selectedModel)
        console.log('[UnaCellMap] After restoreMapping (linkData) — placement:', JSON.stringify(state.unaDimensionPlacement))
      } else {
        console.log('[UnaCellMap] No mapping found — clearing state')
        isSavedMapping.value = false
        cellRegion.value = null
        state.unaMapping.selectedModel = ''
        state.unaMapping.dimensions = {}
        state.unaSelectedModelDimensions = []
        state.unaDimensionPlacement = {}
      }
    }
  } catch (e) {
    console.error('[UnaCellMap] Selection change logic failed:', e)
  }
}

onMounted(async () => {
  await ExcelService.registerCellSelectionCallback('cellmap', onSelectionChange)
  await onSelectionChange()
})

onUnmounted(async () => {
  await ExcelService.unregisterCellSelectionCallback('cellmap')
})
</script>

<template>
  <div class="flex flex-col gap-4">
    <!-- No mapping state -->
    <div
      v-if="!state.unaMapping.selectedModel && !state.unaLoading.dimensions"
      class="text-xs text-surface-400 italic py-3 text-center"
    >
      Select a linked cell to view its details.
    </div>

    <!-- Loading state -->
    <div
      v-if="state.unaLoading.dimensions"
      class="text-xs text-surface-500 flex items-center justify-center gap-1 py-3"
    >
      <i class="pi pi-spin pi-spinner" /> Loading details...
    </div>

    <!-- Cell Details View -->
    <template v-if="state.unaMapping.selectedModel && !state.unaLoading.dimensions">
      <!-- ── Model ────────────────────────────────────── -->
      <FloatLabel variant="on" class="mt-2">
        <InputText
          :model-value="state.unaMapping.selectedModel"
          readonly
          class="w-full"
        />
        <label class="font-semibold capitalize select-none">Model</label>
      </FloatLabel>

      <!-- ── Filters ──────────────────────────────────── -->
      <div v-if="filterDimensions.length > 0" class="flex flex-col gap-3 pt-1">
        <span class="text-[11px] font-bold uppercase text-surface-400 tracking-wide">Filters</span>
        <div v-for="dim in filterDimensions" :key="dimName(dim)" class="my-1">
          <FloatLabel variant="on">
            <InputText
              :model-value="memberDisplay(dim)"
              readonly
              class="w-full"
            />
            <label class="font-semibold capitalize select-none">
              {{ dimLabel(dim) }}
              <i v-if="state.unaLoading.members[dimName(dim)]" class="pi pi-spin pi-spinner text-xs ml-1" />
            </label>
          </FloatLabel>
        </div>
      </div>

      <!-- ── Columns / Category ───────────────────────── -->
      <div v-if="columnDimensions.length > 0 && cellRegion !== 'rowHeader'" class="flex flex-col gap-3 pt-1">
        <span class="text-[11px] font-bold uppercase text-surface-400 tracking-wide">Columns / Category</span>
        <div v-for="dim in columnDimensions" :key="dimName(dim)" class="my-1">
          <FloatLabel variant="on">
            <InputText
              :model-value="memberDisplay(dim)"
              readonly
              class="w-full"
            />
            <label class="font-semibold capitalize select-none">
              {{ dimLabel(dim) }}
              <i v-if="state.unaLoading.members[dimName(dim)]" class="pi pi-spin pi-spinner text-xs ml-1" />
            </label>
          </FloatLabel>
        </div>
      </div>

      <!-- ── Rows / Secondary ─────────────────────────── -->
      <div v-if="rowDimensions.length > 0 && cellRegion !== 'colHeader'" class="flex flex-col gap-3 pt-1">
        <span class="text-[11px] font-bold uppercase text-surface-400 tracking-wide">Rows / Secondary</span>
        <div v-for="dim in rowDimensions" :key="dimName(dim)" class="my-1">
          <FloatLabel variant="on">
            <InputText
              :model-value="memberDisplay(dim)"
              readonly
              class="w-full"
            />
            <label class="font-semibold capitalize select-none">
              {{ dimLabel(dim) }}
              <i v-if="state.unaLoading.members[dimName(dim)]" class="pi pi-spin pi-spinner text-xs ml-1" />
            </label>
          </FloatLabel>
        </div>
      </div>
    </template>
  </div>
</template>
