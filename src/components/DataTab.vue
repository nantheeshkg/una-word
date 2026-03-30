<script setup lang="ts">
import { ref } from 'vue'
import { usePivotStore } from '../composables/usePivotStore'
import { useUnaApi } from '../composables/useUnaApi'
import * as ExcelService from '../services/excel'
import * as ApiService from '../services/api'

const { state, linkedCellCount, hasLinkedCells, showToast } = usePivotStore()
const { fetchUnaData } = useUnaApi()

const loading = ref(false)
const busyMessage = ref('')
const highlightColor = ref('#d4e8fc')

// ── Get Data ──────────────────────────────────────────
const getData = async () => {
  if (linkedCellCount.value === 0) {
    showToast('error', '', 'No linked cells to fetch data for')
    return
  }

  loading.value = true
  busyMessage.value = 'Fetching data...'
  try {
    await fetchUnaData()

    const wsInfo = await ExcelService.getActiveWorksheetInfo()
    const result = await ApiService.getMapData({
      workbook: state.workbookId,
      sheetname: state.worksheetId,
      workbook_name: state.workbookName,
      worksheet_name: wsInfo.worksheetName,
      company_id: state.currentEmpId,
      filter_obj: state.cellFilter,
    })

    if (result?.response) {
      for (const [cellAddr, value] of Object.entries(result.response)) {
        if (state.setData.hasOwnProperty(cellAddr)) {
          await ExcelService.setCellValue(cellAddr, value)
          state.setData[cellAddr] = value
        }
      }
      showToast('success', '', 'Data retrieved successfully')
    }
  } catch (e: unknown) {
    console.error('[DataTab] Get data failed:', e)
    showToast('error', '', 'Failed to get data: ' + (e as Error).message)
  } finally {
    loading.value = false
    busyMessage.value = ''
  }
}

// ── Send Data ─────────────────────────────────────────
const sendData = async () => {
  if (linkedCellCount.value === 0) {
    showToast('error', '', 'No linked cells to send data for')
    return
  }

  loading.value = true
  busyMessage.value = 'Sending data...'
  try {
    const sendPayload: Record<string, unknown> = {}
    for (const cellAddr of Object.keys(state.setData)) {
      sendPayload[cellAddr] = state.setData[cellAddr]
    }

    const result = await ApiService.sendData({
      workbook: state.workbookId,
      sheetname: state.worksheetId,
      company_id: state.currentEmpId,
      data: sendPayload,
      filter_obj: state.cellFilter,
    })

    if (result?.response) {
      showToast('success', '', 'Data sent successfully')
    }
  } catch (e: unknown) {
    console.error('[DataTab] Send data failed:', e)
    showToast('error', '', 'Failed to send data: ' + (e as Error).message)
  } finally {
    loading.value = false
    busyMessage.value = ''
  }
}

// ── Highlight ─────────────────────────────────────────
const toggleHighlight = async () => {
  try {
    const cells = Object.keys(state.setData)
    if (cells.length === 0) return
    if (state.highlightLinks) {
      await ExcelService.highlightCells(cells, null)
    } else {
      await ExcelService.highlightCells(cells, highlightColor.value)
    }
    state.highlightLinks = !state.highlightLinks
  } catch (e) {
    console.error('[DataTab] Highlight failed:', e)
  }
}

// ── Row/Col Ops ───────────────────────────────────────
const addRow = async () => {
  try { await ExcelService.addRowAtSelection() } catch { showToast('error', '', 'Failed to add row') }
}
const deleteRow = async () => {
  try { await ExcelService.deleteRowAtSelection() } catch { showToast('error', '', 'Failed to delete row') }
}
const addCol = async () => {
  try { await ExcelService.addColumnAtSelection() } catch { showToast('error', '', 'Failed to add column') }
}
const deleteCol = async () => {
  try { await ExcelService.deleteColumnAtSelection() } catch { showToast('error', '', 'Failed to delete column') }
}

// ── Preload ───────────────────────────────────────────
const preloadData = async () => {
  loading.value = true
  busyMessage.value = 'Preloading data...'
  try {
    await ApiService.mapDataPreLoad({
      workbook: state.workbookId,
      sheetname: state.worksheetId,
      company_id: state.currentEmpId,
      filter_obj: state.cellFilter,
      preload_data: state.preloadData.check,
    })
    showToast('success', '', 'Preload started — you will receive an email when complete')
    state.dataLoadedOn.date = ''
    state.preloadBy = ''
  } catch {
    showToast('error', '', 'Preload failed')
  } finally {
    loading.value = false
    busyMessage.value = ''
  }
}
</script>

<template>
  <div class="flex flex-col gap-3">
    <!-- Action Buttons -->
    <div class="bg-white rounded-lg p-4 shadow-sm">
      <h3 class="text-[13px] font-bold text-surface-700 mb-3 flex items-center gap-1.5">
        <i class="pi pi-sync text-primary-500 text-sm" /> Data Operations
      </h3>

      <div class="grid grid-cols-2 gap-2">
        <Button
          label="Get Data"
          icon="pi pi-download"
          severity="success"
          :disabled="!hasLinkedCells || loading"
          @click="getData"
        />
        <Button
          label="Send Data"
          icon="pi pi-upload"
          severity="info"
          :disabled="!hasLinkedCells || loading"
          @click="sendData"
        />
      </div>
    </div>

    <!-- Highlight Links -->
    <div class="bg-white rounded-lg p-4 shadow-sm">
      <h3 class="text-[13px] font-bold text-surface-700 mb-3 flex items-center gap-1.5">
        <i class="pi pi-palette text-primary-500 text-sm" /> Highlight Links
      </h3>
      <div class="flex items-center gap-2">
        <label class="text-xs font-semibold text-surface-600">Color:</label>
        <ColorPicker
          v-model="highlightColor"
          format="hex"
        />
        <Button
          :label="state.highlightLinks ? 'Clear Highlight' : 'Highlight'"
          :icon="state.highlightLinks ? 'pi pi-eye-slash' : 'pi pi-eye'"
          severity="help"
          class="flex-1"
          @click="toggleHighlight"
        />
      </div>
    </div>

    <!-- Row / Column Operations -->
    <div class="bg-white rounded-lg p-4 shadow-sm">
      <h3 class="text-[13px] font-bold text-surface-700 mb-3 flex items-center gap-1.5">
        <i class="pi pi-th-large text-primary-500 text-sm" /> Row / Column
      </h3>
      <div class="grid grid-cols-4 gap-2">
        <Button label="Row" icon="pi pi-plus" severity="secondary" size="small" @click="addRow" />
        <Button label="Row" icon="pi pi-minus" severity="danger" size="small" @click="deleteRow" />
        <Button label="Col" icon="pi pi-plus" severity="secondary" size="small" @click="addCol" />
        <Button label="Col" icon="pi pi-minus" severity="danger" size="small" @click="deleteCol" />
      </div>
    </div>

    <!-- Preload Data -->
    <div v-if="state.preloadData.check" class="bg-white rounded-lg p-4 shadow-sm">
      <h3 class="text-[13px] font-bold text-surface-700 mb-3 flex items-center gap-1.5">
        <i class="pi pi-bolt text-primary-500 text-sm" /> Preload Data
      </h3>
      <div class="flex flex-col gap-2">
        <p v-if="state.dataLoadedOn.date" class="text-xs text-surface-600 m-0 flex items-center gap-1">
          <i class="pi pi-clock" /> Last loaded: {{ state.dataLoadedOn.date }}
          <span v-if="state.preloadBy"> by {{ state.preloadBy }}</span>
        </p>
        <Button
          label="Preload Data"
          icon="pi pi-refresh"
          severity="warn"
          @click="preloadData"
        />
      </div>
    </div>

    <!-- Status -->
    <div v-if="hasLinkedCells" class="bg-white rounded-lg p-3 shadow-sm">
      <div class="flex justify-between py-1 text-xs">
        <span class="text-surface-500">Linked Cells</span>
        <span class="font-semibold text-surface-900">{{ linkedCellCount }}</span>
      </div>
      <div v-if="state.workbookName" class="flex justify-between py-1 text-xs">
        <span class="text-surface-500">Workbook</span>
        <span class="font-semibold text-surface-900">{{ state.workbookName }}</span>
      </div>
      <div v-if="state.worksheetName" class="flex justify-between py-1 text-xs">
        <span class="text-surface-500">Sheet</span>
        <span class="font-semibold text-surface-900">{{ state.worksheetName }}</span>
      </div>
    </div>

    <!-- Loading Overlay -->
    <div v-if="loading" class="fixed inset-0 bg-white/90 flex items-center justify-center z-[999]">
      <UnaLoader :message="busyMessage || 'Processing...'" />
    </div>
  </div>
</template>

<script lang="ts">
import { ref } from 'vue'
import { usePivotStore } from '../composables/usePivotStore'
import { useUnaApi } from '../composables/useUnaApi'
import * as ExcelService from '../services/excel'
import * as ApiService from '../services/api'

export default {
  name: 'DataTab',
  setup() {
    const { state, linkedCellCount, hasLinkedCells, showToast } = usePivotStore()
    const { fetchUnaData } = useUnaApi()

    const loading = ref(false)
    const busyMessage = ref('')
    const highlightColor = ref('#d4e8fc')

    // ── Get Data ──────────────────────────────────────────
    const getData = async () => {
      if (linkedCellCount.value === 0) {
        showToast('error', '', 'No linked cells to fetch data for')
        return
      }

      loading.value = true
      busyMessage.value = 'Fetching data...'
      try {
        // Fetch Una data
        await fetchUnaData()

        // Fetch traditional PivotXL data
        const wsInfo = await ExcelService.getActiveWorksheetInfo()
        const result = await ApiService.getMapData({
          workbook: state.workbookId,
          sheetname: state.worksheetId,
          workbook_name: state.workbookName,
          worksheet_name: wsInfo.worksheetName,
          company_id: state.currentEmpId,
          filter_obj: state.cellFilter,
        })

        if (result?.response) {
          // Write values to cells
          for (const [cellAddr, value] of Object.entries(result.response)) {
            if (state.setData.hasOwnProperty(cellAddr)) {
              await ExcelService.setCellValue(cellAddr, value)
              state.setData[cellAddr] = value
            }
          }
          showToast('success', '', 'Data retrieved successfully')
        }
      } catch (e) {
        console.error('[DataTab] Get data failed:', e)
        showToast('error', '', 'Failed to get data: ' + e.message)
      } finally {
        loading.value = false
        busyMessage.value = ''
      }
    }

    // ── Send Data ─────────────────────────────────────────
    const sendData = async () => {
      if (linkedCellCount.value === 0) {
        showToast('error', '', 'No linked cells to send data for')
        return
      }

      loading.value = true
      busyMessage.value = 'Sending data...'
      try {
        const sendPayload = {}
        for (const cellAddr of Object.keys(state.setData)) {
          sendPayload[cellAddr] = state.setData[cellAddr]
        }

        const result = await ApiService.sendData({
          workbook: state.workbookId,
          sheetname: state.worksheetId,
          company_id: state.currentEmpId,
          data: sendPayload,
          filter_obj: state.cellFilter,
        })

        if (result?.response) {
          showToast('success', '', 'Data sent successfully')
        }
      } catch (e) {
        console.error('[DataTab] Send data failed:', e)
        showToast('error', '', 'Failed to send data: ' + e.message)
      } finally {
        loading.value = false
        busyMessage.value = ''
      }
    }

    // ── Highlight ─────────────────────────────────────────
    const toggleHighlight = async () => {
      try {
        const cells = Object.keys(state.setData)
        if (cells.length === 0) return
        if (state.highlightLinks) {
          await ExcelService.highlightCells(cells, null) // clear
        } else {
          await ExcelService.highlightCells(cells, highlightColor.value)
        }
        state.highlightLinks = !state.highlightLinks
      } catch (e) {
        console.error('[DataTab] Highlight failed:', e)
      }
    }

    // ── Row/Col Ops ───────────────────────────────────────
    const addRow = async () => {
      try { await ExcelService.addRowAtSelection() } catch (e) { showToast('error', '', 'Failed to add row') }
    }
    const deleteRow = async () => {
      try { await ExcelService.deleteRowAtSelection() } catch (e) { showToast('error', '', 'Failed to delete row') }
    }
    const addCol = async () => {
      try { await ExcelService.addColumnAtSelection() } catch (e) { showToast('error', '', 'Failed to add column') }
    }
    const deleteCol = async () => {
      try { await ExcelService.deleteColumnAtSelection() } catch (e) { showToast('error', '', 'Failed to delete column') }
    }

    // ── Preload ───────────────────────────────────────────
    const preloadData = async () => {
      loading.value = true
      busyMessage.value = 'Preloading data...'
      try {
        await ApiService.mapDataPreLoad({
          workbook: state.workbookId,
          sheetname: state.worksheetId,
          company_id: state.currentEmpId,
          filter_obj: state.cellFilter,
          preload_data: state.preloadData.check,
        })
        showToast('success', '', 'Preload started — you will receive an email when complete')
        state.dataLoadedOn.date = ''
        state.preloadBy = ''
      } catch (e) {
        showToast('error', '', 'Preload failed')
      } finally {
        loading.value = false
        busyMessage.value = ''
      }
    }

    return {
      state,
      linkedCellCount,
      hasLinkedCells,
      loading,
      busyMessage,
      highlightColor,
      getData,
      sendData,
      toggleHighlight,
      addRow,
      deleteRow,
      addCol,
      deleteCol,
      preloadData,
    }
  },
}
</script>

<style scoped>
.data-tab {
  display: flex;
  flex-direction: column;
  gap: 12px;
}

.action-card {
  background: #fff;
  border-radius: 10px;
  padding: 16px;
  box-shadow: 0 1px 4px rgba(0, 0, 0, 0.06);
}

.section-title {
  font-size: 13px;
  font-weight: 700;
  color: #565759;
  margin: 0 0 12px;
  display: flex;
  align-items: center;
  gap: 6px;
}
.section-title i { color: #eb6535; font-size: 14px; }

.btn-grid {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 8px;
}
.btn-grid-4 {
  grid-template-columns: repeat(4, 1fr);
}


.highlight-row {
  display: flex;
  align-items: center;
  gap: 8px;
}
.color-label {
  font-size: 12px;
  font-weight: 600;
  color: #737578;
}
.color-picker {
  border: 2px solid #e4e8ee;
  border-radius: 6px;
  cursor: pointer;
}

.preload-info {
  display: flex;
  flex-direction: column;
  gap: 8px;
}
.info-text {
  font-size: 12px;
  color: #737578;
  margin: 0;
  display: flex;
  align-items: center;
  gap: 4px;
}

/* ── Status Card ──────────────────────────────────────── */
.status-card {
  background: #fff;
  border-radius: 10px;
  padding: 12px 16px;
  box-shadow: 0 1px 4px rgba(0, 0, 0, 0.06);
}
.status-row {
  display: flex;
  justify-content: space-between;
  padding: 4px 0;
  font-size: 12px;
}
.status-label { color: #8f9397; }
.status-value { font-weight: 600; color: #1e1e2d; }

/* ── Loading ──────────────────────────────────────────── */
.loading-overlay {
  position: fixed;
  inset: 0;
  background: rgba(255, 255, 255, 0.8);
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 12px;
  z-index: 999;
  font-size: 14px;
  font-weight: 600;
  color: #eb6535;
}
.loading-spinner {
  width: 36px !important;
  height: 36px !important;
}
</style>
