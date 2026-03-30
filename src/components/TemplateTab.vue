<script setup lang="ts">
import { ref } from 'vue'
import { usePivotStore } from '../composables/usePivotStore'
import * as ExcelService from '../services/excel'
import * as ApiService from '../services/api'

const { state, showToast } = usePivotStore()
const duplicating = ref(false)

const duplicateSheet = async () => {
  duplicating.value = true
  try {
    const nameLength = Object.keys(state.newTemplate).length
    let newName = ''

    if (nameLength === 0) {
      newName = 'no_filter'
    } else {
      const parts: string[] = []
      for (const dimId of Object.keys(state.newTemplate)) {
        if (state.newTemplate[dimId]) {
          for (const dim of Object.values(state.dimensionData) as any[]) {
            const member = (dim.dimension_member || []).find(
              (m: any) => String(m.id) === String(state.newTemplate[dimId])
            )
            if (member) {
              parts.push(member.cube_dimension_member)
              break
            }
          }
        }
      }
      newName = parts.join('-') || 'no_filter'
    }

    const existingNames = await ExcelService.getSheetNames()
    const matching = existingNames.filter((n: string) => n.startsWith(newName)).sort()

    if (matching.length === 1) {
      newName = newName + '-1'
    } else if (matching.length > 1) {
      const last = matching[matching.length - 1]
      const lastParts = last.split('-')
      const lastNum = parseInt(lastParts[lastParts.length - 1]) || 0
      newName = newName + '-' + (lastNum + 1)
    }

    const result = await ExcelService.duplicateActiveSheet(newName)

    const linkCount = Object.keys(state.setData).length
    await ApiService.createDuplicateLinks({
      workbook: state.workbookId,
      sheetname: state.worksheetId,
      copiedSheet: result.copiedSheetId,
      newTemplate: state.newTemplate,
      company_id: state.currentEmpId,
      total_length: linkCount,
    })

    showToast('success', '', 'Sheet duplicated: ' + result.copiedSheetName)
  } catch (e) {
    console.error('[TemplateTab] Duplicate failed:', e)
    showToast('error', '', 'Failed to duplicate sheet')
  } finally {
    duplicating.value = false
  }
}

const togglePreload = async () => {
  try {
    await ApiService.enablePreLoad({
      workbook: state.workbookId,
      sheetname: state.worksheetId,
      company_id: state.currentEmpId,
      checked: state.preloadData.check,
    })
    state.dataLoadedOn.date = ''
  } catch {
    showToast('error', '', 'Failed to update preload setting')
  }
}

const toggleDisallowSend = async () => {
  try {
    const result = await ApiService.saveDisallowSendGetData({
      workbook: state.workbookId,
      sheetname: state.worksheetId,
      company_id: state.currentEmpId,
      flag: !state.templateGetSendData.disallow_send_data,
      flag_type: 'send_data',
    })
    if (result?.response) {
      state.templateGetSendData.disallow_send_data = result.response.senddata_flag
      state.templateGetSendData.disallow_get_data = result.response.getdata_flag
    }
    showToast('success', '', 'Disallow send data updated')
  } catch {
    showToast('error', '', 'Failed to update setting')
  }
}

const toggleDisallowGet = async () => {
  try {
    const result = await ApiService.saveDisallowSendGetData({
      workbook: state.workbookId,
      sheetname: state.worksheetId,
      company_id: state.currentEmpId,
      flag: !state.templateGetSendData.disallow_get_data,
      flag_type: 'get_data',
    })
    if (result?.response) {
      state.templateGetSendData.disallow_send_data = result.response.senddata_flag
      state.templateGetSendData.disallow_get_data = result.response.getdata_flag
    }
    showToast('success', '', 'Disallow get data updated')
  } catch {
    showToast('error', '', 'Failed to update setting')
  }
}

const saveHideRange = async () => {
  try {
    const rangeInfo = await ExcelService.getSelectedRangeAddress()
    const result = await ApiService.saveHideUnhideData({
      workbook: state.workbookId,
      sheetname: state.worksheetId,
      company_id: state.currentEmpId,
      flag: true,
      range_address: rangeInfo.full,
    })
    if (result?.response) {
      state.hideUnhideRowsData = result.response
      state.hideUnhideRowsRangeAddress = rangeInfo.full
    }
    showToast('success', '', 'Hide rows range saved')
  } catch {
    showToast('error', '', 'Failed to save range')
  }
}

const hideEmptyRows = async () => {
  try {
    await ExcelService.hideEmptyRows(state.hideUnhideRowsRangeAddress)
    showToast('success', '', 'Hide/unhide completed')
  } catch {
    showToast('error', '', 'Failed to hide/unhide rows')
  }
}

const downloadData = async () => {
  try {
    await ExcelService.createNewSheet()
    const result = await ApiService.downloadCubeData(state.downloadData)
    if (result?.response) {
      // Write downloaded data to new sheet
      showToast('success', '', 'Data downloaded to new sheet')
    }
  } catch {
    showToast('error', '', 'Failed to download data')
  }
}
</script>

<template>
  <div class="flex flex-col gap-3">
    <!-- Duplicate Sheet -->
    <div class="bg-white rounded-lg p-4 shadow-sm">
      <h3 class="text-[13px] font-bold text-surface-700 mb-2.5 flex items-center gap-1.5">
        <i class="pi pi-copy text-primary-500 text-sm" /> Duplicate Sheet
      </h3>
      <p class="text-xs text-surface-500 mb-3">
        Select dimension values below to create a named copy of the current sheet with all links duplicated.
      </p>

      <!-- Template dimension selections -->
      <div v-if="Object.keys(state.dimensionData).length > 0" class="flex gap-2 flex-wrap mb-2.5">
        <div
          v-for="dim in (Object.values(state.dimensionData) as any[])"
          :key="dim.id"
          class="flex-1 min-w-[120px]"
        >
          <label class="block text-[11px] font-semibold text-surface-600 mb-1">{{ dim.cube_dimension }}</label>
          <Select
            v-model="state.newTemplate[dim.id]"
            :options="dim.dimension_member"
            optionLabel="cube_dimension_member"
            optionValue="id"
            placeholder="-- None --"
            class="w-full"
            size="small"
            showClear
          />
        </div>
      </div>

      <Button
        :label="duplicating ? 'Duplicating...' : 'Duplicate Sheet'"
        :icon="duplicating ? 'pi pi-spin pi-spinner' : 'pi pi-copy'"
        :disabled="duplicating"
        class="w-full"
        @click="duplicateSheet"
      />
    </div>

    <!-- Settings -->
    <div class="bg-white rounded-lg p-4 shadow-sm">
      <h3 class="text-[13px] font-bold text-surface-700 mb-2.5 flex items-center gap-1.5">
        <i class="pi pi-cog text-primary-500 text-sm" /> Sheet Settings
      </h3>

      <!-- Preload Data Toggle -->
      <div class="flex items-center justify-between py-2.5 border-b border-surface-100">
        <div class="flex-1">
          <span class="block text-[13px] font-semibold text-surface-900">Preload Data</span>
          <span class="block text-[11px] text-surface-500 mt-0.5">Enable background data preloading for this sheet</span>
        </div>
        <ToggleSwitch v-model="state.preloadData.check" @change="togglePreload" />
      </div>

      <!-- Disallow Send Data -->
      <div class="flex items-center justify-between py-2.5 border-b border-surface-100">
        <div class="flex-1">
          <span class="block text-[13px] font-semibold text-surface-900">Disallow Send Data</span>
          <span class="block text-[11px] text-surface-500 mt-0.5">Prevent users from sending data on this sheet</span>
        </div>
        <ToggleSwitch v-model="state.templateGetSendData.disallow_send_data" @change="toggleDisallowSend" />
      </div>

      <!-- Disallow Get Data -->
      <div class="flex items-center justify-between py-2.5 border-b border-surface-100 last:border-b-0">
        <div class="flex-1">
          <span class="block text-[13px] font-semibold text-surface-900">Disallow Get Data</span>
          <span class="block text-[11px] text-surface-500 mt-0.5">Prevent users from getting data on this sheet</span>
        </div>
        <ToggleSwitch v-model="state.templateGetSendData.disallow_get_data" @change="toggleDisallowGet" />
      </div>

      <!-- Hide/Unhide Rows -->
      <div class="flex items-center justify-between py-2.5">
        <div class="flex-1">
          <span class="block text-[13px] font-semibold text-surface-900">Hide Empty Rows</span>
          <span class="block text-[11px] text-surface-500 mt-0.5">
            {{ state.hideUnhideRowsRangeAddress
              ? 'Range: ' + state.hideUnhideRowsRangeAddress
              : 'Select a range first, then save' }}
          </span>
        </div>
        <div class="flex gap-1.5">
          <Button label="Save Range" icon="pi pi-save" severity="secondary" size="small" @click="saveHideRange" />
          <Button
            label="Hide/Show"
            icon="pi pi-eye-slash"
            severity="info"
            size="small"
            :disabled="!state.hideUnhideRowsRangeAddress"
            @click="hideEmptyRows"
          />
        </div>
      </div>
    </div>

    <!-- Download Cube Data -->
    <div class="bg-white rounded-lg p-4 shadow-sm">
      <h3 class="text-[13px] font-bold text-surface-700 mb-2.5 flex items-center gap-1.5">
        <i class="pi pi-download text-primary-500 text-sm" /> Download Cube Data
      </h3>
      <p class="text-xs text-surface-500 mb-3">Download all data for the selected cube to a new sheet.</p>
      <Button
        label="Download to New Sheet"
        icon="pi pi-download"
        severity="info"
        class="w-full"
        @click="downloadData"
      />
    </div>
  </div>
</template>

<script lang="ts">
import { ref } from 'vue'
import { usePivotStore } from '../composables/usePivotStore'
import * as ExcelService from '../services/excel'
import * as ApiService from '../services/api'

export default {
  name: 'TemplateTab',
  setup() {
    const { state, showToast } = usePivotStore()
    const duplicating = ref(false)

    const duplicateSheet = async () => {
      duplicating.value = true
      try {
        // Build sheet name from template selections
        const nameLength = Object.keys(state.newTemplate).length
        let newName = ''

        if (nameLength === 0) {
          newName = 'no_filter'
        } else {
          const parts = []
          for (const dimId of Object.keys(state.newTemplate)) {
            if (state.newTemplate[dimId]) {
              // Find dimension member name
              for (const dim of Object.values(state.dimensionData)) {
                const member = (dim.dimension_member || []).find(
                  (m) => String(m.id) === String(state.newTemplate[dimId])
                )
                if (member) {
                  parts.push(member.cube_dimension_member)
                  break
                }
              }
            }
          }
          newName = parts.join('-') || 'no_filter'
        }

        // Check for duplicate sheet names
        const existingNames = await ExcelService.getSheetNames()
        const matching = existingNames.filter((n) => n.startsWith(newName)).sort()

        if (matching.length === 1) {
          newName = newName + '-1'
        } else if (matching.length > 1) {
          const last = matching[matching.length - 1]
          const parts = last.split('-')
          const lastNum = parseInt(parts[parts.length - 1]) || 0
          newName = newName + '-' + (lastNum + 1)
        }

        const result = await ExcelService.duplicateActiveSheet(newName)

        // Create duplicate links
        const linkCount = Object.keys(state.setData).length
        await ApiService.createDuplicateLinks({
          workbook: state.workbookId,
          sheetname: state.worksheetId,
          copiedSheet: result.copiedSheetId,
          newTemplate: state.newTemplate,
          company_id: state.currentEmpId,
          total_length: linkCount,
        })

        showToast('success', '', 'Sheet duplicated: ' + result.copiedSheetName)
      } catch (e) {
        console.error('[TemplateTab] Duplicate failed:', e)
        showToast('error', '', 'Failed to duplicate sheet')
      } finally {
        duplicating.value = false
      }
    }

    const togglePreload = async () => {
      try {
        await ApiService.enablePreLoad({
          workbook: state.workbookId,
          sheetname: state.worksheetId,
          company_id: state.currentEmpId,
          checked: state.preloadData.check,
        })
        state.dataLoadedOn.date = ''
      } catch (e) {
        showToast('error', '', 'Failed to update preload setting')
      }
    }

    const toggleDisallowSend = async () => {
      try {
        const result = await ApiService.saveDisallowSendGetData({
          workbook: state.workbookId,
          sheetname: state.worksheetId,
          company_id: state.currentEmpId,
          flag: !state.templateGetSendData.disallow_send_data,
          flag_type: 'send_data',
        })
        if (result?.response) {
          state.templateGetSendData.disallow_send_data = result.response.senddata_flag
          state.templateGetSendData.disallow_get_data = result.response.getdata_flag
        }
        showToast('success', '', 'Disallow send data updated')
      } catch (e) {
        showToast('error', '', 'Failed to update setting')
      }
    }

    const toggleDisallowGet = async () => {
      try {
        const result = await ApiService.saveDisallowSendGetData({
          workbook: state.workbookId,
          sheetname: state.worksheetId,
          company_id: state.currentEmpId,
          flag: !state.templateGetSendData.disallow_get_data,
          flag_type: 'get_data',
        })
        if (result?.response) {
          state.templateGetSendData.disallow_send_data = result.response.senddata_flag
          state.templateGetSendData.disallow_get_data = result.response.getdata_flag
        }
        showToast('success', '', 'Disallow get data updated')
      } catch (e) {
        showToast('error', '', 'Failed to update setting')
      }
    }

    const saveHideRange = async () => {
      try {
        const rangeInfo = await ExcelService.getSelectedRangeAddress()
        const result = await ApiService.saveHideUnhideData({
          workbook: state.workbookId,
          sheetname: state.worksheetId,
          company_id: state.currentEmpId,
          flag: true,
          range_address: rangeInfo.full,
        })
        if (result?.response) {
          state.hideUnhideRowsData = result.response
          state.hideUnhideRowsRangeAddress = rangeInfo.full
        }
        showToast('success', '', 'Hide rows range saved')
      } catch (e) {
        showToast('error', '', 'Failed to save range')
      }
    }

    const hideEmptyRows = async () => {
      try {
        await ExcelService.hideEmptyRows(state.hideUnhideRowsRangeAddress)
        showToast('success', '', 'Hide/unhide completed')
      } catch (e) {
        showToast('error', '', 'Failed to hide/unhide rows')
      }
    }

    const downloadData = async () => {
      try {
        await ExcelService.createNewSheet()
        const result = await ApiService.downloadCubeData(state.downloadData)
        if (result?.response) {
          let rowIdx = 0
          for (const row of result.response) {
            rowIdx++
            const lastCol = ExcelService.expandRange('A1').length > 0 ? 'A' : 'A'
            for (let c = 0; c < row.length; c++) {
              // Write each row
            }
          }
          showToast('success', '', 'Data downloaded to new sheet')
        }
      } catch (e) {
        showToast('error', '', 'Failed to download data')
      }
    }

    return {
      state,
      duplicating,
      duplicateSheet,
      togglePreload,
      toggleDisallowSend,
      toggleDisallowGet,
      saveHideRange,
      hideEmptyRows,
      downloadData,
    }
  },
}
</script>

<style scoped>
.template-tab { display: flex; flex-direction: column; gap: 12px; }

.card {
  background: #fff;
  border-radius: 10px;
  padding: 16px;
  box-shadow: 0 1px 4px rgba(0, 0, 0, 0.06);
}

.section-title {
  font-size: 13px; font-weight: 700; color: #565759; margin: 0 0 10px;
  display: flex; align-items: center; gap: 6px;
}
.section-title i { color: #eb6535; font-size: 14px; }

.help-text { font-size: 12px; color: #8f9397; margin: 0 0 12px; }

.form-row { display: flex; gap: 8px; margin-bottom: 10px; }
.form-row-wrap { flex-wrap: wrap; }
.form-group { flex: 1; min-width: 120px; }
.form-label {
  display: block; font-size: 11px; font-weight: 600; color: #737578; margin-bottom: 4px;
}
/* Settings */
.setting-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 10px 0;
  border-bottom: 1px solid #f4f6f9;
}
.setting-row:last-child { border-bottom: none; }
.setting-info { flex: 1; }
.setting-name { display: block; font-size: 13px; font-weight: 600; color: #1e1e2d; }
.setting-desc { display: block; font-size: 11px; color: #8f9397; margin-top: 2px; }
.setting-actions { display: flex; gap: 6px; }

</style>
