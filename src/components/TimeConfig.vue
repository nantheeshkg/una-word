<script setup lang="ts">
import { computed } from 'vue'
import { usePivotStore } from '../composables/usePivotStore'

const { state } = usePivotStore()

const showYtdSection = computed(() => {
  const rt = state.specializedData.relative_time
  return (
    rt !== 'false' &&
    rt !== 'true' &&
    rt !== undefined &&
    state.showSpecialized &&
    !String(rt || '').includes('*')
  )
})

const currentTimeFilters = computed(() => {
  const cubeId = state.newMeasure.cube_id
  return cubeId ? (state.workbookTimeFilters[cubeId] || []) : []
})

const currentYtdYears = computed(() => {
  const rt = state.specializedData.relative_time
  return state.ytdYtgYears[rt] || []
})

const onTimeTypeChange = () => {
  delete state.fixedData.month
  delete state.fixedData.year
  if (state.specializedData.relative_time === 'true') {
    state.newMeasure.month = 0
    state.newMeasure.year = 0
  }
}
</script>

<template>
  <div class="mt-2">
    <div>
      <hr class="border-0 border-t border-surface-200 mb-3" />

      <!-- Time Type Selection -->
      <div class="flex flex-wrap gap-y-1 gap-x-4 mb-2.5">
        <div class="flex items-center gap-1.5 text-xs font-medium text-surface-700 cursor-pointer py-1">
          <RadioButton v-model="state.specializedData.relative_time" inputId="time_fixed" value="false" @change="onTimeTypeChange" />
          <label for="time_fixed">Fixed Time</label>
        </div>
        <div class="flex items-center gap-1.5 text-xs font-medium text-surface-700 cursor-pointer py-1">
          <RadioButton v-model="state.specializedData.relative_time" inputId="time_relative" value="true" @change="onTimeTypeChange" />
          <label for="time_relative">Relative Time</label>
        </div>

        <!-- Specialized dimension members -->
        <div
          v-for="sp in state.spcialDimensionMemberData"
          :key="(sp as any).id"
          class="flex items-center gap-1.5 text-xs font-medium text-surface-700 cursor-pointer py-1"
        >
          <RadioButton
            v-model="state.specializedData.relative_time"
            :inputId="'sp_' + (sp as any).id"
            :value="String((sp as any).id)"
            @change="onTimeTypeChange"
          />
          <label :for="'sp_' + (sp as any).id">{{ (sp as any).specialized_dimension_member }}</label>
        </div>

        <!-- Workbook time filters -->
        <div
          v-for="tf in currentTimeFilters"
          :key="(tf as any).id"
          class="flex items-center gap-1.5 text-xs font-medium text-surface-700 cursor-pointer py-1"
        >
          <RadioButton
            v-model="state.specializedData.relative_time"
            :inputId="'tf_' + (tf as any).id"
            :value="String((tf as any).id)"
            @change="onTimeTypeChange"
          />
          <label :for="'tf_' + (tf as any).id">{{ (tf as any).specialized_dimension_member }}</label>
        </div>
      </div>

      <!-- YTD/YTG Configuration (for specialized dimension) -->
      <div v-if="showYtdSection">
        <!-- Year Type -->
        <div v-if="state.showYtdYtgYear" class="mb-3">
          <label class="block text-[11px] font-bold text-surface-700 mb-1.5">Select Year Type</label>
          <div class="flex flex-wrap gap-y-1 gap-x-4 mb-2.5">
            <div class="flex items-center gap-1.5 text-xs font-medium text-surface-700 cursor-pointer py-1">
              <RadioButton v-model="state.specializedytdytg.year_type" inputId="year_fixed" value="fixed" />
              <label for="year_fixed">Fixed Year</label>
            </div>
            <div class="flex items-center gap-1.5 text-xs font-medium text-surface-700 cursor-pointer py-1">
              <RadioButton v-model="state.specializedytdytg.year_type" inputId="year_relative" value="relative" />
              <label for="year_relative">Relative Year</label>
            </div>
          </div>
        </div>

        <!-- Fixed Year Select -->
        <div v-if="state.showYtdYtgYear && state.specializedytdytg.year_type === 'fixed'" class="mb-3">
          <label class="block text-[11px] font-bold text-surface-700 mb-1.5">Select Year</label>
          <Select
            v-model="state.specializedytdytg.year"
            :options="currentYtdYears"
            placeholder="-- Please select --"
            class="w-full"
            size="small"
            showClear
          />
        </div>

        <!-- Relative Year Input -->
        <div v-if="state.showYtdYtgYear && state.specializedytdytg.year_type === 'relative'" class="mb-3">
          <label class="block text-[11px] font-bold text-surface-700 mb-1.5">Select Year</label>
          <div class="flex items-center gap-1 max-w-[280px]">
            <Button icon="pi pi-minus" severity="secondary" text size="small" @click="state.specializedytdytg.relative_year--" />
            <span class="px-2 text-[11px] font-semibold text-surface-500 whitespace-nowrap">Current Year</span>
            <InputText
              v-model.number="state.specializedytdytg.relative_year"
              type="number"
              size="small"
              class="w-[60px] text-center"
            />
            <Button icon="pi pi-plus" severity="secondary" text size="small" @click="state.specializedytdytg.relative_year++" />
          </div>
        </div>

        <!-- YTD/YTG Type Select -->
        <div v-if="state.specializedytdytg.year_type || !state.showYtdYtgYear" class="mb-3">
          <label class="block text-[11px] font-bold text-surface-700 mb-1.5">Select Type</label>
          <Select
            v-model="state.specializedytdytg.time_ytd_ytg"
            :options="state.ytdYtgTypes"
            placeholder="-- Please select --"
            class="w-full"
            size="small"
            showClear
          />
        </div>
      </div>

      <!-- Fixed Time: Month & Year -->
      <div v-if="state.specializedData.relative_time === 'false' && state.showSpecialized" class="mb-3">
        <div class="flex gap-2">
          <div class="flex-1">
            <label class="block text-[11px] font-bold text-surface-700 mb-1.5">Select Month</label>
            <Select
              v-model="state.fixedData.month"
              :options="state.months"
              optionLabel="key"
              optionValue="value"
              placeholder="-- Please select --"
              class="w-full"
              size="small"
              showClear
            />
          </div>
          <div class="flex-1">
            <label class="block text-[11px] font-bold text-surface-700 mb-1.5">Select Year</label>
            <Select
              v-model="state.fixedData.year"
              :options="state.years"
              optionLabel="key"
              optionValue="value"
              placeholder="-- Please select --"
              class="w-full"
              size="small"
              showClear
            />
          </div>
        </div>
      </div>

      <!-- Relative Time: Month spinner -->
      <div v-if="state.specializedData.relative_time === 'true' && state.showSpecialized" class="mb-3">
        <div class="flex items-center gap-1 max-w-[280px]">
          <Button icon="pi pi-minus" severity="secondary" text size="small" @click="state.relativeData.rel_month--" />
          <span class="px-2 text-[11px] font-semibold text-surface-500 whitespace-nowrap">Current Month</span>
          <InputText
            v-model.number="state.relativeData.rel_month"
            type="number"
            size="small"
            class="w-[60px] text-center"
          />
          <Button icon="pi pi-plus" severity="secondary" text size="small" @click="state.relativeData.rel_month++" />
        </div>
      </div>
    </div>
  </div>
</template>

<script lang="ts">
import { computed } from 'vue'
import { usePivotStore } from '../composables/usePivotStore'

export default {
  name: 'TimeConfig',
  setup() {
    const { state } = usePivotStore()

    const showYtdSection = computed(() => {
      const rt = state.specializedData.relative_time
      return (
        rt !== 'false' &&
        rt !== 'true' &&
        rt !== undefined &&
        state.showSpecialized &&
        !String(rt || '').includes('*')
      )
    })

    const currentTimeFilters = computed(() => {
      const cubeId = state.newMeasure.cube_id
      return cubeId ? (state.workbookTimeFilters[cubeId] || []) : []
    })

    const currentYtdYears = computed(() => {
      const rt = state.specializedData.relative_time
      return state.ytdYtgYears[rt] || []
    })

    const onTimeTypeChange = () => {
      delete state.fixedData.month
      delete state.fixedData.year
      if (state.specializedData.relative_time === 'true') {
        state.newMeasure.month = 0
        state.newMeasure.year = 0
      }
    }

    return { state, showYtdSection, currentTimeFilters, currentYtdYears, onTimeTypeChange }
  },
}
</script>

<style scoped>
.time-config { margin-top: 8px; }
.divider { border: none; border-top: 1px solid #e4e8ee; margin: 0 0 12px; }

.radio-group {
  display: flex;
  flex-wrap: wrap;
  gap: 4px 16px;
  margin-bottom: 10px;
}
.radio-item {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12px;
  font-weight: 500;
  color: #565759;
  cursor: pointer;
  padding: 4px 0;
}
.radio-item label {
  cursor: pointer;
}

.config-block { margin-bottom: 12px; }
.block-label {
  display: block;
  font-size: 11px;
  font-weight: 700;
  color: #565759;
  margin-bottom: 6px;
}

.form-row { display: flex; gap: 8px; }
.form-group { flex: 1; }
/* Spinner */
.spinner-group {
  display: flex;
  align-items: center;
  gap: 4px;
  max-width: 280px;
}
.spinner-prefix {
  padding: 0 8px;
  font-size: 11px;
  font-weight: 600;
  color: #8f9397;
  white-space: nowrap;
}
.spinner-input {
  width: 60px;
  text-align: center;
}
</style>
