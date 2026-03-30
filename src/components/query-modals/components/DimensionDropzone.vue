<script lang="ts" setup>
import { DimensionQuery, QueryAxisRange, QueryMemberSet, type QueryAxis } from '@/apiclient/client'
import { cloneDeep, map } from 'lodash'
import { useField, useFormContext } from 'vee-validate'
import { computed, ref, toRefs, watch } from 'vue'
import type { ModelQueryContext } from '../models'
import GenericTreeList from './GenericTreeList.vue'
import { useRangeBooleans } from '../../../composables/useRangeBooleans'

const rangeIndex = defineModel<number>('rangeIndex', { default: 0 })

const props = defineProps<{
  name: string
  label: string
  selectedDimension?: any
  axis?: boolean
  namedFilters?: { id: string; name: string; dimension: string; model: string; relationship: string }[]
}>()
const { name, axis, selectedDimension, namedFilters } = toRefs(props)
const { values } = useFormContext<ModelQueryContext>()

const useDimensionRoles = computed(() => !!values.modelQuery.useDimensionRoles)

const emit = defineEmits<{
  (e: 'select', dimension: DimensionQuery): void
  (e: 'range-change', payload: { axis: number, range: number }): void
  (e: 'add-named-filter', filter: { id: string; name: string; dimension: string; relationship: string }): void
}>()

// Named filter picker state
const showFilterPicker = ref(false)

const pickNamedFilter = (filter: { id: string; name: string; dimension: string; relationship: string }) => {
  // Add the named filter as a DimensionQuery
  const newDim = new DimensionQuery({
    dimension: filter.dimension,
    members: [],
  })
  // Attach namedFilterId as custom metadata
  ;(newDim as any).namedFilterId = filter.id
  ;(newDim as any).namedFilterName = filter.name
  ;(newDim as any).namedFilterRelationship = filter.relationship || 'Self'
  const current = cloneDeep(dimensions.value || []) as DimensionQuery[]
  // Don't add if already present
  if (current.some(d => (d as any).namedFilterId === filter.id)) {
    showFilterPicker.value = false
    return
  }
  current.push(newDim)
  setDimensions(current)
  showFilterPicker.value = false
  emit('add-named-filter', filter)
}

const dimensionsName = computed(() => {
  if (axis.value) {
    return `${name.value}[${rangeIndex.value}].dimensions`
  }
  return name.value
})

const { value: queryAxisRanges, setValue: setQueryAxisRanges } = useField<QueryAxisRange[]>(name)
const { value: dimensions, setValue: setDimensions } = useField<DimensionQuery[]>(dimensionsName)

const { currentDirectJoin, currentIncludeEmpty, ensureRangeBooleans } = useRangeBooleans(
  queryAxisRanges, rangeIndex, setQueryAxisRanges, axis,
)

const validateQueryRanges = (dimensionQuery: DimensionQuery[]) => {
  if (!axis.value) return

  const currentRanges = map(queryAxisRanges.value, r => new QueryAxisRange(r))
  const updated = currentRanges.map((r) => {
    const newDims = cloneDeep(dimensionQuery)
    if (r.dimensions) {
      newDims.forEach((d) => {
        const match = r.dimensions?.find((x) => {
          // If using dimension roles, match by role
          if (useDimensionRoles.value) {
            return x.dimensionRole === d.dimensionRole
          }
          // Else match by dimension + hierarchy
          return x.dimension === d.dimension && x.hierarchy === d.hierarchy
        })

        d.members = match?.members?.map(m => new QueryMemberSet(m)) || []
      })
    }
    r.dimensions = newDims
    ensureRangeBooleans(r)
    return r
  })

  // Prevent infinite loop — update only if something actually changed
  if (JSON.stringify(updated) !== JSON.stringify(currentRanges)) {
    setQueryAxisRanges(updated)
  }
}

// Create local ref to handle reordering in draggable component
const selectedDimensions = ref<DimensionQuery[]>([] as DimensionQuery[])
watch(dimensions, (newDimensions) => {
  selectedDimensions.value = cloneDeep(newDimensions) || []
  if (!axis.value) return
  const dims = (newDimensions || [] as DimensionQuery[]).map(d => new DimensionQuery({ ...d, model: undefined }))
  validateQueryRanges(dims)
}, { immediate: true, deep: true })

// Sanitize newSelectedDimensions against DimensionQuery class and set values
watch(selectedDimensions, (newSelectedDimensions) => {
  const sanitizedDimensions = map(newSelectedDimensions, d => new DimensionQuery({
    ...d,
    model: undefined, // Remove model from dimensions
  }))

  if (JSON.stringify(sanitizedDimensions) !== JSON.stringify(dimensions.value)) {
    setDimensions(sanitizedDimensions)
  }

  validateQueryRanges(sanitizedDimensions)
}, { immediate: true, deep: true })


const getRangeOptions = () => {
  if (!axis.value) return undefined
  return map(queryAxisRanges.value, (_, index) => ({
    name: `${index}`,
    key: index,
  }))
}

const rangeOptions = computed(() => getRangeOptions())

const handleAddRange = () => {
  if (!axis.value) return

  const ranges = cloneDeep(queryAxisRanges.value || []) as QueryAxis[]
  const insertIndex = Math.min((rangeIndex.value ?? -1) + 1, ranges.length)
  const currentRange = cloneDeep(
    queryAxisRanges.value?.[rangeIndex.value]
    || queryAxisRanges.value?.[0]
    || {},
  ) as QueryAxis

  ensureRangeBooleans(currentRange)

  ranges.splice(insertIndex, 0, currentRange)
  rangeIndex.value = insertIndex
  setQueryAxisRanges(ranges)
}

const handleDeleteRange = () => {
  if (!axis.value) return
  const queryAxisRangesClone = cloneDeep(queryAxisRanges.value || []) as QueryAxis[]
  queryAxisRangesClone.splice(rangeIndex.value, 1)
  if (rangeIndex.value >= queryAxisRangesClone.length) {
    rangeIndex.value = queryAxisRangesClone.length - 1
  }
  setQueryAxisRanges(queryAxisRangesClone)
}

const isSelected = (n: any) => {
  const item = n as unknown as DimensionQuery
  return useDimensionRoles.value ? item.dimensionRole == selectedDimension.value?.dimensionRole : item.dimension == selectedDimension.value?.dimension
}

const getDimensionLabel = (dimension: DimensionQuery, useDimensionRoles: boolean) => {
  let label
  if (useDimensionRoles)
    label = dimension.dimensionRole!
  else if (dimension.hierarchy)
    label = `${dimension.dimension} (${dimension.hierarchy})`
  else
    label = dimension.dimension

  return label || '(deleted)'
}

watch(rangeIndex, () => {
  if (!axis.value) return
  const axisIndex = name.value.includes('axes[1]') ? 1 : 0
  emit('range-change', { axis: axisIndex, range: rangeIndex.value })
})

watch(queryAxisRanges, (newRanges) => {
  if (!axis.value) return

  const length = newRanges?.length || 0

  // If everything was cleared (e.g. model changed), snap back to 0
  if (length === 0) {
    if (rangeIndex.value !== 0) {
      rangeIndex.value = 0
      const axisIndex = name.value.includes('axes[1]') ? 1 : 0
      emit('range-change', { axis: axisIndex, range: 0 })
    }
    return
  }


  // If current index is now invalid, clamp it
  if (rangeIndex.value > length - 1) {
    rangeIndex.value = length - 1
    const axisIndex = name.value.includes('axes[1]') ? 1 : 0
    emit('range-change', { axis: axisIndex, range: rangeIndex.value })
  }
}, { immediate: true })

</script>

<template>
  <div class="flex-grow border rounded-lg min-h-[100px] p-3 flex flex-col">
    <div class="flex items-center gap-2">
      <div class="flex-grow text-sm">
        {{ label }}
      </div>
      <!-- Named filter + button (only for non-axis dropzones, i.e. Filters) -->
      <Button
        v-if="!axis && namedFilters && namedFilters.length > 0"
        v-tooltip.top="'Add named filter'"
        text
        rounded
        severity="secondary"
        size="small"
        icon="pi pi-plus"
        class="!w-6 !h-6 !p-0"
        @click="showFilterPicker = !showFilterPicker"
      />
      <div v-if="axis" class="flex gap-2">
        <Select
          v-model="rangeIndex"
          v-tooltip.top="'Select range'"
          fluid
          :options="rangeOptions"
          option-label="name"
          option-value="key"
          required
          size="small"
        />
        <div class="flex items-center gap-1">
          <Button
            v-tooltip.top="'Add range'"
            text
            rounded
            severity="secondary"
            size="small"
            icon="fa fa-plus"
            @click="handleAddRange"
          />
          <Button
            v-tooltip.top="'Delete range'"
            text
            rounded
            severity="danger"
            size="small"
            icon="fa fa-circle-minus"
            :disabled="!rangeOptions || rangeOptions.length < 2"
            @click="handleDeleteRange"
          />
        </div>
      </div>
    </div>
    <!-- Named filter picker popup -->
    <div v-if="showFilterPicker && namedFilters && namedFilters.length > 0" class="border rounded bg-white shadow-md p-2 mb-1 flex flex-col gap-1 max-h-[120px] overflow-y-auto">
      <div
        v-for="f in namedFilters"
        :key="f.id"
        class="text-xs px-2 py-1 rounded cursor-pointer hover:bg-surface-100 flex items-center justify-between"
        @click="pickNamedFilter(f)"
      >
        <span class="font-medium">{{ f.name }}</span>
        <span class="text-surface-400 text-[10px]">{{ f.dimension }}</span>
      </div>
    </div>
    <div v-if="axis" class="flex items-center pt-2">
      <div class="text-sm flex items-center gap-1">
        <label>Direct Join</label>
        <ToggleSwitch v-model="currentDirectJoin" class="scale-75" />
      </div>

      <div class="text-sm ms-12 flex items-center gap-1">
        <label>Include Empty</label>
        <ToggleSwitch v-model="currentIncludeEmpty" class="scale-75" />
      </div>
    </div>
    <div class="relative flex-grow mt-1 border rounded px-1 py-1.5 bg-gray-50 overflow-auto">
      <GenericTreeList
        v-model="selectedDimensions"
        class="h-full"
        :label="(n: any) => getDimensionLabel(n as unknown as DimensionQuery, useDimensionRoles)"
        :selected="isSelected"
        :group="{ name: 'dimensions', put: ['dimensions'], pull: true }"
        :sort="true"
        hide-nested
        @select="emit('select', $event as unknown as DimensionQuery)"
      />
    </div>
  </div>
</template>
