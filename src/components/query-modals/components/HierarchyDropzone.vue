<script lang="ts" setup>
import type { ModelDto } from '../../../apiclient/client'
import HierarchyListItems from '../../../components/query-modals/components/HierarchyListItems.vue'
import type { DimensionQueryWithChildren } from '../../../components/query-modals/components/models'
import { initHierarchies } from '../../../components/query-modals/components/utilities'
import type { ModelQueryContext } from '../../../components/query-modals/models'
import { useDictionariesStore } from '../../../stores/dictionaries'
import { filter, map } from 'lodash'
import { useFormContext } from 'vee-validate'
import { computed, toRefs } from 'vue'

const props = defineProps({
  columnRangeIndex: {
    type: Number,
    required: true,
  },
  rowRangeIndex: {
    type: Number,
    required: true,
  },
})

const { values } = useFormContext<ModelQueryContext>()
const dictionaries = useDictionariesStore()
const { models, roles } = toRefs(dictionaries)
const { columnRangeIndex, rowRangeIndex } = toRefs(props)

const dimensionsInUse = computed(() => {
  const filterDimensions = map(values.modelQuery.filters, f => f)
  const columnDimensions = map(values.modelQuery.axes?.[0]?.ranges?.[columnRangeIndex.value]?.dimensions, d => d)
  const rowDimensions = map(values.modelQuery.axes?.[1]?.ranges?.[rowRangeIndex.value]?.dimensions, d => d)
  const dims = [
    ...filterDimensions,
    ...columnDimensions,
    ...rowDimensions,
  ]
  return dims
})

const useDimensionRoles = computed(() => !!values.modelQuery.useDimensionRoles)
const hierarchies = computed<DimensionQueryWithChildren[] | undefined>(() => {
  const allHierarchies = initHierarchies(
    useDimensionRoles.value,
    values.modelQuery.model,
    values.modelQuery.requestType,
    models.value as ModelDto[],
    roles.value,
  )

  const filteredHierarchies = filter(allHierarchies, h =>
    useDimensionRoles.value
      ? !dimensionsInUse.value.find(d => d.dimensionRole && d.dimensionRole === h.dimensionRole)
      : !dimensionsInUse.value.find(d => d.dimension && d.dimension === h.dimension),
  )
  return filteredHierarchies
})
</script>

<template>
  <div class="flex flex-col p-4 border rounded-lg gap-2">
    <div class="text-sm">
      Hierarchies
    </div>
    <div class="flex-grow">
      <div class="relative h-full">
        <div class=" absolute inset-0 overflow-y-auto">
          <HierarchyListItems :hierarchies="hierarchies" />
        </div>
      </div>
    </div>
  </div>
</template>
