<script lang="ts" setup>
import type { DimensionQueryWithChildren } from '../../../components/query-modals/components/models'
import { cloneDeep } from 'lodash'
import { computed, ref, toRefs, watch, type PropType } from 'vue'
import GenericTreeList from './GenericTreeList.vue'
import { useFormContext } from 'vee-validate'
import type { ModelQueryContext } from '../../../components/query-modals/models'
import type { DimensionQuery } from '../../../apiclient/client'

const props = defineProps({
  hierarchies: {
    type: Array as PropType<DimensionQueryWithChildren[]>,
    default: () => [],
  },
})

const { values } = useFormContext<ModelQueryContext>()
const useDimensionRoles = computed(() => !!values.modelQuery.useDimensionRoles)

const { hierarchies } = toRefs(props)

const localHierarchies = ref<DimensionQueryWithChildren[]>([] as DimensionQueryWithChildren[])
watch(hierarchies, (newValue) => {
  localHierarchies.value = cloneDeep(newValue || [])
}, { immediate: true })

watch(localHierarchies, (newValue) => {
  if (JSON.stringify(newValue) !== JSON.stringify(localHierarchies.value)) {
    localHierarchies.value = newValue.sort((a, b) => {
      return (a.dimension || '').localeCompare(b.dimension || '')
    })
  }
}, { deep: true })

const getDimensionLabel = (dimension: DimensionQuery, useDimensionRoles: boolean) => {
  let label
  if (useDimensionRoles)
    label = dimension.dimensionRole!
  else if (dimension.hierarchy)
    label = dimension.hierarchy
  else
    label = dimension.dimension

  return label || '(deleted)'
}

</script>

<template>
  <GenericTreeList
    v-model="localHierarchies"
    class="h-full"
    :group="{ name: 'dimensions', put: ['dimensions'], pull: true }"
    children-key="children"
    expanded-key="expanded"
    :label="(dimension: any) => getDimensionLabel(dimension as unknown as DimensionQuery, useDimensionRoles)"
    :sort="false"
  />
</template>
