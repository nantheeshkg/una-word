<script setup lang="ts">
import type { TreeNode } from 'primevue/treenode'
import GenericTreeList from './GenericTreeList.vue'
import { computed, type PropType } from 'vue'
import { QueryMemberSet } from '../../../apiclient/client'
import { v4 } from 'uuid'
import { useFormContext } from 'vee-validate'
import type { ModelQueryContext, DimensionQueryContext } from '../models'

defineProps({
  onDoubleClickHandler: {
    type: Function as PropType<(data: any) => void>,
    default: undefined,
  },
  onEndHandler: {
    type: Function as PropType<(data: any) => void>,
    default: undefined,
  },
})

const nodes = defineModel<TreeNode[]>('nodes', { required: true, default: [] })
const searchByCaption = defineModel<boolean>('searchByCaption', { default: false })
const formContext = useFormContext<ModelQueryContext | DimensionQueryContext>()
const useDimensionRoles = computed(() => !!formContext?.values.modelQuery.useDimensionRoles)

const mapDimensionMember = (item: TreeNode): QueryMemberSet => {
  const mapped = new QueryMemberSet({
    id: v4(),
    key: useDimensionRoles.value ? undefined : item?.key,
    name: useDimensionRoles.value ? item?.label : undefined,
    type: 'Member',
    relationship: 'Self',
  })
  return mapped
}

</script>

<template>
  <GenericTreeList
    v-model="nodes"
    class="min-h-full"
    :group="{ name: 'members', pull: 'clone', put: false }"
    :label="(n: any) => (searchByCaption ? n.data?.caption : n.data?.name) || n.label"
    :sort="false"
    :on-double-click-handler="onDoubleClickHandler"
    :on-end-handler="onEndHandler"
    :clone-handler="mapDimensionMember"
    @dblclick="onDoubleClickHandler"
  />
</template>
