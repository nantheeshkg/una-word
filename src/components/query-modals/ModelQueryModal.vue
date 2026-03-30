<script setup lang="ts">
import { ModelQuery, type ModelDto } from '../../apiclient/client'
import ModelQueryEditor from './components/ModelQueryEditor.vue'

defineProps({
  selectedModel: {
    type: Object as () => ModelDto | undefined,
    default: undefined,
  },
  disableRows: {
    type: Boolean,
    default: false,
  },
  namedFilters: {
    type: Array as () => { id: string; name: string; dimension: string; model: string; relationship: string }[],
    default: () => [],
  },
})

const visible = defineModel<boolean>('visible')
const modelQuery = defineModel<ModelQuery>('modelQuery', {
  required: true,
  default: () => new ModelQuery(),
})

</script>

<template>
  <ModelQueryEditor
    v-model:visible="visible"
    v-model:model-query="modelQuery"
    :disable-rows="disableRows"
    :initial-model="selectedModel"
    :named-filters="namedFilters"
  />
</template>
