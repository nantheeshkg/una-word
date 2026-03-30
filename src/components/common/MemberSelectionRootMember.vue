<script setup lang="ts">
import type { DimensionQuery } from '../../apiclient/client'
import { toRefs } from 'vue'

const filteredRoot = defineModel<boolean>('filteredRoot', { default: false })
const dimension = defineModel<DimensionQuery>('dimension')

const props = defineProps({
  // Additional props can be added as needed
})
</script>

<template>
  <div class="flex items-center gap-2 p-2 bg-surface-50 rounded border text-sm">
    <div class="flex items-center gap-1">
      <ToggleSwitch v-model="filteredRoot" />
      <span>Custom Root Member</span>
    </div>
    <template v-if="filteredRoot && dimension">
      <InputText
        v-model="dimension.rootMemberName"
        placeholder="Root member name"
        size="small"
        class="flex-grow"
      />
    </template>
  </div>
</template>
