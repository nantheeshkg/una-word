<script setup lang="ts">
import { toRefs } from 'vue'

const props = defineProps({
  currentFieldPath: {
    type: String,
    default: '',
  },
  label: {
    type: String,
    default: 'Value',
  },
})
const { currentFieldPath } = toRefs(props)
</script>

<template>
  <div class="flex flex-col gap-1">
    <InputText :placeholder="label" fluid />
  </div>
</template>
