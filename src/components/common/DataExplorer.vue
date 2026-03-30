<script setup lang="ts">
defineProps({
  modelQuery: {
    type: Object,
    default: undefined,
  },
  dashboardItem: {
    type: Object,
    default: undefined,
  },
})
</script>

<template>
  <div class="flex items-center justify-center p-8 text-surface-500 text-sm">
    <i class="pi pi-table mr-2"></i>
    Data preview will be available here.
  </div>
</template>
