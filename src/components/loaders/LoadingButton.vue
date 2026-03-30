<script setup lang="ts">

defineProps({
  split: {
    type: Boolean,
    default: false,
  },
  loading: {
    type: Boolean,
    default: false,
  },
  disabled: {
    type: Boolean,
    default: false,
  },
})
</script>

<template>
  <Button
    :disabled="disabled || loading"
  >
    <span :class="loading && 'invisible'"><slot /></span>
    <div v-if="loading" class="absolute inset-0 flex items-center justify-center">
      <div class="pi pi-spin pi-spinner" />
    </div>
  </Button>
</template>
