<script setup lang="ts">
import LoadingScreen from '../../components/loaders/LoadingScreen.vue'

defineProps({
  loading: {
    type: Boolean,
    default: false,
  },
})
</script>

<template>
  <LoadingScreen :loading="loading">
    <slot />
  </LoadingScreen>
</template>
