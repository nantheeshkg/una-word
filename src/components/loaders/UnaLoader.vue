<script setup lang="ts">
/**
 * UnaLoader — matches Una's native loading screen:
 * compact logo centered with an animated horizontal progress bar beneath.
 */
import UnaLogo from '../UnaLogo.vue'

defineProps<{
  message?: string
}>()
</script>

<template>
  <div class="flex items-center justify-center h-full w-full">
    <div class="flex flex-col items-center gap-3 w-full max-w-[160px]">
      <!-- Una Logo (compact) -->
      <UnaLogo class="w-[80px] h-auto" />

      <!-- Horizontal indeterminate progress bar -->
      <div class="una-loader-track">
        <div class="una-loader-bar" />
      </div>

      <!-- Optional message -->
      <p v-if="message" class="text-[11px] text-surface-500 font-medium m-0 text-center">
        {{ message }}
      </p>
    </div>
  </div>
</template>

<style scoped>
.una-loader-track {
  width: 100%;
  height: 2px;
  background: #e8e8ef;
  border-radius: 2px;
  overflow: hidden;
  position: relative;
}

.una-loader-bar {
  position: absolute;
  top: 0;
  left: 0;
  height: 100%;
  width: 40%;
  background: #eb6535;
  border-radius: 2px;
  animation: una-indeterminate 1.4s ease-in-out infinite;
}

@keyframes una-indeterminate {
  0% {
    left: -40%;
    width: 40%;
  }
  50% {
    left: 30%;
    width: 50%;
  }
  100% {
    left: 100%;
    width: 40%;
  }
}
</style>
