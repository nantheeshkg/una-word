<script setup lang="ts">
import { toRefs } from 'vue'

const props = defineProps({
  selected: {
    type: Boolean,
    default: false,
  },
  el: {
    type: Object,
    default: undefined,
  },
})

const { selected } = toRefs(props)
</script>

<template>
  <li
    class="list-item-node list-none px-2 py-1 rounded cursor-pointer text-sm select-none transition-colors"
    :class="{
      'text-primary-700 font-medium': selected,
    }"
  >
    <slot />
  </li>
</template>

<style scoped>
/* Only highlight on direct hover — not when hovering nested children */
.list-item-node:not(:has(.list-item-node:hover)):hover {
  background-color: var(--p-surface-100, #f1f5f9);
}

/* Selected state: lighter version of primary-100 (primary-50) */
.list-item-node.text-primary-700 {
  background-color: var(--p-primary-50, #fef7f5);
}

/* Selected item hover: primary-100 */
.list-item-node.text-primary-700:not(:has(.list-item-node:hover)):hover {
  background-color: var(--p-primary-100, #fadacf);
}
</style>

