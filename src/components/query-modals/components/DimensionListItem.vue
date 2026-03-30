<!-- <script setup lang="ts">
import { ref } from 'vue'

defineProps({
  dimension: {
    type: Dimension,
    default: false,
  },
})

const emit = defineEmits(['select'])
const itemRef = ref<HTMLElement | null>(null)

const selectItem = () => {
  if (itemRef.value) {
    emit('select', itemRef.value)
  }
}
</script>

<template>
  <ListItem
    ref="itemRef"
    class="list-item"
    :class="{ 'selected': selected }"
    @click="selectItem"
  >
    <slot />
  </ListItem>
</template>

<style scoped>
.list-item {
  @apply px-3 py-1.5 rounded-sm hover:bg-surface-100;
  cursor: pointer;
  user-select: none;
}

.list-item.selected {
  @apply bg-highlight hover:bg-highlight-emphasis;
}

</style> -->
