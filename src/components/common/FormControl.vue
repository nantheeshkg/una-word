<script setup lang="ts">
import { useField } from 'vee-validate'
import { computed, toRefs } from 'vue'

const props = defineProps({
  name: {
    type: String,
    required: true,
  },
  label: {
    type: String,
    default: undefined,
  },
})

const { name } = toRefs(props)

const fieldName = computed(() => name.value)
// Keep as a single object so individual Refs (field.value, field.errorMessage)
// are NOT auto-unwrapped by Vue's <script setup> template compiler.
// Consumers expect fieldValue to be a Ref (they access .value on it).
const field = useField(fieldName)
</script>

<template>
  <div class="flex flex-col gap-1">
    <FloatLabel v-if="label" variant="on">
      <slot :field-value="field.value" :error="field.errorMessage.value">
        <!-- Default slot content rendered by parent -->
      </slot>
      <label class="font-semibold capitalize select-none">
        {{ label }}
      </label>
    </FloatLabel>
    <slot v-else :field-value="field.value" :error="field.errorMessage.value">
      <!-- Default slot content rendered by parent -->
    </slot>
    <small v-if="field.errorMessage.value" class="text-red-500 text-xs">
      {{ field.errorMessage.value }}
    </small>
  </div>
</template>
