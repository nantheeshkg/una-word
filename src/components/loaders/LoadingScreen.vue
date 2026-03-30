<script setup lang="ts">
import LoadingSpinner from '../../components/loaders/LoadingSpinner.vue'
import { computed, ref, toRefs, watch, type PropType, onMounted } from 'vue'

const props = defineProps({
  loading: {
    type: Boolean,
    required: true,
  },
  strict: {
    type: Boolean,
    default: false,
  },
  error: {
    type: Object as PropType<{ title?: string; description?: string; severity?: string } | undefined>,
    default: undefined,
  },
  errorAction: {
    type: Object as PropType<{ label: string, action: () => void } | undefined>,
    default: undefined,
  },
  displayTime: {
    type: Boolean,
    default: false,
  },
})

const { loading, strict, errorAction } = toRefs(props)
const initialLoad = ref(true)
const showContent = ref(false)
const startTime = ref<number | null>(null)
const elapsed = ref<string>('')

onMounted(() => {
  if (loading.value) {
    startTime.value = performance.now()
    elapsed.value = '00:00'
  }
})

watch(loading, (isLoading) => {
  if (!isLoading) {
    showContent.value = true
    startTime.value = null
  }
  else {
    startTime.value = performance.now()
    elapsed.value = '00:00'
  }

  initialLoad.value = false
}, { immediate: true })

const onTick = () => {
  if (startTime.value) {
    const seconds = (performance.now() - startTime.value) / 1000
    const minutes = Math.floor(seconds / 60)
    const secs = seconds % 60
    elapsed.value = `${minutes.toString().padStart(2, '0')}:${secs.toFixed(0).padStart(2, '0')}`
  }
}

setInterval(() => {
  onTick()
}, 1000)

const handleAction = () => {
  if (errorAction?.value?.action)
    errorAction.value.action()
  else
    window.location.reload()
}

const show = computed(() => strict.value ? !loading.value : showContent.value)

</script>

<template>
  <Transition name="fade" mode="out-in" appear>
    <div
      v-if="error"
      key="error"
      class="h-full"
    >
      <div class="mx-auto py-8 max-w-sm">
        <Message
          :severity="error.severity === 'error' ? 'error' : error.severity === 'warn' ? 'warn' : 'info'"
          :closable="false"
        >
          <template #default>
            <div>
              <strong v-if="error.title">{{ error.title }}</strong>
              <p v-if="error.description" class="mt-1">{{ error.description }}</p>
            </div>
          </template>
        </Message>
        <Button
          class="w-full mt-4"
          :label="errorAction?.label || 'Refresh'"
          size="small"
          @click="handleAction"
        />
      </div>
    </div>
    <div
      v-else-if="show"
      key="content"
      class="h-full relative"
    >
      <div
        class="h-full"
        :class="{ 'opacity-50': loading }"
      >
        <slot />
      </div>
      <div
        v-if="loading"
        class="absolute inset-0 flex items-center justify-center"
      >
        <LoadingSpinner />
        <div v-if="displayTime" class="mt-4">
          {{ elapsed }} s
        </div>
      </div>
    </div>
    <div
      v-else key="loader"
      class="flex items-center justify-center min-h-[100px] relative"
    >
      <slot name="loader">
        <LoadingSpinner />
        <div v-if="displayTime" class="mt-4">
          {{ elapsed }} s
        </div>
      </slot>
    </div>
  </Transition>
</template>


