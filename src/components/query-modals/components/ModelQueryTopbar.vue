<script setup lang="ts">
import { DimensionQuery, DimensionType, ModelQuery, RequestType } from '../../../apiclient/client'
import { REQUEST_TYPES, TIME_PERSPECTIVES } from '../../../components/query-modals/components/constants'
import type { ModelQueryContext } from '../../../components/query-modals/models'
import { useDictionariesStore } from '../../../stores/dictionaries'
import { map } from 'lodash'
import { useConfirm } from 'primevue'
import { useFormContext } from 'vee-validate'
import { useI18n } from 'vue-i18n'
import { computed, nextTick, ref, toRefs, watch } from 'vue'

const columnRangeIndex = defineModel<number>('columnRangeIndex', { default: 0 })
const rowRangeIndex = defineModel<number>('rowRangeIndex', { default: 0 })

const dictionaries = useDictionariesStore()
const { models } = toRefs(dictionaries)
const { values, setValues } = useFormContext<ModelQueryContext>()
const { t } = useI18n()

const modelsOptions = computed(() => [
  {
    label: '(default)',
    value: null,
  },
  ...map(models.value, m => ({
    label: m.model.name,
    value: m.model.name,
  })),
])

const confirm = useConfirm()

const useDimensionRoles = computed(() => !!values.modelQuery.useDimensionRoles)
const requestType = computed(() => values.modelQuery.requestType)
const checkLIDDisabled = computed(() => requestType.value !== RequestType.Metrics)
const selectedModelHasStagingDimension = computed(() => {
  if (useDimensionRoles.value) return true

  const modelName = values.modelQuery?.model
  const selectedModel
    = models.value?.find(m => m.model?.name === modelName)
      ?? models.value?.find(m => m.model?.defaultModel)

  return !!selectedModel?.modelDimensions?.some(
    d => d.dimension?.type === DimensionType.Stage,
  )
})

const METRICS_ONLY_OPTIONS = computed(() => {
  const metrics = REQUEST_TYPES.find(o => o.value === RequestType.Metrics)
  return metrics ? [metrics] : []
})

const requestTypeOptions = computed(() => {
  return selectedModelHasStagingDimension.value ? REQUEST_TYPES : METRICS_ONLY_OPTIONS.value
})

watch(requestType, (newVal) => {
  console.log('TODO: VALIDATE DIMENSION/MEMBERS FOR REQUEST TYPE', newVal)
}, { immediate: true })

// Create temporary state to intercept change event to show dialog
const useDimensionRolesRef = ref(useDimensionRoles.value)
watch(useDimensionRoles, (newVal) => {
  useDimensionRolesRef.value = newVal
})

const selectedModel = computed(() => values.modelQuery?.model)
const selectedModelRef = ref(selectedModel.value)
watch(selectedModel, (newVal) => {
  selectedModelRef.value = newVal
}, { immediate: true })

const emit = defineEmits<{
  (e: 'select', dimension: DimensionQuery | undefined): void
}>()

const onUseDimensionRolesChange = () => {
  nextTick(() => {
    useDimensionRolesRef.value = useDimensionRoles.value
  })

  confirm.require({
    message: t('components.query-modals.reset-model-query-confirm'),
    header: t('common.confirmation'),
    icon: 'pi pi-info-circle',
    acceptProps: {
      label: t('common.continue'),
      severity: 'primary',
    },
    rejectProps: {
      label: t('common.cancel'),
      severity: 'secondary',
    },
    accept: () => {
      columnRangeIndex.value = 0
      rowRangeIndex.value = 0
      const modelQuery = new ModelQuery({
        ...values.modelQuery,
        model: undefined,
        filters: [],
        useDimensionRoles: !useDimensionRoles.value,
        axes: [{ ranges: [{ dimensions: [] }] }, { ranges: [{ dimensions: [] }] }],
      })
      setValues({ modelQuery })
      emit('select', undefined)
    },
  })
}

const onModelChange = () => {
  const newValue = selectedModelRef.value
  nextTick(() => {
    selectedModelRef.value = selectedModel.value
  })

  confirm.require({
    message: t('components.query-modals.reset-model-query-confirm'),
    header: t('common.confirmation'),
    icon: 'pi pi-info-circle',
    acceptProps: { label: t('common.continue'), severity: 'primary' },
    rejectProps: { label: t('common.cancel'), severity: 'secondary' },
    accept: () => {
      columnRangeIndex.value = 0
      rowRangeIndex.value = 0
      const modelQuery = new ModelQuery({
        ...values.modelQuery,
        model: newValue,
        requestType: !selectedModelHasStagingDimension.value ? RequestType.Metrics : values.modelQuery.requestType,
        filters: [],
        axes: [{ ranges: [{ dimensions: [] }] }, { ranges: [{ dimensions: [] }] }],
      })
      setValues({ modelQuery })
      emit('select', undefined)
    },
  })
}

</script>

<template>
  <div class="p-2 flex flex-wrap gap-4 items-center">
    <div>
      <div class="flex gap-2">
        <label
          for="useDimensionRoles"
          class="select-none cursor-pointer"
        >
          {{ $t('components.query-modals.use-dimension-roles') }}
        </label>
        <ToggleSwitch
          v-model="useDimensionRolesRef"
          input-id="useDimensionRoles"
          @change="onUseDimensionRolesChange"
        />
      </div>
    </div>
    <div>
      <FormControl
        name="modelQuery.model"
        :label="$t('components.query-modals.model')"
      >
        <Select
          v-model="selectedModelRef"
          class="min-w-36"
          :options="modelsOptions"
          option-label="label"
          option-value="value"
          placeholder="(default)"
          :disabled="useDimensionRoles"
          required
          @change="onModelChange"
        />
      </FormControl>
    </div>
    <div>
      <FormControl
        v-slot="{ fieldValue }"
        name="modelQuery.requestType"
        :label="$t('components.query-modals.data-type')"
      >
        <Select
          v-model="fieldValue.value"
          fluid
          class="min-w-36" 
          :options="requestTypeOptions"
          option-label="label"
          option-value="value"
          required
        />
      </FormControl>
    </div>
    <div>
      <FormControl
        v-slot="{ fieldValue }"
        name="modelQuery.timePerspectiveString"
        :label="$t('common.time')"
      >
        <Select
          v-model="fieldValue.value"
          fluid
          class="min-w-24"
          :options="TIME_PERSPECTIVES"
          option-label="label"
          option-value="value"
          required
          editable
        />
      </FormControl>
    </div>
    <div class="flex">
      <div
        :class="{'hidden': checkLIDDisabled}"
      >
        <FormControl
          v-slot="{ fieldValue }"
          name="modelQuery.checkLID"
        >
          <div class="flex gap-2 items-center">
            <label class="select-none cursor-pointer">{{ $t('components.query-modals.check-lid') }}</label>
            <ToggleSwitch
              v-model="fieldValue.value"
            />
          </div>
        </FormControl>
      </div>
    </div>
  </div>
</template>
