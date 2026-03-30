<script setup lang="ts">
import FormControl from '../../../components/common/FormControl.vue'
import { toRefs, watch, computed } from 'vue'
import { useForm } from 'vee-validate'
import * as yup from 'yup'

type FilterOp = '=' | '<' | '>' | '<=' | '>=' | '<>'

const props = defineProps<{
  properties: string[]
  initialValues?: {
    filterProperty?: string | null
    filterOp?: FilterOp | null
    filterValue?: string | null
  }
  title?: string
}>()

const { properties, initialValues } = toRefs(props)

const visible = defineModel('visible', {
  type: Boolean,
  default: false,
})

const schema = yup.object({
  filterProperty: yup.string().required().label('Property'),
  filterOp: yup
    .mixed<FilterOp>()
    .oneOf(['=', '<', '>', '<=', '>=', '<>'])
    .required()
    .label('Operation'),
  filterValue: yup.string().required().label('Value'),
})
type Schema = yup.InferType<typeof schema>

const { handleSubmit, resetForm, setValues, meta } = useForm<Schema>({
  initialValues: {
    filterProperty: initialValues?.value?.filterProperty ?? undefined,
    filterOp: (initialValues?.value?.filterOp as FilterOp | undefined) ?? undefined,
    filterValue: initialValues?.value?.filterValue ?? undefined,
  },
  validationSchema: schema,
  validateOnMount: true,
})

watch(visible, (v) => {
  if (v) {
    setValues({
      filterProperty: initialValues?.value?.filterProperty ?? undefined,
      filterOp: (initialValues?.value?.filterOp as FilterOp | undefined) ?? undefined,
      filterValue: initialValues?.value?.filterValue ?? undefined,
    })
  }
  else {
    resetForm()
  }
})

const ops: { label: string, value: FilterOp }[] = [
  { label: '=', value: '=' },
  { label: '<', value: '<' },
  { label: '>', value: '>' },
  { label: '<=', value: '<=' },
  { label: '>=', value: '>=' },
  { label: '<>', value: '<>' },
]

const handleClose = () => {
  visible.value = false
}

const emit = defineEmits<{
  confirm: [payload: { filterProperty: string, filterOp: FilterOp, filterValue: string }]
}>()

const handleConfirm = handleSubmit((values) => {
  emit('confirm', {
    filterProperty: values.filterProperty,
    filterOp: values.filterOp,
    filterValue: values.filterValue,
  })
  visible.value = false
})

const disabled = computed(() => !meta.value.valid)
</script>

<template>
  <Dialog
    v-model:visible="visible"
    modal
    :header="title ?? 'Filter Editor'"
    class="w-full max-w-[640px] flex flex-col"
  >
    <template #default>
      <div class="flex flex-col gap-3 pb-6 pt-2">
        <div class="flex gap-3 items-stretch">
          <FormControl v-slot="{ fieldValue }" name="filterProperty" label="Property" class="flex-1 min-w-[120px]">
            <Select
              v-model="fieldValue.value"
              :options="properties"
              fluid
              editable
              placeholder=" "
            />
          </FormControl>

          <FormControl
            v-slot="{ fieldValue }" name="filterOp" label="Operation"
            class="flex-1 min-w-[120px]"
          >
            <Select
              v-model="fieldValue.value"
              :options="ops"
              option-label="label"
              option-value="value"
              fluid
              placeholder=" "
              :style="{ minHeight: '2.5rem' }"
            />
          </FormControl>

          <FormControl
            v-slot="{ fieldValue }" name="filterValue" label="Value"
            class="flex-1 min-w-[120px]"
          >
            <InputText v-model="fieldValue.value" fluid placeholder=" " />
          </FormControl>
        </div>
      </div>
    </template>

    <template #footer>
      <div class="flex justify-end gap-2">
        <Button severity="secondary" size="small" @click="handleClose">
          Cancel
        </Button>
        <Button
          size="small" type="submit" :disabled="disabled"
          @click="handleConfirm"
        >
          Ok
        </Button>
      </div>
    </template>
  </Dialog>
</template>
