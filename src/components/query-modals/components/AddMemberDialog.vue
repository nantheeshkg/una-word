<script setup lang="ts">
import FormControl from '../../../components/common/FormControl.vue'
import { toRefs, watch, computed, ref } from 'vue'
import { useAuth } from '../../../auth/useAuth'
import { useForm } from 'vee-validate'
import * as yup from 'yup'
import { RELATIONSHIPS } from '../../../components/query-modals/components/constants'
import type { MemberProperty } from '../../../components/query-modals/components/models'

type RelationshipOption = typeof RELATIONSHIPS[number]
type RelationshipValue = RelationshipOption['value']

interface NamedFilterItem {
  id: string
  name: string
  dimension: string
  model: string
  relationship: string
  cellAddress: string
}

const props = defineProps<{
  title?: string
  relationships?: RelationshipOption[]
  namedFilters?: NamedFilterItem[]
  initialValues?: {
    propertyName?: MemberProperty | null
    propertyValue?: string | null
    relationship?: RelationshipValue | null
  }
}>()

const { relationships, initialValues, namedFilters } = toRefs(props)

const visible = defineModel('visible', { type: Boolean, default: false })

const relationshipOptions = computed<RelationshipOption[]>(() =>
  relationships?.value?.length ? relationships.value : RELATIONSHIPS,
)
const relationshipAllowedValues = computed<RelationshipValue[]>(
  () => relationshipOptions.value.map(o => o.value) as RelationshipValue[],
)

const schema = yup.object({
  propertyName: yup.mixed<MemberProperty>().oneOf(['key', 'name', 'tag']).required().label('By'),
  propertyValue: yup.string().required().label('Value'),
  relationship: yup
    .mixed<RelationshipValue>()
    .oneOf(relationshipAllowedValues.value)
    .required()
    .label('Relationship'),
})
type Schema = yup.InferType<typeof schema>

const { handleSubmit, resetForm, setValues, setFieldValue, meta, values } = useForm<Schema>({
  initialValues: {
    propertyName: (initialValues?.value?.propertyName as MemberProperty | undefined) ?? 'key',
    propertyValue: initialValues?.value?.propertyValue ?? '',
    relationship: (initialValues?.value?.relationship as RelationshipValue | undefined) ?? 'Self',
  },
  validationSchema: schema,
  validateOnMount: true,
})

// Track the selected named filter ID
const selectedFilterId = ref<string | null>(null)

// Local filters loaded from localStorage (primary) or prop (fallback)
const localFilters = ref<NamedFilterItem[]>([])

// Track property name reactively for showing/hiding filter dropdown
const currentPropertyName = ref<string>('key')

// Load filters — prefer the prop (already filtered by model by ModelQueryEditor)
// and only fall back to localStorage when the prop is empty/missing.
const loadFiltersFromStorage = () => {
  // Primary: use the prop (pre-filtered by the parent to match the grid's model)
  if (namedFilters?.value && namedFilters.value.length > 0) {
    localFilters.value = namedFilters.value
    console.log('[AddMemberDialog] Using', localFilters.value.length, 'filters from prop (model-filtered)')
    return
  }

  // Fallback: read from localStorage (unfiltered — only used when prop is empty)
  try {
    const auth = useAuth()
    const tenant = auth?.state?.session?.tenant || 'default'
    const filterStorageKey = `pivotxl_namedFilters_${tenant}`
    const stored = localStorage.getItem(filterStorageKey)
    if (stored) {
      localFilters.value = JSON.parse(stored)
      console.log('[AddMemberDialog] Loaded', localFilters.value.length, 'filters from localStorage (prop was empty)')
    }
  } catch (e) {
    console.warn('[AddMemberDialog] Failed to read filters from localStorage:', e)
  }
}

// Load on mount
loadFiltersFromStorage()

// Computed: is the user picking a named filter?
const isFilterMode = computed(() =>
  currentPropertyName.value === 'name'
  && localFilters.value.length > 0,
)

// Filter options for dropdown
const filterOptions = computed(() =>
  localFilters.value.map(f => ({
    label: `${f.name} (${f.dimension})`,
    value: f.name,
    filterId: f.id,
    relationship: f.relationship,
  })),
)

// When filter is selected from dropdown, also set the relationship
const onFilterSelect = (filterName: string) => {
  setFieldValue('propertyValue', filterName)
  const filter = filterOptions.value.find(f => f.value === filterName)
  if (filter) {
    selectedFilterId.value = filter.filterId
    // Auto-set the relationship from the filter
    if (filter.relationship) {
      setFieldValue('relationship', filter.relationship as RelationshipValue)
    }
  }
}

watch(visible, (v) => {
  if (v) {
    // Reload filters from localStorage each time dialog opens
    loadFiltersFromStorage()
    console.log('[AddMemberDialog] Opened. filters available:', localFilters.value.length)
    const propName = (initialValues?.value?.propertyName as MemberProperty | undefined) ?? 'key'
    currentPropertyName.value = propName
    setValues({
      propertyName: propName,
      propertyValue: initialValues?.value?.propertyValue ?? '',
      relationship: (initialValues?.value?.relationship as RelationshipValue | undefined) ?? 'Self',
    })
    selectedFilterId.value = null
  }
  else {
    resetForm()
    selectedFilterId.value = null
  }
})

// Keep currentPropertyName in sync with the form field
const onByChange = (val: string) => {
  currentPropertyName.value = val
  console.log('[AddMemberDialog] By changed to:', val, 'isFilterMode:', val === 'name' && localFilters.value.length > 0)
  if (val !== 'name') {
    selectedFilterId.value = null
  }
}

const emit = defineEmits<{
  confirm: [payload: { propertyName: MemberProperty, propertyValue: string, relationship: RelationshipValue, namedFilterId?: string }]
}>()

const handleClose = () => {
  visible.value = false
}

const handleConfirm = handleSubmit((values) => {
  const normalizedValue
    = values.propertyName === 'tag' && values.propertyValue && !values.propertyValue.startsWith('#')
      ? `#${values.propertyValue}`
      : values.propertyValue

  emit('confirm', {
    propertyName: values.propertyName,
    propertyValue: normalizedValue,
    relationship: values.relationship,
    ...(selectedFilterId.value ? { namedFilterId: selectedFilterId.value } : {}),
  })
  visible.value = false
})

const disabled = computed(() => !meta.value.valid)

const byOptions: { label: string, value: MemberProperty }[] = [
  { label: 'key', value: 'key' },
  { label: 'name', value: 'name' },
  { label: 'tag', value: 'tag' },
]
</script>

<template>
  <Dialog
    v-model:visible="visible"
    modal
    :header="title ?? 'Add member'"
    class="w-full max-w-[640px] flex flex-col"
  >
    <template #default>
      <div class="flex flex-wrap p-2 gap-4">
        <div class="min-w-32">
          <FormControl v-slot="{ fieldValue }" name="propertyName" label="By">
            <Select
              v-model="fieldValue.value" :options="byOptions" option-label="label"
              option-value="value" fluid
              @update:model-value="onByChange"
            />
          </FormControl>
        </div>

        <div class="flex-grow min-w-40">
          <!-- Show filter dropdown when "name" is selected and named filters exist -->
          <div v-show="isFilterMode">
            <FormControl v-slot="{ fieldValue }" name="propertyValue" label="Filter">
              <Select
                :model-value="fieldValue.value"
                :options="filterOptions"
                option-label="label"
                option-value="value"
                placeholder="Select a named filter"
                fluid
                @update:model-value="onFilterSelect"
              />
            </FormControl>
          </div>
          <!-- Otherwise show the normal FormulaEditor -->
          <div v-show="!isFilterMode">
            <FormulaEditor
              current-field-path="propertyValue"
              :label="(values?.propertyName ?? 'Value').toString()"
              :is-area="false"
              :use-regular-label="true"
              :has-icon="false"
              :excluded-groups="['Cell', 'Formula']"
              :extra-groups="['dashboard']"
            />
          </div>
        </div>

        <div class="min-w-60">
          <FormControl v-slot="{ fieldValue }" name="relationship" label="Relationship">
            <Select
              v-model="fieldValue.value" :options="relationshipOptions" option-label="label"
              option-value="value" fluid
            />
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
          Accept
        </Button>
      </div>
    </template>
  </Dialog>
</template>
