<script setup lang="ts">
import {
  AiModelQueryHelperRequest,
  AiModelQueryHelperResponse,
  DimensionQuery,
  MatrixWidget,
  ModelDto,
  ModelQuery,
  SavedModelQuery,
  SpaceType,
  TimePerspective,
} from '../../../apiclient/client'
import { computed, ref, toRefs, watch } from 'vue'
import { cloneDeep, findIndex, range } from 'lodash'
import { migrateModelQueryToNewVersion } from '../../../views/dashboards/components/queries/dashboard-queries'
import { useForm } from 'vee-validate'
import MemberSelectionPane from './MemberSelectionPane.vue'
import HierarchyDropzone from './HierarchyDropzone.vue'
import DimensionDropzone from './DimensionDropzone.vue'
import type { ModelQueryContext } from '../../../components/query-modals/models'
import LoadingScreen from '../../../components/common/LoadingScreen.vue'
import DataExplorer from '../../../components/common/DataExplorer.vue'
import { VueMonacoEditor } from '@guolao/vue-monaco-editor'
import { generateQueryName } from '../../../views/dashboards/components/editors/matrix/components/queries/constants'
import { modelQuerySchema } from '../../../models/schemas/validationSchemas'
import { useModelQueriesStore } from '../../../stores/ModelQueriesStore'
import SaveAsDialog from './SaveAsDialog.vue'
import ModelQueryTopbar from '../../../components/query-modals/components/ModelQueryTopbar.vue'
import { AiService } from '../../../apiclient/services'
import { v4 } from 'uuid'
import { getTimePerspectiveDisplayValue } from '../../../components/query-modals/components/constants'


const MONACO_EDITOR_OPTIONS = {
  minimap: { enabled: false },
  wordWrap: 'on' as const,
  scrollBeyondLastLine: false,
  automaticLayout: true,
  scrollbar: {
    verticalScrollbarSize: 5,
    horizontalScrollbarSize: 5,
  },
  tabSize: 2,
  lineNumbers: 'on' as const,
  renderLineHighlight: 'all' as const,
}

const props = defineProps({
  initialModel: {
    type: Object as () => ModelDto | undefined,
    default: undefined,
  },
  disableRows: {
    type: Boolean,
    default: false,
  },
  namedFilters: {
    type: Array as () => { id: string; name: string; dimension: string; model: string; relationship: string; cellAddress: string }[],
    default: () => [],
  },
})

const { initialModel } = toRefs(props)
const visible = defineModel<boolean>('visible')

// Component should not mutate original refs outside of onSave event
const modelQueryOriginal = defineModel<ModelQuery>('modelQuery', {
  required: true,
  default: () => new ModelQuery(),
})

const { values, setValues } = useForm<ModelQueryContext>({
  initialValues: {
    modelQuery: cloneDeep(modelQueryOriginal.value),
  },
  keepValuesOnUnmount: true,
})

// Reinitialize form values when dialog is opened
watch(visible, (newVisible) => {
  if (newVisible) setValues({ modelQuery: cloneDeep(modelQueryOriginal.value) })
})

const advancedMode = ref(false)
const previewMode = ref(false)

// --- Centralized state sync helpers ---
const syncFormToJson = () => {
  jsonText.value = JSON.stringify({
    ...values,
    modelQuery: ModelQuery.fromJS(values.modelQuery).toJSON(),
  }, null, 2)
  jsonError.value = null
}

const syncJsonToForm = () => {
  try {
    const parsed = JSON.parse(jsonText.value)
    if (typeof parsed !== 'object' || parsed === null)
      throw new Error('Root must be an object.')
    if (!('modelQuery' in parsed))
      throw new Error('Missing "modelQuery" in the JSON.')
    if (typeof parsed.modelQuery !== 'object' || parsed.modelQuery === null)
      throw new Error('"modelQuery" must be an object.')

    setValues({ modelQuery: ModelQuery.fromJS(parsed.modelQuery) })
    jsonError.value = null
    return true
  }
  catch (e: any) {
    jsonError.value = e?.message || 'Invalid JSON'
    return false
  }
}

const handlePreviewToggle = () => {
  if (!previewMode.value) {
    // About to enter preview
    if (advancedMode.value) {
      if (syncJsonToForm()) previewMode.value = true
    }
    else {
      previewMode.value = true
    }
  }
  else {
    // Exiting preview
    previewMode.value = false
  }
}
const jsonText = ref<string>('')
const jsonError = ref<string | null>(null)
const columnRangeIndex = ref(0)
const rowRangeIndex = ref(0)

const { loadSavedModelQueries } = useModelQueriesStore()
const savedModelQueriesLoaded = ref(false)
const savedModelQueries = ref<SavedModelQuery[]>([])
const selectedSavedModelQuery = ref<SavedModelQuery | null>(null)
const saveAsVisible = ref(false)

watch(saveAsVisible, (visible) => {
  if (!visible)
    loadSaved()
})

watch(jsonText, (txt) => {
  try {
    JSON.parse(txt)
    jsonError.value = null
  }
  catch (e: any) {
    jsonError.value = e?.message || 'Invalid JSON'
  }
})

const handleAdvancedToggle = () => {
  if (!advancedMode.value) {
    syncFormToJson()
    advancedMode.value = true
  }
  else {
    // Going back to default editor, sync JSON to form
    if (syncJsonToForm()) {
      advancedMode.value = false
    }
  }
}

const activeRangeIndices = ref<{ [axis: number]: number }>({ 0: 0, 1: 0 })
const handleRangeChange = ({ axis, range }: { axis: number, range: number }) => {
  if (axis >= 0) activeRangeIndices.value[axis] = range
}

const saveModelQuery = () => {
  if (advancedMode.value) {
    if (!syncJsonToForm()) return
  }
  modelQueryOriginal.value = new ModelQuery(values.modelQuery)
  visible.value = false
}

const loadSaved = async () => {
  savedModelQueriesLoaded.value = false
  savedModelQueries.value = await loadSavedModelQueries()
  savedModelQueriesLoaded.value = true
}

// Helper to get time perspective display value with fallback
const getTimePerspectiveDisplay = (query: ModelQuery) => {
  return getTimePerspectiveDisplayValue(
    query.timePerspectiveString,
    query.timePerspective,
  ) || 'MTD'
}

// Reinitialize every time the dialog opens
watch(visible, async (newVisible) => {
  // Ignore if closing
  if (!newVisible) return

  loadSaved()

  const initialModelName = initialModel?.value?.model?.name
  const upgradedModelQuery = migrateModelQueryToNewVersion(modelQueryOriginal.value)

  setValues({
    modelQuery: cloneDeep({
      ...upgradedModelQuery,
      model: upgradedModelQuery.model || initialModelName,
      timePerspectiveString: getTimePerspectiveDisplay(upgradedModelQuery),
      timePerspective: upgradedModelQuery.timePerspective || TimePerspective.MTD,
    }),
  })
}, { immediate: true })

watch(selectedSavedModelQuery, (newValue) => {
  if (!newValue?.query) return

  const loadedInstance = new ModelQuery(JSON.parse(newValue.query))
  const migratedInstance = migrateModelQueryToNewVersion(loadedInstance)
  const normalizedPlain = ModelQuery.fromJS(migratedInstance).toJSON()

  const initialModelName = initialModel?.value?.model?.name

  setValues({
    modelQuery: {
      ...normalizedPlain,
      model: initialModelName || normalizedPlain.model,
      timePerspectiveString: getTimePerspectiveDisplay(normalizedPlain),
      timePerspective: normalizedPlain.timePerspective || TimePerspective.MTD,
    },
  })
}, { immediate: true })

const useDimensionRoles = computed(() => !!values.modelQuery.useDimensionRoles)

const modelQuery = computed(() => values.modelQuery)

/**
 * Only show named filters that belong to the same model as this grid.
 * Filters from other models are irrelevant and would confuse the user.
 */
const filteredNamedFilters = computed(() => {
  const currentModel = (modelQuery.value.model || '').trim().toLowerCase()
  if (!currentModel) return []  // no model selected yet → show nothing
  return props.namedFilters.filter(f => (f.model || '').trim().toLowerCase() === currentModel)
})
const requestType = computed(() => modelQuery.value.requestType)
const selectedDimension = ref<DimensionQuery | undefined>()
const selectedDimensionKey = computed(() => {
  if (!selectedDimension.value) return undefined

  const filterIndex = findIndex(modelQuery.value.filters, f =>
    useDimensionRoles.value
      ? f.dimensionRole === selectedDimension.value?.dimensionRole
      : f.dimension === selectedDimension.value?.dimension,
  )
  if (filterIndex !== -1) {
    return `modelQuery.filters.${filterIndex}`
  }

  const axes = modelQuery.value.axes || []
  for (let axisIndex = 0; axisIndex < axes.length; axisIndex++) {
    const ranges = axes[axisIndex].ranges || []
    const currentRangeIndex = activeRangeIndices.value[axisIndex] ?? 0
    const range = ranges[currentRangeIndex]
    if (!range) continue

    const dimensionIndex = findIndex(range.dimensions, d =>
      useDimensionRoles.value
        ? d.dimensionRole === selectedDimension.value?.dimensionRole
        : d.dimension === selectedDimension.value?.dimension,
    )
    if (dimensionIndex !== -1) {
      return `modelQuery.axes.${axisIndex}.ranges.${currentRangeIndex}.dimensions.${dimensionIndex}`
    }
  }

  return undefined
})

const handleSelectDimension = (dimension: DimensionQuery | undefined) => {
  selectedDimension.value = dimension
}

const dashboardItem = computed(() => {
  const queryName = generateQueryName()
  const columnRangesSelector = range(modelQuery.value.axes?.[0]?.ranges?.length ?? 0)
  const rowRangesSelector = range(modelQuery.value.axes?.[1]?.ranges?.length ?? 0)
  return new MatrixWidget({
    i: v4(),
    x: 0,
    y: 0,
    w: 0,
    h: 0,
    static: false,
    name: 'New Matrix',
    metadata: {
      config: {
        queries: [{
          name: queryName,
          modelQuery: modelQuerySchema.cast(modelQuery.value),
        }],
        spaces: [{
          name: 'Dataset',
          type: SpaceType.Dataset,
          querySelector: {
            name: queryName,
            columnRanges: columnRangesSelector,
            rowRanges: rowRangesSelector,
          },
        }],
      },
    },
  })
})

const isBusy = ref(false)
const userMessage = ref('')
const durationMs = ref<number | null>(null)

function onEnter(event: KeyboardEvent) {
  if (event.key === 'Enter' && !event.shiftKey) {
    event.preventDefault()
    SendMessage()
  }
}

const botResponse = ref(new AiModelQueryHelperResponse())
async function SendMessage() {
  if (isBusy.value)
    return

  isBusy.value = true
  botResponse.value.response = userMessage.value
  durationMs.value = null

  const request = new AiModelQueryHelperRequest()
  request.userMessage = userMessage.value
  const jsonQuery = JSON.parse(jsonText.value)
  const query = new ModelQuery()
  query.init(jsonQuery.modelQuery)
  request.currentQuery = query
  request.conversationId = botResponse.value.conversationId
  userMessage.value = ''

  const startTime = performance.now()
  try {
    botResponse.value = await AiService.aiModelQueryHelper(request)
  }
  catch {
    botResponse.value.response = 'An error occurred while processing your request.'
  }
  finally {
    const endTime = performance.now()
    durationMs.value = Math.round(endTime - startTime)
    isBusy.value = false
  }
  if (botResponse.value.query) {
    jsonQuery.modelQuery = botResponse.value.query
    jsonText.value = JSON.stringify(jsonQuery, null, 2)
  }
}

</script>

<template>
  <Dialog
    ref="dialog"
    v-model:visible="visible"
    :style="{ width: '100vw', height: '100vh', maxWidth: '100vw', maxHeight: '100vh', margin: '0', top: '0', left: '0', borderRadius: '0' }"
    modal
    :header="'Model Query Editor'"
    content-class="flex-grow relative"
    v-on="$attrs"
  >
    <template #default>
      <div class="flex w-full h-full gap-2">
        <template v-if="previewMode">
          <div class="absolute inset-0 flex flex-col overflow-y-auto rounded-lg p-2">
            <DataExplorer
              :model-query="modelQuery"
              :dashboard-item="dashboardItem"
            />
          </div>
        </template>
        <template v-if="advancedMode && !previewMode">
          <div class="flex h-full flex-grow gap-2">
            <div class="flex h-full flex-grow flex-col gap-4">
              <div class="flex-grow min-h-[300px] overflow-hidden">
                <VueMonacoEditor
                  v-model:value="jsonText"
                  class-name="border rounded-lg overflow-hidden"
                  theme="vs"
                  language="json"
                  :options="MONACO_EDITOR_OPTIONS"
                  class="h-full w-full"
                />
              </div>
              <Message
                v-if="jsonError"
                severity="error"
              >
                {{ jsonError }}
              </Message>
            </div>
            <div class="flex flex-col min-w-[400px] max-w-[40%] border rounded-lg p-4">
              <h3 class="text-lg font-semibold mb-2">
                AI Help
              </h3>
              <LoadingScreen :loading="isBusy">
                <div v-if="botResponse" class="min-h-[5vh] p-2 max-h-[80%] overflow-y-auto whitespace-pre-wrap">
                  <span v-if="botResponse.response" class="font-bold">Response:</span>
                  <pre v-if="botResponse.response" class="bg-gray-50 rounded p-2 whitespace-pre-wrap font-mono text-sm mb-2">{{ botResponse.response }}</pre>

                  <div v-if="durationMs" class="mt-4 float-left italic text-sm text-gray-500">
                    {{ (durationMs/1000)?.toFixed(1) }} s
                  </div>
                </div>
              </LoadingScreen>
              <IconField class="flex-grow">
                <Textarea
                  v-model="userMessage" rows="1"
                  class="pr-10 mt-2 max-h-[20vh]"
                  auto-resize fluid placeholder="Your message"
                  @keydown.enter="onEnter($event)"
                />
                <InputIcon class="pi pi-send cursor-pointer" :class="{'opacity-50': isBusy}" @click="SendMessage" />
              </IconField>
            </div>
          </div>
        </template>
        <div v-show="!previewMode && !advancedMode" class="flex w-full h-full gap-2">
          <!-- <div class="bg-black w-[400px] h-full text-primary-300 whitespace-pre z-50 overflow-y-scroll rounded-lg p-2 text-sm">
            {{ JSON.stringify(values, null, 2) }}
          </div> -->
          <div class="w-full h-full flex flex-col">
            <div class="flex-grow relative">
              <!-- Don't unmount component or FormControl fields will reset -->
              <div class="absolute inset-0 overflow-y-auto rounded-lg gap-2 flex flex-col">
                <ModelQueryTopbar
                  v-model:row-range-index="rowRangeIndex"
                  v-model:column-range-index="columnRangeIndex"
                />
                <div class="gap-2 p-0 grid grid-cols-4 flex-grow">
                  <HierarchyDropzone
                    :row-range-index="rowRangeIndex"
                    :column-range-index="columnRangeIndex"
                  />
                  <div class="h-full flex flex-col gap-2">
                    <DimensionDropzone
                      class="h-1/3"
                      label="Filters"
                      name="modelQuery.filters"
                      :selected-dimension="selectedDimension"
                      :named-filters="filteredNamedFilters"
                      @select="handleSelectDimension"
                    />
                    <DimensionDropzone
                      v-model:range-index="columnRangeIndex"
                      axis
                      class="h-1/3"
                      label="Columns/Category"
                      name="modelQuery.axes[0].ranges"
                      :selected-dimension="selectedDimension"
                      @select="handleSelectDimension"
                      @range-change="handleRangeChange"
                    />
                    <DimensionDropzone
                      v-if="!disableRows"
                      v-model:range-index="rowRangeIndex"
                      axis
                      class="h-1/3"
                      label="Rows/Secondary"
                      name="modelQuery.axes[1].ranges"
                      :selected-dimension="selectedDimension"
                      @select="handleSelectDimension"
                      @range-change="handleRangeChange"
                    />
                  </div>
                  <div class="col-span-2">
                    <MemberSelectionPane
                      v-if="requestType !== undefined && selectedDimensionKey"
                      mode="model"
                      :selected-dimension-key="selectedDimensionKey"
                      :named-filters="filteredNamedFilters"
                    />
                    <div v-else class=" h-full w-full flex items-center justify-center p-4 bg-surface-50 rounded-lg">
                      <div v-if="requestType === undefined">
                        Select a data type
                      </div>
                      <div v-else-if="!selectedDimensionKey">
                        Select a dimension
                      </div>
                    </div>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
    </template>
    <template #footer>
      <div class="flex justify-between items-center gap-2 w-full">
        <div class="flex gap-2">
          <Button
            v-if="!previewMode"
            type="button"
            :label="advancedMode ? 'Editor' : 'Advanced'"
            icon="pi pi-pen-to-square"
            severity="secondary"
            size="small"
            @click="handleAdvancedToggle"
          />
          <Button
            type="button"
            :label="previewMode ? 'Close Preview' : 'Preview'"
            :icon="previewMode ? 'pi pi-eye-slash' : 'pi pi-eye'"
            severity="secondary"
            size="small"
            @click="handlePreviewToggle"
          />
          <Select
            v-if="!previewMode && !advancedMode"
            v-model="selectedSavedModelQuery"
            size="small"
            placeholder="Predefined Model Queries"
            :loading="!savedModelQueriesLoaded"
            class="w-64"
            :options="savedModelQueries"
            option-label="name"
          />
          <Button
            v-if="!previewMode && !advancedMode"
            icon="pi pi-save"
            type="button"
            label="Save"
            severity="secondary"
            size="small"
            @click="saveAsVisible = true"
          />
          <SaveAsDialog
            v-model:visible="saveAsVisible"
          />
        </div>
        <div class="flex gap-2">
          <Button
            v-if="!previewMode"
            type="button"
            label="Cancel"
            severity="secondary"
            size="small"
            @click="visible = false"
          />
          <Button
            v-if="!previewMode"
            type="button"
            label="OK"
            size="small"
            @click="saveModelQuery()"
          />
        </div>
      </div>
    </template>
  </Dialog>
</template>
