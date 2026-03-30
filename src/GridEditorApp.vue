<script setup lang="ts">
import { ref, watch, onMounted, computed } from 'vue'
import { ModelQuery } from './apiclient/client'
import ModelQueryModal from './components/query-modals/ModelQueryModal.vue'
import { sanitizeModelQuery } from './utils/queryUtils'
import { useAuth } from './auth/useAuth'
import { useDictionariesStore } from './stores/dictionaries'

declare const Office: any

const dictStore = useDictionariesStore()

const auth = useAuth()
const ready = ref(false)
const showQueryEditor = ref(false)
const gridName = ref('New Matrix')
const originalGridName = ref('')

const modelQuery = ref(new ModelQuery({
  requestType: undefined,
  useDimensionRoles: false,
  checkLID: false,
  axes: [
    { ranges: [{ dimensions: [], directJoin: false, includeEmpty: false }] },
    { ranges: [{ dimensions: [], directJoin: false, includeEmpty: false }] },
  ],
  filters: [],
}))

const namedFilters = ref<{ id: string; name: string; dimension: string; model: string; relationship: string; cellAddress: string }[]>([])

const insertRows = computed({
  get: () => (modelQuery.value as any).insertRows ?? true,
  set: (val: boolean) => { (modelQuery.value as any).insertRows = val }
})

const insertColumns = computed({
  get: () => (modelQuery.value as any).insertColumns ?? true,
  set: (val: boolean) => { (modelQuery.value as any).insertColumns = val }
})

const deleteRows = computed({
  get: () => (modelQuery.value as any).deleteRows ?? true,
  set: (val: boolean) => { (modelQuery.value as any).deleteRows = val }
})

const deleteColumns = computed({
  get: () => (modelQuery.value as any).deleteColumns ?? true,
  set: (val: boolean) => { (modelQuery.value as any).deleteColumns = val }
})

const allowRetrieve = computed({
  get: () => (modelQuery.value as any).allowRetrieve ?? true,
  set: (val: boolean) => { (modelQuery.value as any).allowRetrieve = val }
})

const allowSave = computed({
  get: () => (modelQuery.value as any).allowSave ?? false,
  set: (val: boolean) => { (modelQuery.value as any).allowSave = val }
})

const fillMissingValues = computed({
  get: () => (modelQuery.value as any).fillMissingValues ?? false,
  set: (val: boolean) => { (modelQuery.value as any).fillMissingValues = val }
})

const sendToParent = (message: Record<string, unknown>) => {
  // Always include the current and original grid name in messages
  const enriched = {
    ...message,
    gridName: gridName.value,
    originalGridName: originalGridName.value,
  }
  const json = JSON.stringify(enriched)
  try {
    if (typeof Office !== 'undefined' && Office.context?.ui?.messageParent) {
      Office.context.ui.messageParent(json)
    } else if (window.opener) {
      window.opener.postMessage(json, '*')
    }
  } catch (e) {
    console.error('[GridEditorApp] Failed to send message to parent:', e)
  }
}

const closeDialog = () => {
  // When the GridEditor closes, tell the parent to fetch data
  const queryJson = sanitizeModelQuery(modelQuery.value)

  if (queryJson && queryJson.model) {
    sendToParent({ type: 'grid-editor-close', query: queryJson })
  } else {
    sendToParent({ type: 'query-editor-cancel' })
  }
}

const openEditQuery = () => {
  showQueryEditor.value = true
}

// When QueryEditor OK is clicked, just save the query (don't close GridEditor)
watch(showQueryEditor, (isVisible) => {
  if (!isVisible) {
    const queryJson = sanitizeModelQuery(modelQuery.value)

    if (queryJson && queryJson.model) {
      sendToParent({
        type: 'query-save',
        query: queryJson,
      })
    }
  }
})

// When the grid name changes, immediately notify the parent so it tracks the latest name
// (needed because the X button close doesn't trigger closeDialog)
watch(gridName, (newName) => {
  sendToParent({
    type: 'grid-name-change',
    gridName: newName,
  })
})

onMounted(async () => {
  try {
    const params = new URLSearchParams(window.location.search)
    const token = params.get('token')
    const tenant = params.get('tenant')
    const accessToken = params.get('accessToken')
    const encodedQuery = params.get('query')
    const name = params.get('gridName')

    if (name) {
      gridName.value = name
      originalGridName.value = name
    }

    if (token || accessToken) {
      auth.state.session = {
        xApiToken: token || '',
        tenant: tenant || '',
        accessToken: accessToken || '',
        impersonate: '',
      } as any
      auth.state.isAuthenticated = true
      auth.state.isLoaded = true
    }

    if (encodedQuery) {
      try {
        const parsed = JSON.parse(decodeURIComponent(encodedQuery))
        modelQuery.value = ModelQuery.fromJS(parsed)
        // Restore custom grid config properties that ModelQuery.fromJS() drops
        // (they're not part of the official ModelQuery class)
        if (parsed.insertRows !== undefined) (modelQuery.value as any).insertRows = parsed.insertRows
        if (parsed.insertColumns !== undefined) (modelQuery.value as any).insertColumns = parsed.insertColumns
        if (parsed.deleteRows !== undefined) (modelQuery.value as any).deleteRows = parsed.deleteRows
        if (parsed.deleteColumns !== undefined) (modelQuery.value as any).deleteColumns = parsed.deleteColumns
        if (parsed.allowRetrieve !== undefined) (modelQuery.value as any).allowRetrieve = parsed.allowRetrieve
        if (parsed.allowSave !== undefined) (modelQuery.value as any).allowSave = parsed.allowSave
        if (parsed.fillMissingValues !== undefined) (modelQuery.value as any).fillMissingValues = parsed.fillMissingValues

      } catch {
        // Failed to parse initial query
      }
    }

    await dictStore.initialize()

    // Read named filters from localStorage — use tenant-scoped key to prevent cross-tenant leakage
    const filterStorageKey = `pivotxl_namedFilters_${tenant || 'default'}`
    try {
      const stored = localStorage.getItem(filterStorageKey)
      if (stored) {
        namedFilters.value = JSON.parse(stored)
        console.log('[GridEditorApp] Loaded', namedFilters.value.length, 'named filters from localStorage')
      }
    } catch (e) {
      console.error('[GridEditorApp] Failed to read namedFilters from localStorage:', e)
    }

    // If no model set from URL query, default to the first available model
    if (!modelQuery.value.model && dictStore.models?.length) {
      const defaultM = dictStore.models.find((m: any) => m.model?.defaultModel) ?? dictStore.models[0]
      if (defaultM?.model?.name) {
        modelQuery.value = new ModelQuery({
          ...modelQuery.value,
          model: defaultM.model.name,
        })
      }
    }
  } catch (e) {
    console.error('[GridEditorApp] Init error:', e)
  } finally {
    ready.value = true
  }
})
const selectedModelDto = computed(() => {
  if (!modelQuery.value.model) return undefined
  return dictStore.models.find((m: any) => (m.model?.name || m.name) === modelQuery.value.model)
})
</script>

<template>
  <div class="h-screen w-screen bg-white flex flex-col">
    <!-- Loading state -->
    <template v-if="!ready">
      <div class="flex items-center justify-center h-full">
        <UnaLoader message="Loading..." />
      </div>
    </template>

    <template v-else>
      <div class="p-8 flex flex-col flex-1 gap-4">
        <!-- Header: Settings + Close -->
        <div class="flex items-center justify-between">
          <span class="text-xl font-semibold text-surface-800">Settings</span>
          <!-- <Button icon="pi pi-times" text rounded severity="secondary" @click="closeDialog" /> -->
        </div>

        <Divider class="my-0" />

        <!-- Name Input -->
        <div>
          <FloatLabel variant="on">
            <InputText id="grid-name" v-model="gridName" />
            <label for="grid-name">Name</label>
          </FloatLabel>
        </div>

        <!-- Tabs: Spaces, Configuration, Queries, Triggers -->
        <Tabs value="queries" class="flex-1 flex flex-col">
          <TabList>
            <!-- <Tab value="spaces">Spaces</Tab> -->
            <Tab value="queries">Queries</Tab>
            <Tab value="configuration">Configuration</Tab>
            <!-- <Tab value="triggers">Triggers</Tab> -->
          </TabList>

          <TabPanels class="flex-1">
            <TabPanel value="spaces" class="p-4">
              <p class="text-surface-500">Spaces content</p>
            </TabPanel>

            <TabPanel value="configuration" class="p-4 flex flex-col gap-4">
              <div class="flex items-center gap-3">
                <Checkbox v-model="insertRows" binary inputId="insertRows" />
                <label for="insertRows" class="text-sm font-medium text-surface-700 cursor-pointer select-none">Insert Rows</label>
              </div>
              <div class="flex items-center gap-3">
                <Checkbox v-model="insertColumns" binary inputId="insertColumns" />
                <label for="insertColumns" class="text-sm font-medium text-surface-700 cursor-pointer select-none">Insert Columns</label>
              </div>
              <div class="flex items-center gap-3">
                <Checkbox v-model="deleteRows" binary inputId="deleteRows" />
                <label for="deleteRows" class="text-sm font-medium text-surface-700 cursor-pointer select-none">Delete Rows</label>
              </div>
              <div class="flex items-center gap-3">
                <Checkbox v-model="deleteColumns" binary inputId="deleteColumns" />
                <label for="deleteColumns" class="text-sm font-medium text-surface-700 cursor-pointer select-none">Delete Columns</label>
              </div>
              <div class="flex items-center gap-3 mt-2">
                <Checkbox v-model="allowRetrieve" binary inputId="allowRetrieve" />
                <label for="allowRetrieve" class="text-sm font-medium text-surface-700 cursor-pointer select-none">Allow Retrieve</label>
              </div>
              <div class="flex items-center gap-3">
                <Checkbox v-model="allowSave" binary inputId="allowSave" />
                <label for="allowSave" class="text-sm font-medium text-surface-700 cursor-pointer select-none">Allow Save</label>
              </div>
              <div class="flex items-center gap-3">
                <Checkbox v-model="fillMissingValues" binary inputId="fillMissingValues" />
                <label for="fillMissingValues" class="text-sm font-medium text-surface-700 cursor-pointer select-none">Fill Missing Values</label>
              </div>
            </TabPanel>

            <TabPanel value="queries" class="p-4">
              <Button
                label="Edit Query"
                icon="pi pi-pencil"
                severity="primary"
                outlined
                @click="openEditQuery"
              />
            </TabPanel>

            <TabPanel value="triggers" class="p-4">
              <p class="text-surface-500">Triggers content</p>
            </TabPanel>
          </TabPanels>
        </Tabs>

        <!-- OK Button -->
        <div class="flex justify-end mt-4">
          <Button label="OK" type="button" size="small" @click="closeDialog" />
        </div>
      </div>

      <!-- ModelQueryEditor overlay -->
      <ModelQueryModal
        v-model:visible="showQueryEditor"
        v-model:model-query="modelQuery"
        :selected-model="defaultModel"
        :named-filters="namedFilters"
      />
    </template>

    <ConfirmDialog />
    <Toast />
  </div>
</template>
