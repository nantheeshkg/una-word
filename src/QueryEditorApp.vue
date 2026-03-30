<script setup lang="ts">
import { ref, watch, onMounted } from 'vue'
import { ModelQuery } from '@/apiclient/client'
import ModelQueryModal from '@/components/query-modals/ModelQueryModal.vue'
import { sanitizeModelQuery } from '@/utils/queryUtils'
import { useAuth } from '@/auth/useAuth'
import { useDictionariesStore } from '@/stores/dictionaries'

declare const Office: any

const auth = useAuth()
const ready = ref(false)
const editorVisible = ref(true)
const appliedQuery = ref<ModelQuery | null>(null)

const modelQuery = ref(new ModelQuery({
  requestType: 0,
  useDimensionRoles: false,
  checkLID: false,
  axes: [
    { ranges: [{ dimensions: [], directJoin: false, includeEmpty: false }] },
    { ranges: [{ dimensions: [], directJoin: false, includeEmpty: false }] },
  ],
  filters: [],
}))

const namedFilters = ref<{ id: string; name: string; dimension: string; model: string; relationship: string; cellAddress: string }[]>([])

const sendToParent = (message: Record<string, unknown>) => {
  const json = JSON.stringify(message)
  try {
    if (typeof Office !== 'undefined' && Office.context?.ui?.messageParent) {
      Office.context.ui.messageParent(json)
    } else if (window.opener) {
      window.opener.postMessage(json, '*')
    }
  } catch (e) {
    console.error('[QueryEditorApp] Failed to send message to parent:', e)
  }
}

watch(editorVisible, (isVisible) => {
  if (!isVisible) {
    const queryJson = sanitizeModelQuery(modelQuery.value)

    if (queryJson && queryJson.model) {
      sendToParent({
        type: 'query-editor-result',
        query: queryJson,
      })
    } else {
      sendToParent({
        type: 'query-editor-cancel',
      })
    }
  }
})

onMounted(async () => {
  try {
    const params = new URLSearchParams(window.location.search)
    const token = params.get('token')
    const tenant = params.get('tenant')
    const accessToken = params.get('accessToken')
    const encodedQuery = params.get('query')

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
      } catch {
        // Failed to parse initial query
      }
    }

    // Read named filters from localStorage (primary) or URL params (fallback)
    // Use tenant-scoped key to prevent cross-tenant filter leakage
    const filterStorageKey = `pivotxl_namedFilters_${tenant || 'default'}`
    try {
      const stored = localStorage.getItem(filterStorageKey)
      if (stored) {
        namedFilters.value = JSON.parse(stored)
        console.log('[QueryEditorApp] Loaded', namedFilters.value.length, 'named filters from localStorage', namedFilters.value)
      }
    } catch (e) {
      console.error('[QueryEditorApp] Failed to read namedFilters from localStorage:', e)
    }

    // Fallback to URL params if localStorage was empty
    if (namedFilters.value.length === 0) {
      const encodedFilters = params.get('namedFilters')
      if (encodedFilters) {
        try {
          namedFilters.value = JSON.parse(decodeURIComponent(encodedFilters))
          console.log('[QueryEditorApp] Loaded', namedFilters.value.length, 'named filters from URL params')
        } catch (e) {
          console.error('[QueryEditorApp] Failed to parse named filters from URL:', e)
        }
      }
    }

    const dictStore = useDictionariesStore()
    await dictStore.initialize()
  } catch (e) {
    console.error('[QueryEditorApp] Init error:', e)
  } finally {
    ready.value = true
  }
})
</script>

<template>
  <div class="h-screen w-screen bg-white">
    <!-- Loading state while auth/dictionaries initialize -->
    <template v-if="!ready">
      <div class="flex items-center justify-center h-full">
        <UnaLoader message="Loading models and dimensions..." />
      </div>
    </template>
    <template v-else>
      <!-- ModelQueryEditor renders as a Dialog overlay (fills entire window) -->
      <ModelQueryModal
        v-model:visible="editorVisible"
        v-model:model-query="modelQuery"
        :named-filters="namedFilters"
      />
    </template>

    <ConfirmDialog />
    <Toast />
  </div>
</template>
