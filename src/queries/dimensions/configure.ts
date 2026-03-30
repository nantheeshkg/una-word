import { ref, onMounted } from 'vue'
import type { Dimension } from '@/apiclient/client'
import { MetaService } from '@/apiclient/services'

/**
 * Fetches all available dimensions (no model filter).
 * Used by DimensionQueryModal to populate the dimension dropdown.
 */
export const useDimensionsList = () => {
  const data = ref<Dimension[]>([])
  const isLoading = ref(false)
  const error = ref<Error | null>(null)

  const fetch = async () => {
    isLoading.value = true
    error.value = null
    try {
      data.value = await MetaService.getDimensions(undefined)
    }
    catch (e) {
      error.value = e instanceof Error ? e : new Error(String(e))
      console.error('[useDimensionsList] Failed to load:', e)
    }
    finally {
      isLoading.value = false
    }
  }

  onMounted(fetch)

  return { data, isLoading, error, refetch: fetch }
}
