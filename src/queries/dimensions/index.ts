import { ref, onMounted } from 'vue'
import { MetaService } from '@/apiclient/services'

/**
 * Fetches the list of filter dimension roles from the Meta API.
 */
export const useFilterDimensionRoles = () => {
  const data = ref<string[]>([])
  const isLoading = ref(false)
  const error = ref<Error | null>(null)

  const fetch = async () => {
    isLoading.value = true
    error.value = null
    try {
      data.value = await MetaService.getFilterDimensionRoles()
    }
    catch (e) {
      error.value = e instanceof Error ? e : new Error(String(e))
      console.error('[useFilterDimensionRoles] Failed to load:', e)
    }
    finally {
      isLoading.value = false
    }
  }

  onMounted(fetch)

  return { data, isLoading, error, refetch: fetch }
}
