import { ref, watch, type Ref } from 'vue'
import type { DimensionMember, RequestType } from '@/apiclient/client'
import { MetaService } from '@/apiclient/services'

interface HierarchyMembersResult {
  queryResult: Ref<DimensionMember[]>
}

/**
 * Reactive composable that fetches hierarchy members whenever the inputs change.
 */
export const getHierarchyMembers = (
  dimensionName: Ref<string | undefined>,
  requestType: Ref<RequestType | undefined>,
  hierarchyName: Ref<string | undefined>,
): HierarchyMembersResult => {
  const queryResult = ref<DimensionMember[]>([])

  const fetchMembers = async (): Promise<void> => {
    const dim = dimensionName.value
    if (!dim) {
      queryResult.value = []
      return
    }

    // Clear stale data immediately so the previous dimension's tree
    // is not shown while the new data is loading.
    queryResult.value = []

    try {
      const hierarchy = hierarchyName.value
      if (hierarchy) {
        queryResult.value = await MetaService.getHierarchyMembers(dim, hierarchy, requestType.value)
      } else {
        queryResult.value = await MetaService.getDimensionMembers(dim)
      }
    } catch (e) {
      console.error('[member-selection-control] Failed to fetch members:', e)
      queryResult.value = []
    }
  }

  watch([dimensionName, requestType, hierarchyName], () => {
    fetchMembers()
  }, { immediate: true })

  return { queryResult }
}
