import { defineStore } from 'pinia'
import type { SavedModelQuery } from '@/apiclient/client'
import { QueryService } from '@/apiclient/services'

export const useModelQueriesStore = defineStore('modelQueries', () => {
  const loadSavedModelQueries = async (): Promise<SavedModelQuery[]> => {
    try {
      return await QueryService.getModelQueries()
    } catch (e) {
      console.error('[ModelQueriesStore] Failed to load saved queries:', e)
      return []
    }
  }

  const saveSavedModelQuery = async (query: SavedModelQuery): Promise<SavedModelQuery[]> => {
    try {
      await QueryService.saveModelQuery(query)
      return await loadSavedModelQueries()
    } catch (e) {
      console.error('[ModelQueriesStore] Failed to save query:', e)
      return []
    }
  }

  return {
    loadSavedModelQueries,
    saveSavedModelQuery,
  }
})
