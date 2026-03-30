import { defineStore } from 'pinia'
import { ref } from 'vue'
import type { DimensionRoleInfo, ModelDto } from '@/apiclient/client'
import { MetaService, ModelService } from '@/apiclient/services'

export const useDictionariesStore = defineStore('dictionaries', () => {
  const models = ref<ModelDto[]>([])
  const roles = ref<string[]>([])
  const rolesInfo = ref<DimensionRoleInfo[]>([])

  const loadModels = async (): Promise<void> => {
    try {
      models.value = await ModelService.getModelsWithHierarchy()
    } catch (e) {
      console.error('[dictionaries] Failed to load models:', e)
      models.value = []
    }
  }

  const loadRoles = async (): Promise<void> => {
    try {
      roles.value = await MetaService.getFilterDimensionRoles()
    } catch (e) {
      console.error('[dictionaries] Failed to load roles:', e)
      roles.value = []
    }
  }

  const loadRolesInfo = async (): Promise<void> => {
    try {
      rolesInfo.value = await MetaService.getFilterDimensionRolesInfo()
    } catch (e) {
      console.error('[dictionaries] Failed to load rolesInfo:', e)
      rolesInfo.value = []
    }
  }

  const initialize = async (): Promise<void> => {
    await Promise.all([loadModels(), loadRoles(), loadRolesInfo()])
  }

  return {
    models,
    roles,
    rolesInfo,
    loadModels,
    loadRoles,
    loadRolesInfo,
    initialize,
  }
})
