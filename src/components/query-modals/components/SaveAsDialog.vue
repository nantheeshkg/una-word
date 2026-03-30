<script setup lang="ts">
import { ModelQuery, SavedModelQuery } from '../../../apiclient/client'
import { useFormContext } from 'vee-validate'
import { onMounted, ref } from 'vue'
import type { ModelQueryContext } from '../models'
import { useModelQueriesStore } from '../../../stores/ModelQueriesStore'

const visible = defineModel('visible', {
  type: Boolean,
  default: false,
})

const savedModelQueries = ref<SavedModelQuery[]>([])
const loading = ref(false)

const { values } = useFormContext<ModelQueryContext>()
const { saveSavedModelQuery, loadSavedModelQueries } = useModelQueriesStore()

onMounted(async () => {
  loading.value = true
  try {
    savedModelQueries.value = await loadSavedModelQueries()
  }
  finally {
    loading.value = false
  }
})

const saveAsModel = ref<SavedModelQuery | string>('')
const saveAsShared = ref(false)

const saveAs = async () => {
  // TODO - is modelQueryClone.value all we need?
  const model = ModelQuery.fromJS(values.modelQuery)
  const stringValue = JSON.stringify(model)
  // const stringValue = JSON.stringify(modelQueryClone.value)
  if (saveAsModel.value instanceof SavedModelQuery) {
    saveAsModel.value.query = stringValue
    saveAsModel.value.isPublic = saveAsShared.value
    savedModelQueries.value = await saveSavedModelQuery(saveAsModel.value)
  }
  else {
    const newSaveAsModel = new SavedModelQuery({
      name: saveAsModel.value.toString(),
      query: stringValue,
      isPublic: saveAsShared.value,
    })
    savedModelQueries.value = await saveSavedModelQuery(newSaveAsModel)
  }
  visible.value = false
}
</script>
<template>
  <Dialog
    v-model:visible="visible"
    modal
    :header="'Save As'"
    class="flex"
    content-class="flex-grow relative"
  >
    <div class="grid grid-cols-[auto_1fr] gap-4 items-center">
      <label for="name" class="font-semibold">Name</label>
      <Select
        id="name" v-model="saveAsModel" editable
        :options="savedModelQueries" option-label="name" placeholder="Name"
        :loading="loading"
        class="w-full md:w-56" autofocus
      />

      <label for="isPublic" class="font-semibold">Shared</label>
      <ToggleSwitch
        id="isPublic" v-model="saveAsShared"
      />
    </div>
    <div class="flex gap-2 mt-4">
      <div class="flex gap-2 ml-auto">
        <Button
          type="button"
          label="Cancel"
          severity="secondary"
          size="small"
          @click="visible = false"
        />
        <Button
          type="button" label="Save" @click="saveAs()"
        />
      </div>
    </div>
  </Dialog>
</template>
