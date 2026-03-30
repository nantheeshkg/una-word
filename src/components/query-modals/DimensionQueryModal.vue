<script setup lang="ts">
import { AiDimensionQueryHelperRequest, AiDimensionQueryHelperResponse, DimensionQuery } from '@/apiclient/client'
import { AiService, SecurityService } from '@/apiclient/services'
import { useFilterDimensionRoles } from '@/queries/dimensions'
import { computed, onMounted, ref, watch } from 'vue'
import MemberSelectionPane from './components/MemberSelectionPane.vue'
import { useDimensionsList } from '@/queries/dimensions/configure'
import { DimensionQueryContext } from '@/components/query-modals/models'
import { useForm } from 'vee-validate'
import { cloneDeep } from 'lodash'

const fieldKey = 'modelQuery'

const visible = defineModel<boolean>('visible')
const originalDimensionQuery = defineModel<DimensionQuery>('dimensionQuery', {
  required: true,
  default: () => new DimensionQuery(),
})

const props = defineProps({
  isTree: {
    type: Boolean,
    required: false,
    default: false,
  },
})

const emit = defineEmits(['cancel', 'save'])

const { values, setValues } = useForm<DimensionQueryContext>({
  initialValues: {
    modelQuery: cloneDeep(originalDimensionQuery.value),
  },
  keepValuesOnUnmount: true,
})

const securityProfiles = ref()

// Reinitialize form values when dialog is opened
watch(visible, (isVisible) => {
  if (isVisible) setValues({ modelQuery: cloneDeep(originalDimensionQuery.value) })
}, { immediate: true })

const dimensionQuery = computed<DimensionQuery>(() => values.modelQuery)
const useDimensionRoles = computed(() => !!values.modelQuery.useDimensionRoles)
const dimension = computed(() => dimensionQuery.value?.dimension)
const dimensionRole = computed(() => dimensionQuery.value?.dimensionRole)

const { data: roles } = useFilterDimensionRoles()
const { data: dimensions } = useDimensionsList()

onMounted(async () => {
  const profiles = await SecurityService.getDimensionSecurityProfiles()
  securityProfiles.value = [...profiles, '{Model.ReadProfile}', '{Model.WriteProfile}']
})

// Reset members when mode, dimension, or role changes
watch([useDimensionRoles, dimension, dimensionRole], ([newUseDimensionRoles, newDimension, newDimensionRole]) => {
  const updatedDimensionQuery = new DimensionQuery({
    ...dimensionQuery.value,
    members: [],
    dimension: newUseDimensionRoles ? undefined : newDimension,
    dimensionRole: newUseDimensionRoles ? newDimensionRole : undefined,
  })
  setValues({
    ...values,
    modelQuery: updatedDimensionQuery,
  })
})

const showMemberSelectionPane = computed(() => {
  if (useDimensionRoles.value) {
    return !!dimensionQuery.value?.dimensionRole
  }
  else {
    return !!dimensionQuery.value?.dimension
  }
})

const cancel = () => {
  emit('cancel')
  visible.value = false
}

const save = () => {
  originalDimensionQuery.value = new DimensionQuery(dimensionQuery.value)
  emit('save')
  visible.value = false
}

const aiHelp = ref(false)
const toggleAiHelp = () => {
  aiHelp.value = !aiHelp.value
}

const isBusy = ref(false)
const userMessage = ref('')
const durationMs = ref<number | null>(null)

const onEnter = (event: KeyboardEvent) => {
  if (event.key === 'Enter' && !event.shiftKey) {
    event.preventDefault()
    SendMessage()
  }
}

const botResponse = ref(new AiDimensionQueryHelperResponse())
const SendMessage = async () => {
  if (isBusy.value)
    return

  isBusy.value = true
  botResponse.value.response = userMessage.value
  durationMs.value = null

  const request = new AiDimensionQueryHelperRequest()
  request.userMessage = userMessage.value
  request.currentQuery = dimensionQuery.value
  request.conversationId = botResponse.value.conversationId
  userMessage.value = ''

  const startTime = performance.now()
  try {
    botResponse.value = await AiService.aiDimensionQueryHelper(request)
  }
  catch {
    botResponse.value.response = 'An error occurred while processing your request.'
  }
  finally {
    const endTime = performance.now()
    durationMs.value = Math.round(endTime - startTime)
    isBusy.value = false
  }
  if (botResponse.value.query)
    setValues({
      ...values,
      modelQuery: new DimensionQuery(botResponse.value.query),
    })
}
</script>

<template>
  <Dialog
    v-model:visible="visible"
    :style="{ width: '65vw', height: '60vh', minWidth: '1000px' }"
    modal
    :header="'Dimension Query Editor'"
    :pt="{
      content: {
        class: 'flex-grow relative overflow-auto'
      }
    }"
    v-on="$attrs"
    @hide="cancel"
  >
    <template #default>
      <div class="h-full flex gap-6">
        <div class="h-full flex flex-col gap-2 flex-grow">
          <div class="pt-1.5 pb-1">
            <div>
              <div class="flex justify-between flex-wrap gap-8">
                <div class="flex-grow max-w-[600px] grid lg:grid-cols-2 gap-y-2 gap-x-4">
                  <div>
                    <FormControl
                      v-if="!useDimensionRoles"
                      v-slot="{ fieldValue }"
                      :name="`${fieldKey}.dimension`"
                      label="Dimension"
                    >
                      <Select
                        v-model="fieldValue.value"
                        :options="dimensions"
                        option-label="name"
                        option-value="name"
                        fluid
                      />
                    </FormControl>
                    <FormControl
                      v-else
                      v-slot="{ fieldValue }"
                      :name="`${fieldKey}.dimensionRole`"
                      label="Role"
                    >
                      <Select
                        v-model="fieldValue.value"
                        :options="roles"
                        fluid
                      />
                    </FormControl>
                  </div>
                  <div>
                    <FormControl
                      v-slot="{ fieldValue }"
                      :name="`${fieldKey}.securityProfile`"
                      label="Security profile"
                    >
                      <Select
                        v-model="fieldValue.value"
                        :options="securityProfiles"
                        fluid
                        :show-clear="true"
                      />
                    </FormControl>
                  </div>
                </div>
                <div class="p-2 flex items-center">
                  <FormControl
                    v-slot="{ fieldValue }"
                    :name="`${fieldKey}.useDimensionRoles`"
                    label=" "
                  >
                    <ToggleSwitch v-model="fieldValue.value" />
                  </FormControl>
                  &nbsp;
                  <label>Use dimension roles</label>
                </div>
              </div>
            </div>
          </div>
          <div class="flex-grow">
            <MemberSelectionPane
              v-if="showMemberSelectionPane"
              mode="dimension"
              :selected-dimension-key="fieldKey"
              :is-tree="props.isTree"
            />
            <div v-else class="h-full w-full flex items-center justify-center p-4 bg-surface-50 rounded-lg">
              <div>No dimension query provided</div>
            </div>
          </div>
        </div>
        <div v-if="aiHelp" class="w-[33%] flex flex-col">
          <h3 class="text-lg font-semibold mb-2">
            AI Help
          </h3>
          <LoadingScreen :loading="isBusy">
            <div v-if="botResponse" class="min-h-[5vh] max-h-[30vh] mt-2 p-2 overflow-y-auto whitespace-pre-wrap flex-grow">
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
    <template #footer>
      <div class="w-full flex justify-between">
        <div class="flex justify-start gap-2 mt-4">
          <Button
            type="button"
            label="Ai Help"
            severity="secondary"
            icon="pi pi-sparkles"
            @click="toggleAiHelp"
          />
        </div>
        <div class="flex justify-end gap-2 mt-4">
          <Button
            type="button"
            label="Cancel"
            severity="secondary"
            @click="cancel"
          />
          <Button
            type="button"
            label="Save"
            :disabled="!dimensionQuery?.members || dimensionQuery.members.length === 0"
            @click="save"
          />
        </div>
      </div>
    </template>
  </Dialog>
</template>
