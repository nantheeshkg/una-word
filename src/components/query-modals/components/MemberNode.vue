<script setup lang="ts">
import { VueDraggable } from 'vue-draggable-plus'
import { DimensionMember, QueryMemberSet } from '../../../apiclient/client'
import { RELATIONSHIPS } from '../../../components/query-modals/components/constants'
import { getDisplayName } from '../../../components/query-modals/components/utilities'
import { computed } from 'vue'
import type { SortPayload } from '../../../components/query-modals/components/models'
import { cloneDeep } from 'lodash'
import ListItem from '../../../components/ListItem.vue'

const members = defineModel<QueryMemberSet[]>()
const selectedMember = defineModel<QueryMemberSet | undefined>('selectedMember')

const props = defineProps({
  node: {
    type: Object as () => QueryMemberSet | undefined,
    required: false,
    default: undefined,
  },
  dimensionMembers: {
    type: Array as () => DimensionMember[] | undefined,
    default: undefined,
  },
  level: {
    type: Number,
    default: 0,
  },
  searchByCaption: {
    type: Boolean,
    default: false,
  },
})

const emit = defineEmits<{
  (e: 'item-context', payload: { event: MouseEvent, item: QueryMemberSet }): void
  (e: 'sort', payload: SortPayload): void
}>()

const group = {
  name: 'members',
  put: ['members'],
  pull: true,
}

const innerMembers = computed({
  get: () => members.value,
  set: (val: QueryMemberSet[] | undefined) => {
    emit('sort', { node: props.node, level: props.level, members: cloneDeep(val) || [] })
  },
})

</script>

<template>
  <VueDraggable
    v-if="innerMembers"
    v-model="innerMembers"
    :group="group"
    class="h-full min-h-8 p-0 m-0 list-none flex flex-col gap-1"
    :sort="true"
    tag="ul"
  >
    <ListItem
      v-for="item in innerMembers"
      :key="item.id"
      :tabindex="0"
      :data-id="item.id"
      :selected="selectedMember === item"
      :style="{ marginLeft: level * 8 + 'px' }"
      @focus="selectedMember = item"
      @click="(e: MouseEvent) => e.stopPropagation()"
      @contextmenu.prevent="emit('item-context', { event: $event, item })"
    >
      <div>
        <div
          v-if="item.type !== 'Member'"
          class="pb-2"
        >
          <div :class="['pb-2', !item.subsets || item.subsets.length < 1 && 'text-danger-500', item.type === 'Range' && item.subsets && item.subsets.length !== 2 && 'text-danger-500']">
            {{ item.type }}
          </div>

          <MemberNode
            v-model:selected-member="selectedMember"
            :node="item"
            :model-value="item.subsets"
            :search-by-caption="searchByCaption"
            :dimension-members="dimensionMembers"
            :group="group"
            :level="level + 1"
            @update:model-value="(val: QueryMemberSet[] | undefined) => (item.subsets = val)"
            @item-context="emit('item-context', $event)"
            @sort="emit('sort', $event)"
          />
        </div>

        <div v-else class="flex items-stretch gap-1">
          <div class="flex-grow relative">
            <div class="absolute inset-0 flex items-center">
              <div class="w-full text-ellipsis overflow-hidden whitespace-nowrap">
                {{ getDisplayName(item, dimensionMembers, searchByCaption) }}
              </div>
            </div>
          </div>
          <div>
            <Select
              v-model="item.relationship"
              class="form-select"
              :options="RELATIONSHIPS"
              option-label="label"
              option-value="value"
              required
              variant="outlined"
              size="small"
            />
          </div>
        </div>
      </div>
    </ListItem>
  </VueDraggable>
</template>
