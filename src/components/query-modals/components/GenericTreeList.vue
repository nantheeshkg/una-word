<script setup lang="ts">
import { VueDraggable, type SortableEvent } from 'vue-draggable-plus'
import { computed, toRefs, type PropType } from 'vue'
import ListItem from '../../../components/ListItem.vue'
import { cloneDeep, get, keys } from 'lodash'
import type { GroupOptions } from 'sortablejs'

// Generic recursive tree list component

export type GenericTreeNode = Record<string, unknown>

const nodes = defineModel<GenericTreeNode[]>({ required: true })

const props = defineProps({
  group: {
    type: Object as PropType<GroupOptions | undefined>,
    default: undefined,
  },
  root: {
    type: Boolean,
    default: true,
  },
  label: {
    type: Function as PropType<((node: GenericTreeNode) => string)>,
    default: (n: unknown): string => get(n, 'displayName') || get(n, 'name') || '(deleted)',
  },
  selected: {
    type: Function as PropType<((node: GenericTreeNode) => boolean)>,
    default: () => false,
  },
  sort: {
    type: Boolean,
    default: false,
  },
  indent: {
    type: Number,
    default: 0,
  },
  cloneHandler: {
    type: Function as PropType<(data: any) => void>,
    default: undefined,
  },
  hideNested: {
    type: Boolean,
    default: false,
  },
})

const {
  group,
  label,
  cloneHandler,
} = toRefs(props)

const emit = defineEmits({
  select: (_node: GenericTreeNode) => true,
  end: (_event: SortableEvent) => true,
  dblclick: (_node: any) => true,
})

const handleExpandClick = (e: MouseEvent, node: GenericTreeNode) => {
  e.stopPropagation()
  node.expanded = !node.expanded
}

const cloneFn = computed(() => {
  return (original: any) => {
    if (props.cloneHandler) return props.cloneHandler(original)
    return cloneDeep(original)
  }
})

</script>

<template>
  <VueDraggable
    v-model="nodes"
    tag="ul"
    :group="group"
    :sort="sort"
    :style="{ paddingLeft: indent == 0 ? '0px' : '4px' }"
    :clone="cloneFn"
    @end="emit('end', $event)"
  >
    <template v-for="node in nodes" :key="node.id">
      <ListItem
        :selected="selected(node)"
        :el="(node as any)"
        @dblclick="(e: MouseEvent) => {
          e.stopPropagation()
          emit('dblclick', node)
        }"
        @click="emit('select', node)"
      >
        <div class="flex items-center gap-1">
          <Button
            v-if="keys(node.children).length && !hideNested"
            :icon="!node.expanded ? 'pi pi-caret-right': 'pi pi-caret-down'"
            severity="secondary"
            icon-pos="right"
            size="small"
            text
            class="h-4 w-4"
            @click="handleExpandClick($event, node)"
            @dblclick="$event.stopPropagation()"
          />
          <span>
            {{ label(node) }}
          </span>
        </div>
        <GenericTreeList
          v-if="node.expanded && keys(node.children).length"
          v-model="(node.children as GenericTreeNode[])"
          :group="group"
          :root="false"
          :sort="sort"
          :label="label"
          :indent="indent + 1"
          :clone-handler="cloneHandler"
          @select="emit('select', $event)"
          @dblclick="emit('dblclick', $event)"
        />
      </ListItem>
    </template>
  </VueDraggable>
</template>
