<script setup lang="ts">
import { DimensionMember, DimensionQuery, ModelQuery, QueryMemberSet, RequestType } from '../../../apiclient/client'
import type { TreeNode } from 'primevue/treenode'
import { computed, nextTick, ref, toRefs, watch } from 'vue'
import MemberNode from './MemberNode.vue'
import _, { cloneDeep, debounce, map } from 'lodash'
import MemberSelectionListItems from './MemberSelectionListItems.vue'
import { useField, useFormContext } from 'vee-validate'
import type { ModelQueryContext, DimensionQueryContext } from '../../../components/query-modals/models'
import { useDictionariesStore } from '../../../stores/dictionaries'
import { getHierarchyMembers } from '../../../queries/member-selection-control'
import { v4 } from 'uuid'
import type { MenuItem } from 'primevue/menuitem'
import { useI18n } from 'vue-i18n'
import { useToast } from 'primevue'
import { cloneNodes, inferIsManual, insertNode, isTrendOrMeasure, normalizeTag } from '../../../components/query-modals/components/utilities'
import MemberSelectionRootMember from '../../../components/common/MemberSelectionRootMember.vue'
import AddMemberDialog from '../../../components/query-modals/components/AddMemberDialog.vue'
import FilterEditorDialog from '../../../components/query-modals/components/FilterEditorDialog.vue'
import type { MemberProperty, SortPayload } from '../../../components/query-modals/components/models'
import { PasteableType, readClipboard, writeClipboard, type Pasteable } from '../../../utilities/clipboard'
import { useContextMenu, type MenuType } from '../../../stores/MenuManagerStore'

const { t } = useI18n()
const toast = useToast()
const dictionaries = useDictionariesStore()
const { models, rolesInfo } = toRefs(dictionaries)
const isTreeModel = defineModel<boolean>('isTree', { default: false })

const props = defineProps({
  mode: {
    type: String as () => 'model' | 'dimension',
    required: true,
  },
  selectedDimensionKey: {
    type: String,
    required: true,
  },
  namedFilters: {
    type: Array as () => { id: string; name: string; dimension: string; model: string; relationship: string; cellAddress: string }[],
    default: () => [],
  },
})
const { mode, selectedDimensionKey } = toRefs(props)
const draggableRef = ref<HTMLElement>()

const focusItem = (itemId: string | number | undefined) => {
  if (itemId === null || itemId === undefined) return
  const el = draggableRef.value?.querySelector(`[data-id="${itemId}"]`) as HTMLElement
  el?.focus()
}

const formContext = useFormContext<ModelQueryContext | DimensionQueryContext>()
const modelQuery = computed(() => formContext.values.modelQuery)
const useDimensionRoles = computed(() => !!formContext?.values.modelQuery.useDimensionRoles)
const model = computed(() => modelQuery.value?.model)
const requestType = computed(() => {
  if (mode.value === 'model') {
    const mq = modelQuery.value as ModelQuery
    return mq.requestType
  }
  return RequestType.Metrics
})

const { value: selectedDimensionQuery, setValue: setSelectedDimensionQuery } = useField<DimensionQuery>(selectedDimensionKey)

const queryMembers = computed<QueryMemberSet[]>({
  get: () => selectedDimensionQuery.value?.members || [],
  set: (v) => {
    const newSelectedDimension = new DimensionQuery({
      ...cloneDeep(selectedDimensionQuery.value),
      members: map(v, m => new QueryMemberSet({ ...m })),
    })
    setSelectedDimensionQuery(newSelectedDimension)
  },
})

// Dimensions for the selected model (from dictionaries store)
const dimensions = computed(() => {
  const md = models.value?.find(m => model.value ? m.model.name == model.value : m.model.defaultModel)?.modelDimensions || []
  return map(md, m => m.dimension)
})

// Selection context
const trendOrMeasure = computed(() => isTrendOrMeasure(selectedDimensionQuery.value))
const dimensionName = computed(() => selectedDimensionQuery.value?.dimension || (trendOrMeasure.value && `@${selectedDimensionQuery.value?.dimensionRole}`) || undefined)
const hierarchyName = computed(() => selectedDimensionQuery.value?.hierarchy)

// Fetch members for current dimension/hierarchy
const { queryResult: dimensionMembers } = getHierarchyMembers(dimensionName, requestType, hierarchyName)

const convertToTreeNode = (member: DimensionMember): TreeNode => {
  const node: TreeNode = {
    key: member.id ? member.id.toString() : '',
    label: member.name,
    data: member,
    selectable: true,
    leaf: false,
    children: [],
    expanded: false,
    id: v4(),
  }
  return node
}

const dimensionMemberTreeNode = computed<TreeNode[]>(() => dimensionMembers.value?.map(a => convertToTreeNode(a)) || [])

const ensureNodeShape = (node: TreeNode): TreeNode => ({
  ...node,
  id: (node as any).id ?? v4(),
  expanded: Boolean((node as any).expanded),
})

const buildTreeRecursive = (flatNodes: TreeNode[], parentId: string | null | undefined): TreeNode[] => {
  return flatNodes
    .filter(node => node.data?.parentId === parentId)
    .map((node) => {
      const kids = buildTreeRecursive(flatNodes, node.data?.id)
      return ensureNodeShape({ ...node, children: kids } as any)
    })
}

const makeNode = (
  key: string,
  label: string,
  d: DimensionQuery,
  expanded = false,
): TreeNode => ensureNodeShape({
  key,
  label,
  data: d,
  children: [],
  expanded,
  id: v4(),
} as any)

const rootBase = computed<TreeNode[]>(() => {
  const d = selectedDimensionQuery.value
  if (!d) return []

  if (!useDimensionRoles.value || isTrendOrMeasure(d)) {
    const label = d.hierarchy
      ? `${d.dimension} (${d.hierarchy})`
      : (useDimensionRoles.value ? d.dimensionRole ?? '' : d.dimension ?? '')
    return [makeNode('0', label, d, true)]
  }
  else {
    return [
      makeNode('0', 'Default Read', d),
      makeNode('1', 'Default Write', d),
    ]
  }
})

const allDimensionMembers = computed<DimensionMember[]>(() => {
  const rootMembers = rootBase.value.map(r => new DimensionMember({ id: parseInt(r.key), name: r.label }))
  return [...rootMembers, ...dimensionMembers.value || []]
})

const originalRoot = computed<TreeNode[]>(() => {
  const roots = rootBase.value
  if (roots.length === 0) return []

  if (roots.length === 1) {
    const children = buildTreeRecursive(dimensionMemberTreeNode.value ?? [], undefined)
    return [{ ...ensureNodeShape(roots[0]), children }]
  }
  return roots.map(ensureNodeShape)
})

const selectedDimension = computed(() => {
  return useDimensionRoles.value ? rolesInfo.value?.find(a => a.dimensionRole === selectedDimensionQuery?.value?.dimensionRole) : dimensions.value?.find(d => d.name == selectedDimensionQuery?.value?.dimension)
})

const selectedDimensionDefaultProperties = ref<string[]>([])
watch(
  [selectedDimension, useDimensionRoles],
  ([dim, useRoles]) => {
    if (dim && dim.properties) {
      // Always start from dimension properties
      const props = useRoles
        ? dim.properties.map(p => p ?? '')
        : dim.properties.map(p => (p as any).name ?? '')
      // Add any custom properties that are not in the list
      const customProps = selectedDimensionQuery.value?.properties ?? []
      for (const val of customProps) {
        if (!props.includes(val)) {
          props.push(val)
        }
      }
      selectedDimensionDefaultProperties.value = props
    }
    else {
      selectedDimensionDefaultProperties.value = []
    }
  },
  { immediate: true },
)

/** Search/filter over the tree */
const searchByCaption = ref(false)
const searchText = ref<string>('')

const filteredRoot = computed<TreeNode[]>(() => {
  const root = originalRoot.value
  const q = (searchText.value ?? '').trim().toLowerCase()
  if (!q) return root

  const byCaption = searchByCaption.value

  const recursiveFilter = (nodes: TreeNode[], isRoot = false): TreeNode[] =>
    nodes.reduce<TreeNode[]>((acc, node) => {
      const values = isRoot
        ? [node.label?.toString().toLowerCase()]
        : byCaption
          ? [node.data?.caption?.toString().toLowerCase()]
          : [node.data?.name?.toString().toLowerCase()]

      const matched = values.some(v => v && v.includes(q))
      const kids = node.children?.length ? recursiveFilter(node.children, false) : []

      if (matched || kids.length) acc.push({ ...ensureNodeShape(node), children: kids })
      return acc
    }, [])

  return recursiveFilter(root, true)
})

/** The visual, reactive tree */
const tree = ref<TreeNode[]>([])
watch(filteredRoot, (next) => {
  // shallow-clone the top level to keep a fresh array identity
  tree.value = Array.isArray(next) ? next.map(n => ({ ...n })) : []
}, { immediate: true })

/** Context menu & editing state */
const selectedMember = ref<QueryMemberSet | undefined>()
const menu = ref<MenuType>()
const { show: showContextMenu } = useContextMenu(menu)
const filterModalVisible = ref(false)
const addMemberModalVisible = ref(false)
const contextMenuItems = ref<MenuItem[]>([])

const isEditMember = ref(false)
const editingFilterInitial = ref<{ filterProperty?: string | null, filterOp?: any, filterValue?: string | null }>()
const isEditManualMember = ref(false)
const addManualMemberInitial = ref<{
  propertyName?: MemberProperty | null
  propertyValue?: string | null
  relationship?: string | null
}>()

/** NEW: expose isTree from v-model */
const isTree = computed(() => isTreeModel.value)

/** Operations / nodes management */
const addNewOperation = (type: string | undefined) => {
  if (!type) return
  const newOperation = new QueryMemberSet({
    id: v4(),
    type,
    subsets: [],
  })
  if (!selectedMember.value) {
    queryMembers.value = [...queryMembers.value, newOperation]
  }
  else if (selectedMember.value?.type !== 'Member') {
    insertRecursively(queryMembers.value, newOperation, selectedMember.value.id)
  }
  else {
    insertNested(queryMembers.value, newOperation, selectedMember.value.id)
  }
  selectedMember.value = undefined
}

const insertNested = (nodes: QueryMemberSet[], member: QueryMemberSet, selectedId: string) => {
  for (let i = 0; i < nodes.length; i++) {
    if (nodes[i].id === selectedId) {
      // Replace member with operation, and nest member under operation
      const memberToNest = nodes[i]
      member.subsets = [memberToNest]
      nodes[i] = member
      return true
    }
    else if (nodes[i].subsets?.length) {
      const found = insertNested(nodes[i].subsets ?? [], member, selectedId)
      if (found) return true
    }
  }
  return false
}

const insertRecursively = (nodes: QueryMemberSet[], member: QueryMemberSet, parentId: string | undefined) => {
  for (let i = 0; i < nodes.length; i++) {
    if (nodes[i].id === parentId) {
      if (!nodes[i].subsets) nodes[i].subsets = []
      nodes[i].subsets?.push(member)
      return true
    }
    else if (nodes[i].subsets?.length) {
      const found = insertRecursively(nodes[i].subsets ?? [], member, parentId)
      if (found) return true
    }
  }
  return false
}

const canEdit = (m?: QueryMemberSet) => !!m && (m.type === 'Filter' || inferIsManual(m))

const openContextMenu = (payload: { event: MouseEvent, item: QueryMemberSet | undefined }) => {
  const paste = {
    label: 'Paste',
    icon: 'pi pi-clipboard',
    command: () => handlePasteMember(),
  }

  selectedMember.value = payload?.item
  contextMenuItems.value = [
    ...(selectedMember.value
      ? [
          ...(canEdit(selectedMember.value)
            ? [
                {
                  label: 'Edit',
                  icon: 'pi pi-pencil',
                  command: () => {
                    if (selectedMember.value?.type === 'Filter') {
                      isEditMember.value = true
                      editingFilterInitial.value = {
                        filterProperty: selectedMember.value.filterProperty ?? null,
                        filterOp: selectedMember.value.filterOp ?? null,
                        filterValue: selectedMember.value.filterValue ?? null,
                      }
                      filterModalVisible.value = true
                    }
                    else if (selectedMember.value && inferIsManual(selectedMember.value)) {
                      const m = selectedMember.value
                      const which: MemberProperty = (m.key ? 'key' : m.name ? 'name' : 'tag')
                      addManualMemberInitial.value = {
                        propertyName: which,
                        propertyValue: m[which] ?? '',
                        relationship: m.relationship ?? 'Self',
                      }
                      isEditManualMember.value = true
                      addMemberModalVisible.value = true
                    }
                  },
                },
                { separator: true },
              ]
            : []),
          {
            label: 'Copy',
            icon: 'pi pi-copy',
            command: () => handleCopyMember(),
          },
          paste,
          {
            separator: true,
          },
          {
            label: 'Delete',
            icon: 'pi pi-trash text-danger-500',
            command: () => handleDeleteMember(),
          },
        ]
      : [paste]
    ),
  ]
  showContextMenu(payload?.event)
}

const handleDeleteMember = () => {
  // Flatten query members and remove selected member by id
  const flatten = (acc: string[], node: QueryMemberSet): void => {
    acc.push(node.id)
    if (node.subsets) {
      map(node.subsets, n => flatten(acc, n))
    }
  }

  const arr = [] as string[]
  map(queryMembers.value, n => flatten(arr, n))
  const index = arr.indexOf(selectedMember.value?.id || '')

  // if first index, focus the next item
  // if not first index, focus the previous item
  // if only one item, no focus
  let nextFocusId: string | undefined = undefined
  if (arr.length > 1 && index >= 0) {
    if (index === 0) {
      nextFocusId = arr[1] // Focus next item if first
    }
    else {
      nextFocusId = arr[index - 1] // Focus previous item otherwise
    }
  }

  if (selectedMember.value) {
    queryMembers.value = removeMembersByKeys(queryMembers.value, [selectedMember.value.id])
  }

  nextTick(() => focusItem(nextFocusId))
}

const removeMembersByKeys = (nodes: QueryMemberSet[], keysToRemove: string[]): QueryMemberSet[] => {
  return nodes
    .map((node) => {
      const filteredChildren = node.subsets ? removeMembersByKeys(node.subsets, keysToRemove) : []
      if (node.id && keysToRemove.includes(node.id)) {
        return null
      }
      node.subsets = filteredChildren
      return node
    })
    .filter((node): node is QueryMemberSet => node !== null)
}

const addMember = (node: TreeNode) => {
  const newQueryMember = new QueryMemberSet({
    id: v4(),
    key: node.key?.toString(),
    type: 'Member',
    relationship: 'Self',
  })
  const current = queryMembers.value
  let next: QueryMemberSet[] = []

  if (!selectedMember.value || selectedMember.value.type === 'Member') {
    next = [...current, newQueryMember]
  }
  else {
    const tree = cloneNodes(current)
    insertNode(newQueryMember, tree, selectedMember.value.id)
    next = tree
  }

  queryMembers.value = next
  selectedMember.value = undefined
}

const addNewFilterNode = (payload: { filterProperty: string, filterOp: string, filterValue: string }) => {
  const newNode = new QueryMemberSet({
    id: v4(),
    type: 'Filter',
    filterProperty: payload.filterProperty,
    filterOp: payload.filterOp,
    filterValue: payload.filterValue,
    subsets: [],
  })

  const current = queryMembers.value
  let next: QueryMemberSet[] = []

  if (!selectedMember.value || selectedMember.value.type === 'Member') {
    next = [...current, newNode]
  }
  else {
    const tree = cloneNodes(current)
    insertNode(newNode, tree, selectedMember.value.id)
    next = tree
  }

  queryMembers.value = next
  selectedMember.value = undefined
}

const updateExistingFilterNode = (payload: { filterProperty: string, filterOp: string, filterValue: string }) => {
  if (!selectedMember.value?.id) return
  const targetId = selectedMember.value.id

  const walk = (nodes: QueryMemberSet[]): QueryMemberSet[] =>
    nodes.map((n) => {
      const updated = new QueryMemberSet({
        ...n,
        id: n.id,
        subsets: n.subsets ? walk(n.subsets) : [],
      })

      if (n.id === targetId && n.type === 'Filter') {
        updated.filterProperty = payload.filterProperty
        updated.filterOp = payload.filterOp
        updated.filterValue = payload.filterValue
      }
      return updated
    })

  queryMembers.value = walk(queryMembers.value)
  selectedMember.value = undefined
}

const onFilterConfirm = (p: { filterProperty: string, filterOp: string, filterValue: string }) => {
  if (isEditMember.value) updateExistingFilterNode(p)
  else addNewFilterNode(p)
  isEditMember.value = false
  editingFilterInitial.value = undefined
}

const addNewManualMemberNode = (payload: { propertyName: MemberProperty, propertyValue: string, relationship: string, namedFilterId?: string }) => {
  const newNode = new QueryMemberSet({
    id: v4(),
    type: 'Member',
    relationship: payload.relationship,
  })

  newNode[payload.propertyName] = normalizeTag(payload.propertyName, payload.propertyValue)

  // Attach named filter metadata in the tag field so it survives QueryMemberSet.toJSON()
  if (payload.namedFilterId) {
    newNode.tag = `#namedFilter:${payload.namedFilterId}`
  }

  const current = queryMembers.value ?? []
  let next: QueryMemberSet[] = []

  if (!selectedMember.value || selectedMember.value.type === 'Member') {
    next = [...current, newNode]
  }
  else {
    const tree = cloneNodes(current)
    insertNode(newNode, tree, selectedMember.value.id)
    next = tree
  }

  queryMembers.value = next
  selectedMember.value = undefined
}

const updateExistingManualMemberNode = (payload: { propertyName: MemberProperty, propertyValue: string, relationship: string }) => {
  if (!selectedMember.value?.id) return
  const targetId = selectedMember.value.id

  const walk = (nodes: QueryMemberSet[]): QueryMemberSet[] =>
    nodes.map((n) => {
      const updated = new QueryMemberSet({
        ...n,
        subsets: n.subsets ? walk(n.subsets) : [],
      })

      if (n.id === targetId && inferIsManual(n)) {
        updated.key = undefined
        updated.name = undefined
        updated.tag = undefined
        updated[payload.propertyName] = normalizeTag(payload.propertyName, payload.propertyValue)
        updated.relationship = payload.relationship
      }
      return updated
    })

  const next = walk(queryMembers.value)
  queryMembers.value = next
  selectedMember.value = undefined
}

const onAddMemberConfirm = (p: { propertyName: MemberProperty, propertyValue: string, relationship: string, namedFilterId?: string }) => {
  if (isEditManualMember.value) {
    updateExistingManualMemberNode(p)
  }
  else {
    addNewManualMemberNode(p)
  }
  isEditManualMember.value = false
  addManualMemberInitial.value = undefined
  addMemberModalVisible.value = false
}

const handleCopyMember = () => {
  const copyMember = selectedMember.value
  if (copyMember) {
    const pasteable = {
      type: PasteableType.MemberSelectionPane,
      text: copyMember.name || copyMember.key,
      payload: copyMember,
    } as Pasteable
    writeClipboard(pasteable)
  }
}

const handlePasteMember = async () => {
  try {
    const payload = await readClipboard(PasteableType.MemberSelectionPane)
    if (!payload) return
    if (payload.type === 'Filter') {
      if (!payload.filterProperty || !payload.filterOp || !payload.filterValue) {
        throw new Error('Invalid filter payload')
      }
      addNewFilterNode({
        filterProperty: payload.filterProperty,
        filterOp: payload.filterOp,
        filterValue: payload.filterValue,
      })
    }
    else if (payload.type === 'Member') {
      const newNode = new QueryMemberSet({ ...payload, id: v4() })
      const current = queryMembers.value
      let next: QueryMemberSet[] = []

      if (!selectedMember.value || selectedMember.value.type === 'Member') {
        // insert after index of selected member
        const selectedIndex = current.findIndex(m => m.id === selectedMember.value?.id)
        if (selectedIndex >= 0) {
          next = [
            ...current.slice(0, selectedIndex + 1),
            newNode,
            ...current.slice(selectedIndex + 1),
          ]
        }
        else {
          next = [...current, newNode]
        }
      }
      else {
        const membersCopy = [...current]
        insertRecursively(membersCopy, newNode, selectedMember.value.id)
        next = membersCopy
      }
      queryMembers.value = next
      nextTick(() => focusItem(newNode.id))
    }
    else {
      addNewOperation(payload.type)
    }
  }
  catch {
    toast.add({
      severity: 'error',
      summary: t('common.paste-failed'),
      detail: t('common.invalid-clipboard-data'),
      life: 3000,
    })
  }
}

const customPropertyInput = ref('')

const addCustomProperty = () => {
  const val = customPropertyInput.value.trim()
  if (!val) return

  // Add to options if not present
  if (!selectedDimensionDefaultProperties.value.includes(val)) {
    selectedDimensionDefaultProperties.value.push(val)
  }
  // Add to selected properties if not present
  if (selectedDimensionQuery.value.properties && !selectedDimensionQuery.value.properties.includes(val)) {
    selectedDimensionQuery.value.properties.push(val)
  }
  customPropertyInput.value = ''
}

const sortQueue = ref<SortPayload[]>([])

const handleSort = (payload: SortPayload) => {
  sortQueue.value.push(payload)
  processSortQueue()
}

const findNode = (nodes: QueryMemberSet[], nodeId: string): QueryMemberSet | undefined => {
  for (const n of nodes) {
    if (n.id === nodeId) return n
    if (n.subsets) {
      const found = findNode(n.subsets, nodeId)
      if (found) return found
    }
  }
  return undefined
}

const processSortQueue = debounce(() => {
  // Process from shallowest level to deepest (to avoid conflicts)
  let newQueryMembers = cloneDeep(queryMembers.value)

  const sorted = sortQueue.value.sort((a, b) => a.level - b.level)
  for (const sortEvent of sorted) {
    const { node, members } = sortEvent
    if (!node) {
      newQueryMembers = members
    }
    else {
      const targetNode = findNode(newQueryMembers, node.id)
      if (!targetNode) continue
      targetNode.subsets = members
    }
  }
  queryMembers.value = newQueryMembers
  sortQueue.value = []
}, 10)

const containerRef = ref<HTMLElement | undefined>()
const handleBlur = () => {
  setTimeout(() => {
    if (containerRef.value?.contains(document.activeElement) || document.activeElement?.className.includes('p-contextmenu')) return
    selectedMember.value = undefined
  }, 10)
}

const handleKeyDown = (event: KeyboardEvent) => {
  event.stopPropagation()
  if (event.key === 'Delete') {
    handleDeleteMember()
  }
  if (event.ctrlKey) {
    if (event.key.toLowerCase() === 'c') {
      handleCopyMember()
    }
    else if (event.key.toLowerCase() === 'v') {
      handlePasteMember()
    }
  }
}


</script>

<template>
  <div
    ref="containerRef"
    class="flex flex-col gap-2 h-full min-h-[300px]"
    :tabindex="0"
    @focusout="handleBlur"
  >
    <div>
      <div class="grid grid-cols-2 gap-2 items-center">
        <div class="grid grid-cols-2 gap-2 items-center">
          <div>
            <FormControl
              v-slot="{ fieldValue }"
              label="Properties"
              :name="`${selectedDimensionKey}.properties`"
              class="!mt-0"
            >
              <MultiSelect
                v-model="fieldValue.value"
                display="chip"
                filter
                :options="selectedDimensionDefaultProperties"
                class="w-full"
                :max-selected-labels="1"
                :pt="{ option: { class: 'select-none'} }"
              />
            </FormControl>
          </div>
          <div>
            <InputGroup v-if="useDimensionRoles" class="h-full min-w-0 w-full">
              <FloatLabel variant="on">
                <InputText
                  v-model="customPropertyInput"
                  class="w-full"
                  @keyup.enter="addCustomProperty"
                />
                <label>Add property</label>
              </FloatLabel>
              <InputGroupAddon>
                <Button
                  icon="pi pi-plus"
                  severity="secondary"
                  @click="addCustomProperty"
                />
              </InputGroupAddon>
            </InputGroup>
          </div>

          <!--  -->
        </div>
        <div class="flex items-center justify-end pr-4">
          <FormControl
            v-slot="{ fieldValue }"
            :name="`${selectedDimensionKey}.postOrder`"
          >
            <div class="flex gap-2 items-center">
              <label class="select-none cursor-pointer">Post Order</label>
              <ToggleSwitch v-if="fieldValue != null" v-model="fieldValue.value" />
            </div>
          </FormControl>
        </div>
      </div>
    </div>

    <div v-if="isTree">
      <MemberSelectionRootMember
        v-if="selectedDimensionQuery"
        v-model:filtered-root="filteredRoot"
        v-model:dimension="selectedDimensionQuery"
      />
    </div>

    <div class="flex-grow relative grid grid-cols-2 gap-2">
      <div class="flex flex-col gap-2">
        <IconField>
          <InputIcon
            class="pi pi-tag cursor-pointer"
            :title="searchByCaption ? 'Caption' : 'Name'"
            @click="searchByCaption = !searchByCaption"
          />
          <InputText
            v-model="searchText"
            fluid
            :placeholder="'Search'"
            class="container-fluid"
          />
          <InputIcon class="pi pi-search cursor-pointer" />
        </IconField>

        <div class="flex-grow border rounded p-2 relative">
          <div class="absolute inset-0 overflow-auto p-1">
            <MemberSelectionListItems
              :search-by-caption="searchByCaption"
              :nodes="tree"
              :on-double-click-handler="(n: TreeNode) => addMember(n)"
              @keydown="handleKeyDown"
            />
          </div>
        </div>
      </div>

      <div class="h-full flex flex-col gap-2 border rounded-md p-2">
        <div class="flex">
          <Button
            v-tooltip.top="$t('components.query-modals.union')"
            text
            outlined
            severity="secondary"
            size="small"
            icon="pi pi-clone"
            @click="addNewOperation('Union')"
          />
          <Button
            v-tooltip.top="$t('components.query-modals.intersect')"
            text
            outlined
            severity="secondary"
            size="small"
            icon="pi pi-link"
            @click="addNewOperation('Intersect')"
          />
          <Button
            v-tooltip.top="$t('components.query-modals.exclude')"
            text
            outlined
            severity="secondary"
            size="small"
            icon="pi pi-ban"
            @click="addNewOperation('Exclude')"
          />
          <Button
            v-tooltip.top="$t('components.query-modals.range')"
            text
            outlined
            severity="secondary"
            size="small"
            icon="pi pi-arrows-h"
            @click="addNewOperation('Range')"
          />
          <Button
            v-tooltip.top="$t('components.query-modals.filter')"
            text
            outlined
            severity="secondary"
            size="small"
            icon="pi pi-filter"
            @click="() => { isEditMember = false; editingFilterInitial = undefined; filterModalVisible = true }"
          />
          <Button
            v-tooltip.top="$t('components.query-modals.add-member')"
            text outlined severity="secondary"
            size="small"
            icon="pi pi-plus" class="ms-auto"
            @click="() => {
              isEditManualMember = false
              addManualMemberInitial = { propertyName: 'key', propertyValue: '', relationship: 'Self' }
              addMemberModalVisible = true
            }"
          />
        </div>

        <div
          ref="draggableRef"
          class="flex-grow border rounded bg-gray-50 relative focus-visible:outline-none"
          :tabindex="0"
          @keydown="handleKeyDown"
        >
          <div class="absolute inset-0 overflow-auto p-1">
            <MemberNode
              v-if="queryMembers"
              v-model="queryMembers"
              v-model:selected-member="selectedMember"
              :search-by-caption="searchByCaption"
              :dimension-members="allDimensionMembers"
              :level="0"
              class="pe-2"
              @item-context="openContextMenu"
              @keydown="handleKeyDown"
              @sort="handleSort"
              @contextmenu.prevent="openContextMenu({ event: $event, item: undefined })"
            />
          </div>
        </div>

        <ContextMenu
          ref="menu"
          :model="contextMenuItems"
        />

        <FilterEditorDialog
          v-model:visible="filterModalVisible"
          :title="isEditMember ? 'Edit Filter' : 'Filter Editor'"
          :properties="selectedDimensionDefaultProperties"
          :initial-values="editingFilterInitial"
          @confirm="onFilterConfirm"
        />

        <AddMemberDialog
          v-model:visible="addMemberModalVisible"
          :title="isEditManualMember ? 'Edit Member' : 'Add member'"
          :initial-values="addManualMemberInitial"
          :named-filters="namedFilters"
          @confirm="onAddMemberConfirm"
        />

      </div>
    </div>
  </div>
</template>
