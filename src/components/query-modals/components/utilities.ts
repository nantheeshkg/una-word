import { DimensionMember, DimensionQuery, QueryMemberSet, RequestType, type ModelDimensionDto, type ModelDto } from '@/apiclient/client'
import type { DimensionQueryWithChildren, MemberProperty } from './models'
import { v4 } from 'uuid'

export const FILTERS = 'filters'
export const HIERARCHIES = 'hierarchies'
export const ROWS = 'rows'
export const COLUMNS = 'columns'

export const isTrendOrMeasure = (el: DimensionQuery | undefined) => {
  if (!el) return false
  return el.dimension === '@Measure' || el.dimension === '@Trend' || el.dimensionRole === 'Measure' || el.dimensionRole === 'Trend'
}

const elementHasName = (element: HTMLElement, name: string) => element.getAttribute('name') === name
export const isFilters = (element: HTMLElement) => elementHasName(element, FILTERS)
export const isHierarchies = (element: HTMLElement) => elementHasName(element, HIERARCHIES)
export const isRows = (element: HTMLElement) => elementHasName(element, ROWS)
export const isColumns = (element: HTMLElement) => elementHasName(element, COLUMNS)

const getHierarchies = (modelDimensions: ModelDimensionDto[]): DimensionQueryWithChildren[] => {
  return modelDimensions.map((d) => {
    // Create the base DimensionQuery object with additional properties
    const baseDimension = Object.assign(DimensionQuery.fromJS({
      dimension: d.dimension?.name,
      dimensionRole: d.dimensionRole,
      model: d.modelName,
      members: [],
      postOrder: false,
      securityProfile: undefined,
    }), {
      id: v4(),
      expanded: false,
      propertiesCombo: d.dimension?.properties,
    }) as DimensionQueryWithChildren

    // Map hierarchies to children and create their own DimensionQuery objects
    const children = d.dimension?.hierarchies?.filter(a => a.name).map((h) => {
      return Object.assign(DimensionQuery.fromJS({
        dimension: d.dimension?.name,
        dimensionRole: d.dimensionRole,
        model: d.modelName,
        members: [],
        hierarchy: h.name,
        postOrder: false,
        securityProfile: undefined,
      }), {
        id: v4(),
        propertiesCombo: d.dimension?.properties,
      })
    }) || []

    // Return the base dimension object with the children property
    return Object.assign(baseDimension, {
      children,
    })
  })
}

const getHierarchyRoles = (roles: string[]): DimensionQueryWithChildren[] => {
  return roles.map((a) => {
    const base = DimensionQuery.fromJS({
      dimensionRole: a,
      members: [],
      postOrder: false,
      securityProfile: undefined,
    })

    return Object.assign(base, {
      id: v4(),
      expanded: false,
      propertiesCombo: [],
      children: [] as DimensionQueryWithChildren[],
    }) as DimensionQueryWithChildren
  })
}

export const initHierarchies = (
  useDimensionRoles: boolean,
  selectedModel: string | undefined,
  requestType: RequestType | undefined,
  models: ModelDto[] | undefined,
  roles: string[],
) => {
  if (!models) return []

  let allHierarchies: DimensionQueryWithChildren[] = []

  const defaultModel = models?.find(m => m.model.defaultModel)
  const model = selectedModel || defaultModel?.model?.name
  const selectedModelData = models?.find(a => a.model.name === model)
  allHierarchies = useDimensionRoles ? getHierarchyRoles(roles) : getHierarchies(selectedModelData?.modelDimensions || [])
  allHierarchies.unshift(Object.assign({
    ...new DimensionQuery({
      dimension: useDimensionRoles ? undefined : '@Trend',
      members: [],
      dimensionRole: 'Trend',
    }),
    id: v4(),
    children: [],
    expanded: false,
  }),
  )
  allHierarchies.unshift(Object.assign({
    ...new DimensionQuery({
      dimension: useDimensionRoles ? undefined : '@Measure',
      members: [],
      dimensionRole: 'Measure',
    }),
    id: v4(),
    children: [],
    expanded: false,
  }),
  )

  let dataSpecificHierarchies

  switch (requestType) {
    case RequestType.Stats:
      dataSpecificHierarchies = allHierarchies
      break
    case RequestType.Metrics:
      dataSpecificHierarchies = allHierarchies.filter(a => a.dimension !== '@Trend' && a.dimensionRole !== 'Trend' && a.dimensionRole !== 'Stage')
      break
    case RequestType.Cohort:
    default:
      dataSpecificHierarchies = allHierarchies.filter(a => a.dimension !== '@Trend' && a.dimensionRole !== 'Trend' && a.dimensionRole !== 'Cohort')
      break
  }

  return dataSpecificHierarchies
}

export const inferIsManual = (m: QueryMemberSet | undefined): boolean => {
  if (!m) return false
  if (m.type !== 'Member') return false
  const c = (m.key ? 1 : 0) + (m.name ? 1 : 0) + (m.tag ? 1 : 0)
  return c === 1
}

export const getDisplayName = (
  m: QueryMemberSet,
  members: DimensionMember[] | undefined,
  searchByCaption: boolean = false,
) => {
  const member = members?.find(a => a.id?.toString() === m.key)
  let foundName
  if (member) {
    foundName = searchByCaption ? (member.caption || member.name) : member.name
  }

  return foundName || m.name || m.key || m.tag || undefined
}

export const normalizeTag = (name: MemberProperty, value: string) =>
  name === 'tag' && value && !value.startsWith('#') ? `#${value}` : value

export const cloneNodes = (nodes: QueryMemberSet[]): QueryMemberSet[] =>
  nodes.map(n => new QueryMemberSet({
    ...n,
    subsets: n.subsets ? cloneNodes(n.subsets) : [],
  }))

export const insertNode = (newNode: QueryMemberSet, nodes: QueryMemberSet[], pid: string): boolean => {
  for (const n of nodes) {
    if (n.id === pid) {
      if (!n.subsets) n.subsets = []
      n.subsets = [...n.subsets, newNode]
      return true
    }
    if (n.subsets?.length && insertNode(newNode, n.subsets, pid)) return true
  }
  return false
}
