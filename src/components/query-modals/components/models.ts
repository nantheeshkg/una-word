import type { DimensionPropertyBaseDto, DimensionQuery, QueryMemberSet } from '@/apiclient/client'

export type DimensionQueryWithChildren = DimensionQuery & {
  children: DimensionQuery[]
  expanded: boolean
  id: string
  propertiesCombo: DimensionPropertyBaseDto[]
}

export type MemberProperty = 'key' | 'name' | 'tag'

export type SortPayload = { node: QueryMemberSet | undefined, level: number, members: QueryMemberSet[] }
