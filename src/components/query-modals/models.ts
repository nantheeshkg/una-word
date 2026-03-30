import type { DimensionQuery, ModelQuery } from '@/apiclient/client'

// TODO: Rename both of these properties to "query"

export class ModelQueryContext {
  modelQuery: ModelQuery = null!
}

export class DimensionQueryContext {
  modelQuery: DimensionQuery = null!
}
