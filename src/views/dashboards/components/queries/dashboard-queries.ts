import { ModelQuery } from '@/apiclient/client'

/**
 * Migrate a ModelQuery to the latest schema version.
 * Currently a pass-through — extend as the query format evolves.
 */
export const migrateModelQueryToNewVersion = (query: ModelQuery): ModelQuery => {
  return new ModelQuery(query)
}
