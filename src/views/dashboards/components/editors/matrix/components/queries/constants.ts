let queryCounter = 0

/**
 * Generate a unique query name for use in matrix widget configurations.
 */
export const generateQueryName = (): string => {
  queryCounter += 1
  return `Query_${queryCounter}_${Date.now()}`
}
