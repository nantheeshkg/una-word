/**
 * Shared utility functions for ModelQuery calculations.
 * Extracted from excel.ts to avoid circular dependencies.
 */

/**
 * Count QueryMemberSet entries (recursive — handles subsets).
 */
export const countMemberSets = (members: any[]): number => {
    let count = 0
    for (const ms of members) {
        if (ms.key || ms.caption) {
            count += 1
        }
        if (Array.isArray(ms.subsets) && ms.subsets.length > 0) {
            count += countMemberSets(ms.subsets)
        }
    }
    return count
}

/**
 * Calculate the number of dimension members in a QueryAxis.
 * Structure: QueryAxis.ranges[] → QueryAxisRange.dimensions[] → DimensionQuery.members[] → QueryMemberSet
 */
export const countAxisMembers = (axis: any): number => {
    if (!axis || !Array.isArray(axis.ranges)) {
        return 1
    }

    let totalMembers = 0
    for (const range of axis.ranges) {
        if (Array.isArray(range.dimensions)) {
            for (const dim of range.dimensions) {
                if (Array.isArray(dim.members) && dim.members.length > 0) {
                    totalMembers += countMemberSets(dim.members)
                } else {
                    totalMembers += 1
                }
            }
        }
    }

    return Math.max(totalMembers, 1)
}

/**
 * Sanitize a ModelQuery object for use outside of Vue's reactive system.
 * - Strips Vue/VeeValidate reactive proxies via JSON round-trip
 * - Enriches with defaultRowCount / defaultColumnCount for Excel grid sizing
 *
 * Call this in consumer components (QueryEditorApp, GridEditorApp) before
 * sending the query to the parent/Excel, so the client's ModelQueryEditor
 * can remain unmodified.
 */
export const sanitizeModelQuery = (modelQueryValue: any): Record<string, unknown> => {
    // Capture custom grid config properties BEFORE JSON round-trip.
    // These are not part of the official ModelQuery class, so toJSON() drops them.
    const insertRows = modelQueryValue.insertRows
    const insertColumns = modelQueryValue.insertColumns
    const deleteRows = modelQueryValue.deleteRows
    const deleteColumns = modelQueryValue.deleteColumns
    const allowRetrieve = (modelQueryValue as any).allowRetrieve
    const allowSave = (modelQueryValue as any).allowSave
    const fillMissingValues = modelQueryValue.fillMissingValues
    const forceUpdate = (modelQueryValue as any).forceUpdate
    const headersAsText = (modelQueryValue as any).headersAsText

    // 1. Strip reactive proxies via JSON round-trip
    const plain = JSON.parse(JSON.stringify(modelQueryValue))

    // 2. Restore custom grid config properties that toJSON() dropped.
    // Apply defaults matching GridEditorApp.vue so new grids always have these set.
    plain.insertRows = insertRows ?? true
    plain.insertColumns = insertColumns ?? true
    plain.deleteRows = deleteRows ?? true
    plain.deleteColumns = deleteColumns ?? true
    plain.allowRetrieve = allowRetrieve ?? true
    plain.allowSave = allowSave ?? false
    plain.fillMissingValues = fillMissingValues ?? false
    plain.forceUpdate = forceUpdate ?? false
    plain.headersAsText = headersAsText ?? true

    // 3. Enrich with default member counts for Excel grid sizing
    const axes = plain.axes as any[] | undefined
    if (!plain.defaultRowCount) {
        plain.defaultRowCount = axes && axes[1] ? countAxisMembers(axes[1]) : 1
    }
    if (!plain.defaultColumnCount) {
        plain.defaultColumnCount = axes && axes[0] ? countAxisMembers(axes[0]) : 1
    }

    return plain
}
