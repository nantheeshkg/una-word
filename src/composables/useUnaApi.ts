/** useUnaApi — composable for all Una API interactions. */
import { usePivotStore } from './usePivotStore'
import * as Api from '../services/api'
import * as Excel from '../services/excel'

interface LinkData {
    una_model?: string
    una_dimensions?: Record<string, string>
    una_dimension_details?: DimensionDetail[]
    linked_at?: string
}

interface DimensionDetail {
    dimension_name: string
    member_id: string | null
    member_name: string
    member_key: string | null
    relationship?: string
}

interface Query {
    model: string
    dimensions: Record<string, string>
    _cellAddress?: string
}

export const useUnaApi = () => {
    const { state, showToast } = usePivotStore()

    // ─── Models ────────────────────────────────────────────────────
    const fetchModels = async (): Promise<void> => {
        state.unaLoading.models = true
        state.unaErrors.models = null
        try {
            const res = await Api.getUnaModels() as { response?: unknown[]; models?: unknown[] } | unknown[]
            // Handle different response formats
            if (Array.isArray(res)) {
                state.unaModels = res
            } else if (res?.response && Array.isArray(res.response)) {
                state.unaModels = res.response
            } else if (res?.models) {
                state.unaModels = res.models
            } else {
                state.unaModels = []
            }
            console.log('[UnaAPI] Loaded models:', state.unaModels.length)
        } catch (e) {
            state.unaErrors.models = 'Failed to load models'
            console.error('[UnaAPI] Fetch models error:', e)
        } finally {
            state.unaLoading.models = false
        }
    }

    // Track which model's dimensions are currently loaded
    let _lastLoadedModel: string | null = null

    // ─── On model selection change ─────────────────────────────────
    const onModelChange = async (modelName: string | undefined, preserveDimensions = false): Promise<void> => {
        if (!modelName) {
            state.unaSelectedModelDimensions = []
            state.unaDimensionMembers = {}
            state.unaDimensionPlacement = {}
            if (!preserveDimensions) state.unaMapping.dimensions = {}
            return
        }

        // When preserving dimensions (Cell Details restore) and the model hasn't changed,
        // skip the full refetch — dimensions and members are already loaded.
        // This avoids a brief UI flash where state.unaLoading.dimensions toggles true→false.
        if (preserveDimensions
            && _lastLoadedModel === modelName
            && state.unaSelectedModelDimensions.length > 0) {
            console.log('[UnaAPI] onModelChange — model unchanged, skipping refetch')
            return
        }

        state.unaLoading.dimensions = true
        state.unaErrors.dimensions = null
        if (!preserveDimensions) state.unaMapping.dimensions = {}

        try {
            // Find the selected model object
            const selectedModel = state.unaModels.find(
                (m: any) => (m.model?.name || m.name) === modelName
            )

            let dims: any[] = []
            if (selectedModel) {
                // Extract dimensions from model object
                dims = (selectedModel as any).modelDimensions ||
                    (selectedModel as any).model?.dimensions ||
                    (selectedModel as any).dimensions || []
            } else {
                // Fallback: fetch dimensions via API
                const res = await Api.getUnaDimensions(modelName) as any
                const data = res?.response || res || []
                if (Array.isArray(data)) {
                    dims = data
                } else if (data && data.dimensions) {
                    dims = data.dimensions
                }
            }

            // Standardize dims array: each element should be { dimension: { name: '...' } }
            dims = dims.map(d => {
                if (typeof d === 'string') return { dimension: { name: d } }
                if (d && typeof d.dimension === 'string') return { dimension: { name: d.dimension } }
                if (d && !d.dimension && d.name) return { dimension: { name: d.name } }
                if (d && d.dimension && typeof d.dimension === 'object') return d
                // Final fallback
                return { dimension: { name: String(d.name || d.caption || d) } }
            })

            // Ensure @Measure is present
            const hasMeasureDim = dims.some(d => {
                const dName = d.dimension?.name || d.name
                return dName === '@Measure'
            })

            if (!hasMeasureDim) {
                dims.unshift({ dimension: { name: '@Measure' } })
            }

            state.unaSelectedModelDimensions = dims
            _lastLoadedModel = modelName!
            console.log('[UnaAPI] Extracted dimensions:', dims)
            console.log('[UnaAPI] Model dimensions count:', dims.length)

            // Fetch members for each dimension
            state.unaDimensionMembers = {}
            for (const dim of dims) {
                const dimName = dim.dimension?.name || dim.name
                if (dimName) {
                    fetchDimensionMembers(dimName)
                }
            }
        } catch (e) {
            state.unaErrors.dimensions = 'Failed to load dimensions'
            console.error('[UnaAPI] Fetch dimensions error:', e)
        } finally {
            state.unaLoading.dimensions = false
        }
    }

    // ─── Dimension Members ─────────────────────────────────────────
    const fetchDimensionMembers = async (dimensionName: string): Promise<void> => {
        if (!dimensionName) return
        state.unaLoading.members[dimensionName] = true
        state.unaErrors.members[dimensionName] = null

        try {
            const res = await Api.getUnaDimensionMembers(dimensionName) as { response?: unknown[]; members?: unknown[] } | unknown[]
            const members = Array.isArray(res)
                ? res
                : (res?.response || res?.members || [])
            state.unaDimensionMembers[dimensionName] = members
            console.log(`[UnaAPI] Loaded ${members.length} members for ${dimensionName}`)

            // Try to restore pending dimension selections
            restorePendingDimensionSelections()
        } catch (e) {
            state.unaErrors.members[dimensionName] = 'Failed to load'
            console.error(`[UnaAPI] Fetch members for ${dimensionName} error:`, e)
        } finally {
            state.unaLoading.members[dimensionName] = false
        }
    }

    // ─── Restore pending selections (when loading from saved link) ─
    const restorePendingDimensionSelections = (): void => {
        if (!state.unaPendingRestore) return

        const pending = state.unaPendingRestore
        const details = pending.dimensionDetails || []
        const simpleDims = pending.dimensions || {}

        if (details.length > 0) {
            for (const detail of details) {
                const d = detail as any
                const dimName = d.dimension_name
                const relationship = d.relationship || 'Self'
                const isNonSelfRelationship = relationship !== 'Self'
                const members = state.unaDimensionMembers[dimName]

                // Strip relationship label from member_name for matching
                // e.g., "Revenue → Leaf Descendants" → "Revenue"
                const baseMemberName = d.member_name?.split(' → ')[0] || d.member_name

                console.log(`[UnaAPI] Restoring detail for ${dimName}, searching for:`, d.member_id, d.member_name, `relationship: ${relationship}`)
                if (members && members.length > 0) {
                    const match = members.find(
                        (m: any) =>
                            String(m.id) === String(d.member_id) ||
                            String(m.key) === String(d.member_key || d.member_id) ||
                            m.name === baseMemberName ||
                            m.caption === baseMemberName
                    )
                    if (match) {
                        console.log(`[UnaAPI] Match found for ${dimName}:`, (match as any).name || (match as any).caption, `relationship: ${relationship}`)
                        if (isNonSelfRelationship) {
                            // For non-Self relationships, keep the display string with relationship label
                            // so the Cell Details UI shows e.g., "Revenue → Leaf Descendants" or just
                            // the resolved member name if we already resolved it from headers
                            state.unaMapping.dimensions[dimName] = d.member_name
                        } else {
                            state.unaMapping.dimensions[dimName] = match
                        }
                    } else if (isNonSelfRelationship) {
                        // For non-Self relationships, the resolved member may not be in the
                        // dimension members list (since it was resolved from the API).
                        // Keep the display string as-is.
                        console.log(`[UnaAPI] No direct match for ${dimName} (${relationship}), using display name: "${d.member_name}"`)
                        state.unaMapping.dimensions[dimName] = d.member_name
                    } else {
                        console.warn(`[UnaAPI] No match found for ${dimName} among ${members.length} members`)
                    }
                } else {
                    console.log(`[UnaAPI] No members loaded yet for ${dimName}`)
                }
            }
        }

        // Also check simple values if not already set by details
        for (const [dimName, memberVal] of Object.entries(simpleDims)) {
            if (state.unaMapping.dimensions[dimName]) continue

            const members = state.unaDimensionMembers[dimName]
            if (members && members.length > 0) {
                const match = members.find((m: any) =>
                    m.name === memberVal ||
                    m.caption === memberVal ||
                    String(m.id) === String(memberVal) ||
                    String(m.key) === String(memberVal)
                )
                if (match) {
                    state.unaMapping.dimensions[dimName] = match
                }
            }
        }

        // Check if all dimensions are resolved
        const pendingDims = state.unaSelectedModelDimensions.filter((dim: any) => {
            const dimName = dim.dimension?.name || dim.name
            return dimName && (!state.unaDimensionMembers[dimName] || state.unaDimensionMembers[dimName].length === 0)
        })

        if (pendingDims.length === 0) {
            console.log('[UnaAPI] All dimensions resolved, clearing pending restore')
            state.unaPendingRestore = null
        } else {
            console.log(`[UnaAPI] Still waiting for members: ${pendingDims.map((d: any) => d.dimension?.name || d.name).join(', ')}`)
        }
    }

    // ─── Link Una Data to Cell ─────────────────────────────────────
    const linkUnaData = async (): Promise<void> => {
        if (!state.unaMapping.selectedModel) {
            showToast('error', '', 'Please select a model')
            return
        }

        try {
            const cellInfo = await Excel.getActiveCellAddress()
            const cellRef = cellInfo.cellRef

            // Build dimension details
            const dimensionDetails: DimensionDetail[] = []
            const dimensionsSimple: Record<string, string> = {}

            for (const [dimName, memberObj] of Object.entries(state.unaMapping.dimensions)) {
                if (memberObj) {
                    const member = memberObj as { id?: string; name?: string; caption?: string; key?: string }
                    dimensionDetails.push({
                        dimension_name: dimName,
                        member_id: member.id || null,
                        member_name: member.name || member.caption || String(memberObj),
                        member_key: member.key || null,
                    })
                    dimensionsSimple[dimName] = member.name || member.caption || String(memberObj)
                }
            }

            const unaLinkData: LinkData = {
                una_model: state.unaMapping.selectedModel,
                una_dimensions: dimensionsSimple,
                una_dimension_details: dimensionDetails,
                linked_at: new Date().toISOString(),
            }

            // Save to Excel storage
            await Excel.saveLinkToExcel(state.worksheetId, cellRef, unaLinkData)

            // Update setData
            state.setData[cellRef] = ''
            state.showIds = Object.keys(state.setData).length

            showToast('success', '', 'Una data linked to cell ' + cellRef)
            console.log('[UnaAPI] Linked data to cell:', cellRef, unaLinkData)
        } catch (e) {
            console.error('[UnaAPI] Link Una data failed:', e)
            showToast('error', '', 'Failed to link data: ' + (e as Error).message)
        }
    }

    // ─── Link Una Cell Map (Complex JSON) ──────────────────────────
    const linkCellMapData = async (): Promise<void> => {
        if (!state.unaMapping.selectedModel) {
            showToast('error', '', 'Please select a model')
            return
        }

        try {
            const cellInfo = await Excel.getActiveCellAddress()
            const cellRef = cellInfo.cellRef

            // Build dimensions structure for ModelQuery
            const axes: any[] = []
            const filters: any[] = []
            const placement: Record<string, 'filter' | 'column' | 'row'> = {}

            let axesCount = 0
            for (const [dimName, memberObj] of Object.entries(state.unaMapping.dimensions)) {
                if (!memberObj) continue
                const member = memberObj as any
                const memberData = {
                    type: 'Member',
                    key: member.key || member.id || member.name,
                    name: member.name || member.caption || String(memberObj),
                    tag: member.tag || null,
                    relationship: 'Self'
                }

                if (dimName === '@Measure' || dimName === 'Measure') {
                    filters.push({
                        dimension: dimName,
                        dimensionRole: 'Measure',
                        members: [memberData]
                    })
                    placement[dimName] = 'filter'
                } else if (axesCount < 2) {
                    axes.push({
                        directJoin: false,
                        includeEmpty: true,
                        dimensions: [{
                            dimension: dimName,
                            postOrder: false,
                            members: [memberData]
                        }]
                    })
                    placement[dimName] = axesCount === 0 ? 'column' : 'row'
                    axesCount++
                } else {
                    filters.push({
                        dimension: dimName,
                        postOrder: false,
                        members: [memberData]
                    })
                    placement[dimName] = 'filter'
                }
            }

            state.unaDimensionPlacement = placement

            const queryJson = {
                queries: {
                    [cellRef]: {
                        model: state.unaMapping.selectedModel,
                        requestType: 2,
                        axes: axes,
                        filters: filters,
                        timePerspective: 1,
                        checkLID: false
                    }
                }
            }

            // Save to Excel storage
            console.log(`[UnaAPI] Saving link to sheet: "${state.worksheetId}" at ${cellRef}`)
            await Excel.saveLinkToExcel(state.worksheetId, cellRef, queryJson)

            // Update setData
            state.setData[cellRef] = ''
            state.showIds = Object.keys(state.setData).length

            console.log('[UnaAPI] Linked cell map to cell:', cellRef, queryJson)
        } catch (e) {
            console.error('[UnaAPI] Link Cell Map failed:', e)
            throw e
        }
    }

    const deleteCellLink = async (): Promise<void> => {
        try {
            const cellInfo = await Excel.getActiveCellAddress()
            const cellRef = cellInfo.cellRef

            await Excel.deleteLinkFromExcel(state.worksheetId, cellRef)

            if (state.setData.hasOwnProperty(cellRef)) {
                delete state.setData[cellRef]
                state.showIds = Object.keys(state.setData).length
            }

            // Clear UI mapping for active cell
            state.unaMapping.selectedModel = ''
            state.unaMapping.dimensions = {}
            state.unaSelectedModelDimensions = []
            state.unaDimensionPlacement = {}
            state.unaPendingRestore = null

            showToast('success', '', 'Link deleted for ' + cellRef)
        } catch (e) {
            showToast('error', '', 'Failed to delete link')
            throw e
        }
    }

    const restoreMapping = async (linkData: any): Promise<void> => {
        console.log('[UnaAPI] Restoring mapping from data:', linkData)
        if (!linkData) return

        // ── Always clear previous state before restoring ──
        state.unaMapping.dimensions = {}
        state.unaDimensionPlacement = {}
        state.unaPendingRestore = null

        if (linkData.una_model) {
            // Traditional LinkData
            state.unaMapping.selectedModel = linkData.una_model
            state.unaPendingRestore = {
                dimensions: linkData.una_dimensions,
                dimensionDetails: linkData.una_dimension_details
            }
            await onModelChange(linkData.una_model, true)
        } else if (linkData.queries) {
            // Complex JSON structure
            const cellRefs = Object.keys(linkData.queries)
            if (cellRefs.length === 0) return

            const cellRef = cellRefs[0]
            const query = linkData.queries[cellRef]
            if (query) {
                state.unaMapping.selectedModel = query.model

                const dims: Record<string, string> = {}
                const details: DimensionDetail[] = []
                const placement: Record<string, 'filter' | 'column' | 'row'> = {}

                // Cell position within the grid (provided by findModelQueryForCell)
                const cellRowOffset: number | undefined = linkData._cellRowOffset
                const cellColOffset: number | undefined = linkData._cellColOffset

                // ─── Helper: get the relationship label for display ───
                const getRelationshipLabel = (rel: string | undefined): string => {
                    if (!rel || rel === 'Self') return ''
                    // Convert camelCase to spaced label
                    const labels: Record<string, string> = {
                        Children: 'Children',
                        SelfAndChildren: 'Self & Children',
                        Descendants: 'Descendants',
                        SelfAndDescendants: 'Self & Descendants',
                        LeafDescendants: 'Leaf Descendants',
                        Parent: 'Parent',
                        FirstSibling: 'First Sibling',
                        LastSibling: 'Last Sibling',
                        PrevSibling: 'Previous Sibling',
                        NextSibling: 'Next Sibling',
                        Set: 'Set',
                    }
                    return labels[rel] || rel
                }

                // ─── processDim: extracts first member from a DimensionQuery ───
                // Handles QueryMemberSet with subsets (nested members)
                // When the stored member has no name (only key), looks it up from loaded members
                const processDim = (d: any, axisPlacement: 'filter' | 'column' | 'row') => {
                    const dimName = d.dimension
                    let member = d.members?.[0]
                    const relationship = member?.relationship || 'Self'
                    // Handle QueryMemberSet with subsets (the API model uses `subsets`, not `members`)
                    if (member && member.subsets && Array.isArray(member.subsets) && member.subsets.length > 0) {
                        member = member.subsets[0]
                    }
                    if (dimName && member) {
                        let baseName = member.caption || member.name || ''
                        // If name is missing or looks like a raw number, look up from loaded members
                        if (!baseName || /^\d+$/.test(String(baseName))) {
                            const loadedMembers = state.unaDimensionMembers[dimName]
                            if (loadedMembers && loadedMembers.length > 0) {
                                const keyStr = String(member.key)
                                const match = loadedMembers.find(
                                    (m: any) =>
                                        String(m.id) === keyStr ||
                                        String(m.key) === keyStr ||
                                        String(m.uniqueName) === keyStr
                                )
                                if (match) baseName = (match as any).caption || (match as any).name || baseName
                            }
                            if (!baseName) baseName = String(member.key)
                        }
                        const relLabel = getRelationshipLabel(relationship)
                        const memberName = relLabel ? `${baseName} → ${relLabel}` : baseName
                        dims[dimName] = memberName
                        details.push({
                            dimension_name: dimName,
                            member_id: String(member.key),
                            member_name: memberName,
                            member_key: String(member.key),
                            relationship: relationship,
                        })
                        placement[dimName] = axisPlacement
                    }
                }


                // ─── Eagerly fetch sheet-level header ranges once (for non-Self resolution) ───
                // Use the exact MQ name to look up header ranges if available (from findModelQueryForCell).
                // Falls back to searching by model name across all sheet queries.
                let cachedModelQuery: { colHeadersRange: string; rowHeadersRange: string } | null = null
                const hasOffsets = cellColOffset !== undefined || cellRowOffset !== undefined
                const mqName: string | undefined = linkData._mqName
                if (hasOffsets) {
                    try {
                        const sheetInfo = await Excel.getActiveWorksheetInfo()
                        const modelQueries = await Excel.getAllModelQueriesForSheet(sheetInfo.worksheetName)
                        // Prefer exact name match, fall back to model match
                        const matchingMQ = (mqName
                            ? modelQueries.find(mq => mq.name === mqName)
                            : null
                        ) || modelQueries.find(mq => {
                            try { return (mq.query as any).model === query.model }
                            catch { return false }
                        })
                        if (matchingMQ) {
                            cachedModelQuery = {
                                colHeadersRange: matchingMQ.colHeadersRange,
                                rowHeadersRange: matchingMQ.rowHeadersRange,
                            }
                            console.log('[UnaAPI] Resolved header ranges from MQ:', matchingMQ.name,
                                'colHeaders:', cachedModelQuery.colHeadersRange,
                                'rowHeaders:', cachedModelQuery.rowHeadersRange)
                        }
                    } catch (e) {
                        console.warn('[UnaAPI] Could not pre-fetch model query header ranges:', e)
                    }
                }

                // ─── Process axes with optional cell-position resolution ───
                // If cell offsets are provided, try to resolve specific member at position.
                // ─── Helper: look up a display name for a member key from loaded dimension members ───
                const lookupMemberName = (dimName: string, memberKey: any): string | null => {
                    const members = state.unaDimensionMembers[dimName]
                    if (!members || members.length === 0) return null
                    const keyStr = String(memberKey)
                    const match = members.find(
                        (m: any) =>
                            String(m.id) === keyStr ||
                            String(m.key) === keyStr ||
                            String(m.uniqueName) === keyStr
                    )
                    if (match) return (match as any).caption || (match as any).name || null
                    return null
                }

                // ─── processAxisDim: resolve column/row dimension member at the clicked cell ───
                //
                // Priority order for display name:
                //   1. Excel header text (always the most reliable — it's what the grid shows)
                //   2. Position-based member with name lookup from loaded dimension members
                //   3. Member name/caption from the stored query
                //   4. Raw member key (last resort)
                //
                // dimIndexOnAxis: when multiple dimensions share the same axis (e.g., 2 column dims),
                // the header range has multiple rows (for columns) or columns (for rows).
                const processAxisDim = async (d: any, axisIndex: number, dimIndexOnAxis: number = 0) => {
                    const dimName = d.dimension
                    let member = d.members?.[0]
                    const relationship = member?.relationship || 'Self'
                    const isNonSelfRelationship = relationship !== 'Self'
                    // Handle QueryMemberSet with subsets (the API model uses `subsets`, not `members`)
                    if (member && member.subsets && Array.isArray(member.subsets) && member.subsets.length > 0) {
                        member = member.subsets[0]
                    }

                    const axisPlacement: 'column' | 'row' = axisIndex === 0 ? 'column' : 'row'
                    const offset = axisIndex === 0 ? cellColOffset : cellRowOffset

                    // ── Priority 1: Read display name from the Excel header range ──
                    // This works for ALL relationship types (Self, Children, LeafDescendants, etc.)
                    // because the headers always contain the resolved display text.
                    if (cachedModelQuery && offset !== undefined && offset >= 0) {
                        try {
                            const headerRangeName = axisIndex === 0
                                ? cachedModelQuery.colHeadersRange
                                : cachedModelQuery.rowHeadersRange

                            if (headerRangeName) {
                                const headerValue = await Excel.readCellFromRange(
                                    headerRangeName,
                                    axisIndex === 0 ? dimIndexOnAxis : offset,
                                    axisIndex === 0 ? offset : dimIndexOnAxis
                                )
                                if (headerValue && String(headerValue).trim()) {
                                    const resolvedName = String(headerValue).trim()
                                    dims[dimName] = resolvedName
                                    details.push({
                                        dimension_name: dimName,
                                        member_id: String(member?.key || ''),
                                        member_name: resolvedName,
                                        member_key: String(member?.key || ''),
                                        relationship: relationship,
                                    })
                                    placement[dimName] = axisPlacement
                                    console.log(`[UnaAPI] ✅ Resolved ${dimName} from Excel header[${dimIndexOnAxis}] at offset ${offset}: "${resolvedName}"`)
                                    return
                                }
                            }
                        } catch (e) {
                            console.warn(`[UnaAPI] Header reading failed for ${dimName}:`, e)
                        }
                    }

                    // ── Priority 2: Position-based member resolution (Self with multiple members) ──
                    let resolvedFromPosition = false
                    if (offset !== undefined && d.members?.length > 1) {
                        if (offset >= 0 && offset < d.members.length) {
                            let posMember = d.members[offset]
                            if (posMember && posMember.subsets && Array.isArray(posMember.subsets) && posMember.subsets.length > 0) {
                                posMember = posMember.subsets[0]
                            }
                            if (posMember) {
                                member = posMember
                                resolvedFromPosition = true
                            }
                        }
                    }

                    // ── Resolve display name: try member name, then loaded members lookup, then key ──
                    if (dimName && member) {
                        let displayName = member.caption || member.name || ''

                        // If name is missing or looks like a raw number, look it up from loaded members
                        if (!displayName || /^\d+$/.test(String(displayName))) {
                            const lookedUp = lookupMemberName(dimName, member.key)
                            if (lookedUp) {
                                displayName = lookedUp
                            } else {
                                displayName = displayName || String(member.key)
                            }
                        }

                        const relLabel = getRelationshipLabel(relationship)
                        const memberName = (resolvedFromPosition || !isNonSelfRelationship)
                            ? displayName
                            : (relLabel ? `${displayName} → ${relLabel}` : displayName)
                        dims[dimName] = memberName
                        details.push({
                            dimension_name: dimName,
                            member_id: String(member.key),
                            member_name: memberName,
                            member_key: String(member.key),
                            relationship: relationship,
                        })
                        placement[dimName] = axisPlacement
                        console.log(`[UnaAPI] Resolved ${dimName} via ${resolvedFromPosition ? 'position' : 'query member'}: "${memberName}"`)
                    }
                }

                // Handle both query formats:
                // - Simple: axes[].dimensions[]
                // - ModelQueryEditor: axes[].ranges[].dimensions[]
                // processAxisDim is now async, so we need to await all promises
                const axisDimPromises: Promise<void>[] = []
                query.axes?.forEach((axis: any, axisIndex: number) => {
                    if (axis.dimensions) {
                        axis.dimensions.forEach((d: any, dimIdx: number) => axisDimPromises.push(processAxisDim(d, axisIndex, dimIdx)))
                    } else if (axis.ranges) {
                        let dimIdx = 0
                        axis.ranges.forEach((range: any) => {
                            range.dimensions?.forEach((d: any) => {
                                axisDimPromises.push(processAxisDim(d, axisIndex, dimIdx))
                                dimIdx++
                            })
                        })
                    }
                })
                await Promise.all(axisDimPromises)

                // Process filters (same for all cells in the grid)
                query.filters?.forEach((d: any) => processDim(d, 'filter'))

                // ── Apply resolved dimensions immediately to the UI ──
                // This ensures the Cell Details panel updates right away.
                // We intentionally do NOT set state.unaPendingRestore, because
                // the dimension values are already fully resolved from the Excel
                // headers. Setting unaPendingRestore would cause the async
                // restorePendingDimensionSelections (triggered by member loading)
                // to overwrite these correct values.
                state.unaMapping.dimensions = { ...dims }
                state.unaDimensionPlacement = placement
                console.log('[UnaAPI] Applied dims immediately:', JSON.stringify(dims))
                console.log('[UnaAPI] Applied placement:', JSON.stringify(placement))

                // If members are already loaded (model unchanged, subsequent click),
                // null out unaPendingRestore since filter values are already resolved.
                // Otherwise (first click / model change), set it so that
                // restorePendingDimensionSelections can update filter names once members load.
                const membersAlreadyLoaded = _lastLoadedModel === query.model
                    && state.unaSelectedModelDimensions.length > 0
                if (membersAlreadyLoaded) {
                    state.unaPendingRestore = null
                    console.log('[UnaAPI] Members already loaded, skipping pending restore')
                } else {
                    state.unaPendingRestore = {
                        dimensions: dims,
                        dimensionDetails: details
                    }
                    console.log('[UnaAPI] Members not loaded yet, setting pending restore for', details.length, 'dimensions')
                }

                await onModelChange(query.model, true)
            }
        }
    }

    // ─── Fetch Una Data for All Model Queries on Current Sheet ───────
    const fetchUnaData = async (triggeredByFilterId?: string, onlyGridName?: string): Promise<void> => {
        try {
            // Step 1: Get the current sheet name
            const sheetInfo = await Excel.getActiveWorksheetInfo()
            const sheetName = sheetInfo.worksheetName
            console.log('[UnaAPI] fetchUnaData — sheet:', sheetName, triggeredByFilterId ? `(triggered by filter: ${triggeredByFilterId})` : '', onlyGridName ? `(only grid: ${onlyGridName})` : '')

            // Step 2: Read all model queries stored in hidden sheet for this sheet
            const modelQueries = await Excel.getAllModelQueriesForSheet(sheetName)
            console.log('[UnaAPI] fetchUnaData — found', modelQueries.length, 'model queries')

            if (modelQueries.length === 0) {
                console.log('[UnaAPI] No model queries found for this sheet')
                showToast('warn', '', 'No model queries found for this sheet')
                return
            }

            let totalCellsUpdated = 0
            let gridsUpdatedCount = 0

            // Step 3: For each model query, call the API and write results
            for (const mq of modelQueries) {
                console.log(`[UnaAPI] Processing query: ${mq.name} → ${mq.rangeAddress}`)

                // If only a specific grid should be fetched, skip all others
                if (onlyGridName && mq.name !== onlyGridName) {
                    console.log(`[UnaAPI] Skipping ${mq.name} — only fetching ${onlyGridName}`)
                    continue
                }

                // If triggered by a specific filter change, skip grids that don't reference it
                if (triggeredByFilterId) {
                    const queryStr = JSON.stringify(mq.query)
                    if (!queryStr.includes(`#namedFilter:${triggeredByFilterId}`)) {
                        console.log(`[UnaAPI] Skipping ${mq.name} — not associated with filter ${triggeredByFilterId}`)
                        continue
                    }
                }

                if (!mq.rangeAddress) {
                    console.warn(`[UnaAPI] Skipping ${mq.name} — no range address`)
                    continue
                }

                const allowRetrieve = (mq.query as any).allowRetrieve ?? true
                console.log(`[UnaAPI] allowRetrieve for ${mq.name} is ${allowRetrieve}`)


                try {
                    // Ensure requestType is 2 (data retrieval)
                    // Deep-clone to avoid mutating the stored mq.query when resolving named filters
                    const query: any = JSON.parse(JSON.stringify({ ...mq.query, requestType: 2 }))

                    // Resolve named filter references before sending to API
                    // Members with tag = "#namedFilter:<filterId>" are filter references
                    // We read the currently selected value from the filter's Excel cell
                    // Read named filters from the Excel hidden sheet for this sheet
                    let storedFilters: any[] = []
                    try {
                        const wsCustomId = await Excel.getOrCreateWorksheetCustomId()
                        storedFilters = await Excel.getNamedFiltersForSheet(wsCustomId)
                    } catch (e) { /* ignore */ }

                    if (storedFilters.length > 0) {
                        // Recursive search through nested member tree (handles hierarchical nf.members)
                        const findInTree = (nodes: any[], value: string): any | undefined => {
                            for (const node of nodes) {
                                if (String(node.name) === value || String(node.key) === value) return node
                                if (Array.isArray(node.children) && node.children.length > 0) {
                                    const found = findInTree(node.children, value)
                                    if (found) return found
                                }
                            }
                            return undefined
                        }

                        const resolveMembers = async (members: any[]): Promise<any[]> => {
                            const resolved: any[] = []
                            for (const m of members) {
                                if (m.tag && typeof m.tag === 'string' && m.tag.startsWith('#namedFilter:')) {
                                    const filterId = m.tag.substring('#namedFilter:'.length)
                                    const nf = storedFilters.find((f: any) => f.id === filterId)
                                    if (nf) {
                                        // 1) Read from Excel cell if available
                                        let selectedValue = ''
                                        if (nf.cellAddress) {
                                            selectedValue = await Excel.readCellValue(nf.cellAddress) || ''
                                        }
                                        // 2) Fall back to in-memory selectedValue (Data tab filter, no cell)
                                        if (!selectedValue && nf.selectedValue) {
                                            selectedValue = String(nf.selectedValue)
                                        }
                                        if (selectedValue) {
                                            const matchedMember = findInTree(nf.members || [], selectedValue)
                                            console.log(`[UnaAPI] Resolved named filter "${nf.name}" → "${selectedValue}" key="${matchedMember ? matchedMember.key : selectedValue}"`)
                                            resolved.push({
                                                id: m.id,
                                                type: 'Member',
                                                key: matchedMember ? String(matchedMember.key) : String(selectedValue),
                                                relationship: m.relationship || nf.relationship || 'Self',
                                            })
                                        } else {
                                            console.warn(`[UnaAPI] Named filter "${nf.name}" has no selected value, skipping`)
                                            resolved.push(m)
                                        }
                                    } else {
                                        console.warn(`[UnaAPI] Named filter "${filterId}" not found in stored filters`)
                                        resolved.push(m)
                                    }
                                } else {
                                    resolved.push(m)
                                }
                            }
                            return resolved
                        }

                        // Resolve in filters
                        if (Array.isArray(query.filters)) {
                            for (const filter of query.filters) {
                                if (Array.isArray(filter.members)) {
                                    filter.members = await resolveMembers(filter.members)
                                }
                            }
                        }
                        // Resolve in axes
                        if (Array.isArray(query.axes)) {
                            for (const axis of query.axes) {
                                if (Array.isArray(axis.ranges)) {
                                    for (const range of axis.ranges) {
                                        if (Array.isArray(range.dimensions)) {
                                            for (const dim of range.dimensions) {
                                                if (Array.isArray(dim.members)) {
                                                    dim.members = await resolveMembers(dim.members)
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }

                    console.log(`[UnaAPI] Query for ${mq.name}:`, query)
                    // Send the model query to the API
                    const result = await Api.runUnaQuery([query]) as any
                    console.log(`[UnaAPI] API result for ${mq.name}:`, result)

                    if (result && result.results && result.results.length > 0) {
                        const queryResult = result.results[0]

                        const qData = queryResult.data
                        let gridCellsWritten = 0

                        if (qData && Array.isArray(qData.data) && Array.isArray(qData.axisHeaders)) {
                            // Parse Una sparse data format (multi-dimension aware)
                            const colHeaders = qData.axisHeaders[0] as number[][] // e.g. [[202501, 3], [202502, 3], ...]
                            const rowHeaders = qData.axisHeaders[1] as number[][] // e.g. [[5], [3], [6]]
                            const numCols = colHeaders.length
                            const numRows = rowHeaders.length

                            // Extract ALL dimension info per axis (supports N dimensions per axis)
                            const colAxisDims = (qData.axes?.[0] || []) as { dimension: string; members: any[] }[]
                            const rowAxisDims = (qData.axes?.[1] || []) as { dimension: string; members: any[] }[]
                            const numColDims = colAxisDims.length // e.g. 2 for Period + Department
                            const numRowDims = rowAxisDims.length // e.g. 1 for Account

                            // Build key → caption map per axis dimension. Includes subset members (Self / ranges),
                            // and merges loaded dimension members so axis metadata gaps (common for Self) still resolve.
                            const ingestMemberKey = (map: Record<string, string>, m: any) => {
                                if (!m || m.key === undefined || m.key === null) return
                                const label = m.caption || m.name
                                if (label === undefined || label === null || String(label).trim() === '') return
                                map[String(m.key)] = String(label).trim()
                            }
                            const buildAxisKeyLabelMaps = (
                                axisDims: { dimension: string; members: any[] }[],
                            ): Record<string, string>[] => {
                                return axisDims.map(dim => {
                                    const map: Record<string, string> = {}
                                    const dimName = dim.dimension || ''
                                    for (const m of dim.members || []) {
                                        ingestMemberKey(map, m)
                                        if (Array.isArray(m?.subsets)) {
                                            for (const sub of m.subsets) ingestMemberKey(map, sub)
                                        }
                                    }
                                    const loaded = state.unaDimensionMembers[dimName]
                                    if (Array.isArray(loaded)) {
                                        for (const lm of loaded as any[]) ingestMemberKey(map, lm)
                                    }
                                    return map
                                })
                            }
                            const headerLabelForKey = (
                                maps: Record<string, string>[],
                                dimIndex: number,
                                compoundKeys: any[],
                            ): string => {
                                const key = compoundKeys?.[dimIndex]
                                if (key === undefined || key === null) return ''
                                const map = maps[dimIndex]
                                if (!map) return String(key)
                                const fromMap = map[String(key)]
                                if (fromMap) return fromMap
                                const n = Number(key)
                                if (!Number.isNaN(n) && map[String(n)]) return map[String(n)]!
                                return String(key)
                            }

                            const colDimKeyToName = buildAxisKeyLabelMaps(colAxisDims)
                            const rowDimKeyToName = buildAxisKeyLabelMaps(rowAxisDims)

                            // Build compound key → index ARRAY maps (handles duplicate keys,
                            // e.g. when both a normal member and a filter resolve to the same key)
                            const colKeyToIdx: Record<string, number[]> = {}
                            colHeaders.forEach((keys, idx) => {
                                const k = JSON.stringify(keys)
                                if (!colKeyToIdx[k]) colKeyToIdx[k] = []
                                colKeyToIdx[k].push(idx)
                            })
                            const rowKeyToIdx: Record<string, number[]> = {}
                            rowHeaders.forEach((keys, idx) => {
                                const k = JSON.stringify(keys)
                                if (!rowKeyToIdx[k]) rowKeyToIdx[k] = []
                                rowKeyToIdx[k].push(idx)
                            })

                            console.log(`[UnaAPI] Una data: ${numRows} rows × ${numCols} cols (${numColDims} col dims, ${numRowDims} row dims)`)

                            // Build 3 separate arrays: colHeaderRows, rowHeaderCols, dataCells

                            // 1. Column headers (without corner cells) — one row per col dimension
                            const colHeaderRows: unknown[][] = []
                            for (let d = 0; d < numColDims; d++) {
                                const row: unknown[] = []
                                for (const colKey of colHeaders) {
                                    row.push(headerLabelForKey(colDimKeyToName, d, colKey))
                                }
                                colHeaderRows.push(row)
                            }
                            // Fallback: if no column dimensions, create a single empty header row
                            if (numColDims === 0) {
                                colHeaderRows.push(Array(numCols).fill(''))
                            }

                            // 2. Row headers (without corner cells) — one column per row dimension
                            const rowHeaderCols: unknown[][] = []
                            for (const rowKey of rowHeaders) {
                                const row: unknown[] = []
                                for (let d = 0; d < numRowDims; d++) {
                                    row.push(headerLabelForKey(rowDimKeyToName, d, rowKey))
                                }
                                rowHeaderCols.push(row)
                            }
                            if (rowHeaderCols.length === 0 && numRowDims > 0) {
                                rowHeaderCols.push(Array(numRowDims).fill(''))
                            }

                            // 3. Data cells only (no headers)
                            const effectiveRows = Math.max(numRows, 1)
                            const effectiveCols = Math.max(numCols, 1)
                            const dataCells: unknown[][] = []
                            for (let r = 0; r < effectiveRows; r++) {
                                const row: unknown[] = Array(effectiveCols).fill('')
                                dataCells.push(row)
                            }

                            // Fill in data values using full compound key matching
                            // Write to ALL matching indices (handles duplicate member keys)
                            for (const entry of qData.data) {
                                const colCompound = JSON.stringify(entry.metadata?.[0])
                                const rowCompound = JSON.stringify(entry.metadata?.[1])
                                const value = entry.data

                                const colIndices = colKeyToIdx[colCompound]
                                const rowIndices = rowKeyToIdx[rowCompound]

                                if (colIndices && rowIndices) {
                                    for (const colIdx of colIndices) {
                                        for (const rowIdx of rowIndices) {
                                            dataCells[rowIdx][colIdx] = value
                                        }
                                    }
                                } else {
                                    console.warn(`[UnaAPI] Unmapped: col=${colCompound}, row=${rowCompound}, val=${value}`)
                                }
                            }

                            // Fill individual empty cells with 0 when fillMissingValues is enabled.
                            // This only affects cells where no data was returned from the API
                            // (individual empty cells), not entire rows or columns.
                            if ((mq.query as any).fillMissingValues) {
                                for (let r = 0; r < dataCells.length; r++) {
                                    for (let c = 0; c < dataCells[r].length; c++) {
                                        if (dataCells[r][c] === '') {
                                            dataCells[r][c] = 0
                                        }
                                    }
                                }
                                console.log('[UnaAPI] fillMissingValues: replaced empty cells with 0')
                            }

                            console.log('[UnaAPI] Built split arrays:', `colHeaders: ${colHeaderRows.length} rows, rowHeaders: ${rowHeaderCols.length} rows, data: ${dataCells.length}×${dataCells[0]?.length || 0}`)

                            // Read resize config from stored model query
                            const resizeConfig: Excel.ResizeConfig = {
                                insertRows: !!(mq.query as any).insertRows,
                                insertColumns: !!(mq.query as any).insertColumns,
                                deleteRows: !!(mq.query as any).deleteRows,
                                deleteColumns: !!(mq.query as any).deleteColumns,
                                headersAsText: (mq.query as any).headersAsText ?? true,
                            }
                            console.log('[UnaAPI] Resize config for', mq.name, ':', JSON.stringify(resizeConfig))

                            if (!allowRetrieve) {
                                console.log(`[UnaAPI] ⚠️ allowRetrieve is false for ${mq.name}. Updating headers + resize, preserving data & formulas.`)
                                // When allowRetrieve is false:
                                //   • Use writeDataToSplitRanges for full row/col insert/delete support
                                //   • Pass fresh headers from the API response
                                //   • Read existing FORMULAS (not just values) so formulas are preserved
                                try {
                                    // Read existing formulas from the _Data range
                                    // range.formulas returns formula strings (e.g. "=A1+B1") for formula cells
                                    // and plain values for non-formula cells — preserves both
                                    let existingFormulas: unknown[][] = []
                                    if (mq.dataRange) {
                                        try {
                                            existingFormulas = await (globalThis as any).Excel.run(async (ctx: any) => {
                                                const parts = mq.dataRange!.split('!')
                                                let sheet: any
                                                let rangePart = parts.length === 2 ? parts[1]! : parts[0]!
                                                if (parts.length === 2) {
                                                    sheet = ctx.workbook.worksheets.getItem(parts[0]!.replace(/^'|'$/g, ''))
                                                    rangePart = parts[1] as string
                                                } else {
                                                    sheet = ctx.workbook.worksheets.getActiveWorksheet()
                                                    rangePart = parts[0] as string
                                                }
                                                const range = sheet.getRange(rangePart)
                                                range.load('formulas')
                                                await ctx.sync()
                                                return range.formulas as unknown[][]
                                            }) || []
                                        } catch (_e) {
                                            console.warn(`[UnaAPI] Could not read existing formulas for ${mq.name}, treating as empty`)
                                        }
                                    }
                                    const oldRows = existingFormulas.length
                                    const oldCols = existingFormulas[0]?.length || 0

                                    // Build new data array at API dimensions, copying existing formulas/values
                                    const preservedData: unknown[][] = []
                                    for (let r = 0; r < numRows; r++) {
                                        const row: unknown[] = []
                                        for (let c = 0; c < numCols; c++) {
                                            if (r < oldRows && c < oldCols) {
                                                row.push(existingFormulas[r][c])
                                            } else {
                                                row.push('')
                                            }
                                        }
                                        preservedData.push(row)
                                    }

                                    console.log(`[UnaAPI] Preserved data+formulas: old ${oldRows}×${oldCols} → new ${numRows}×${numCols}`)

                                    // Use writeDataToSplitRanges for full structural resize + header update
                                    // (this writes data as .values, which converts formulas to their results)
                                    await Excel.writeDataToSplitRanges(mq.name, colHeaderRows, rowHeaderCols, preservedData, resizeConfig)

                                    // Now rewrite the Data range using .formulas to restore formula cells
                                    const safeName = mq.name.replace(/[^a-zA-Z0-9_]/g, '_')
                                    await (globalThis as any).Excel.run(async (ctx: any) => {
                                        const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
                                        const dataItem = activeSheet.names.getItemOrNullObject(`${safeName}_Data`)
                                        dataItem.load('name')
                                        await ctx.sync()
                                        if (!dataItem.isNullObject) {
                                            const dataRange = dataItem.getRange()
                                            dataRange.load('rowCount, columnCount')
                                            await ctx.sync()
                                            // Build formulas array matching the new Data range dimensions
                                            const targetRows = dataRange.rowCount as number
                                            const targetCols = dataRange.columnCount as number
                                            const formulaData: unknown[][] = []
                                            for (let r = 0; r < targetRows; r++) {
                                                const row: unknown[] = []
                                                for (let c = 0; c < targetCols; c++) {
                                                    if (r < preservedData.length && c < (preservedData[r]?.length || 0)) {
                                                        row.push(preservedData[r][c])
                                                    } else {
                                                        row.push('')
                                                    }
                                                }
                                                formulaData.push(row)
                                            }
                                            dataRange.formulas = formulaData
                                            await ctx.sync()
                                            console.log(`[UnaAPI] ✅ Formulas restored on _Data range (${targetRows}×${targetCols})`)
                                        }
                                    })

                                    gridCellsWritten += preservedData.length * (preservedData[0]?.length || 1)
                                    totalCellsUpdated += gridCellsWritten
                                    gridsUpdatedCount++
                                    continue
                                } catch (e) {
                                    console.warn(`[UnaAPI] Failed to update with data preservation for ${mq.name}:`, e)
                                }
                            }

                            // Write to 3 split named ranges with resize config
                            await Excel.writeDataToSplitRanges(mq.name, colHeaderRows, rowHeaderCols, dataCells, resizeConfig)
                            gridCellsWritten += dataCells.length * (dataCells[0]?.length || 1)
                            totalCellsUpdated += gridCellsWritten
                            gridsUpdatedCount++
                        } else if (qData && Array.isArray(qData.cells)) {
                            // Fallback: write entire cells array to the data range
                            const resizeConfig: Excel.ResizeConfig = {
                                insertRows: !!(mq.query as any).insertRows,
                                insertColumns: !!(mq.query as any).insertColumns,
                                deleteRows: !!(mq.query as any).deleteRows,
                                deleteColumns: !!(mq.query as any).deleteColumns,
                            }
                            await Excel.writeDataToNamedRange(`${mq.name}_Data`, qData.cells, resizeConfig)
                            gridCellsWritten += qData.cells.length * (qData.cells[0]?.length || 1)
                            totalCellsUpdated += gridCellsWritten
                        } else if (queryResult.value !== undefined) {
                            await Excel.writeDataToNamedRange(`${mq.name}_Data`, [[queryResult.value]])
                            gridCellsWritten += 1
                            totalCellsUpdated += 1
                        }

                        if (gridCellsWritten === 0) {
                            console.warn(`[UnaAPI] No writable data in result for ${mq.name}. Status: ${queryResult.status}`)
                            console.log('[UnaAPI] Full result:', JSON.stringify(queryResult).substring(0, 1000))
                            // Clear existing data cells when API returns no writable data
                            // (e.g., measure with no values — qData is null or has unexpected structure)
                            try {
                                if (mq.dataRange) {
                                    const existingData = await Excel.readRangeValues(mq.dataRange)
                                    if (existingData && existingData.length > 0) {
                                        const emptyData = existingData.map((row: any[]) => row.map(() => ''))
                                        await Excel.writeDataToNamedRange(`${mq.name}_Data`, emptyData)
                                        console.log(`[UnaAPI] Cleared ${existingData.length}×${existingData[0]?.length || 0} data cells for ${mq.name} (no writable data in result)`)
                                    }
                                }
                            } catch (clearErr) {
                                console.warn(`[UnaAPI] Failed to clear data for ${mq.name}:`, clearErr)
                            }
                        }
                    } else {
                        console.warn(`[UnaAPI] Empty or no results for ${mq.name}`)
                        // Clear existing data cells (preserve headers) when API returns no data
                        try {
                            if (mq.dataRange) {
                                const existingData = await Excel.readRangeValues(mq.dataRange)
                                if (existingData && existingData.length > 0) {
                                    const emptyData = existingData.map((row: any[]) => row.map(() => ''))
                                    await Excel.writeDataToNamedRange(`${mq.name}_Data`, emptyData)
                                    console.log(`[UnaAPI] Cleared ${existingData.length}×${existingData[0]?.length || 0} data cells for ${mq.name}`)
                                }
                            }
                        } catch (clearErr) {
                            console.warn(`[UnaAPI] Failed to clear data for ${mq.name}:`, clearErr)
                        }
                    }
                } catch (queryErr) {
                    console.error(`[UnaAPI] Failed to fetch/write for ${mq.name}:`, queryErr)
                }
            }

            if (totalCellsUpdated > 0) {
                showToast('success', '', `Updated ${totalCellsUpdated} cells from Una`)
            } else {
                showToast('warn', '', 'Queries sent but no data was returned')
            }
        } catch (e) {
            console.error('[UnaAPI] Fetch Una data failed:', e)
            showToast('error', '', 'Failed to fetch Una data')
        }
    }

    // ─── Send Data to Una via UpdateMatrix (same format as Una web app) ──
    const sendUnaData = async (): Promise<void> => {
        try {
            // Step 1: Get the current sheet name
            const sheetInfo = await Excel.getActiveWorksheetInfo()
            const sheetName = sheetInfo.worksheetName
            console.log('[UnaAPI] sendUnaData — sheet:', sheetName)

            // Step 2: Read all model queries stored in hidden sheet for this sheet
            const modelQueries = await Excel.getAllModelQueriesForSheet(sheetName)
            console.log('[UnaAPI] sendUnaData — found', modelQueries.length, 'model queries')

            if (modelQueries.length === 0) {
                console.log('[UnaAPI] No model queries found for this sheet')
                showToast('warn', '', 'No model queries found on this sheet to send')
                return
            }

            let totalRowsSent = 0
            let gridsSentCount = 0
            let gridsDisabledCount = 0

            // Helper: convert a key to a number (stored query has keys as strings like "5", "202501")
            // The UpdateMatrix API requires them as numbers
            const toNumKey = (key: any): number => {
                if (typeof key === 'number') return key
                const num = Number(key)
                return isNaN(num) ? 0 : num
            }

            // Step 3: For each model query, read data from Excel and build UpdateMatrix payload
            for (const mq of modelQueries) {
                console.log(`[UnaAPI] sendUnaData — processing query: ${mq.name}`)

                if (!mq.dataRange) {
                    console.warn(`[UnaAPI] Skipping ${mq.name} — no data range`)
                    continue
                }

                const allowSave = (mq.query as any).allowSave ?? false
                if (!allowSave) {
                    console.log(`[UnaAPI] Skipping sendData for ${mq.name} — allowSave is disabled`)
                    gridsDisabledCount++
                    continue
                }

                try {
                    // Deep-clone to avoid mutating the stored mq.query when resolving named filters
                    const query = JSON.parse(JSON.stringify(mq.query)) as any
                    const modelName = query.model
                    if (!modelName) {
                        console.warn(`[UnaAPI] Skipping ${mq.name} — no model name`)
                        continue
                    }

                    // ── Resolve named filter references before using the query ──
                    // Members with tag = "#namedFilter:<filterId>" reference a sheet-level
                    // filter dropdown cell. We must replace them with the actual selected
                    // member key read from the Excel cell, so both the GET fetch and the
                    // UpdateMatrix payload use the correct filter values.
                    let storedFilters: any[] = []
                    try {
                        const wsCustomId = await Excel.getOrCreateWorksheetCustomId()
                        storedFilters = await Excel.getNamedFiltersForSheet(wsCustomId)
                    } catch (e) { /* ignore */ }

                    if (storedFilters.length > 0) {
                        // Recursive search through nested member tree
                        const findInTree2 = (nodes: any[], value: string): any | undefined => {
                            for (const node of nodes) {
                                if (String(node.name) === value || String(node.key) === value) return node
                                if (Array.isArray(node.children) && node.children.length > 0) {
                                    const found = findInTree2(node.children, value)
                                    if (found) return found
                                }
                            }
                            return undefined
                        }

                        const resolveMembers = async (members: any[]): Promise<any[]> => {
                            const resolved: any[] = []
                            for (const m of members) {
                                if (m.tag && typeof m.tag === 'string' && m.tag.startsWith('#namedFilter:')) {
                                    const filterId = m.tag.substring('#namedFilter:'.length)
                                    const nf = storedFilters.find((f: any) => f.id === filterId)
                                    if (nf) {
                                        let selectedValue = ''
                                        if (nf.cellAddress) {
                                            selectedValue = await Excel.readCellValue(nf.cellAddress) || ''
                                        }
                                        if (!selectedValue && nf.selectedValue) {
                                            selectedValue = String(nf.selectedValue)
                                        }
                                        if (selectedValue) {
                                            const matchedMember = findInTree2(nf.members || [], selectedValue)
                                            console.log(`[UnaAPI][sendData] Resolved named filter "${nf.name}" → "${selectedValue}" key="${matchedMember ? matchedMember.key : selectedValue}"`)
                                            resolved.push({
                                                id: m.id,
                                                type: 'Member',
                                                key: matchedMember ? String(matchedMember.key) : String(selectedValue),
                                                relationship: m.relationship || nf.relationship || 'Self',
                                            })
                                        } else {
                                            console.warn(`[UnaAPI][sendData] Named filter "${nf.name}" has no selected value, keeping original`)
                                            resolved.push(m)
                                        }
                                    } else {
                                        console.warn(`[UnaAPI][sendData] Named filter "${filterId}" not found or has no cellAddress`)
                                        resolved.push(m)
                                    }
                                } else {
                                    resolved.push(m)
                                }
                            }
                            return resolved
                        }

                        // Resolve in query filters
                        if (Array.isArray(query.filters)) {
                            for (const filter of query.filters) {
                                if (Array.isArray(filter.members)) {
                                    filter.members = await resolveMembers(filter.members)
                                }
                            }
                        }
                        // Resolve in query axes
                        if (Array.isArray(query.axes)) {
                            for (const axis of query.axes) {
                                if (Array.isArray(axis.ranges)) {
                                    for (const range of axis.ranges) {
                                        if (Array.isArray(range.dimensions)) {
                                            for (const dim of range.dimensions) {
                                                if (Array.isArray(dim.members)) {
                                                    dim.members = await resolveMembers(dim.members)
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
                        console.log('[UnaAPI][sendData] Named filters resolved in query')
                    }

                    // ── Read data cells from Excel (the editable grid area) ──
                    const dataValues = await Excel.readRangeValues(mq.dataRange)
                    if (!dataValues || dataValues.length === 0) {
                        console.warn(`[UnaAPI] Skipping ${mq.name} — no data in range`)
                        continue
                    }
                    console.log(`[UnaAPI] Read ${dataValues.length} rows × ${dataValues[0]?.length || 0} cols from data range`)

                    // ── Extract axis dimensions from the stored query ──
                    // axes[0] = columns, axes[1] = rows
                    const axes = query.axes as any[] || []
                    const colAxis = axes[0]
                    const rowAxis = axes[1]

                    // Build axisDimensions: [[colDim1, colDim2, ...], [rowDim1, rowDim2, ...]]
                    const extractDimNames = (axis: any): string[] => {
                        const names: string[] = []
                        if (!axis) return names
                        if (axis.dimensions) {
                            for (const d of axis.dimensions) {
                                names.push(d.dimension || '')
                            }
                        } else if (axis.ranges) {
                            for (const range of axis.ranges) {
                                for (const d of (range.dimensions || [])) {
                                    names.push(d.dimension || '')
                                }
                            }
                        }
                        return names
                    }

                    const colDimNames = extractDimNames(colAxis)
                    const rowDimNames = extractDimNames(rowAxis)
                    const axisDimensions = [colDimNames, rowDimNames]

                    console.log('[UnaAPI] axisDimensions:', axisDimensions)

                    // ── Resolve ACTUAL axis member keys by fetching data from the API first ──
                    // The stored query may have a parent member (e.g., Period key=2025) with a
                    // relationship like "Children" or "LeafDescendants", but the API resolves
                    // this to actual child keys (202501, 202502, ...). We MUST use the resolved
                    // keys, not the stored query keys, otherwise we get "Dimension count mismatch".
                    // NOTE: The query's named filters are already resolved above, so this fetch
                    // will use the correct filter values (e.g., Scenario=Plan).
                    console.log('[UnaAPI] Fetching resolved axis headers from API...')
                    const fetchQuery = { ...query, requestType: 2 }
                    const fetchResult = await Api.runUnaQuery([fetchQuery]) as any

                    let axis0Metadata: number[][] = []
                    let rowMemberKeys: number[][] = []

                    if (fetchResult?.results?.[0]?.data?.axisHeaders) {
                        const axisHeaders = fetchResult.results[0].data.axisHeaders
                        // axisHeaders[0] = column headers (e.g., [[202501], [202502], ...])
                        // axisHeaders[1] = row headers (e.g., [[5], [3], [6], ...])
                        const colHeaders = (axisHeaders[0] || []) as number[][]
                        const rowHeaders = (axisHeaders[1] || []) as number[][]

                        // Convert to number arrays
                        axis0Metadata = colHeaders.map((keys: any[]) => keys.map((k: any) => toNumKey(k)))
                        rowMemberKeys = rowHeaders.map((keys: any[]) => keys.map((k: any) => toNumKey(k)))

                        console.log('[UnaAPI] Resolved axis0Metadata from API:', axis0Metadata)
                        console.log('[UnaAPI] Resolved rowMemberKeys from API:', rowMemberKeys)
                    } else {
                        // Fallback: extract from stored query (may not work for non-Self relationships)
                        console.warn('[UnaAPI] Could not fetch resolved headers, falling back to stored query keys')
                        const extractMemberKeys = (axis: any): number[][] => {
                            if (!axis) return []
                            const allDims: any[] = []
                            if (axis.dimensions) {
                                for (const d of axis.dimensions) allDims.push(d)
                            } else if (axis.ranges) {
                                for (const range of axis.ranges) {
                                    for (const d of (range.dimensions || [])) allDims.push(d)
                                }
                            }
                            if (allDims.length === 0) return []
                            const dimMemberKeys: number[][] = allDims.map(d => {
                                const members = d.members || []
                                const keys: number[] = []
                                for (const m of members) {
                                    if (m.subsets && Array.isArray(m.subsets)) {
                                        for (const sub of m.subsets) keys.push(toNumKey(sub.key))
                                    } else {
                                        keys.push(toNumKey(m.key))
                                    }
                                }
                                return keys
                            })
                            if (dimMemberKeys.length === 1) return dimMemberKeys[0].map(k => [k])
                            const crossProduct = (arrays: number[][]): number[][] => {
                                if (arrays.length === 0) return [[]]
                                const [first, ...rest] = arrays
                                const restProduct = crossProduct(rest)
                                return first.flatMap(key => restProduct.map(combo => [key, ...combo]))
                            }
                            return crossProduct(dimMemberKeys)
                        }
                        axis0Metadata = extractMemberKeys(colAxis)
                        rowMemberKeys = extractMemberKeys(rowAxis)
                    }

                    console.log('[UnaAPI] Final axis0Metadata:', axis0Metadata)
                    console.log('[UnaAPI] Final rowMemberKeys:', rowMemberKeys)

                    // ── Build filters from the stored query (keys as NUMBERS) ──
                    const queryFilters = query.filters || []
                    const filters: { dimension: string; key: number }[] = []
                    for (const f of queryFilters) {
                        const dimName = f.dimension || ''
                        // Get the first member's key as a number
                        let memberKey = 0
                        if (f.members && f.members.length > 0) {
                            let member = f.members[0]
                            if (member && member.subsets && Array.isArray(member.subsets) && member.subsets.length > 0) {
                                member = member.subsets[0]
                            }
                            if (member) {
                                memberKey = toNumKey(member.key)
                            }
                        } else if (f.key !== undefined) {
                            memberKey = toNumKey(f.key)
                        }
                        filters.push({ dimension: dimName, key: memberKey })
                    }
                    console.log('[UnaAPI] filters:', filters)

                    // ── Build a map of current API values so we can detect changes ──
                    // Key: "colKey|rowKey" → value (from the API fetch we already did)
                    const apiValueMap: Record<string, number | null> = {}
                    if (fetchResult?.results?.[0]?.data?.data) {
                        const apiData = fetchResult.results[0].data.data as any[]
                        for (const entry of apiData) {
                            // entry.metadata = [[colKeys], [rowKeys]], entry.data = value
                            const colKey = JSON.stringify(entry.metadata?.[0])
                            const rowKey = JSON.stringify(entry.metadata?.[1])
                            apiValueMap[`${colKey}|${rowKey}`] = entry.data
                        }
                        console.log('[UnaAPI] Built API value map with', Object.keys(apiValueMap).length, 'entries')
                    }

                    // ── Read action values for this grid's data range ──
                    let actionValues: string[] = []
                    const actionColIdx = await Excel.getActionColumnIndex()
                    if (actionColIdx >= 0 && mq.dataRange) {
                        try {
                            actionValues = await (globalThis as any).Excel.run(async (ctx: any) => {
                                const sheet = ctx.workbook.worksheets.getActiveWorksheet()
                                const parts = mq.dataRange!.split('!')
                                const rangePart = parts.length === 2 ? parts[1] : parts[0]
                                const range = sheet.getRange(rangePart)
                                range.load('rowIndex, rowCount')
                                await ctx.sync()

                                const aRange = sheet.getRangeByIndexes(range.rowIndex, actionColIdx, range.rowCount, 1)
                                aRange.load('values')
                                await ctx.sync()
                                return aRange.values.map((v: any[]) => String(v[0] || '').toLowerCase().trim())
                            })
                            console.log(`[UnaAPI] Read ${actionValues.length} action values for ${mq.name}`)
                        } catch (e) {
                            console.warn(`[UnaAPI] Failed to read action values for ${mq.name}`, e)
                        }
                    }

                    // ── Build lineItems from Excel data ──
                    const allLineItems: { metadata: number[]; data: (number | null)[] }[] = []
                    let changedCount = 0
                    const forceUpdate = (mq.query as any).forceUpdate ?? false

                    for (let r = 0; r < dataValues.length; r++) {
                        const rowData = dataValues[r]
                        const metadata = rowMemberKeys[r] || []
                        if (metadata.length === 0) continue

                        // Convert cell values to numbers (or null)
                        const data: (number | null)[] = rowData.map((cell: unknown) => {
                            if (cell === '' || cell === null || cell === undefined) return null
                            const num = Number(cell)
                            return isNaN(num) ? null : num
                        })

                        const rowActionValue = actionValues[r] || ''

                        // Check if any cell in this row changed vs the API value
                        let hasChanged = false
                        for (let c = 0; c < data.length; c++) {
                            const colKey = axis0Metadata[c]
                            if (!colKey) continue
                            const lookupKey = `${JSON.stringify(colKey)}|${JSON.stringify(metadata)}`
                            const apiVal = apiValueMap[lookupKey] ?? null
                            const excelVal = data[c]

                            // Compare: treat null/0 differences, and use tolerance for floats
                            if (apiVal !== excelVal) {
                                // Both null → same
                                if (apiVal === null && excelVal === null) continue
                                // One null, other not → changed
                                if (apiVal === null || excelVal === null) {
                                    hasChanged = true
                                    break
                                }
                                // Both numbers — check with small tolerance for floating point
                                if (Math.abs(apiVal - excelVal) > 0.0001) {
                                    hasChanged = true
                                    break
                                }
                            }
                        }

                        // Filtering logic:
                        // 1. If forceUpdate is true, send all rows.
                        // 2. If forceUpdate is false, only send if rowActionValue is 'update' or 'insert'.
                        if (forceUpdate) {
                            allLineItems.push({ metadata, data })
                            if (hasChanged) changedCount++
                        } else if (rowActionValue === 'update' || rowActionValue === 'insert') {
                            allLineItems.push({ metadata, data })
                            if (hasChanged) changedCount++
                        }
                    }

                    const lineItems = allLineItems
                    console.log(`[UnaAPI] Prepared ${lineItems.length} rows to send (ForceUpdate: ${forceUpdate}, ${changedCount} actually changed)`)
                    console.log('[UnaAPI] Data rows being sent:', lineItems)

                    if (lineItems.length === 0) {
                        console.log('[UnaAPI] No data rows to send')
                        showToast('info', '', 'No data rows to send')
                        continue
                    }

                    // ── Build the dataset ID ──
                    // Use a unique key per model query (similar to how Una generates dataset IDs)
                    const datasetId = `dataset_${mq.name.replace(/[^a-zA-Z0-9]/g, '').slice(-6) || Date.now().toString(36)}`

                    // ── Extract variables from the stored query (global variables like CurrentPeriod) ──
                    const variables: string[][] = Array.isArray(query.variables)
                        ? query.variables
                        : []

                    // ── Build the full UpdateMatrix payload ──
                    const payload = {
                        model: modelName,
                        variables,
                        spaces: {
                            [datasetId]: {
                                requestType: 2,
                                model: modelName,
                                axisDimensions,
                                axis0Metadata,
                                filters,
                                lineItems,
                            }
                        }
                    }

                    console.log('[UnaAPI] UpdateMatrix payload:', JSON.stringify(payload).substring(0, 2000))

                    // ── Send to Una API ──
                    const result = await Api.updateUnaMatrix(payload)
                    console.log('[UnaAPI] UpdateMatrix result:', result)

                    totalRowsSent += lineItems.length
                    gridsSentCount++
                } catch (queryErr) {
                    console.error(`[UnaAPI] Failed to send data for ${mq.name}:`, queryErr)
                    showToast('error', '', `Failed to send data for grid: ${(queryErr as Error).message}`)
                }
            }

            if (totalRowsSent > 0) {
                showToast('success', '', `Sent ${totalRowsSent} row(s) to Una`)
            } else if (gridsDisabledCount > 0 && gridsSentCount === 0) {
                showToast('warn', '', 'Send data is disabled for this grid')
            } else {
                showToast('warn', '', 'No data rows were sent')
            }
        } catch (e) {
            console.error('[UnaAPI] Send Una data failed:', e)
            showToast('error', '', 'Failed to send data to Una: ' + (e as Error).message)
        }
    }

    const buildQueryFromLink = (linkData: any): Query | null => {
        if (!linkData) return null

        if (linkData.queries) {
            // Complex JSON structure — already in full Una API format
            // Return the query object directly (it has model, requestType, axes, filters, etc.)
            const cellRef = Object.keys(linkData.queries)[0]
            const query = linkData.queries[cellRef]
            if (query) {
                return query as unknown as Query
            }
            return null
        }

        if (!linkData.una_model) return null

        const details = linkData.una_dimension_details || []
        const simpleDims = linkData.una_dimensions || {}
        const modelName = linkData.una_model

        if (details.length > 0) {
            const dims: Record<string, string> = {}
            for (const d of details) {
                dims[d.dimension_name] = d.member_name || d.member_id || ''
            }
            return { model: modelName, dimensions: dims }
        } else {
            return { model: modelName, dimensions: simpleDims }
        }
    }

    return {
        fetchModels,
        onModelChange,
        fetchDimensionMembers,
        restorePendingDimensionSelections,
        linkUnaData,
        linkCellMapData,
        deleteCellLink,
        restoreMapping,
        fetchUnaData,
        sendUnaData,
        buildQueryFromLink,
    }
}
