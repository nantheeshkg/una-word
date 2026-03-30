/**
 * useExcelIntegration — wires up Excel events and manages the
 * workbook lifecycle (init, sheet change, cell selection).
 */
import { usePivotStore } from './usePivotStore'
import * as Excel from '../services/excel'
import * as Api from '../services/api'

interface LinkData {
    una_model?: string
    una_dimensions?: Record<string, unknown>
    una_dimension_details?: unknown[]
    cube_dimension_measure?: Record<string, unknown>
    cube_id?: string
    linked_cells?: number[]
    tag_obj?: Record<string, unknown>
    version_obj?: Record<string, unknown>
    lock_cell_u_id?: string
    relative_flag?: string
    relative_data?: Record<string, unknown>
    fixed_data?: Record<string, unknown>
    spe_ytd_ytg?: string
}

interface ApiResponse {
    response?: {
        workbook_filter?: unknown[]
        workbook_filter_second?: unknown[]
        cell_filter?: Record<string, unknown>
        cell_data?: Record<string, unknown>
        workbook_time_filter?: Record<string, unknown>
        dimension_data?: Record<string, unknown>
        measure_data?: unknown[]
        flag?: boolean
        data?: {
            preload_data_date?: string
            preload_by?: string
        }
    }
}

interface WorkbookFilter {
    id: string | number
    filter_id: string
    filter_default_id: string
}

export const useExcelIntegration = () => {
    const { state, showToast, resetForSheetChange } = usePivotStore()

    // ─── Initialisation ────────────────────────────────────────────
    const init = async (): Promise<void> => {
        try {
            const info = await Excel.getWorkbookInfo()
            state.workbookId = info.workbookId
            state.workbookName = info.workbookName
            state.worksheetId = info.worksheetId
            state.worksheetName = info.worksheetName
            state.prevWorkbookId = info.workbookId
            state.prevWorksheetId = info.worksheetId
            console.log('[ExcelIntegration] Initialized:', info)

            // Load workbook filters, cubes, preload data
            await Promise.all([
                loadWorkbookFilters(),
                loadCubes(),
                loadPreloadData(),
            ])

            // Register Excel event listeners
            await registerEvents()
        } catch (e) {
            console.error('[ExcelIntegration] Init failed:', e)
            // Fallback: we may not be in an Excel environment (dev mode)
            console.warn('[ExcelIntegration] Running outside Excel, using mock mode')
        }
    }

    // ─── Load workbook-level data ──────────────────────────────────
    const loadWorkbookFilters = async (): Promise<void> => {
        if (!state.workbookId || !state.worksheetId) return

        // Skip legacy PivotXL filters in Una mode (no company_id)
        if (!state.currentEmpId) {
            console.log('[ExcelIntegration] Skipping PivotXL filters (Una mode)')
            return
        }

        try {
            const result = await Api.getWorkbookFilterId(
                state.workbookId,
                state.worksheetId,
                state.currentEmpId
            ) as ApiResponse
            if (result && result.response) {
                state.workbookFilterId = result.response.workbook_filter || []
                state.workbookFilterIdSecond = result.response.workbook_filter_second || []
                state.cellFilter = result.response.cell_filter || {}
                state.cellFilterSecond = result.response.cell_filter || {}
                state.setData = result.response.cell_data || {}
                state.showIds = Object.keys(state.setData).length

                // Extract time filters
                if (result.response.workbook_time_filter) {
                    state.workbookTimeFilters = result.response.workbook_time_filter
                }
            }
        } catch (e) {
            console.error('[ExcelIntegration] Load filters failed:', e)
        }
    }

    const loadCubes = async (): Promise<void> => {
        // Skip legacy PivotXL cubes in Una mode (no company_id)
        if (!state.currentEmpId) {
            console.log('[ExcelIntegration] Skipping PivotXL cubes (Una mode)')
            return
        }

        try {
            const result = await Api.getCubes(state.currentEmpId) as ApiResponse
            if (result && result.response) {
                state.cubeData = result.response as unknown[]
            }
        } catch (e) {
            console.error('[ExcelIntegration] Load cubes failed:', e)
        }
    }

    const loadPreloadData = async (): Promise<void> => {
        if (!state.workbookId || !state.worksheetId) return

        // Skip legacy PivotXL preload in Una mode (no company_id)
        if (!state.currentEmpId) {
            console.log('[ExcelIntegration] Skipping PivotXL preload (Una mode)')
            return
        }

        try {
            const result = await Api.checkPreLoadData(
                state.workbookId,
                state.worksheetId,
                state.currentEmpId
            ) as ApiResponse
            if (result && result.response) {
                state.preloadData.check = result.response.flag || false
                state.dataLoadedOn.date = result.response.data?.preload_data_date || ''
                state.preloadBy = result.response.data?.preload_by || ''
            }
        } catch (e) {
            console.error('[ExcelIntegration] Load preload data failed:', e)
        }
    }

    // ─── Event Handlers ────────────────────────────────────────────
    const registerEvents = async (): Promise<void> => {
        try {
            // Use named callback so it coexists with UnaCellMap's callback
            await Excel.registerCellSelectionCallback('excelIntegration', onCellSelected)
            await Excel.registerCellChangeHandler(onCellChanged)
            await Excel.registerSheetActivatedHandler(onSheetChanged)
        } catch (e) {
            console.error('[ExcelIntegration] Register events failed:', e)
        }
    }

    const onCellSelected = async (event: Excel.WorksheetSelectionChangedEventArgs): Promise<void> => {
        if (state.activeTab !== 'mapdata' || state.filterChoice !== 'link') return

        const addr = event.address
        if (state.setData.hasOwnProperty(addr)) {
            // Cell has an existing link — load its mapping data
            if (state.useExcelStorage) {
                try {
                    const linkData = await Excel.getLinkForCell(state.worksheetId, addr) as LinkData | null
                    if (linkData) {
                        populateUIFromLinkData(linkData, addr)
                    } else {
                        // Fallback to DB
                        await fetchLinkFromDB(addr)
                    }
                } catch (e) {
                    await fetchLinkFromDB(addr)
                }
            } else {
                await fetchLinkFromDB(addr)
            }
        }
    }

    const onCellChanged = async (event: Excel.WorksheetChangedEventArgs): Promise<void> => {
        const rangeRef = event.address
        const cells = Excel.expandRange(rangeRef)

        for (const cellAddr of cells) {
            if (state.setData.hasOwnProperty(cellAddr)) {
                try {
                    // In a real implementation, we'd read the cell value
                    // For now, just mark it as changed
                    console.log('[ExcelIntegration] Cell changed:', cellAddr)
                } catch (e) {
                    console.error('[ExcelIntegration] Cell change handling failed:', e)
                }
            }
        }
    }

    const onSheetChanged = async (): Promise<void> => {
        try {
            const info = await Excel.getWorkbookInfo()
            if (info.workbookId !== state.prevWorkbookId || info.worksheetId !== state.prevWorksheetId) {
                state.prevWorkbookId = info.workbookId
                state.prevWorksheetId = info.worksheetId
                state.workbookId = info.workbookId
                state.workbookName = info.workbookName
                state.worksheetId = info.worksheetId
                state.worksheetName = info.worksheetName

                resetForSheetChange()
                // Re-attach ALL selection callbacks to the new active worksheet
                await Excel.reattachSelectionHandler()
                await Excel.registerCellChangeHandler(onCellChanged)
                await loadWorkbookFilters()
                await loadPreloadData()
            }
        } catch (e) {
            console.error('[ExcelIntegration] Sheet change handling failed:', e)
        }
    }

    // ─── Link Data Population —─────────────────────────────────────
    const populateUIFromLinkData = (linkData: LinkData, cellAddress: string): boolean => {
        if (!linkData) return false

        // Una link
        if (linkData.una_model) {
            state.unaMapping.selectedModel = linkData.una_model
            state.unaDimensionPlacement = {}
            state.unaPendingRestore = {
                model: linkData.una_model,
                dimensions: { ...(linkData.una_dimensions || {}) },
                dimensionDetails: linkData.una_dimension_details || [],
                cellAddress,
            }
            state.unaMapping.dimensions = {}
            return true
        }

        // Traditional PivotXL link
        if (!linkData.cube_dimension_measure) return false

        const linkKeys = Object.keys(linkData.cube_dimension_measure)
        state.linkExist = linkKeys.length
        if (state.linkExist > 0) {
            state.relativeData = {}
            state.fixedData = {}
            state.specializedData = {}
            state.specializedytdytg = {}
            state.showYtdYtgYear = true
            state.tagObj = {}
            state.valueMeasure = linkData.cube_dimension_measure
            state.filterArr = (linkData.linked_cells || []) as number[]
            state.tagObj = linkData.tag_obj || {}
            state.versionObj = linkData.version_obj || {}
            state.lockCellUId = linkData.lock_cell_u_id || ''

            state.showVersionData = !!state.lockCellUId
            if (Object.keys(state.tagObj).length > 0) {
                state.lockCellUId = ''
                state.showVersionData = false
            }

            state.specializedData.relative_time = linkData.relative_flag
            if (linkData.relative_data) state.relativeData = linkData.relative_data
            if (linkData.fixed_data) state.fixedData = linkData.fixed_data

            // Parse spe_ytd_ytg
            if (linkData.spe_ytd_ytg && String(linkData.spe_ytd_ytg).includes('-')) {
                const match = linkData.spe_ytd_ytg.match(/^([^–-]+)-(.*)$/)
                const tempArr = match ? [match[1], match[2]] : [linkData.spe_ytd_ytg]
                if (tempArr[1] && tempArr[1].includes('**')) {
                    const relYearData = linkData.spe_ytd_ytg.split('**')
                    state.specializedytdytg.time_ytd_ytg = tempArr[0]
                    state.specializedytdytg.year_type = 'relative'
                    state.specializedytdytg.relative_year = parseInt(relYearData[1])
                } else {
                    state.specializedytdytg.time_ytd_ytg = tempArr[0]
                    state.specializedytdytg.year_type = 'fixed'
                    state.specializedytdytg.year = tempArr[1]
                }
                state.showVersionData = false
            } else if (linkData.spe_ytd_ytg === 'time_filter') {
                state.specializedData.relative_time = (state.specializedData.relative_time as string) + '*time_filter'
                state.showVersionData = false
            } else if (linkData.spe_ytd_ytg) {
                state.specializedytdytg.time_ytd_ytg = linkData.spe_ytd_ytg
                state.showYtdYtgYear = false
                state.showVersionData = false
            }

            if (state.filterArr.length > 0) state.showVersionData = false

            // Build filter connections
            state.connect = {}
            for (const filterId of state.filterArr) {
                for (const wf of state.workbookFilterId) {
                    const filter = wf as WorkbookFilter
                    if (parseInt(String(filter.id)) === parseInt(String(filterId))) {
                        if (filter.filter_id === 'tag_filter') {
                            const temp = filter.filter_default_id.split('*')
                            state.connect[temp[0]] = parseInt(String(filter.id))
                        } else {
                            state.connect[filter.filter_id] = parseInt(String(filter.id))
                        }
                    }
                }
            }

            // Load dimension data if cube changed
            if (!state.newMeasure.cube_id || state.newMeasure.cube_id !== linkData.cube_id) {
                if (linkData.cube_id) loadDimensionData(linkData.cube_id)
            } else {
                updateSameCube()
            }
            return true
        }
        return false
    }

    const fetchLinkFromDB = async (cellAddress: string): Promise<void> => {
        try {
            const result = await Api.getLinkFromDB({
                workbook: state.workbookId,
                sheetname: state.worksheetId,
                column_value: cellAddress,
                company_id: state.currentEmpId,
            }) as ApiResponse
            if (result && result.response && (result.response as LinkData).cube_dimension_measure) {
                populateUIFromLinkData(result.response as LinkData, cellAddress)
            }
        } catch (e) {
            console.error('[ExcelIntegration] Fetch link from DB failed:', e)
        }
    }

    // ─── Dimension Data Loading ────────────────────────────────────
    const loadDimensionData = async (cubeId: string): Promise<void> => {
        try {
            const result = await Api.getDimensionData(
                cubeId,
                state.workbookId,
                state.worksheetId,
                state.currentEmpId
            ) as ApiResponse
            if (result && result.response) {
                state.dimensionData = result.response.dimension_data || {}
                state.measureData = result.response.measure_data || []
                state.dLength = Object.keys(state.dimensionData).length

                // Build ID mappings
                state.measureIdConnect = {}
                for (const m of state.measureData) {
                    const measure = m as { measure_name: string; id: unknown }
                    state.measureIdConnect[measure.measure_name] = measure.id
                }

                state.dimensionIdConnect = {}
                for (const dim of Object.values(state.dimensionData)) {
                    for (const member of ((dim as { dimension_member?: unknown[] }).dimension_member || [])) {
                        const memObj = member as { cube_dimension_id: string | number; cube_dimension_member: string | number; id: unknown }
                        state.dimensionIdConnect[memObj.cube_dimension_id + '**' + memObj.cube_dimension_member] = memObj.id
                    }
                }

                // Set newMeasure from valueMeasure
                state.newMeasure = { cube_id: cubeId }
                for (const [dimId, memberId] of Object.entries(state.valueMeasure)) {
                    state.newMeasure[dimId] = memberId
                }

                // Apply filters
                applyFilters()
            }
        } catch (e) {
            console.error('[ExcelIntegration] Load dimension data failed:', e)
            showToast('error', '', 'Error loading dimension data')
        }
    }

    const updateSameCube = (): void => {
        state.newMeasure = {}
        for (const [dimId, memberId] of Object.entries(state.valueMeasure)) {
            state.newMeasure[dimId] = memberId
        }
        applyFilters()
    }

    const applyFilters = (): void => {
        state.newFilter = {}
        for (const dim of Object.values(state.dimensionData)) {
            const dimension = dim as { is_filter?: boolean; id: string | number }
            if (dimension.is_filter) {
                let flag = true
                for (const wf of state.workbookFilterId) {
                    const filter = wf as WorkbookFilter
                    if (filter.filter_id === 'tag_filter') {
                        const temp = filter.filter_default_id.split('*')
                        if (parseInt(temp[0]) === parseInt(String(dimension.id))) {
                            if (state.filterArr.indexOf(parseInt(String(filter.id))) > -1) {
                                state.newFilter[dimension.id] = filter.id + '**filter**' + filter.id
                                flag = false
                            }
                        }
                    } else {
                        if (parseInt(filter.filter_id) === parseInt(String(dimension.id))) {
                            if (state.filterArr.indexOf(parseInt(String(filter.id))) > -1) {
                                state.newFilter[dimension.id] = filter.id + '**filter**' + filter.id
                                flag = false
                            }
                        }
                    }
                }
                if (flag && state.newMeasure[dimension.id]) {
                    state.newFilter[dimension.id] = state.newMeasure[dimension.id] + '**dimension**' + dimension.id
                }
            }
        }
        // Apply tag filters
        for (const [dimId, tagId] of Object.entries(state.tagObj)) {
            state.newFilter[dimId] = tagId + '**tag**' + dimId
        }
    }

    // ─── Special Dimension ─────────────────────────────────────────
    const loadSpecialDimension = async (cubeId: string): Promise<void> => {
        try {
            const result = await Api.getSpecialDimension(cubeId) as ApiResponse
            if (result && result.response) {
                state.showSpecialized = result.response.flag || false
            }
        } catch (e) {
            console.error('[ExcelIntegration] Load special dimension failed:', e)
        }
    }

    const loadSpecialDimensionMembers = async (cubeId: string): Promise<void> => {
        try {
            const result = await Api.getSpecialDimensionMember(cubeId, state.currentEmpId) as { response?: unknown[] }
            if (result && result.response) {
                state.ytdYtgYears = {}
                state.years = []
                usePivotStore().createFixedYears()
                state.months = Array.from({ length: 12 }, (_, i) => ({ key: String(i + 1), value: String(i + 1) }))

                state.spcialDimensionMemberData = result.response
                for (const val of state.spcialDimensionMemberData) {
                    const member = val as {
                        specialized_dimension_member?: string;
                        id?: string;
                        added_years?: unknown[];
                        other_settings?: { year_type?: string }
                    }
                    // Add closure months
                    state.months.unshift({
                        key: (member.specialized_dimension_member || '') + '-Closure Month',
                        value: (member.id || '') + '-Closure Month',
                    })
                    // Add years
                    if (member.added_years) {
                        if (!state.ytdYtgYears[member.id!]) state.ytdYtgYears[member.id!] = []
                        for (const y of member.added_years) {
                            if (!String(y).includes('Current Year')) {
                                state.ytdYtgYears[member.id!].push(String(y))
                            }
                        }
                    }
                    // Add closure year
                    if (member.other_settings?.year_type === 'fixed' || member.other_settings?.year_type === 'relative') {
                        if (state.ytdYtgYears[member.id!]) {
                            state.ytdYtgYears[member.id!].unshift('Closure Year')
                        }
                        state.years.unshift({
                            key: (member.specialized_dimension_member || '') + '-Closure Year',
                            value: (member.id || '') + '-Closure Year',
                        })
                    }
                }
            }
        } catch (e) {
            console.error('[ExcelIntegration] Load special dimension members failed:', e)
        }
    }

    // ─── Cleanup ───────────────────────────────────────────────────
    const cleanup = async (): Promise<void> => {
        try {
            await Excel.unregisterCellSelectionCallback('excelIntegration')
        } catch (e) {
            // ignore
        }
    }

    return {
        init,
        cleanup,
        loadWorkbookFilters,
        loadCubes,
        loadPreloadData,
        loadDimensionData,
        loadSpecialDimension,
        loadSpecialDimensionMembers,
        populateUIFromLinkData,
        fetchLinkFromDB,
        applyFilters,
        updateSameCube,
    }
}
