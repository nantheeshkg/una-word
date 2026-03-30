/** useExcelInit — Excel workbook/worksheet initialization. */
import { usePivotStore } from './usePivotStore'
import * as Excel from '../services/excel'

export const useExcelInit = () => {
    const { state, showToast } = usePivotStore()

    /** Initialize workbook/worksheet info. Models are fetched separately after auth. */
    const initializeExcel = async (): Promise<boolean> => {
        console.log('[ExcelInit] Starting initialization...')

        try {
            // Only attempt Excel API calls inside the Office add-in environment
            if (typeof (globalThis as any).Excel !== 'undefined') {
                // Get or create workbook identifier, worksheet info
                const info = await Excel.getWorkbookInfo()

                state.workbookId = info.workbookId
                state.workbookName = info.workbookName
                state.worksheetId = info.worksheetId
                state.worksheetName = info.worksheetName
                state.prevWorkbookId = info.workbookId
                state.prevWorksheetId = info.worksheetId

                console.log('[ExcelInit] Workbook ID:', state.workbookId)
                console.log('[ExcelInit] Workbook Name:', state.workbookName)
                console.log('[ExcelInit] Worksheet ID:', state.worksheetId)
                console.log('[ExcelInit] Worksheet Name:', state.worksheetName)
            } else {
                console.log('[ExcelInit] Not running inside Excel, skipping workbook init')
            }

            console.log('[ExcelInit] Initialization complete')
            return true
        } catch (error) {
            console.error('[ExcelInit] Initialization failed:', error)
            showToast('error', '', 'Failed to initialize Excel: ' + (error as Error).message)
            return false
        }
    }

    /** Check if worksheet changed (switched or renamed) and update state. */
    const checkWorksheetChange = async (): Promise<boolean | { renamed: true; oldName: string; newName: string }> => {
        try {
            const info = await Excel.getActiveWorksheetInfo()
            console.log(`[ExcelInit] Comparing IDs - Current: "${state.worksheetId}", Found: "${info.worksheetId}"`)

            if (info.worksheetId !== state.worksheetId) {
                console.log('[ExcelInit] Worksheet changed:', state.worksheetName, '->', info.worksheetName)
                state.worksheetId = info.worksheetId
                state.worksheetName = info.worksheetName
                state.prevWorksheetId = info.worksheetId

                // Reset sheet-specific data
                state.setData = {}
                state.showIds = 0
                state.unaMapping = { selectedModel: '', dimensions: {} }
                state.unaDimensionPlacement = {}

                showToast('info', '', `Switched to sheet: ${info.worksheetName}`)
                return true
            }

            // Same sheet, but name changed (user renamed the tab)
            if (info.worksheetName !== state.worksheetName) {
                const oldName = state.worksheetName
                console.log('[ExcelInit] Worksheet renamed:', oldName, '->', info.worksheetName)
                state.worksheetName = info.worksheetName
                showToast('info', '', `Sheet renamed: ${oldName} → ${info.worksheetName}`)
                return { renamed: true, oldName, newName: info.worksheetName }
            }

            return false
        } catch (error) {
            console.error('[ExcelInit] Check worksheet change failed:', error)
            return false
        }
    }

    /** Load all linked cells from Excel storage for current sheet. */
    const loadSheetLinks = async (): Promise<void> => {
        if (!state.worksheetId) {
            console.warn('[ExcelInit] No worksheet ID, skipping link load')
            return
        }

        try {
            const allLinks = await Excel.getAllLinksForSheet(state.worksheetId)
            const cellAddresses = Object.keys(allLinks)

            if (cellAddresses.length === 0) {
                console.log('[ExcelInit] No links found on this sheet')
                return
            }

            // Populate setData with linked cells
            state.setData = {}
            for (const cellAddr of cellAddresses) {
                state.setData[cellAddr] = '' // Value will be populated on getData()
            }
            state.showIds = cellAddresses.length

            console.log('[ExcelInit] Loaded', cellAddresses.length, 'linked cells from sheet:', state.worksheetName)
        } catch (error) {
            console.error('[ExcelInit] Load sheet links failed:', error)
        }
    }

    return {
        initializeExcel,
        checkWorksheetChange,
        loadSheetLinks,
    }
}
