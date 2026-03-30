/** Excel Service — wraps all Office.js / Excel JavaScript API calls. */
import { countAxisMembers, countMemberSets } from '../utils/queryUtils'
import { buildExcelTextHeaderMatrix, textNumberFormatMatrix } from './excel/utils'
declare const Excel: any

interface WorkbookInfo {
    workbookId: string
    workbookName: string
    worksheetId: string
    worksheetName: string
}

interface WorksheetInfo {
    worksheetId: string
    worksheetName: string
}

interface CellAddress {
    full: string
    cellRef: string
    sheet: string
}

interface RangeAddress {
    full: string
    rangeRef: string
    sheet: string
}

interface RangeValues {
    address: string
    values: unknown[][]
}

interface SheetDuplicate {
    copiedSheetId: string
    copiedSheetName: string
}

interface UsedRangeData {
    address: string
    values: unknown[][]
}

interface NewSheetInfo {
    name: string
}

// ─── Workbook / Worksheet ──────────────────────────────────────────
export const getWorkbookInfo = async (): Promise<WorkbookInfo> => {
    return Excel.run(async (ctx) => {
        const wb = ctx.workbook
        const ws = wb.worksheets.getActiveWorksheet()
        const props = wb.properties.custom
        const wbIdProp = props.getItemOrNullObject('workbook_identifier')

        wb.load('name')
        ws.load('id, name')
        wbIdProp.load('key, value')
        await ctx.sync()

        let workbookId = ''
        if (!wbIdProp.isNullObject && wbIdProp.value) {
            workbookId = wbIdProp.value
        } else {
            workbookId = generateUUID()
            props.add('workbook_identifier', workbookId)
            await ctx.sync()
        }

        return {
            workbookId,
            workbookName: wb.name,
            worksheetId: ws.id,
            worksheetName: ws.name,
        }
    })
}

export const getActiveWorksheetInfo = async (): Promise<WorksheetInfo> => {
    return Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getActiveWorksheet()
        ws.load('id, name')
        await ctx.sync()
        return { worksheetId: ws.id, worksheetName: ws.name }
    })
}

// ─── Cell Operations ───────────────────────────────────────────────
export const getActiveCellAddress = async (): Promise<CellAddress> => {
    return Excel.run(async (ctx) => {
        const cell = ctx.workbook.getActiveCell()
        cell.load('address')
        await ctx.sync()
        const parts = cell.address.split('!')
        return { full: cell.address, cellRef: parts[1] || parts[0], sheet: parts[0] }
    })
}

/**
 * Select a range on the active worksheet so it is highlighted in Excel.
 */
export const selectRange = async (rangeAddress: string): Promise<void> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        // Strip sheet prefix if present (e.g. "Sheet1!A1:D5" → "A1:D5")
        const cellPart = rangeAddress.includes('!') ? rangeAddress.split('!')[1] : rangeAddress
        const range = sheet.getRange(cellPart)
        range.select()
        await ctx.sync()
    })
}

export const getSelectedRangeAddress = async (): Promise<RangeAddress> => {
    return Excel.run(async (ctx) => {
        const range = ctx.workbook.getSelectedRange()
        range.load('address')
        await ctx.sync()
        const parts = range.address.split('!')
        return { full: range.address, rangeRef: parts[1] || parts[0], sheet: parts[0] }
    })
}

export const getSelectedRangeValues = async (): Promise<RangeValues> => {
    return Excel.run(async (ctx) => {
        const range = ctx.workbook.getSelectedRange()
        range.load('address, values')
        await ctx.sync()
        const parts = range.address.split('!')
        return { address: parts[1], values: range.values as unknown[][] }
    })
}

export const setCellValue = async (cellAddress: string, value: unknown): Promise<void> => {
    return Excel.run(async (ctx) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const range = sheet.getRange(cellAddress)
        range.values = [[value]]
        await ctx.sync()
    })
}

export const setCellValues = async (startCell: string, values2D: unknown[][]): Promise<void> => {
    return Excel.run(async (ctx) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const range = sheet.getRange(startCell)
        range.values = values2D
        range.format.autofitColumns()
        await ctx.sync()
    })
}

export const setCellValidation = async (cellAddress: string, isText: boolean): Promise<void> => {
    return Excel.run(async (ctx) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const range = sheet.getRange(cellAddress)
        if (isText) {
            range.dataValidation.rule = { custom: { formula: `=ISTEXT(${cellAddress})` } }
        } else {
            range.dataValidation.rule = { custom: { formula: `=ISNUMBER(${cellAddress})` } }
        }
        await ctx.sync()
    })
}

// ─── Highlighting ──────────────────────────────────────────────────
export const highlightCells = async (cellAddresses: string[], color?: string): Promise<void> => {
    if (!cellAddresses || cellAddresses.length === 0) return
    return Excel.run(async (ctx) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        for (const addr of cellAddresses) {
            const range = sheet.getRange(addr)
            if (color) {
                range.format.fill.color = color
            } else {
                range.format.fill.clear()
            }
        }
        await ctx.sync()
    })
}

export const fillCellColor = async (cellAddresses: string[], color = '#ededed'): Promise<void> => {
    return highlightCells(cellAddresses, color)
}

// ─── Row / Column Operations ───────────────────────────────────────
export const addRowAtSelection = async (): Promise<void> => {
    return Excel.run(async (ctx) => {
        const range = ctx.workbook.getSelectedRange()
        range.load('address')
        await ctx.sync()
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const rowRange = sheet.getRange(range.address)
        rowRange.insert('Down')
        await ctx.sync()
    })
}

export const deleteRowAtSelection = async (): Promise<void> => {
    return Excel.run(async (ctx) => {
        const range = ctx.workbook.getSelectedRange()
        range.load('address')
        await ctx.sync()
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const rowRange = sheet.getRange(range.address)
        rowRange.delete('Up')
        await ctx.sync()
    })
}

export const addColumnAtSelection = async (): Promise<void> => {
    return Excel.run(async (ctx) => {
        const range = ctx.workbook.getSelectedRange()
        range.load('address')
        await ctx.sync()
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const colRange = sheet.getRange(range.address)
        colRange.insert('Right')
        await ctx.sync()
    })
}

export const deleteColumnAtSelection = async (): Promise<void> => {
    return Excel.run(async (ctx) => {
        const range = ctx.workbook.getSelectedRange()
        range.load('address')
        await ctx.sync()
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const colRange = sheet.getRange(range.address)
        colRange.delete('Left')
        await ctx.sync()
    })
}

// ─── Sheet Duplication ─────────────────────────────────────────────-
export const duplicateActiveSheet = async (newName?: string): Promise<SheetDuplicate> => {
    return Excel.run(async (ctx) => {
        const sheets = ctx.workbook.worksheets
        const source = sheets.getActiveWorksheet()
        const copied = source.copy('End')
        if (newName && newName !== 'no_filter') {
            copied.name = newName
        }
        source.load('name')
        copied.load('id, name')
        await ctx.sync()
        return { copiedSheetId: copied.id, copiedSheetName: copied.name }
    })
}

export const getSheetNames = async (): Promise<string[]> => {
    return Excel.run(async (ctx) => {
        const sheets = ctx.workbook.worksheets
        sheets.load('items/name')
        await ctx.sync()
        return sheets.items.map((s) => s.name)
    })
}

// ─── Event Handlers ────────────────────────────────────────────────

// Multi-callback support: multiple components can register named callbacks
// that all fire from a single underlying Excel selection event.
const _selectionCallbacks: Record<string, (event: Excel.WorksheetSelectionChangedEventArgs) => void> = {}
let _multiSelectionHandler: Excel.EventHandlerResult<Excel.WorksheetSelectionChangedEventArgs> | null = null

/**
 * Register a named cell selection callback. Multiple callbacks can coexist.
 * The underlying Excel event handler is created once and routes to all callbacks.
 */
export const registerCellSelectionCallback = async (
    name: string,
    callback: (event: Excel.WorksheetSelectionChangedEventArgs) => void
): Promise<void> => {
    _selectionCallbacks[name] = callback
    console.log(`[ExcelService] Registered selection callback: "${name}" (total: ${Object.keys(_selectionCallbacks).length})`)
    await ensureSelectionHandler()
}

/**
 * Unregister a named cell selection callback. Removes the underlying
 * Excel handler if no callbacks remain.
 */
export const unregisterCellSelectionCallback = async (name: string): Promise<void> => {
    delete _selectionCallbacks[name]
    console.log(`[ExcelService] Unregistered selection callback: "${name}" (remaining: ${Object.keys(_selectionCallbacks).length})`)
    if (Object.keys(_selectionCallbacks).length === 0) {
        await removeMultiSelectionHandler()
    }
}

const ensureSelectionHandler = async (): Promise<void> => {
    if (_multiSelectionHandler) return // already registered
    return Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getActiveWorksheet()
        _multiSelectionHandler = ws.onSelectionChanged.add((event: Excel.WorksheetSelectionChangedEventArgs) => {
            for (const cb of Object.values(_selectionCallbacks)) {
                try { cb(event) } catch (e) {
                    console.error('[ExcelService] Selection callback error:', e)
                }
            }
        })
        await ctx.sync()
        console.log('[ExcelService] Multi-selection handler registered on worksheet')
    })
}

const removeMultiSelectionHandler = async (): Promise<void> => {
    if (_multiSelectionHandler) {
        try {
            await Excel.run(_multiSelectionHandler.context, async (ctx) => {
                _multiSelectionHandler!.remove()
                await ctx.sync()
                _multiSelectionHandler = null
                console.log('[ExcelService] Multi-selection handler removed')
            })
        } catch (e) {
            _multiSelectionHandler = null
        }
    }
}

/**
 * Re-attach the multi-selection handler to the current active worksheet.
 * Call this after a sheet change so the handler binds to the new sheet.
 */
export const reattachSelectionHandler = async (): Promise<void> => {
    await removeMultiSelectionHandler()
    if (Object.keys(_selectionCallbacks).length > 0) {
        await ensureSelectionHandler()
    }
}

// Legacy single-handler API (still works but now routes through multi-callback)
export const registerCellSelectionHandler = async (callback: (event: Excel.WorksheetSelectionChangedEventArgs) => void): Promise<void> => {
    await registerCellSelectionCallback('legacy', callback)
}


export const registerCellChangeHandler = async (callback: (event: Excel.WorksheetChangedEventArgs) => void): Promise<void> => {
    return Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getActiveWorksheet()
        ws.onChanged.add(callback)
        await ctx.sync()
    })
}

export const registerSheetActivatedHandler = async (callback: (event: Excel.WorksheetActivatedEventArgs) => void): Promise<void> => {
    return Excel.run(async (ctx) => {
        const allSheets = ctx.workbook.worksheets
        allSheets.onActivated.add(callback)
        await ctx.sync()
    })
}

// ─── Hide/Unhide Rows ──────────────────────────────────────────────
export const hideEmptyRows = async (rangeAddress: string): Promise<void> => {
    return Excel.run(async (ctx) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const parts = rangeAddress.split('!')
        const sel = parts[1] || parts[0]
        const range = sheet.getRange(sel)
        range.load('values')
        await ctx.sync()

        const rangeParts = sel.split(':')
        if (rangeParts.length < 2) return
        const startRow = parseInt(rangeParts[0].replace(/[A-Za-z]/g, ''), 10)
        const startCol = rangeParts[0].replace(/\d/g, '')
        const endCol = rangeParts[1].replace(/\d/g, '')

        const values = range.values as unknown[][]
        values.forEach((rowVals, i) => {
            const rowIdx = startRow + i
            const isEmpty = rowVals.every(
                (cell) => cell === null || cell === '' || (typeof cell === 'string' && cell.trim() === '')
            )
            const rowRange = sheet.getRange(`${startCol}${rowIdx}:${endCol}${rowIdx}`)
            rowRange.rowHidden = isEmpty
        })
        await ctx.sync()
    })
}

// ─── Excel Link Storage (Custom Properties) ───────────────────────
interface ExcelLinkStorage {
    saveLinkDataToExcel(sheetId: string, cellAddress: string, linkData: unknown): Promise<void>
    deleteLinkDataFromExcel(sheetId: string, cellAddress: string): Promise<void>
    getLinkDataForCell(sheetId: string, cellAddress: string): Promise<unknown>
    getAllLinkDataFromExcel(sheetId: string): Promise<Record<string, unknown>>
}

declare global {
    interface Window {
        ExcelLinkStorage?: ExcelLinkStorage
    }
}

export const saveLinkToExcel = async (sheetId: string, cellAddress: string, linkData: unknown): Promise<void> => {
    if (window.ExcelLinkStorage) {
        try {
            await window.ExcelLinkStorage.saveLinkDataToExcel(sheetId, cellAddress, linkData)
            console.log('[ExcelService] Link saved for:', cellAddress)
        } catch (e) {
            console.error('[ExcelService] Save link failed:', e)
        }
    } else {
        console.error('[ExcelService] ExcelLinkStorage not available — link NOT saved!')
    }
}

export const deleteLinkFromExcel = async (sheetId: string, cellAddress: string): Promise<void> => {
    if (window.ExcelLinkStorage) {
        try {
            await window.ExcelLinkStorage.deleteLinkDataFromExcel(sheetId, cellAddress)
            console.log('[ExcelService] Link deleted for:', cellAddress)
        } catch (e) {
            console.error('[ExcelService] Delete link failed:', e)
        }
    } else {
        console.error('[ExcelService] ExcelLinkStorage not available — link NOT deleted!')
    }
}

export const getLinkForCell = async (sheetId: string, cellAddress: string): Promise<unknown> => {
    if (window.ExcelLinkStorage) {
        try {
            const data = await window.ExcelLinkStorage.getLinkDataForCell(sheetId, cellAddress)
            console.log('[ExcelService] getLinkForCell:', cellAddress, data ? 'FOUND' : 'NOT FOUND')
            return data
        } catch (e) {
            console.error('[ExcelService] Get cell link failed:', e)
            return null
        }
    }
    console.error('[ExcelService] ExcelLinkStorage not available — cannot read link!')
    return null
}

export const getAllLinksForSheet = async (sheetId: string): Promise<Record<string, unknown>> => {
    if (window.ExcelLinkStorage) {
        try {
            return await window.ExcelLinkStorage.getAllLinkDataFromExcel(sheetId)
        } catch (e) {
            console.error('[ExcelService] Get all links failed:', e)
            return {}
        }
    }
    console.error('[ExcelService] ExcelLinkStorage not available!')
    return {}
}

/**
 * Read the raw cell values from a range address (e.g. "Sheet1!B3:M3").
 * Returns a 2D array of values.
 */
export const readRangeValues = async (rangeAddress: string): Promise<unknown[][]> => {
    return Excel.run(async (ctx: any) => {
        // Parse sheet name from address if present (e.g. "Sheet1!B3:M3")
        const parts = rangeAddress.split('!')
        let sheet: any
        let rangePart: string

        if (parts.length === 2) {
            const sheetName = parts[0].replace(/^'|'$/g, '')
            sheet = ctx.workbook.worksheets.getItem(sheetName)
            rangePart = parts[1]
        } else {
            sheet = ctx.workbook.worksheets.getActiveWorksheet()
            rangePart = parts[0]
        }

        const range = sheet.getRange(rangePart)
        range.load('values')
        await ctx.sync()

        return range.values as unknown[][]
    })
}

// ─── Used Range ────────────────────────────────────────────────────
export const getUsedRangeData = async (): Promise<UsedRangeData> => {
    return Excel.run(async (ctx) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const usedRange = sheet.getUsedRange()
        usedRange.load('address, values')
        await ctx.sync()
        return { address: usedRange.address, values: usedRange.values as unknown[][] }
    })
}

// ─── Hide / Show Cells by marker text ──────────────────────────────

/** Scan the active sheet for cells containing "hiderow" or "hidecolumn" and hide the corresponding rows/columns. */
export const hideCells = async (): Promise<{ hiddenRows: number; hiddenCols: number }> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const usedRange = sheet.getUsedRange()
        usedRange.load('values, rowIndex, columnIndex, rowCount, columnCount')
        await ctx.sync()

        const values = usedRange.values as unknown[][]
        const startRow = usedRange.rowIndex as number
        const startCol = usedRange.columnIndex as number
        const hiddenRowSet = new Set<number>()
        const hiddenColSet = new Set<number>()

        for (let r = 0; r < values.length; r++) {
            const row = values[r]
            if (!row) continue
            for (let c = 0; c < row.length; c++) {
                const cellVal = String(row[c] ?? '').toLowerCase().trim()
                if (cellVal === 'hiderow' && !hiddenRowSet.has(startRow + r)) {
                    // Hide the entire row (1-based row number for getRange)
                    const rowRange = sheet.getRange(`${startRow + r + 1}:${startRow + r + 1}`)
                    rowRange.rowHidden = true
                    hiddenRowSet.add(startRow + r)
                }
                if (cellVal === 'hidecolumn' && !hiddenColSet.has(startCol + c)) {
                    // Hide the entire column via index
                    const colRange = sheet.getRangeByIndexes(0, startCol + c, 1, 1).getEntireColumn()
                    colRange.columnHidden = true
                    hiddenColSet.add(startCol + c)
                }
            }
        }

        await ctx.sync()
        console.log(`[ExcelService] hideCells: hidden ${hiddenRowSet.size} row(s), ${hiddenColSet.size} column(s)`)
        return { hiddenRows: hiddenRowSet.size, hiddenCols: hiddenColSet.size }
    })
}

/** Scan the active sheet for cells containing "hiderow" or "hidecolumn" and unhide the corresponding rows/columns. */
export const showCells = async (): Promise<{ shownRows: number; shownCols: number }> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        // Pass true so hidden rows/columns are still included in the used range
        const usedRange = sheet.getUsedRange(true)
        usedRange.load('values, rowIndex, columnIndex, rowCount, columnCount')
        await ctx.sync()

        const values = usedRange.values as unknown[][]
        const startRow = usedRange.rowIndex as number
        const startCol = usedRange.columnIndex as number
        const shownRowSet = new Set<number>()
        const shownColSet = new Set<number>()

        for (let r = 0; r < values.length; r++) {
            const row = values[r]
            if (!row) continue
            for (let c = 0; c < row.length; c++) {
                const cellVal = String(row[c] ?? '').toLowerCase().trim()
                if (cellVal === 'hiderow' && !shownRowSet.has(startRow + r)) {
                    const rowRange = sheet.getRange(`${startRow + r + 1}:${startRow + r + 1}`)
                    rowRange.rowHidden = false
                    shownRowSet.add(startRow + r)
                }
                if (cellVal === 'hidecolumn' && !shownColSet.has(startCol + c)) {
                    const colRange = sheet.getRangeByIndexes(0, startCol + c, 1, 1).getEntireColumn()
                    colRange.columnHidden = false
                    shownColSet.add(startCol + c)
                }
            }
        }

        await ctx.sync()
        console.log(`[ExcelService] showCells: shown ${shownRowSet.size} row(s), ${shownColSet.size} column(s)`)
        return { shownRows: shownRowSet.size, shownCols: shownColSet.size }
    })
}

// ─── Action Column — Row Modification Tracking ────────────────────

/**
 * Ensure an "action" named range exists on the active sheet.
 * If one already exists, reuse it. Otherwise:
 *   - If column A is empty, use it directly (no shift).
 *   - If column A has data, insert a new column at A:A and shift right.
 * Creates a worksheet-scoped named range `action` pointing to $A:$A.
 */
export const ensureActionColumn = async (): Promise<{ columnIndex: number; wasCreated: boolean }> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const existing = sheet.names.getItemOrNullObject('action')
        existing.load('name')
        await ctx.sync()

        if (!existing.isNullObject) {
            // Named range already exists — find its column index
            const range = existing.getRange()
            range.load('columnIndex')
            await ctx.sync()
            console.log('[ExcelService] Action column already exists at column index:', range.columnIndex)
            return { columnIndex: range.columnIndex as number, wasCreated: false }
        }

        // Check if column A is empty (has no data)
        const usedRange = sheet.getUsedRangeOrNullObject()
        usedRange.load('columnIndex')
        await ctx.sync()

        let needsInsert = false
        if (!usedRange.isNullObject) {
            // If the used range starts at column 0 (A), column A has data → need to insert
            needsInsert = usedRange.columnIndex === 0
        }

        if (needsInsert) {
            // Column A has data — insert a new column at A:A (shifts existing content right)
            const colA = sheet.getRange('A:A')
            colA.insert('Right')
            await ctx.sync()
            console.log('[ExcelService] Action column: inserted new column at A:A (shifted data right)')
        } else {
            console.log('[ExcelService] Action column: column A is free, using it directly (no shift)')
        }

        // Create worksheet-scoped named range pointing to $A:$A
        const actionRange = sheet.getRange('$A:$A')
        sheet.names.add('action', actionRange)
        await ctx.sync()

        console.log('[ExcelService] Action column created at A:A')
        return { columnIndex: 0, wasCreated: needsInsert }
    })
}

/**
 * Read-only: return the column index of the "action" named range on the
 * active sheet, or -1 if none exists.
 */
export const getActionColumnIndex = async (): Promise<number> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const item = sheet.names.getItemOrNullObject('action')
        item.load('name')
        await ctx.sync()

        if (item.isNullObject) return -1

        const range = item.getRange()
        range.load('columnIndex')
        await ctx.sync()
        return range.columnIndex as number
    })
}

/**
 * Write a tracking value to the action column cell at the given row.
 * @param actionColIndex - 0-based column index of the action column
 * @param rowIndex - 0-based row index in the sheet
 * @param value - one of "update", "insert", "empty", "delete", or "" to clear
 */
export const setActionValue = async (
    actionColIndex: number,
    rowIndex: number,
    value: string
): Promise<void> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const cell = sheet.getRangeByIndexes(rowIndex, actionColIndex, 1, 1)
        cell.values = [[value]]
        await ctx.sync()
    })
}

/**
 * Read all non-empty values from the action column.
 * Returns an array of { row (0-based), value } entries.
 */
export const getActionColumnValues = async (): Promise<{ row: number; value: string }[]> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const item = sheet.names.getItemOrNullObject('action')
        item.load('name')
        await ctx.sync()

        if (item.isNullObject) return []

        const usedRange = sheet.getUsedRange(true) // include hidden rows
        usedRange.load('rowIndex, rowCount')
        await ctx.sync()

        const startRow = usedRange.rowIndex as number
        const rowCount = usedRange.rowCount as number

        const range = item.getRange()
        range.load('columnIndex')
        await ctx.sync()
        const colIdx = range.columnIndex as number

        // Read action values for the used range rows
        const actionRange = sheet.getRangeByIndexes(startRow, colIdx, rowCount, 1)
        actionRange.load('values')
        await ctx.sync()

        const results: { row: number; value: string }[] = []
        const vals = actionRange.values as unknown[][]
        for (let r = 0; r < vals.length; r++) {
            const v = String(vals[r]?.[0] ?? '').trim()
            if (v) {
                results.push({ row: startRow + r, value: v })
            }
        }
        return results
    })
}

/**
 * Clear all values in the action column (keep the named range itself).
 * Called after a successful Send Data to reset tracking.
 */
export const clearActionColumn = async (): Promise<void> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const item = sheet.names.getItemOrNullObject('action')
        item.load('name')
        await ctx.sync()

        if (item.isNullObject) return

        const usedRange = sheet.getUsedRange(true)
        usedRange.load('rowIndex, rowCount')
        await ctx.sync()

        const range = item.getRange()
        range.load('columnIndex')
        await ctx.sync()

        const actionRange = sheet.getRangeByIndexes(
            usedRange.rowIndex as number,
            range.columnIndex as number,
            usedRange.rowCount as number,
            1
        )
        actionRange.clear('Contents')
        await ctx.sync()
        console.log('[ExcelService] Action column cleared')
    })
}

export const clearActiveSheet = async (): Promise<void> => {
    return Excel.run(async (ctx) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const range = sheet.getRange()
        range.clear()
        await ctx.sync()
    })
}

export const createNewSheet = async (): Promise<NewSheetInfo> => {
    return Excel.run(async (ctx) => {
        const sheets = ctx.workbook.worksheets
        const sheet = sheets.add()
        sheet.activate()
        sheet.load('name, position')
        await ctx.sync()
        return { name: sheet.name }
    })
}

// ─── Read a specific cell from a range address ────────────────────
/**
 * Read a single cell's **formatted display text** from a range address using row/column offsets.
 * Loads `text` on the full range (not via getCell) for reliable formatting across platforms.
 * Falls back to raw `values` and attempts date serial number conversion if needed.
 * @param rangeAddress - e.g. "Sheet1!B2:L2" or a named range address
 * @param rowOffset - 0-based row offset within the range
 * @param colOffset - 0-based column offset within the range
 */
export const readCellFromRange = async (
    rangeAddress: string,
    rowOffset: number,
    colOffset: number
): Promise<unknown> => {
    return Excel.run(async (ctx: any) => {
        // rangeAddress might be like "Sheet1!B2:L2" — need to get the sheet and range parts
        const parts = rangeAddress.split('!')
        let sheet: any
        let rangePart: string

        if (parts.length === 2) {
            // Remove surrounding quotes from sheet name if present
            const sheetName = parts[0].replace(/^'|'$/g, '')
            sheet = ctx.workbook.worksheets.getItem(sheetName)
            rangePart = parts[1]
        } else {
            sheet = ctx.workbook.worksheets.getActiveWorksheet()
            rangePart = parts[0]
        }

        const range = sheet.getRange(rangePart)
        // Load text (formatted display), values (raw), and numberFormat on the full range
        range.load('text, values, numberFormat, rowCount, columnCount')
        await ctx.sync()

        const rowCount = range.rowCount as number
        const colCount = range.columnCount as number

        if (rowOffset < 0 || rowOffset >= rowCount ||
            colOffset < 0 || colOffset >= colCount) {
            return null
        }

        // 1st priority: formatted text from the range (handles dates, currencies, etc.)
        const textArr = range.text as string[][]
        const textVal = textArr?.[rowOffset]?.[colOffset]
        if (textVal && textVal.trim()) {
            return textVal.trim()
        }

        // 2nd priority: raw value with date serial number detection
        const values = range.values as unknown[][]
        const rawVal = values?.[rowOffset]?.[colOffset]

        if (rawVal == null) return null

        // Check if this is a date serial number (number with a date-like format)
        const formats = range.numberFormat as string[][]
        const fmt = formats?.[rowOffset]?.[colOffset] || ''
        if (typeof rawVal === 'number' && isDateFormat(fmt)) {
            return excelSerialToDateString(rawVal, fmt)
        }

        return rawVal
    })
}

/**
 * Check if a number format string looks like a date format.
 */
const isDateFormat = (fmt: string): boolean => {
    if (!fmt || fmt === 'General' || fmt === '@') return false
    // Date formats typically contain d, m, y patterns (case-insensitive)
    const lower = fmt.toLowerCase()
    return /[dmy]/.test(lower) && !/[#0]/.test(lower)
}

/**
 * Convert an Excel serial number to a "MMM YYYY" date string (e.g. "Jan 2024").
 * Always uses a full 4-digit year with a space separator so the result matches
 * the period member names returned by the Una API.
 * Excel serial: days since 1899-12-30 (with the 1900 leap year bug).
 */
const excelSerialToDateString = (serial: number, fmt: string): string => {
    // Excel epoch: Jan 0, 1900 = serial 1  (but Excel incorrectly treats 1900 as a leap year)
    const excelEpoch = new Date(Date.UTC(1899, 11, 30)) // Dec 30, 1899
    const msPerDay = 86400000
    const date = new Date(excelEpoch.getTime() + serial * msPerDay)

    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
    const month = months[date.getUTCMonth()]
    const year4 = String(date.getUTCFullYear())
    const day = String(date.getUTCDate()).padStart(2, '0')

    // DD-Mon style (e.g. "01-Jan-2024") — preserve day component
    const lower = fmt.toLowerCase()
    if (lower.includes('d') && lower.includes('mmm')) {
        return `${day}-${month}-${year4}`
    }

    // All month-year variants (MMM-YY, MMM-YYYY, MMM YY, MMM YYYY, etc.)
    // → normalise to "Jan 2024" so it matches Una API period member names
    return `${month} ${year4}`
}

// ─── Utilities ─────────────────────────────────────────────────────
export const generateUUID = (): string => {
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, (c) => {
        const r = (Math.random() * 16) | 0
        const v = c === 'x' ? r : (r & 0x3) | 0x8
        return v.toString(16)
    })
}

/**
 * Named Range Helper
 *
 * Uses a hidden worksheet ("_PivotXL_Data") to store model query JSON.
 * Each query is written into a cell on that sheet, and an actual
 * worksheet-scoped Named Range is created pointing to that cell.
 * This makes the named range visible in Excel's Name Manager
 * (Formulas > Name Manager) with "Worksheet" scope.
 */

// Hidden sheet name is now dynamic (tenant-scoped). Use getHiddenSheetName() from excel/hiddenSheet.ts.
// Import it here for local use.
import { getHiddenSheetName as getHiddenSheetNameFn, setCurrentTenant } from './excel/hiddenSheet'
export { setCurrentTenant } // re-export so consumers of excel.ts can call ExcelService.setCurrentTenant()
const getHSName = getHiddenSheetNameFn

/**
 * Separator used to scope hidden sheet keys by worksheet name.
 * Format: `{gridName}@@{sheetName}` (e.g. `UNA_New_Matrix@@Sheet1`)
 */
const KEY_SEPARATOR = '@@'

/** Count the number of dimensions in an axis (used for calculating header rows/cols). */
const countDimsInAxis = (axis: any): number => {
    if (!axis || !Array.isArray(axis.ranges)) return 1
    let count = 0
    for (const range of axis.ranges) {
        if (Array.isArray(range.dimensions)) {
            count += range.dimensions.length
        }
    }
    return Math.max(count, 1)
}

/** Build a sheet-scoped hidden sheet key. */
const scopedKey = (name: string, sheetName: string): string =>
    `${name}${KEY_SEPARATOR}${sheetName}`

/** Parse a scoped key into { name, sheetName }. Returns null if unscoped (legacy). */
const parseScopedKey = (key: string): { name: string; sheetName: string } | null => {
    const idx = key.indexOf(KEY_SEPARATOR)
    if (idx === -1) return null
    return { name: key.substring(0, idx), sheetName: key.substring(idx + KEY_SEPARATOR.length) }
}

/**
 * Get or create the hidden data sheet used for storing named range values.
 */
const getOrCreateHiddenSheet = async (ctx: any): Promise<any> => {
    const sheetName = getHSName()
    console.log('[ExcelService][HIDDEN_SHEET] Looking for hidden sheet:', sheetName)
    const sheet = ctx.workbook.worksheets.getItemOrNullObject(sheetName)
    sheet.load('name, visibility')
    await ctx.sync()

    if (!sheet.isNullObject) return sheet

    const newSheet = ctx.workbook.worksheets.add(sheetName)
    newSheet.visibility = Excel.SheetVisibility.hidden
    newSheet.load('name')
    await ctx.sync()
    return newSheet
}

/**
 * Find the next available row on the hidden sheet for a new named range,
 * or return the row of an existing entry.
 */
const findRowForName = async (ctx: any, hiddenSheet: any, name: string): Promise<{ row: number, isNew: boolean }> => {
    // Use column A for name keys and column B for JSON values
    const usedRange = hiddenSheet.getUsedRangeOrNullObject()
    usedRange.load('values, rowCount, rowIndex')
    await ctx.sync()

    if (usedRange.isNullObject) return { row: 1, isNew: true }

    // rowIndex is 0-based, convert to 1-based row number
    const startRow = (usedRange.rowIndex || 0) + 1
    const values = usedRange.values as unknown[][]
    for (let i = 0; i < values.length; i++) {
        if (values[i][0] === name) {
            const actualRow = startRow + i
            console.log('[ExcelService][FIND_ROW] Found existing entry at row:', actualRow)
            return { row: actualRow, isNew: false }
        }
    }

    const nextRow = startRow + values.length
    console.log('[ExcelService][FIND_ROW] Name not found, using next available row:', nextRow, `(usedRange starts at row ${startRow}, has ${values.length} rows)`)
    return { row: nextRow, isNew: true }
}

/**
 * Find a row by scoped key, falling back to the unscoped (legacy) key if not found.
 * This provides backward compatibility with workbooks created before sheet-scoping.
 * If found via legacy key, migrates the key in-place to the scoped format.
 */
const findRowForNameScoped = async (
    ctx: any,
    hiddenSheet: any,
    name: string,
    sheetName: string
): Promise<{ row: number, isNew: boolean }> => {
    // Try scoped key first
    const scoped = scopedKey(name, sheetName)
    const result = await findRowForName(ctx, hiddenSheet, scoped)
    if (!result.isNew) return result

    // Fallback: try unscoped (legacy) key
    const legacy = await findRowForName(ctx, hiddenSheet, name)
    if (!legacy.isNew) {
        // Migrate: rewrite column A to scoped format
        const nameCell = hiddenSheet.getRange(`A${legacy.row}`)
        nameCell.values = [[scoped]]
        await ctx.sync()
        console.log(`[ExcelService][FIND_ROW] Migrated legacy key "${name}" → "${scoped}" at row ${legacy.row}`)
        return legacy
    }

    // Not found at all — return a new row position (use scoped key externally)
    return result
}

/**
 * Update the model query JSON on the hidden sheet AND recreate the named ranges
 * at the existing position to reflect any axis dimension changes.
 */
export const updateModelQueryJson = async (
    name: string,
    modelQueryJson: Record<string, unknown>
): Promise<void> => {
    console.log('[ExcelService][UPDATE] updateModelQueryJson called with name:', name)

    return Excel.run(async (ctx: any) => {
        // Step 1: Update JSON on hidden sheet (using sheet-scoped key)
        const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
        activeSheet.load('name')
        await ctx.sync()
        const currentSheetName = activeSheet.name

        const hiddenSheet = await getOrCreateHiddenSheet(ctx)
        const { row, isNew } = await findRowForNameScoped(ctx, hiddenSheet, name, currentSheetName)

        if (isNew) {
            console.warn('[ExcelService][UPDATE] Entry not found for:', name, '— cannot update')
            return
        }

        const jsonString = JSON.stringify(modelQueryJson)
        const valueCell = hiddenSheet.getRange(`B${row}`)
        valueCell.values = [[jsonString]]
        await ctx.sync()

        console.log('[ExcelService][UPDATE] ✅ Query JSON updated for:', name)

        // Step 2: Find the existing grid's anchor position from the ColHeaders range
        const safeName = name.replace(/[^a-zA-Z0-9_]/g, '_')
        const colHeadersItem = activeSheet.names.getItemOrNullObject(`${safeName}_ColHeaders`)
        const rowHeadersItem = activeSheet.names.getItemOrNullObject(`${safeName}_RowHeaders`)
        colHeadersItem.load('name')
        rowHeadersItem.load('name')
        await ctx.sync()

        if (colHeadersItem.isNullObject || rowHeadersItem.isNullObject) {
            console.warn('[ExcelService][UPDATE] Named ranges not found — skipping range recreation')
            return
        }

        // Get existing positions AND extents
        const colHeadersRange = colHeadersItem.getRange()
        const rowHeadersRange = rowHeadersItem.getRange()
        const dataItem = activeSheet.names.getItemOrNullObject(`${safeName}_Data`)
        dataItem.load('name')
        colHeadersRange.load('rowIndex, columnIndex, rowCount, columnCount')
        rowHeadersRange.load('rowIndex, columnIndex, rowCount, columnCount')
        await ctx.sync()

        // The grid anchor is the top-left corner:
        // anchor row = colHeaders rowIndex (top of the grid)
        // anchor col = rowHeaders columnIndex (left of the grid)
        const anchorRow = colHeadersRange.rowIndex
        const anchorCol = rowHeadersRange.columnIndex
        console.log('[ExcelService][UPDATE] Existing anchor: row=', anchorRow, ', col=', anchorCol)

        // Calculate old grid total extent so we can clear it
        let oldTotalRows = colHeadersRange.rowCount + rowHeadersRange.rowCount  // header rows + data rows
        let oldTotalCols = rowHeadersRange.columnCount + colHeadersRange.columnCount  // header cols + data cols

        if (!dataItem.isNullObject) {
            const oldDataRange = dataItem.getRange()
            oldDataRange.load('rowCount, columnCount')
            await ctx.sync()
            // Recalculate using actual data range (more accurate)
            oldTotalRows = colHeadersRange.rowCount + oldDataRange.rowCount
            oldTotalCols = rowHeadersRange.columnCount + oldDataRange.columnCount
        }

        console.log('[ExcelService][UPDATE] Old grid extent:', oldTotalRows, '×', oldTotalCols)

        // Step 3: Calculate new dimensions from the updated query
        const axes = modelQueryJson.axes as any[] | undefined


        const actualColCount = axes && axes[0] ? countAxisMembers(axes[0]) : 1
        const actualRowCount = axes && axes[1] ? countAxisMembers(axes[1]) : 1
        const adjustableCols = (modelQueryJson as any).adjustableColumns ?? true
        const adjustableRows = (modelQueryJson as any).adjustableRows ?? true
        const calcColCount = adjustableCols ? actualColCount : ((modelQueryJson as any).defaultColumnCount ?? actualColCount)
        const calcRowCount = adjustableRows ? actualRowCount : ((modelQueryJson as any).defaultRowCount ?? actualRowCount)
        const numHeaderRows = axes && axes[0] ? countDimsInAxis(axes[0]) : 1
        const numHeaderCols = axes && axes[1] ? countDimsInAxis(axes[1]) : 1

        // Use the LARGER of the calculated count and the current data range dimensions.
        // This prevents grids from shrinking when the query uses member sets or leaf
        // descendants that only expand at API time (countAxisMembers returns 1, but the
        // actual data has more rows/cols). The subsequent getData() call will adjust
        // the range based on the actual API response and the resize config.
        let colCount = calcColCount
        let rowCount = calcRowCount
        if (!dataItem.isNullObject) {
            const currentDataRange = dataItem.getRange()
            currentDataRange.load('rowCount, columnCount')
            await ctx.sync()
            colCount = Math.max(colCount, currentDataRange.columnCount)
            rowCount = Math.max(rowCount, currentDataRange.rowCount)
            console.log('[ExcelService][UPDATE] Using max of calculated vs current: rows=', rowCount, '(calc:', calcRowCount, ', current:', currentDataRange.rowCount, '), cols=', colCount, '(calc:', calcColCount, ', current:', currentDataRange.columnCount, ')')
        }

        const newTotalRows = numHeaderRows + rowCount
        const newTotalCols = numHeaderCols + colCount

        console.log('[ExcelService][UPDATE] New dimensions: cols=', colCount, ', rows=', rowCount, ', headerRows=', numHeaderRows, ', headerCols=', numHeaderCols)

        // Step 4: Clear extra columns if the grid is shrinking in width
        // (we don't insert/delete columns, so leftover data must be cleared)
        // Never clear rows below the grid — user formulas must be preserved.
        if (oldTotalCols > newTotalCols) {
            const extraColStart = anchorCol + newTotalCols
            const extraColCount = oldTotalCols - newTotalCols
            const clearArea = activeSheet.getRangeByIndexes(anchorRow, extraColStart, newTotalRows, extraColCount)
            clearArea.clear('Contents')
            await ctx.sync()
            console.log('[ExcelService][UPDATE] Cleared', extraColCount, 'extra columns at col', extraColStart)
        }

        // Step 5: Delete old named ranges
        await deleteNamedRangeIfExists(ctx, `${safeName}_ColHeaders`, activeSheet)
        await deleteNamedRangeIfExists(ctx, `${safeName}_RowHeaders`, activeSheet)
        await deleteNamedRangeIfExists(ctx, `${safeName}_Data`, activeSheet)

        // Step 6: Create new named ranges at the same anchor position

        const newColHeadersRange = activeSheet.getRangeByIndexes(
            anchorRow, anchorCol + numHeaderCols, numHeaderRows, colCount
        )
        const newRowHeadersRange = activeSheet.getRangeByIndexes(
            anchorRow + numHeaderRows, anchorCol, rowCount, numHeaderCols
        )
        const newDataRange = activeSheet.getRangeByIndexes(
            anchorRow + numHeaderRows, anchorCol + numHeaderCols, rowCount, colCount
        )

        activeSheet.names.add(`${safeName}_ColHeaders`, newColHeadersRange)
        activeSheet.names.add(`${safeName}_RowHeaders`, newRowHeadersRange)
        activeSheet.names.add(`${safeName}_Data`, newDataRange)
        await ctx.sync()

        console.log('[ExcelService][UPDATE] ✅ Named ranges recreated at anchor position for:', name)
    })
}

/**
 * Diagnostic: List all worksheets and all named ranges in the workbook.
 * Call this to verify what Excel actually has.
 */
export const debugListAllNamedRangesAndSheets = async (): Promise<void> => {
    return Excel.run(async (ctx: any) => {
        // List all worksheets
        const sheets = ctx.workbook.worksheets
        sheets.load('items/name, items/visibility')
        await ctx.sync()

        console.log('[ExcelService][DEBUG] ═══════════════════════════════════════')
        console.log('[ExcelService][DEBUG] WORKSHEETS (' + sheets.items.length + '):')
        for (const s of sheets.items) {
            console.log(`[ExcelService][DEBUG]   📄 "${s.name}" — visibility: ${s.visibility}`)
        }

        // List worksheet-scoped named ranges for each sheet
        for (const s of sheets.items) {
            const wsNames = s.names
            wsNames.load('items/name, items/type, items/value, items/visible')
            await ctx.sync()

            console.log(`[ExcelService][DEBUG] NAMED RANGES for "${s.name}" (${wsNames.items.length}):`)
            if (wsNames.items.length === 0) {
                console.log('[ExcelService][DEBUG]   (none)')
            }
            for (const n of wsNames.items) {
                console.log(`[ExcelService][DEBUG]   📌 "${n.name}" — type: ${n.type}, value: ${n.value}, visible: ${n.visible}`)
            }
        }
        console.log('[ExcelService][DEBUG] ═══════════════════════════════════════')

        // Also check the hidden sheet contents
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHSName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (!hiddenSheet.isNullObject) {
            const usedRange = hiddenSheet.getUsedRangeOrNullObject()
            usedRange.load('address, values')
            await ctx.sync()

            if (!usedRange.isNullObject) {
                console.log('[ExcelService][DEBUG] HIDDEN SHEET DATA at', usedRange.address, ':')
                const vals = usedRange.values as unknown[][]
                for (let i = 0; i < vals.length; i++) {
                    const key = vals[i][0]
                    const valPreview = typeof vals[i][1] === 'string'
                        ? (vals[i][1] as string).substring(0, 80) + '...'
                        : vals[i][1]
                    console.log(`[ExcelService][DEBUG]   Row ${i + 1}: key="${key}", value="${valPreview}"`)
                }
            } else {
                console.log('[ExcelService][DEBUG] HIDDEN SHEET is empty (no used range)')
            }
        } else {
            console.log('[ExcelService][DEBUG] HIDDEN SHEET does not exist yet')
        }
    })
}

/**
 * Get all model queries stored in the hidden sheet for a given worksheet.
 * Returns an array of { name, query, rangeAddress } objects.
 */
export const getAllModelQueriesForSheet = async (
    sheetName: string
): Promise<{ name: string; displayName: string; query: Record<string, unknown>; rangeAddress: string; colHeadersRange: string; rowHeadersRange: string; dataRange: string }[]> => {
    return Excel.run(async (ctx: any) => {
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHSName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (hiddenSheet.isNullObject) return []

        const usedRange = hiddenSheet.getUsedRangeOrNullObject()
        usedRange.load('values')
        await ctx.sync()

        if (usedRange.isNullObject) return []

        const rows = usedRange.values as unknown[][]
        const prefix = `UNA_`
        const results: { name: string; displayName: string; query: Record<string, unknown>; rangeAddress: string; colHeadersRange: string; rowHeadersRange: string; dataRange: string }[] = []

        for (const row of rows) {
            const key = row[0] as string
            const jsonStr = row[1] as string
            const displayName = (row[2] as string) || ''

            if (!key || !key.startsWith(prefix) || !jsonStr) continue

            // Filter by sheet scope: only include keys that end with @@sheetName
            // OR legacy keys (no @@ separator) that have named ranges on this sheet
            const parsed = parseScopedKey(key)
            if (parsed && parsed.sheetName !== sheetName) continue

            // The grid name (used for named range lookups) is the part before @@
            const gridName = parsed ? parsed.name : key

            try {
                const query = JSON.parse(jsonStr) as Record<string, unknown>
                const safeName = gridName.replace(/[^a-zA-Z0-9_]/g, '_')

                // Resolve all 3 sub-ranges
                let colHeadersRange = ''
                let rowHeadersRange = ''
                let dataRange = ''

                const targetSheet = ctx.workbook.worksheets.getItem(sheetName)
                const colHeadersItem = targetSheet.names.getItemOrNullObject(`${safeName}_ColHeaders`)
                const rowHeadersItem = targetSheet.names.getItemOrNullObject(`${safeName}_RowHeaders`)
                const dataItem = targetSheet.names.getItemOrNullObject(`${safeName}_Data`)
                colHeadersItem.load('name')
                rowHeadersItem.load('name')
                dataItem.load('name')
                await ctx.sync()

                if (!colHeadersItem.isNullObject) {
                    const r = colHeadersItem.getRange()
                    r.load('address')
                    await ctx.sync()
                    colHeadersRange = r.address || ''
                }
                if (!rowHeadersItem.isNullObject) {
                    const r = rowHeadersItem.getRange()
                    r.load('address')
                    await ctx.sync()
                    rowHeadersRange = r.address || ''
                }
                if (!dataItem.isNullObject) {
                    const r = dataItem.getRange()
                    r.load('address')
                    await ctx.sync()
                    dataRange = r.address || ''
                }

                // Skip entries where none of the named ranges exist on this sheet
                if (!colHeadersRange && !rowHeadersRange && !dataRange) continue

                // Return the base grid name (without sheet scope) — downstream consumers
                // (useUnaApi.ts, App.vue) use it for named range operations and as internal identifiers.
                // rangeAddress is the data range for backward compatibility
                results.push({ name: gridName, displayName, query, rangeAddress: dataRange, colHeadersRange, rowHeadersRange, dataRange })
            } catch (e) {
                console.error('[ExcelService] Failed to parse query for', key, e)
            }
        }

        return results
    })
}

/**
 * Check if a cell address falls within any of the 3 model query sub-ranges.
 * Returns the matching model query data, or null if the cell is not inside any range.
 * Also returns cellRowOffset / cellColOffset — the cell's position relative to the range origin.
 */
export const findModelQueryForCell = async (
    sheetName: string,
    cellAddress: string
): Promise<{ name: string; query: Record<string, unknown>; rangeAddress: string; cellRowOffset: number; cellColOffset: number; cellRegion: 'colHeader' | 'rowHeader' | 'data' } | null> => {
    return Excel.run(async (ctx: any) => {
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHSName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (hiddenSheet.isNullObject) return null

        const usedRange = hiddenSheet.getUsedRangeOrNullObject()
        usedRange.load('values')
        await ctx.sync()

        if (usedRange.isNullObject) return null

        const rows = usedRange.values as unknown[][]
        const prefix = `UNA_`

        const activeSheet = ctx.workbook.worksheets.getItem(sheetName)
        const targetCell = activeSheet.getRange(cellAddress)
        targetCell.load('rowIndex, columnIndex')
        await ctx.sync()

        const cellRow = targetCell.rowIndex
        const cellCol = targetCell.columnIndex

        // Helper to check if cell falls within a named range
        const isInsideRange = async (rangeName: string): Promise<boolean> => {
            const item = activeSheet.names.getItemOrNullObject(rangeName)
            item.load('name')
            await ctx.sync()
            if (item.isNullObject) return false

            const range = item.getRange()
            range.load('rowIndex, columnIndex, rowCount, columnCount')
            await ctx.sync()

            return (
                cellRow >= range.rowIndex &&
                cellRow < range.rowIndex + range.rowCount &&
                cellCol >= range.columnIndex &&
                cellCol < range.columnIndex + range.columnCount
            )
        }

        for (const row of rows) {
            const key = row[0] as string
            const jsonStr = row[1] as string

            if (!key || !key.startsWith(prefix) || !jsonStr) continue

            // Filter by sheet scope
            const parsed = parseScopedKey(key)
            if (parsed && parsed.sheetName !== sheetName) continue
            const gridName = parsed ? parsed.name : key

            try {
                const safeName = gridName.replace(/[^a-zA-Z0-9_]/g, '_')

                // Check all 3 sub-ranges
                const inColHeaders = await isInsideRange(`${safeName}_ColHeaders`)
                const inRowHeaders = await isInsideRange(`${safeName}_RowHeaders`)
                const inData = await isInsideRange(`${safeName}_Data`)

                if (inColHeaders || inRowHeaders || inData) {
                    const query = JSON.parse(jsonStr) as Record<string, unknown>
                    // Return the data range address as the primary range
                    const dataItem = activeSheet.names.getItemOrNullObject(`${safeName}_Data`)
                    dataItem.load('name')
                    await ctx.sync()
                    let rangeAddress = ''
                    let cellRowOffset = 0
                    let cellColOffset = 0
                    if (!dataItem.isNullObject) {
                        const r = dataItem.getRange()
                        r.load('address, rowIndex, columnIndex')
                        await ctx.sync()
                        rangeAddress = r.address || ''
                        cellRowOffset = cellRow - r.rowIndex
                        cellColOffset = cellCol - r.columnIndex
                    }
                    const cellRegion: 'colHeader' | 'rowHeader' | 'data' = inData ? 'data' : inColHeaders ? 'colHeader' : 'rowHeader'
                    return { name: gridName, query, rangeAddress, cellRowOffset, cellColOffset, cellRegion }
                }
            } catch (e) {
                console.warn('[ExcelService] Error checking model query', key, e)
            }
        }

        return null
    })
}

/**
 * Configuration flags that control whether named ranges are resized
 * when the response data differs in size from the current range.
 */
export interface ResizeConfig {
    /** Allow extending rows when response has more rows than current range */
    insertRows?: boolean
    /** Allow extending columns when response has more columns than current range */
    insertColumns?: boolean
    /** Allow shrinking rows when response has fewer rows than current range */
    deleteRows?: boolean
    /** Allow shrinking columns when response has fewer columns than current range */
    deleteColumns?: boolean
    /** Force header cells to text format (default: true) */
    headersAsText?: boolean
}

/**
 * Write a 2D data matrix to a single named range (standalone / fallback path).
 * Uses Excel native Range.insert() / Range.delete() to shift surrounding content
 * when the range needs to grow or shrink, preventing overlap with other grids.
 *
 * When resizeConfig is provided, it controls whether the range is resized:
 *   - insertRows/insertColumns: allow extending when data is larger
 *   - deleteRows/deleteColumns: allow shrinking when data is smaller
 * When resizeConfig is omitted, the old behavior (always resize) is preserved.
 */
export const writeDataToNamedRange = async (
    rangeName: string,
    data: unknown[][],
    resizeConfig?: ResizeConfig
): Promise<void> => {
    console.log('[ExcelService][WRITE_NR] Writing data to named range:', rangeName, `(${data.length} rows × ${data[0]?.length || 0} cols)`, resizeConfig ? `config: ${JSON.stringify(resizeConfig)}` : '(no resize config)')

    return Excel.run(async (ctx: any) => {
        const safeName = rangeName.replace(/[^a-zA-Z0-9_]/g, '_')
        const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
        const namedItem = activeSheet.names.getItemOrNullObject(safeName)
        namedItem.load('name')
        await ctx.sync()

        if (namedItem.isNullObject) {
            console.error('[ExcelService] Named range not found:', safeName)
            return
        }

        const range = namedItem.getRange()
        range.load('address, rowCount, columnCount, rowIndex, columnIndex')
        await ctx.sync()

        console.log('[ExcelService][WRITE_NR] Target range:', range.address, `(${range.rowCount}×${range.columnCount})`)

        const dataRows = data.length
        const dataCols = data[0]?.length || 0
        const oldRows = range.rowCount
        const oldCols = range.columnCount

        // Determine effective target dimensions based on resize config
        let targetRows = dataRows
        let targetCols = dataCols

        if (resizeConfig) {
            if (dataRows > oldRows && !resizeConfig.insertRows) {
                targetRows = oldRows
            }
            if (dataRows < oldRows && !resizeConfig.deleteRows) {
                targetRows = oldRows
            }
            if (dataCols > oldCols && !resizeConfig.insertColumns) {
                targetCols = oldCols
            }
            if (dataCols < oldCols && !resizeConfig.deleteColumns) {
                targetCols = oldCols
            }
            console.log(`[ExcelService][WRITE_NR] Effective target: ${targetRows}×${targetCols} (data: ${dataRows}×${dataCols}, range: ${oldRows}×${oldCols})`)
        }

        // Prepare the data to write: pad or truncate to fit targetRows × targetCols
        const writeData: unknown[][] = []
        for (let r = 0; r < targetRows; r++) {
            const row: unknown[] = []
            for (let c = 0; c < targetCols; c++) {
                if (r < dataRows && c < dataCols) {
                    row.push(data[r][c])
                } else {
                    row.push('')
                }
            }
            writeData.push(row)
        }

        const rowDiff = targetRows - oldRows
        const colDiff = targetCols - oldCols

        // ── Excel native insert / delete (ENTIRE rows/columns) ──
        // Uses getEntireRow()/getEntireColumn() so ALL content on the sheet shifts,
        // preventing corruption of other grids with different column/row widths.
        if (rowDiff > 0) {
            // INSERT entire rows at the bottom of the current range
            const insertAnchor = activeSheet.getRangeByIndexes(range.rowIndex + oldRows, 0, rowDiff, 1)
            insertAnchor.getEntireRow().insert('Down')
            await ctx.sync()
            console.log(`[ExcelService][WRITE_NR] Inserted ${rowDiff} entire rows at row ${range.rowIndex + oldRows}`)
        } else if (rowDiff < 0) {
            // DELETE entire rows from the bottom of the range
            const deleteAnchor = activeSheet.getRangeByIndexes(range.rowIndex + targetRows, 0, Math.abs(rowDiff), 1)
            deleteAnchor.getEntireRow().delete('Up')
            await ctx.sync()
            console.log(`[ExcelService][WRITE_NR] Deleted ${Math.abs(rowDiff)} entire rows at row ${range.rowIndex + targetRows}`)
        }

        // Column changes: NO insert/delete — just resize the named range.
        // Inserting/deleting entire columns would shift data on ALL rows,
        // corrupting grids above or below that have different column widths.

        // ── Recreate named range with new dimensions and write data ──
        const needsResize = targetRows !== oldRows || targetCols !== oldCols
        if (needsResize) {
            console.log(`[ExcelService][WRITE_NR] Resizing named range from ${oldRows}×${oldCols} to ${targetRows}×${targetCols}`)
            namedItem.delete()
            await ctx.sync()

            const newRange = activeSheet.getRangeByIndexes(range.rowIndex, range.columnIndex, targetRows, targetCols)
            newRange.load('address')
            activeSheet.names.add(safeName, newRange)
            await ctx.sync()

            newRange.values = writeData
            await ctx.sync()
            console.log('[ExcelService][WRITE_NR] ✅ Resized and written to', newRange.address)
        } else {
            range.values = writeData
            await ctx.sync()
            console.log('[ExcelService][WRITE_NR] ✅ Data written to', range.address)
        }
    })
}

/**
 * Write column headers, row headers, and data to the 3 split named ranges.
 * Uses Excel native Range.insert() / Range.delete() to shift surrounding
 * content when the grid grows or shrinks, preventing overlap with other grids.
 *
 * The insert/delete operates on the FULL grid width (for rows) or FULL grid
 * height (for columns) so that all 3 sub-ranges stay aligned.
 *
 * @param baseName - The base model query name (e.g. UNA_Revenue_1740000000000)
 * @param colHeaders - 2D array for column header rows (without corner cells)
 * @param rowHeaders - 2D array for row header columns (one column per row dim)
 * @param data - 2D array for data cells only
 * @param resizeConfig - Optional config flags controlling whether ranges are resized
 */
export const writeDataToSplitRanges = async (
    baseName: string,
    colHeaders: unknown[][],
    rowHeaders: unknown[][],
    data: unknown[][],
    resizeConfig?: ResizeConfig
): Promise<void> => {
    const safeName = baseName.replace(/[^a-zA-Z0-9_]/g, '_')
    console.log('[ExcelService][WRITE_SPLIT] Writing split ranges for:', safeName, resizeConfig ? `config: ${JSON.stringify(resizeConfig)}` : '')
    console.log('[ExcelService][WRITE_SPLIT] ColHeaders:', colHeaders.length, 'rows, RowHeaders:', rowHeaders.length, 'rows, Data:', data.length, 'rows')

    return Excel.run(async (ctx: any) => {
        const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()

        // ── Step 1: Load all 3 named ranges to determine current grid dimensions ──
        const colHeadersItem = activeSheet.names.getItemOrNullObject(`${safeName}_ColHeaders`)
        const rowHeadersItem = activeSheet.names.getItemOrNullObject(`${safeName}_RowHeaders`)
        const dataItem = activeSheet.names.getItemOrNullObject(`${safeName}_Data`)
        colHeadersItem.load('name')
        rowHeadersItem.load('name')
        dataItem.load('name')
        await ctx.sync()

        if (dataItem.isNullObject) {
            console.error('[ExcelService][WRITE_SPLIT] Data named range not found:', `${safeName}_Data`)
            return
        }

        const colHeadersRange = !colHeadersItem.isNullObject ? colHeadersItem.getRange() : null
        const rowHeadersRange = !rowHeadersItem.isNullObject ? rowHeadersItem.getRange() : null
        const dataRange = dataItem.getRange()

        if (colHeadersRange) colHeadersRange.load('rowIndex, columnIndex, rowCount, columnCount')
        if (rowHeadersRange) rowHeadersRange.load('rowIndex, columnIndex, rowCount, columnCount')
        dataRange.load('rowIndex, columnIndex, rowCount, columnCount')
        await ctx.sync()

        // ── Step 2: Determine the full grid bounding box ──
        const gridTopRow = colHeadersRange ? colHeadersRange.rowIndex : dataRange.rowIndex
        const gridLeftCol = rowHeadersRange ? rowHeadersRange.columnIndex : dataRange.columnIndex
        const oldDataRows = dataRange.rowCount
        const oldDataCols = dataRange.columnCount
        const numHeaderRows = colHeadersRange ? colHeadersRange.rowCount : 0
        const numHeaderCols = rowHeadersRange ? rowHeadersRange.columnCount : 0
        const oldGridWidth = numHeaderCols + oldDataCols   // full width including row headers
        const oldGridHeight = numHeaderRows + oldDataRows  // full height including col headers

        console.log(`[ExcelService][WRITE_SPLIT] Current grid: top=${gridTopRow}, left=${gridLeftCol}, width=${oldGridWidth}, height=${oldGridHeight}, dataRows=${oldDataRows}, dataCols=${oldDataCols}`)

        // ── Step 3: Calculate effective target data dimensions ──
        const newDataRows = data.length
        const newDataCols = data[0]?.length || 0
        let targetDataRows = newDataRows
        let targetDataCols = newDataCols

        if (resizeConfig) {
            if (newDataRows > oldDataRows && !resizeConfig.insertRows) {
                targetDataRows = oldDataRows  // truncate
            }
            if (newDataRows < oldDataRows && !resizeConfig.deleteRows) {
                targetDataRows = oldDataRows  // pad
            }
            if (newDataCols > oldDataCols && !resizeConfig.insertColumns) {
                targetDataCols = oldDataCols  // truncate
            }
            if (newDataCols < oldDataCols && !resizeConfig.deleteColumns) {
                targetDataCols = oldDataCols  // pad
            }
        }

        // (rowDiff/colDiff calculated after clamping below)

        // Guard: never let the grid shrink to 0 rows or 0 columns.
        // If the API returns no data for a filter combo, keep 1 empty row/col
        // so the grid structure (named ranges, user formatting) is preserved.
        if (targetDataRows < 1) {
            console.warn(`[ExcelService][WRITE_SPLIT] ⚠️ targetDataRows was ${targetDataRows}, clamping to 1 to preserve grid`)
            targetDataRows = 1
        }
        if (targetDataCols < 1) {
            console.warn(`[ExcelService][WRITE_SPLIT] ⚠️ targetDataCols was ${targetDataCols}, clamping to 1 to preserve grid`)
            targetDataCols = 1
        }

        const rowDiffClamped = targetDataRows - oldDataRows
        const colDiffClamped = targetDataCols - oldDataCols

        console.log(`[ExcelService][WRITE_SPLIT] Target data: ${targetDataRows}×${targetDataCols} (new: ${newDataRows}×${newDataCols}, old: ${oldDataRows}×${oldDataCols}), rowDiff=${rowDiffClamped}, colDiff=${colDiffClamped}`)

        // ── Step 4: Excel native insert/delete for ROWS (ENTIRE rows) ──
        // Uses getEntireRow() so ALL content across all columns shifts uniformly,
        // preventing corruption of other grids with different column widths.
        if (rowDiffClamped > 0) {
            // INSERT entire rows at the bottom of the current grid
            const insertAnchor = activeSheet.getRangeByIndexes(
                gridTopRow + oldGridHeight, 0, rowDiffClamped, 1
            )
            insertAnchor.getEntireRow().insert('Down')
            await ctx.sync()

            // Copy formatting from the last data row to newly inserted rows
            // so that user-applied borders/styling carry over to the new rows
            const lastDataRow = activeSheet.getRangeByIndexes(
                gridTopRow + oldGridHeight - 1, gridLeftCol, 1, oldGridWidth
            )
            const newRows = activeSheet.getRangeByIndexes(
                gridTopRow + oldGridHeight, gridLeftCol, rowDiffClamped, oldGridWidth
            )
            newRows.copyFrom(lastDataRow, 'Formats')
            await ctx.sync()

            console.log(`[ExcelService][WRITE_SPLIT] ✅ Inserted ${rowDiffClamped} entire rows at row ${gridTopRow + oldGridHeight} (format copied)`)
        } else if (rowDiffClamped < 0) {
            // DELETE entire rows from the bottom of the grid
            const absRowDiff = Math.abs(rowDiffClamped)
            const deleteAnchor = activeSheet.getRangeByIndexes(
                gridTopRow + oldGridHeight - absRowDiff, 0, absRowDiff, 1
            )
            deleteAnchor.getEntireRow().delete('Up')
            await ctx.sync()
            console.log(`[ExcelService][WRITE_SPLIT] ✅ Deleted ${absRowDiff} entire rows at row ${gridTopRow + oldGridHeight - absRowDiff}`)
        }

        // Column changes: NO insert/delete — just resize the named range.
        // Inserting/deleting entire columns would shift data on ALL rows,
        // corrupting grids above or below that have different column widths.

        // ── Step 5b: Handle leftover/new column formatting ──
        // Since we don't insert/delete columns (to avoid corrupting other grids),
        // we handle formatting manually — same approach as rows:
        //   • Columns grew  → copy formatting from last data column to new columns
        //   • Columns shrank → clear content + formatting from extra columns
        const newGridWidth = numHeaderCols + targetDataCols
        const newGridHeight = numHeaderRows + targetDataRows
        if (oldGridWidth > newGridWidth) {
            // Columns shrank: clear content AND formatting from the extra columns
            const extraColStart = gridLeftCol + newGridWidth
            const extraColCount = oldGridWidth - newGridWidth
            const clearArea = activeSheet.getRangeByIndexes(gridTopRow, extraColStart, newGridHeight, extraColCount)
            clearArea.clear('All')
            await ctx.sync()
            console.log(`[ExcelService][WRITE_SPLIT] Cleared ${extraColCount} extra columns (content + formatting) at col ${extraColStart}`)
        } else if (oldGridWidth < newGridWidth) {
            // Columns grew: copy formatting from the last data column to new columns
            // so user-applied borders carry over (same as the row copy behavior)
            const lastDataCol = activeSheet.getRangeByIndexes(
                gridTopRow, gridLeftCol + oldGridWidth - 1, newGridHeight, 1
            )
            const newCols = activeSheet.getRangeByIndexes(
                gridTopRow, gridLeftCol + oldGridWidth, newGridHeight, newGridWidth - oldGridWidth
            )
            newCols.copyFrom(lastDataCol, 'Formats')
            await ctx.sync()
            console.log(`[ExcelService][WRITE_SPLIT] Copied formatting to ${newGridWidth - oldGridWidth} new columns`)
        }

        // ── Step 6: Delete old named ranges ──
        if (!colHeadersItem.isNullObject) { colHeadersItem.delete() }
        if (!rowHeadersItem.isNullObject) { rowHeadersItem.delete() }
        dataItem.delete()
        await ctx.sync()

        // ── Step 7: Create new named ranges with correct dimensions ──
        const newColHeadersRange = activeSheet.getRangeByIndexes(
            gridTopRow, gridLeftCol + numHeaderCols, numHeaderRows, targetDataCols
        )
        const newRowHeadersRange = activeSheet.getRangeByIndexes(
            gridTopRow + numHeaderRows, gridLeftCol, targetDataRows, numHeaderCols
        )
        const newDataRange = activeSheet.getRangeByIndexes(
            gridTopRow + numHeaderRows, gridLeftCol + numHeaderCols, targetDataRows, targetDataCols
        )

        activeSheet.names.add(`${safeName}_ColHeaders`, newColHeadersRange)
        activeSheet.names.add(`${safeName}_RowHeaders`, newRowHeadersRange)
        activeSheet.names.add(`${safeName}_Data`, newDataRange)
        await ctx.sync()

        // ── Step 8: Prepare and write data to all 3 ranges ──

        // ColHeaders: pad/truncate to numHeaderRows × targetDataCols
        const writeColHeaders: unknown[][] = []
        for (let r = 0; r < numHeaderRows; r++) {
            const row: unknown[] = []
            for (let c = 0; c < targetDataCols; c++) {
                if (r < colHeaders.length && c < (colHeaders[r]?.length || 0)) {
                    row.push(colHeaders[r][c])
                } else {
                    row.push('')
                }
            }
            writeColHeaders.push(row)
        }
        if (writeColHeaders.length > 0 && writeColHeaders[0].length > 0) {
            newColHeadersRange.clear('Contents')
            if (resizeConfig?.headersAsText !== false) {
                newColHeadersRange.numberFormat = textNumberFormatMatrix(numHeaderRows, targetDataCols)
                await ctx.sync()
                newColHeadersRange.values = buildExcelTextHeaderMatrix(writeColHeaders)
            } else {
                // Reset to General format in case cells were previously formatted as text
                newColHeadersRange.numberFormat = Array.from({ length: numHeaderRows }, () => Array(targetDataCols).fill('General'))
                await ctx.sync()
                newColHeadersRange.values = writeColHeaders as any
            }
        }

        // RowHeaders: pad/truncate to targetDataRows × numHeaderCols
        const writeRowHeaders: unknown[][] = []
        for (let r = 0; r < targetDataRows; r++) {
            const row: unknown[] = []
            for (let c = 0; c < numHeaderCols; c++) {
                if (r < rowHeaders.length && c < (rowHeaders[r]?.length || 0)) {
                    row.push(rowHeaders[r][c])
                } else {
                    row.push('')
                }
            }
            writeRowHeaders.push(row)
        }
        if (writeRowHeaders.length > 0 && writeRowHeaders[0].length > 0) {
            newRowHeadersRange.clear('Contents')
            if (resizeConfig?.headersAsText !== false) {
                newRowHeadersRange.numberFormat = textNumberFormatMatrix(targetDataRows, numHeaderCols)
                await ctx.sync()
                newRowHeadersRange.values = buildExcelTextHeaderMatrix(writeRowHeaders)
            } else {
                // Reset to General format in case cells were previously formatted as text
                newRowHeadersRange.numberFormat = Array.from({ length: targetDataRows }, () => Array(numHeaderCols).fill('General'))
                await ctx.sync()
                newRowHeadersRange.values = writeRowHeaders as any
            }
        }

        // Data: pad/truncate to targetDataRows × targetDataCols
        const writeData: unknown[][] = []
        for (let r = 0; r < targetDataRows; r++) {
            const row: unknown[] = []
            for (let c = 0; c < targetDataCols; c++) {
                if (r < data.length && c < (data[r]?.length || 0)) {
                    row.push(data[r][c])
                } else {
                    row.push('')
                }
            }
            writeData.push(row)
        }
        if (writeData.length > 0 && writeData[0].length > 0) {
            newDataRange.values = writeData
        }

        await ctx.sync()
        console.log('[ExcelService][WRITE_SPLIT] ✅ All split ranges written for:', safeName, `(${targetDataRows}×${targetDataCols})`)
    })
}


// ─── Named Range Storage (Model Query) ─────────────────────────────

// countAxisMembers and countMemberSets are now imported from '../utils/queryUtils'

/**
 * Check if a grid with the given name already exists on the active worksheet.
 * Returns true if any of the 3 named ranges (ColHeaders, RowHeaders, Data) exist.
 */
export const gridNameExistsOnSheet = async (gridName: string): Promise<boolean> => {
    return Excel.run(async (ctx: any) => {
        const safeName = `UNA_${gridName.replace(/[^a-zA-Z0-9_]/g, '_')}`
        const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
        activeSheet.load('name')

        const colHeaders = activeSheet.names.getItemOrNullObject(`${safeName}_ColHeaders`)
        const rowHeaders = activeSheet.names.getItemOrNullObject(`${safeName}_RowHeaders`)
        const data = activeSheet.names.getItemOrNullObject(`${safeName}_Data`)
        colHeaders.load('name')
        rowHeaders.load('name')
        data.load('name')
        await ctx.sync()

        if (!colHeaders.isNullObject || !rowHeaders.isNullObject || !data.isNullObject) {
            return true
        }

        // Also check hidden sheet with scoped key
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHSName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (!hiddenSheet.isNullObject) {
            const sKey = scopedKey(safeName, activeSheet.name)
            const { isNew } = await findRowForName(ctx, hiddenSheet, sKey)
            if (!isNew) return true
        }

        return false
    })
}


/**
 * Helper to delete a named range if it exists.
 * @param ctx - Excel request context
 * @param rangeName - The name of the named range to delete
 * @param worksheet - Optional worksheet to scope the lookup. If not provided, uses active worksheet.
 */
const deleteNamedRangeIfExists = async (ctx: any, rangeName: string, worksheet?: any): Promise<void> => {
    const ws = worksheet || ctx.workbook.worksheets.getActiveWorksheet()
    const item = ws.names.getItemOrNullObject(rangeName)
    item.load('name')
    await ctx.sync()
    if (!item.isNullObject) {
        item.delete()
        await ctx.sync()
    }
}

// ─── Overlap Prevention ────────────────────────────────────────────

interface RectE {
    top: number    // 0-based row index (inclusive)
    left: number   // 0-based col index (inclusive)
    bottom: number // exclusive (top + rowCount)
    right: number  // exclusive (left + colCount)
}

const rectsOverlapE = (a: RectE, b: RectE): boolean =>
    a.left < b.right && a.right > b.left && a.top < b.bottom && a.bottom > b.top

/**
 * Collect all occupied rectangles on the active sheet: existing grids,
 * the action column (if present), and named filter cells.
 */
const collectObstaclesE = async (ctx: any, activeSheet: any, sheetName: string): Promise<RectE[]> => {
    const obstacles: RectE[] = []

    // 1. Existing grids — iterate all UNA_ keys for this sheet
    const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHSName())
    hiddenSheet.load('name')
    await ctx.sync()

    if (!hiddenSheet.isNullObject) {
        const usedRange = hiddenSheet.getUsedRangeOrNullObject()
        usedRange.load('values')
        await ctx.sync()

        if (!usedRange.isNullObject) {
            const rows = usedRange.values as unknown[][]
            for (const row of rows) {
                const key = String(row[0] ?? '')
                if (!key.startsWith('UNA_')) continue
                const parsed = parseScopedKey(key)
                if (parsed && parsed.sheetName !== sheetName) continue
                const gridName = parsed ? parsed.name : key
                const safeName = gridName.replace(/[^a-zA-Z0-9_]/g, '_')

                const ch = activeSheet.names.getItemOrNullObject(`${safeName}_ColHeaders`)
                const rh = activeSheet.names.getItemOrNullObject(`${safeName}_RowHeaders`)
                const dt = activeSheet.names.getItemOrNullObject(`${safeName}_Data`)
                ch.load('name'); rh.load('name'); dt.load('name')
                await ctx.sync()

                let minRow = Infinity, minCol = Infinity, maxRow = -1, maxCol = -1
                const rangeItems = [
                    { item: ch, exists: !ch.isNullObject },
                    { item: rh, exists: !rh.isNullObject },
                    { item: dt, exists: !dt.isNullObject },
                ]
                for (const ri of rangeItems) {
                    if (!ri.exists) continue
                    const r = ri.item.getRange()
                    r.load('rowIndex, columnIndex, rowCount, columnCount')
                    await ctx.sync()
                    minRow = Math.min(minRow, r.rowIndex)
                    minCol = Math.min(minCol, r.columnIndex)
                    maxRow = Math.max(maxRow, r.rowIndex + r.rowCount)
                    maxCol = Math.max(maxCol, r.columnIndex + r.columnCount)
                }
                if (maxRow > -1) {
                    obstacles.push({ top: minRow, left: minCol, bottom: maxRow, right: maxCol })
                }
            }
        }
    }

    // 2. Action column
    const actionItem = activeSheet.names.getItemOrNullObject('action')
    actionItem.load('name')
    await ctx.sync()
    if (!actionItem.isNullObject) {
        const actionRange = actionItem.getRange()
        actionRange.load('columnIndex')
        await ctx.sync()
        obstacles.push({ top: 0, left: actionRange.columnIndex, bottom: 1048576, right: actionRange.columnIndex + 1 })
    }

    // 3. Filter cells
    if (!hiddenSheet.isNullObject) {
        const usedRange2 = hiddenSheet.getUsedRangeOrNullObject()
        usedRange2.load('values')
        await ctx.sync()
        if (!usedRange2.isNullObject) {
            const rows2 = usedRange2.values as unknown[][]
            for (const row of rows2) {
                const key = String(row[0] ?? '')
                if (!key.startsWith('NF_')) continue
                try {
                    const filtersJson = String(row[1] ?? '')
                    if (!filtersJson) continue
                    const filters = JSON.parse(filtersJson) as any[]
                    for (const f of filters) {
                        if (!f.cellAddress) continue
                        const cellRange = activeSheet.getRange(f.cellAddress)
                        cellRange.load('rowIndex, columnIndex')
                        await ctx.sync()
                        const labelRow = Math.max(0, cellRange.rowIndex - 1)
                        obstacles.push({
                            top: labelRow,
                            left: cellRange.columnIndex,
                            bottom: cellRange.rowIndex + 1,
                            right: cellRange.columnIndex + 1,
                        })
                    }
                } catch (_e) { /* skip */ }
            }
        }
    }

    return obstacles
}

export const saveModelQueryAsNamedRange = async (
    name: string,
    modelQueryJson: Record<string, unknown>,
    displayName: string = ''
): Promise<{ repositioned: boolean; newAddress: string }> => {
    console.log('[ExcelService][SAVE] saveModelQueryAsNamedRange called with name:', name)

    // Calculate matrix dimensions from axes
    const axes = modelQueryJson.axes as any[] | undefined
    const actualColCount = axes && axes[0] ? countAxisMembers(axes[0]) : 1
    const actualRowCount = axes && axes[1] ? countAxisMembers(axes[1]) : 1
    const adjustableCols = (modelQueryJson as any).adjustableColumns ?? true
    const adjustableRows = (modelQueryJson as any).adjustableRows ?? true
    const colCount = adjustableCols ? actualColCount : ((modelQueryJson as any).defaultColumnCount ?? actualColCount)
    const rowCount = adjustableRows ? actualRowCount : ((modelQueryJson as any).defaultRowCount ?? actualRowCount)
    console.log('[ExcelService][SAVE] Matrix dimensions: rows=', rowCount, ', cols=', colCount)

    return Excel.run(async (ctx: any) => {
        // Step 1: Get active sheet name for scoped key
        const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
        activeSheet.load('name')
        const selection = ctx.workbook.getSelectedRange()
        selection.load('address, rowIndex, columnIndex')
        await ctx.sync()
        const currentSheetName = activeSheet.name

        // Step 2: Store JSON on hidden sheet with sheet-scoped key
        const hiddenSheet = await getOrCreateHiddenSheet(ctx)
        const sKey = scopedKey(name, currentSheetName)
        const { row } = await findRowForName(ctx, hiddenSheet, sKey)

        const jsonString = JSON.stringify(modelQueryJson)
        const nameCell = hiddenSheet.getRange(`A${row}`)
        const valueCell = hiddenSheet.getRange(`B${row}`)
        const displayNameCell = hiddenSheet.getRange(`C${row}`)
        nameCell.values = [[sKey]]
        valueCell.values = [[jsonString]]
        displayNameCell.values = [[displayName]]  // user-provided display name
        await ctx.sync()

        // Step 3: Get anchor + check for overlaps with all obstacles
        const totalGridRows = (axes && axes[0] ? countDimsInAxis(axes[0]) : 1) + rowCount
        const totalGridCols = (axes && axes[1] ? countDimsInAxis(axes[1]) : 1) + colCount

        const obstacles = await collectObstaclesE(ctx, activeSheet, currentSheetName)
        let proposedRect: RectE = {
            top: selection.rowIndex,
            left: selection.columnIndex,
            bottom: selection.rowIndex + totalGridRows,
            right: selection.columnIndex + totalGridCols,
        }
        let repositioned = false
        let maxIter = 50
        while (maxIter-- > 0) {
            const overlapping = obstacles.filter(obs => rectsOverlapE(proposedRect, obs))
            if (overlapping.length === 0) break
            const rightEdge = Math.max(...overlapping.map(o => o.right))
            const width = proposedRect.right - proposedRect.left
            proposedRect = {
                top: proposedRect.top,
                left: rightEdge + 1,
                bottom: proposedRect.bottom,
                right: rightEdge + 1 + width,
            }
            repositioned = true
        }

        const startRow = proposedRect.top
        const startCol = proposedRect.left
        console.log('[ExcelService][SAVE] Anchor: row=', startRow, ', col=', startCol, repositioned ? '(repositioned)' : '')

        // Step 4: Calculate sub-range positions
        const numHeaderRows = axes && axes[0] ? countDimsInAxis(axes[0]) : 1
        const numHeaderCols = axes && axes[1] ? countDimsInAxis(axes[1]) : 1
        console.log('[ExcelService][SAVE] Header dimensions: headerRows=', numHeaderRows, ', headerCols=', numHeaderCols)

        // ColHeaders: top-right area (excluding corner)
        const colHeadersRange = activeSheet.getRangeByIndexes(
            startRow,
            startCol + numHeaderCols,
            numHeaderRows,
            colCount
        )
        colHeadersRange.load('address')

        // RowHeaders: left area below corner
        const rowHeadersRange = activeSheet.getRangeByIndexes(
            startRow + numHeaderRows,
            startCol,
            rowCount,
            numHeaderCols
        )
        rowHeadersRange.load('address')

        // Data: inner area (excluding headers)
        const dataRange = activeSheet.getRangeByIndexes(
            startRow + numHeaderRows,
            startCol + numHeaderCols,
            rowCount,
            colCount
        )
        dataRange.load('address')
        await ctx.sync()

        console.log('[ExcelService][SAVE] ColHeaders range:', colHeadersRange.address)
        console.log('[ExcelService][SAVE] RowHeaders range:', rowHeadersRange.address)
        console.log('[ExcelService][SAVE] Data range:', dataRange.address)

        // Step 5: Delete existing named ranges if they exist, then create new ones
        const safeName = name.replace(/[^a-zA-Z0-9_]/g, '_')

        await deleteNamedRangeIfExists(ctx, `${safeName}_ColHeaders`, activeSheet)
        await deleteNamedRangeIfExists(ctx, `${safeName}_RowHeaders`, activeSheet)
        await deleteNamedRangeIfExists(ctx, `${safeName}_Data`, activeSheet)

        activeSheet.names.add(`${safeName}_ColHeaders`, colHeadersRange)
        activeSheet.names.add(`${safeName}_RowHeaders`, rowHeadersRange)
        activeSheet.names.add(`${safeName}_Data`, dataRange)
        await ctx.sync()

        // Build human-readable address
        let colLetters = ''
        let n = startCol + 1
        while (n > 0) {
            const rem = (n - 1) % 26
            colLetters = String.fromCharCode(65 + rem) + colLetters
            n = Math.floor((n - 1) / 26)
        }
        const newAddress = `${colLetters}${startRow + 1}`

        console.log('[ExcelService][SAVE] ✅ 3 named ranges created (worksheet scope):', `${safeName}_ColHeaders`, `${safeName}_RowHeaders`, `${safeName}_Data`)
        return { repositioned, newAddress }
    })
}

export const getModelQueryFromNamedRange = async (
    name: string
): Promise<Record<string, unknown> | null> => {
    console.log('[ExcelService][LOAD] Step 1 — getModelQueryFromNamedRange called with name:', name)

    return Excel.run(async (ctx: any) => {
        const safeName = name.replace(/[^a-zA-Z0-9_]/g, '_')
        const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
        const namedItem = activeSheet.names.getItemOrNullObject(safeName)
        namedItem.load('name')
        await ctx.sync()

        if (namedItem.isNullObject) return null

        const range = namedItem.getRange()
        range.load('values')
        await ctx.sync()

        const cellValue = range.values?.[0]?.[0]
        if (!cellValue || typeof cellValue !== 'string') return null

        try {
            return JSON.parse(cellValue) as Record<string, unknown>
        } catch (e) {
            console.error('[ExcelService] Failed to parse stored model query:', e)
            return null
        }
    })
}

export const updateGridDisplayName = async (
    name: string,
    displayName: string
): Promise<void> => {
    console.log('[ExcelService][DISPLAY_NAME] updateGridDisplayName:', name, '→', displayName)

    return Excel.run(async (ctx: any) => {
        const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
        activeSheet.load('name')
        await ctx.sync()
        const currentSheetName = activeSheet.name

        const hiddenSheet = await getOrCreateHiddenSheet(ctx)
        const { row, isNew } = await findRowForNameScoped(ctx, hiddenSheet, name, currentSheetName)

        if (isNew) {
            console.warn('[ExcelService][DISPLAY_NAME] Entry not found:', name)
            return
        }

        const displayNameCell = hiddenSheet.getRange(`C${row}`)
        displayNameCell.values = [[displayName]]
        await ctx.sync()

        console.log('[ExcelService][DISPLAY_NAME] ✅ Display name updated for:', name, '→', displayName)
    })
}

/**
 * Rename a grid's named ranges, hidden sheet key, and filter keys.
 * Since Excel JS API doesn't support renaming NamedItems, this:
 *   1. Reads the cell ranges of the old named ranges
 *   2. Deletes the old named ranges
 *   3. Creates new named ranges with the new name pointing to the same cells
 *   4. Updates the hidden sheet: column A (key) and column C (display name)
 *   5. Renames the FILTERS_ key if it exists
 *
 * @param oldName - The current internal name (e.g. UNA_Revenue_1740000000000)
 * @param newName - The new internal name (e.g. UNA_Sales)
 * @param newDisplayName - The new user-visible display name (e.g. "Sales")
 */
export const renameGridNamedRanges = async (
    oldName: string,
    newName: string,
    newDisplayName: string
): Promise<void> => {
    console.log('[ExcelService][RENAME] renameGridNamedRanges:', oldName, '→', newName, '(display:', newDisplayName, ')')

    return Excel.run(async (ctx: any) => {
        const oldSafe = oldName.replace(/[^a-zA-Z0-9_]/g, '_')
        const newSafe = newName.replace(/[^a-zA-Z0-9_]/g, '_')
        const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
        activeSheet.load('name')
        await ctx.sync()
        const currentSheetName = activeSheet.name

        // Step 1: Read existing named ranges and their cell ranges
        const suffixes = ['_ColHeaders', '_RowHeaders', '_Data'] as const
        const rangeRefs: Record<string, { rowIndex: number; columnIndex: number; rowCount: number; columnCount: number } | null> = {}

        for (const suffix of suffixes) {
            const item = activeSheet.names.getItemOrNullObject(`${oldSafe}${suffix}`)
            item.load('name')
            await ctx.sync()

            if (!item.isNullObject) {
                const range = item.getRange()
                range.load('rowIndex, columnIndex, rowCount, columnCount')
                await ctx.sync()
                rangeRefs[suffix] = {
                    rowIndex: range.rowIndex,
                    columnIndex: range.columnIndex,
                    rowCount: range.rowCount,
                    columnCount: range.columnCount,
                }
            } else {
                rangeRefs[suffix] = null
            }
        }

        // Step 2: Delete old named ranges
        for (const suffix of suffixes) {
            if (rangeRefs[suffix]) {
                await deleteNamedRangeIfExists(ctx, `${oldSafe}${suffix}`, activeSheet)
            }
        }

        // Step 3: Create new named ranges at the same cell positions
        for (const suffix of suffixes) {
            const ref = rangeRefs[suffix]
            if (ref) {
                const newRange = activeSheet.getRangeByIndexes(ref.rowIndex, ref.columnIndex, ref.rowCount, ref.columnCount)
                activeSheet.names.add(`${newSafe}${suffix}`, newRange)
                await ctx.sync()
                console.log(`[ExcelService][RENAME] ✅ Created ${newSafe}${suffix}`)
            }
        }

        // Step 4: Update hidden sheet — rename key (col A), display name (col C)
        const hiddenSheet = await getOrCreateHiddenSheet(ctx)
        const { row, isNew } = await findRowForNameScoped(ctx, hiddenSheet, oldName, currentSheetName)

        if (!isNew) {
            const newScopedKey = scopedKey(newName, currentSheetName)
            const nameCell = hiddenSheet.getRange(`A${row}`)
            const displayNameCell = hiddenSheet.getRange(`C${row}`)
            nameCell.values = [[newScopedKey]]
            displayNameCell.values = [[newDisplayName]]
            await ctx.sync()
            console.log('[ExcelService][RENAME] ✅ Hidden sheet key updated: row', row)
        }

        // Step 5: Rename FILTERS_ key if it exists
        const oldFilterKey = `FILTERS_${oldName}`
        const newFilterKey = `FILTERS_${newName}`
        const { row: filterRow, isNew: filterIsNew } = await findRowForNameScoped(ctx, hiddenSheet, oldFilterKey, currentSheetName)

        if (!filterIsNew) {
            const filterNameCell = hiddenSheet.getRange(`A${filterRow}`)
            filterNameCell.values = [[newFilterKey]]
            await ctx.sync()
            console.log('[ExcelService][RENAME] ✅ Filter key renamed:', oldFilterKey, '→', newFilterKey)
        }

        console.log('[ExcelService][RENAME] ✅ Grid rename complete:', oldName, '→', newName)
    })
}

export const deleteModelQueryNamedRange = async (name: string): Promise<void> => {
    console.log('[ExcelService][DELETE] deleteModelQueryNamedRange called with name:', name)

    return Excel.run(async (ctx: any) => {
        const safeName = name.replace(/[^a-zA-Z0-9_]/g, '_')

        // Delete all 3 sub-ranges
        await deleteNamedRangeIfExists(ctx, `${safeName}_ColHeaders`)
        await deleteNamedRangeIfExists(ctx, `${safeName}_RowHeaders`)
        await deleteNamedRangeIfExists(ctx, `${safeName}_Data`)
        console.log('[ExcelService][DELETE] ✅ All 3 sub-ranges deleted for:', safeName)

        // Clean up hidden sheet row
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHSName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (!hiddenSheet.isNullObject) {
            const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
            activeSheet.load('name')
            await ctx.sync()
            const { row, isNew } = await findRowForNameScoped(ctx, hiddenSheet, name, activeSheet.name)
            if (!isNew) {
                const rowRange = hiddenSheet.getRange(`A${row}:C${row}`)
                rowRange.clear()
                await ctx.sync()
                console.log('[ExcelService][DELETE] ✅ Hidden sheet row cleared:', row)
            }
        }
    })
}

/**
 * Rename the FILTERS_ key on the hidden sheet when a worksheet tab is renamed.
 * Without this, filters saved under `FILTERS_{oldName}` become invisible
 * because the app now looks up `FILTERS_{newName}`.
 */
export const renameFilterKeysForSheet = async (
    oldSheetName: string,
    newSheetName: string
): Promise<void> => {
    const oldKey = `FILTERS_${oldSheetName}`
    const newKey = `FILTERS_${newSheetName}`
    console.log('[ExcelService][FILTER] Renaming filter key:', oldKey, '→', newKey)

    return Excel.run(async (ctx: any) => {
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHSName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (hiddenSheet.isNullObject) {
            console.log('[ExcelService][FILTER] No hidden sheet, nothing to rename')
            return
        }

        const { row, isNew } = await findRowForName(ctx, hiddenSheet, oldKey)

        if (!isNew) {
            const nameCell = hiddenSheet.getRange(`A${row}`)
            nameCell.values = [[newKey]]
            await ctx.sync()
            console.log('[ExcelService][FILTER] ✅ Filter key renamed:', oldKey, '→', newKey)
        } else {
            console.log('[ExcelService][FILTER] No filter key found for:', oldKey)
        }
    })
}

/**
 * Rename ALL `@@`-scoped grid keys on the hidden sheet when a worksheet tab is renamed.
 * Without this, grids saved under `UNA_*@@oldName` become invisible because
 * `getAllModelQueriesForSheet` now looks for keys ending with `@@newName`.
 */
export const renameGridKeysForSheet = async (
    oldSheetName: string,
    newSheetName: string
): Promise<void> => {
    console.log('[ExcelService][GRID_RENAME] Renaming grid keys for sheet:', oldSheetName, '→', newSheetName)

    return Excel.run(async (ctx: any) => {
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHSName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (hiddenSheet.isNullObject) {
            console.log('[ExcelService][GRID_RENAME] No hidden sheet, nothing to rename')
            return
        }

        const usedRange = hiddenSheet.getUsedRangeOrNullObject()
        usedRange.load('values, rowIndex, rowCount')
        await ctx.sync()

        if (usedRange.isNullObject) {
            console.log('[ExcelService][GRID_RENAME] Hidden sheet is empty')
            return
        }

        const values = usedRange.values as unknown[][]
        const startRow = (usedRange.rowIndex || 0) + 1
        const suffix = KEY_SEPARATOR + oldSheetName
        let renamed = 0

        for (let i = 0; i < values.length; i++) {
            const key = String(values[i][0] ?? '')
            if (key.endsWith(suffix)) {
                const baseName = key.substring(0, key.length - suffix.length)
                const newKey = scopedKey(baseName, newSheetName)
                const cell = hiddenSheet.getRange(`A${startRow + i}`)
                cell.values = [[newKey]]
                renamed++
                console.log(`[ExcelService][GRID_RENAME] ${key} → ${newKey}`)
            }
        }

        await ctx.sync()
        console.log(`[ExcelService][GRID_RENAME] ✅ Renamed ${renamed} key(s)`)
    })
}

// ─── Named Filters (Workbook-level, keyed by custom worksheet ID) ──

export interface NamedFilterMember {
    id: string
    key: string
    name: string
    children?: NamedFilterMember[]
}

export interface NamedFilter {
    id: string
    name: string
    namedRangeName?: string
    model: string
    dimension: string
    cellAddress?: string
    relationship: string
    members: NamedFilterMember[]
    /**
     * Flat list of ALL member names at every hierarchy level (years AND months).
     * Populated from the raw API response and used for the Excel cell dropdown,
     * which cannot render a tree — it only supports a flat list.
     * The tree-structured `members` field is used by the Data tab panel (unchanged).
     */
    memberNames?: string[]
    /** In-memory only — tracks the currently selected filter value (not persisted) */
    selectedValue?: string
}

const FILTER_CHUNK_HEADER = '__FILTER_JSON_CHUNKS__:'
const FILTER_CELL_MAX_CHARS = 30000

const splitFilterJsonChunks = (value: string): string[] => {
    if (!value) return ['']
    const chunks: string[] = []
    for (let i = 0; i < value.length; i += FILTER_CELL_MAX_CHARS) {
        chunks.push(value.slice(i, i + FILTER_CELL_MAX_CHARS))
    }
    return chunks
}

const parseFiltersFromRow = (row: unknown[]): NamedFilter[] => {
    const colB = row?.[1]
    if (typeof colB !== 'string' || colB.length === 0) return []

    let payload = colB
    if (colB.startsWith(FILTER_CHUNK_HEADER)) {
        const count = Number.parseInt(colB.slice(FILTER_CHUNK_HEADER.length), 10)
        if (!Number.isFinite(count) || count <= 0) return []
        const pieces: string[] = []
        for (let i = 0; i < count; i++) {
            const part = row?.[2 + i]
            if (typeof part !== 'string') return []
            pieces.push(part)
        }
        payload = pieces.join('')
    }

    const parsed = JSON.parse(payload) as NamedFilter[]
    return Array.isArray(parsed) ? parsed : []
}

const writeFiltersRowPayload = (
    hiddenSheet: any,
    row: number,
    key: string,
    filters: NamedFilter[]
) => {
    const nameCell = hiddenSheet.getRange(`A${row}`)
    nameCell.values = [[key]]

    const toStore = filters.map(f => {
        const { selectedValue: _sv, ...rest } = f as any
        return rest as NamedFilter
    })
    const json = JSON.stringify(toStore)

    if (json.length <= FILTER_CELL_MAX_CHARS) {
        hiddenSheet.getRange(`B${row}`).values = [[json]]
        return toStore.length
    }

    const chunks = splitFilterJsonChunks(json)
    const rowValues = [`${FILTER_CHUNK_HEADER}${chunks.length}`, ...chunks]
    hiddenSheet.getRangeByIndexes(row - 1, 1, 1, rowValues.length).values = [rowValues]
    return toStore.length
}

/**
 * Get or create a stable custom ID for a worksheet.
 * Stored on the hidden sheet as `WSID_{excelWsId}` → customId.
 * This is resilient to sheet renames.
 */
export const getOrCreateWorksheetCustomId = async (excelWsId?: string): Promise<string> => {
    return Excel.run(async (ctx: any) => {
        let wsId = excelWsId
        if (!wsId) {
            const ws = ctx.workbook.worksheets.getActiveWorksheet()
            ws.load('id')
            await ctx.sync()
            wsId = ws.id
        }
        const hiddenSheet = await getOrCreateHiddenSheet(ctx)
        const key = `WSID_${wsId}`
        const { row, isNew } = await findRowForName(ctx, hiddenSheet, key)

        if (!isNew) {
            const valueCell = hiddenSheet.getRange(`B${row}`)
            valueCell.load('values')
            await ctx.sync()
            const stored = valueCell.values[0][0]
            if (stored && typeof stored === 'string' && stored.length > 0) {
                return stored
            }
        }
        // Generate a new custom ID
        const customId = `ws_${Date.now()}_${Math.random().toString(36).substring(2, 8)}`
        const nameCell = hiddenSheet.getRange(`A${row}`)
        const valueCell = hiddenSheet.getRange(`B${row}`)
        nameCell.values = [[key]]
        valueCell.values = [[customId]]
        await ctx.sync()
        console.log('[ExcelService][WSID] Created a custom worksheet ID:', customId, 'for Excel ws.id:', wsId)
        return customId
    })
}

/**
 * Get all named filters across all sheets in the workbook.
 * Returns an array of { worksheetCustomId, filters } objects.
 */
export const getAllNamedFiltersAcrossSheets = async (): Promise<{ worksheetCustomId: string; filters: NamedFilter[] }[]> => {
    return Excel.run(async (ctx: any) => {
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHSName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (hiddenSheet.isNullObject) return []

        const usedRange = hiddenSheet.getUsedRangeOrNullObject()
        usedRange.load('values')
        await ctx.sync()

        if (usedRange.isNullObject) return []

        const rows = usedRange.values as unknown[][]
        const result: { worksheetCustomId: string; filters: NamedFilter[] }[] = []

        for (let i = 0; i < rows.length; i++) {
            const row = rows[i]
            if (!row) continue
            const key = String(row[0] || '')
            if (key.startsWith('FILTERS_')) {
                const worksheetCustomId = key.substring('FILTERS_'.length)
                try {
                    const filters = parseFiltersFromRow(row as unknown[])
                    if (filters.length > 0) {
                        result.push({ worksheetCustomId, filters })
                    }
                } catch (e) {
                    console.warn('[ExcelService][FILTER] Failed to parse filters for key:', key, e)
                }
            }
        }
        console.log('[ExcelService][FILTER] getAllNamedFiltersAcrossSheets:', result.length, 'sheets with filters')
        return result
    })
}

/**
 * Create a workbook-scoped named range pointing to a cell on the active sheet.
 */
export const createWorkbookNamedRange = async (rangeName: string, cellAddress: string): Promise<void> => {
    if (!rangeName) return
    const safeName = rangeName.replace(/[^a-zA-Z0-9_]/g, '_')
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const cell = sheet.getRange(cellAddress)
        // Delete existing workbook-scoped named range if it exists
        const existing = ctx.workbook.names.getItemOrNullObject(safeName)
        existing.load('name')
        await ctx.sync()
        if (!existing.isNullObject) {
            existing.delete()
            await ctx.sync()
        }
        ctx.workbook.names.add(safeName, cell)
        await ctx.sync()
        console.log('[ExcelService][FILTER] ✅ Workbook named range created:', safeName, '→', cellAddress)
    })
}

/**
 * Delete a workbook-scoped named range.
 */
export const deleteWorkbookNamedRange = async (rangeName: string): Promise<void> => {
    if (!rangeName) return
    const safeName = rangeName.replace(/[^a-zA-Z0-9_]/g, '_')
    return Excel.run(async (ctx: any) => {
        const item = ctx.workbook.names.getItemOrNullObject(safeName)
        item.load('name')
        await ctx.sync()
        if (!item.isNullObject) {
            item.delete()
            await ctx.sync()
            console.log('[ExcelService][FILTER] ✅ Workbook named range deleted:', safeName)
        }
    })
}

/**
 * Save (or update) a named filter. All filters for the sheet are stored
 * as a single JSON array in one row keyed by `FILTERS_{worksheetCustomId}`.

/**
 * Save filter selections for a specific worksheet to the hidden sheet.
 * @param worksheetCustomId - The custom worksheet ID (stable across renames)
 * @param filter - The filter to save
 */
export const saveNamedFilter = async (worksheetCustomId: string, filter: NamedFilter): Promise<void> => {
    const key = `FILTERS_${worksheetCustomId}`
    console.log('[ExcelService][FILTER] Saving filter:', filter.name, '→ key:', key, 'namedRange:', filter.namedRangeName || '(none)')

    return Excel.run(async (ctx: any) => {
        const hiddenSheet = await getOrCreateHiddenSheet(ctx)
        const { row, isNew } = await findRowForName(ctx, hiddenSheet, key)

        // Load existing filters array (if the row already exists)
        let filters: NamedFilter[] = []
        if (!isNew) {
            const usedRange = hiddenSheet.getUsedRangeOrNullObject()
            usedRange.load('values, rowIndex')
            await ctx.sync()
            try {
                if (!usedRange.isNullObject) {
                    const startRow = (usedRange.rowIndex || 0) + 1
                    const rowIdx = row - startRow
                    const rows = usedRange.values as unknown[][]
                    if (rowIdx >= 0 && rowIdx < rows.length) {
                        filters = parseFiltersFromRow(rows[rowIdx] as unknown[])
                    }
                }
            } catch (e) {
                console.warn('[ExcelService][FILTER] Could not parse existing filters, starting fresh')
                filters = []
            }
        }

        // Upsert: replace if same id exists, otherwise append
        const idx = filters.findIndex(f => f.id === filter.id)
        if (idx >= 0) {
            filters[idx] = filter
            console.log('[ExcelService][FILTER] Updated existing filter at index', idx)
        } else {
            filters.push(filter)
            console.log('[ExcelService][FILTER] Appended new filter, total:', filters.length)
        }

        // Write back (chunk payload if needed to avoid Excel cell text truncation)
        const persistedCount = writeFiltersRowPayload(hiddenSheet, row, key, filters)
        await ctx.sync()

        console.log('[ExcelService][FILTER] ✅ Saved', persistedCount, 'filters for worksheetCustomId:', worksheetCustomId)
    })
}

/**
 * Load all named filters for a specific sheet.
 */
export const getNamedFiltersForSheet = async (worksheetCustomId: string): Promise<NamedFilter[]> => {
    const key = `FILTERS_${worksheetCustomId}`
    return Excel.run(async (ctx: any) => {
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHSName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (hiddenSheet.isNullObject) return []

        const usedRange = hiddenSheet.getUsedRangeOrNullObject()
        usedRange.load('values, rowIndex')
        await ctx.sync()

        if (usedRange.isNullObject) return []

        const startRow = (usedRange.rowIndex || 0) + 1
        const rows = usedRange.values as unknown[][]
        for (let i = 0; i < rows.length; i++) {
            const row = rows[i]
            if (!row) continue
            if (row[0] === key) {
                try {
                    const filters = parseFiltersFromRow(row as unknown[])
                    console.log('[ExcelService][FILTER] Loaded', filters.length, 'filters for worksheetCustomId:', worksheetCustomId, 'from row', startRow + i)
                    return filters
                } catch (e) {
                    console.error('[ExcelService][FILTER] Failed to parse filters for worksheetCustomId:', worksheetCustomId, e)
                    return []
                }
            }
        }

        console.log('[ExcelService][FILTER] No filters found for worksheetCustomId:', worksheetCustomId)
        return []
    })
}

/**
 * Delete a named filter by its id.
 */
export const deleteNamedFilter = async (worksheetCustomId: string, filterId: string): Promise<void> => {
    const key = `FILTERS_${worksheetCustomId}`
    console.log('[ExcelService][FILTER] Deleting filter:', filterId, 'from key:', key)

    return Excel.run(async (ctx: any) => {
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHSName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (hiddenSheet.isNullObject) return

        const { row, isNew } = await findRowForName(ctx, hiddenSheet, key)
        if (isNew) {
            console.warn('[ExcelService][FILTER] No filters row found for sheet')
            return
        }

        const usedRange = hiddenSheet.getUsedRangeOrNullObject()
        usedRange.load('values, rowIndex')
        await ctx.sync()

        let filters: NamedFilter[] = []
        try {
            if (usedRange.isNullObject) return
            const startRow = (usedRange.rowIndex || 0) + 1
            const rows = usedRange.values as unknown[][]
            const rowIdx = row - startRow
            if (rowIdx < 0 || rowIdx >= rows.length) return
            filters = parseFiltersFromRow(rows[rowIdx] as unknown[])
        } catch (e) {
            console.error('[ExcelService][FILTER] Could not parse filters for deletion')
            return
        }

        const before = filters.length
        filters = filters.filter(f => f.id !== filterId)

        // Write back (chunk payload if needed)
        const persistedCount = writeFiltersRowPayload(hiddenSheet, row, key, filters)
        await ctx.sync()

        console.log('[ExcelService][FILTER] ✅ Deleted filter, count:', before, '→', persistedCount)
    })
}

/**
 * Sync the stored `cellAddress` of each named filter against the live address
 * reported by its workbook-scoped named range.
 *
 * When the user inserts / deletes rows or columns via the Excel UI, Excel
 * automatically updates every named range to track the shifted position.
 * However the `cellAddress` string we store as plain text in the NamedFilter
 * JSON on the hidden sheet is NOT updated by Excel — it stays stale.
 *
 * This function resolves the current address of each filter's named range and
 * writes the corrected value back to the filter object (in-memory) and to the
 * hidden sheet (persisted).
 *
 * @param worksheetCustomId - stable custom ID of the active worksheet
 * @param filters           - in-memory NamedFilter array (mutated in place)
 * @returns true if at least one cellAddress was updated
 */
export const syncFilterCellAddresses = async (
    worksheetCustomId: string,
    filters: NamedFilter[]
): Promise<boolean> => {
    if (!filters || filters.length === 0) return false

    return Excel.run(async (ctx: any) => {
        let anyChanged = false
        const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
        activeSheet.load('name')
        await ctx.sync()
        const activeSheetName = String(activeSheet.name || '')

        for (const nf of filters) {
            // Only resync filters that have a workbook-scope named range anchor
            if (!nf.namedRangeName || !nf.cellAddress) continue

            const safeName = nf.namedRangeName.replace(/[^a-zA-Z0-9_]/g, '_')
            const item = ctx.workbook.names.getItemOrNullObject(safeName)
            item.load('name')
            await ctx.sync()

            if (item.isNullObject) {
                console.warn(`[ExcelService][FILTER_SYNC] Named range not found: "${safeName}" — cannot sync address for filter "${nf.name}"`)
                continue
            }

            const range = item.getRange()
            range.load('address')
            await ctx.sync()

            // address is like "Sheet1!$B$3" or "'My Sheet'!$B$3"
            const rawAddress: string = range.address || ''
            const rawSheetPart = rawAddress.includes('!') ? rawAddress.split('!')[0] : ''
            const rawSheetName = rawSheetPart
                ? rawSheetPart.replace(/^'/, '').replace(/'$/, '').replace(/''/g, "'")
                : ''

            // If a reused filter points to a named range on another sheet, do not
            // force this sheet's filter cellAddress to that external address.
            if (rawSheetName && rawSheetName !== activeSheetName) {
                console.log(
                    `[ExcelService][FILTER_SYNC] Skipping cross-sheet named range sync for filter "${nf.name}"` +
                    ` (named range on "${rawSheetName}", active sheet "${activeSheetName}")`
                )
                continue
            }

            // Extract just the cell ref without $ signs
            const liveAddress = (rawAddress
                .replace(/^[^!]+!/, '')  // strip "Sheet1!" prefix
                .replace(/\$/g, '')       // strip $ signs → "B3"
                .split(':')[0]            // take first cell of any range
                ?? '').toUpperCase()

            const storedAddress = (nf.cellAddress || '').replace(/\$/g, '').toUpperCase()

            if (liveAddress.toUpperCase() !== storedAddress) {
                console.log(`[ExcelService][FILTER_SYNC] Filter "${nf.name}": cellAddress shifted ${nf.cellAddress} → ${liveAddress}`)
                nf.cellAddress = liveAddress
                anyChanged = true
            }
        }

        if (anyChanged) {
            // Persist updated filters back to the hidden sheet in one batch
            const hiddenSheet = await getOrCreateHiddenSheet(ctx)
            const key = `FILTERS_${worksheetCustomId}`
            const { row, isNew } = await findRowForName(ctx, hiddenSheet, key)

            if (!isNew) {
                writeFiltersRowPayload(hiddenSheet, row, key, filters)
                await ctx.sync()
                console.log('[ExcelService][FILTER_SYNC] ✅ Persisted updated cellAddresses for', filters.length, 'filters')
            }
        }

        return anyChanged
    })
}

/**
 * Set a flat-list data validation dropdown on an Excel cell.
 * Clears existing validation first, adds an input prompt so the dropdown
 * arrow is always visible when the cell is selected.
 */
export const setDataValidationDropdown = async (
    cellAddress: string,
    items: string[],
    filterName?: string,
): Promise<void> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const cell = sheet.getRange(cellAddress)

        // Clear any existing validation first to avoid conflicts
        cell.dataValidation.clear()

        // Force text format so numeric-looking values (e.g. "2025") aren't
        // auto-interpreted as dates by Excel
        cell.numberFormat = [['@']]
        await ctx.sync()

        // Build the source string — escape items that contain commas
        const source = items.map(i => i.includes(',') ? `"${i}"` : i).join(',')

        cell.dataValidation.rule = {
            list: {
                inCellDropDown: true,
                source,
            },
        }
        // Show error alert if invalid value entered
        cell.dataValidation.errorAlert = {
            showAlert: true,
            title: 'Invalid Entry',
            message: 'Please select a value from the dropdown list.',
            style: 'Stop',
        }
        await ctx.sync()
        console.log('[ExcelService][FILTER] ✅ Data validation set on', cellAddress, '—', items.length, 'items')
    })
}

/**
 * Apply filter styling to a cell: gray background + filter name in the cell above.
 */
export const setCellFilterStyle = async (cellAddress: string, filterName: string): Promise<void> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const cell = sheet.getRange(cellAddress)

        // Apply gray background to the filter cell
        cell.format.fill.color = '#E8E8E8'
        cell.format.borders.getItem('EdgeBottom').style = 'Thin'
        cell.format.borders.getItem('EdgeBottom').color = '#999999'
        cell.format.borders.getItem('EdgeTop').style = 'Thin'
        cell.format.borders.getItem('EdgeTop').color = '#999999'
        cell.format.borders.getItem('EdgeLeft').style = 'Thin'
        cell.format.borders.getItem('EdgeLeft').color = '#999999'
        cell.format.borders.getItem('EdgeRight').style = 'Thin'
        cell.format.borders.getItem('EdgeRight').color = '#999999'

        // Write the filter name in the cell directly above
        const cellAbove = cell.getOffsetRange(-1, 0)
        cellAbove.values = [[filterName]]
        cellAbove.format.font.size = 9
        cellAbove.format.font.italic = true
        cellAbove.format.font.color = '#666666'

        await ctx.sync()
        console.log('[ExcelService][FILTER] ✅ Style applied to', cellAddress, '— label:', filterName)
    })
}

/**
 * Clear filter styling from a cell: remove gray background + clear the label cell above.
 */
export const clearCellFilterStyle = async (cellAddress: string): Promise<void> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const cell = sheet.getRange(cellAddress)

        // Reset fill
        cell.format.fill.clear()
        cell.format.borders.getItem('EdgeBottom').style = 'None'
        cell.format.borders.getItem('EdgeTop').style = 'None'
        cell.format.borders.getItem('EdgeLeft').style = 'None'
        cell.format.borders.getItem('EdgeRight').style = 'None'

        // Clear the label cell above ONLY if it still has the italic style
        // set by setCellFilterStyle — this avoids deleting user content
        const cellAbove = cell.getOffsetRange(-1, 0)
        cellAbove.format.font.load('italic')
        await ctx.sync()
        if (cellAbove.format.font.italic) {
            cellAbove.values = [['']]
            cellAbove.format.font.italic = false
            await ctx.sync()
        }
        console.log('[ExcelService][FILTER] ✅ Style cleared from', cellAddress)
    })
}

/**
 * Clear data validation, value, and styling from an Excel cell.
 */
export const clearDataValidation = async (cellAddress: string): Promise<void> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const cell = sheet.getRange(cellAddress)
        cell.dataValidation.clear()
        cell.values = [['']];
        // Also clear filter styling
        cell.format.fill.clear()
        cell.format.borders.getItem('EdgeBottom').style = 'None'
        cell.format.borders.getItem('EdgeTop').style = 'None'
        cell.format.borders.getItem('EdgeLeft').style = 'None'
        cell.format.borders.getItem('EdgeRight').style = 'None'
        // Clear the label cell above ONLY if it still has the italic style
        // set by setCellFilterStyle — this avoids deleting user content
        const cellAbove = cell.getOffsetRange(-1, 0)
        cellAbove.format.font.load('italic')
        await ctx.sync()
        if (cellAbove.format.font.italic) {
            cellAbove.values = [['']]
            cellAbove.format.font.italic = false
            await ctx.sync()
        }
        console.log('[ExcelService][FILTER] ✅ Data validation + style cleared on', cellAddress)
    })
}

/**
 * Read the current value of a cell.
 */
export const readCellValue = async (cellAddress: string): Promise<string> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const cell = sheet.getRange(cellAddress)
        // Load text (formatted display), values (raw), and numberFormat so date serials
        // like 45292 are returned as their display string "Jan 2024" rather than the raw number.
        cell.load('text, values, numberFormat')
        await ctx.sync()

        const val = (cell.values as unknown[][])[0]?.[0]
        const fmt = (cell.numberFormat as string[][])[0]?.[0] || ''

        // If the raw value is a number, it may be an Excel date serial.
        // Prioritise serial conversion over cell.text because cell.text reflects the
        // cell's number format (e.g. "MMM-YY" → "Jan-24") which may differ from the
        // "MMM YYYY" format used by the Una API's period member names.
        if (typeof val === 'number') {
            if (isDateFormat(fmt)) {
                // Cell explicitly formatted as a date → convert to "Jan 2024"
                return excelSerialToDateString(val, fmt)
            }
            // Cell is @-formatted (text) or General but still holds a numeric serial.
            // This happens when the format was set to @ AFTER a date serial was stored.
            // Plausible Excel date range: ~20000 (1954) to ~60000 (2064).
            if (val > 20000 && val < 60000) {
                return excelSerialToDateString(val, 'MMM YYYY')
            }
        }

        // For non-date values prefer the formatted display text
        const textVal = (cell.text as string[][])[0]?.[0]
        if (textVal && String(textVal).trim()) {
            return String(textVal).trim()
        }

        return val !== null && val !== undefined ? String(val) : ''
    })
}

/**
 * Write a value to a cell.
 * Always sets text format (@) before writing so date-like strings (e.g. "Jan 2024")
 * are never auto-converted to Excel date serials by the host.
 */
export const writeCellValue = async (cellAddress: string, value: string): Promise<void> => {
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const cell = sheet.getRange(cellAddress)
        cell.numberFormat = [['@']]
        cell.values = [[value]]
        await ctx.sync()
        console.log('[ExcelService][FILTER] ✅ Cell value written:', cellAddress, '=', value)
    })
}


/**
 * Expand a range like "A1:C3" into individual cell addresses
 */
export const expandRange = (rangeRef: string): string[] => {
    const ALPHA = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
    const colToIndex = (col: string): number => {
        let idx = 0
        for (let i = 0; i < col.length; i++) {
            idx = idx * 26 + ALPHA.indexOf(col[i]) + 1
        }
        return idx
    }
    const indexToCol = (idx: number): string => {
        let col = ''
        while (idx > 0) {
            idx--
            col = ALPHA[idx % 26] + col
            idx = Math.floor(idx / 26)
        }
        return col
    }

    const parts = rangeRef.split(':')
    if (parts.length === 1) return [parts[0]]

    const startCol = parts[0].replace(/[0-9]/g, '')
    const startRow = parseInt(parts[0].replace(/[A-Za-z]/g, ''), 10)
    const endCol = parts[1].replace(/[0-9]/g, '')
    const endRow = parseInt(parts[1].replace(/[A-Za-z]/g, ''), 10)

    const cells: string[] = []
    for (let c = colToIndex(startCol); c <= colToIndex(endCol); c++) {
        for (let r = startRow; r <= endRow; r++) {
            cells.push(indexToCol(c) + r)
        }
    }
    return cells
}

