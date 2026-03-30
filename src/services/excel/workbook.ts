/** Workbook, worksheet, cell, and range operations. */
import type {
    WorkbookInfo, WorksheetInfo, CellAddress, RangeAddress,
    RangeValues, SheetDuplicate, UsedRangeData, NewSheetInfo,
} from './types'
import { generateUUID, isDateFormat, excelSerialToDateString } from './utils'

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

// ─── Sheet Duplication ─────────────────────────────────────────────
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

// ─── Range Reading ─────────────────────────────────────────────────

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
