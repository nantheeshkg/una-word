/** Named Filters, data validation dropdowns, cell styling for filters. */
import type { NamedFilter } from './types'
import { generateUUID } from './utils'
import { getHiddenSheetName, getOrCreateHiddenSheet, findRowForName } from './hiddenSheet'

// ─── Named filter JSON hygiene (Vue v-for / Excel validation need real arrays) ──

function coerceFilterMembers(members: unknown): NamedFilter['members'] {
    if (Array.isArray(members)) return members as NamedFilter['members']
    if (typeof members === 'string') {
        try {
            const p = JSON.parse(members) as unknown
            return Array.isArray(p) ? (p as NamedFilter['members']) : []
        } catch {
            return []
        }
    }
    return []
}

function coerceMemberNames(arr: unknown): string[] | undefined {
    if (arr == null) return undefined
    if (Array.isArray(arr)) return arr.map(x => String(x)).filter(s => s.length > 0)
    if (typeof arr === 'string') return arr.length > 0 ? [arr] : undefined
    return undefined
}

function sanitizeNamedFilters(filters: NamedFilter[]): NamedFilter[] {
    return filters.map(f => ({
        ...f,
        members: coerceFilterMembers((f as { members?: unknown }).members),
        memberNames: coerceMemberNames((f as { memberNames?: unknown }).memberNames),
    }))
}

function normalizeDropdownItems(items: unknown): string[] {
    if (items == null) return []
    if (typeof items === 'string') return items.length > 0 ? [items] : []
    if (!Array.isArray(items)) return []
    const out: string[] = []
    for (const it of items) {
        if (it == null) continue
        if (typeof it === 'object' && 'name' in (it as object) && (it as { name?: unknown }).name != null) {
            out.push(String((it as { name: unknown }).name))
        } else {
            const s = String(it)
            if (s) out.push(s)
        }
    }
    return out
}

// ─── Named Filters (Workbook-level, keyed by custom worksheet ID) ──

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
        console.log('[ExcelService][WSID] Created custom worksheet ID:', customId, 'for Excel ws.id:', wsId)
        return customId
    })
}

/**
 * Get all named filters across all sheets in the workbook.
 * Returns an array of { worksheetCustomId, filters } objects.
 */
export const getAllNamedFiltersAcrossSheets = async (): Promise<{ worksheetCustomId: string; filters: NamedFilter[] }[]> => {
    return Excel.run(async (ctx: any) => {
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHiddenSheetName())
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
            const key = String(rows[i][0] || '')
            if (key.startsWith('FILTERS_')) {
                const worksheetCustomId = key.substring('FILTERS_'.length)
                try {
                    const filters = sanitizeNamedFilters(JSON.parse(rows[i][1] as string) as NamedFilter[])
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
 *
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
            const valueCell = hiddenSheet.getRange(`B${row}`)
            valueCell.load('values')
            await ctx.sync()
            try {
                filters = JSON.parse(valueCell.values[0][0] as string) as NamedFilter[]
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

        // Write back
        const nameCell = hiddenSheet.getRange(`A${row}`)
        const valueCell = hiddenSheet.getRange(`B${row}`)
        nameCell.values = [[key]]
        valueCell.values = [[JSON.stringify(filters)]]
        await ctx.sync()

        console.log('[ExcelService][FILTER] ✅ Saved', filters.length, 'filters for worksheetCustomId:', worksheetCustomId)
    })
}

/**
 * Load all named filters for a specific sheet.
 */
export const getNamedFiltersForSheet = async (worksheetCustomId: string): Promise<NamedFilter[]> => {
    const key = `FILTERS_${worksheetCustomId}`
    return Excel.run(async (ctx: any) => {
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHiddenSheetName())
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
            if (rows[i][0] === key) {
                try {
                    const filters = sanitizeNamedFilters(JSON.parse(rows[i][1] as string) as NamedFilter[])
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
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHiddenSheetName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (hiddenSheet.isNullObject) return

        const { row, isNew } = await findRowForName(ctx, hiddenSheet, key)
        if (isNew) {
            console.warn('[ExcelService][FILTER] No filters row found for sheet')
            return
        }

        const valueCell = hiddenSheet.getRange(`B${row}`)
        valueCell.load('values')
        await ctx.sync()

        let filters: NamedFilter[] = []
        try {
            filters = JSON.parse(valueCell.values[0][0] as string) as NamedFilter[]
        } catch (e) {
            console.error('[ExcelService][FILTER] Could not parse filters for deletion')
            return
        }

        const before = filters.length
        filters = filters.filter(f => f.id !== filterId)

        // Write back the updated array
        valueCell.values = [[JSON.stringify(filters)]]
        await ctx.sync()

        console.log('[ExcelService][FILTER] ✅ Deleted filter, count:', before, '→', filters.length)
    })
}

/**
 * Set a flat-list data validation dropdown on an Excel cell.
 * Clears existing validation first, adds an input prompt so the dropdown
 * arrow is always visible when the cell is selected.
 */
export const setDataValidationDropdown = async (
    cellAddress: string,
    items: string[] | unknown,
    filterName?: string,
): Promise<void> => {
    const list = normalizeDropdownItems(items)
    return Excel.run(async (ctx: any) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet()
        const cell = sheet.getRange(cellAddress)

        // Clear any existing validation first to avoid conflicts
        cell.dataValidation.clear()

        // Force text so numeric member labels are not auto-dates
        cell.numberFormat = [['@']]
        await ctx.sync()

        if (list.length === 0) {
            console.warn('[ExcelService][FILTER] No dropdown items — skipping list validation for', cellAddress)
            await ctx.sync()
            return
        }

        // Build the source string — escape items that contain commas
        const source = list.map(i => i.includes(',') ? `"${i}"` : i).join(',')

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
        console.log('[ExcelService][FILTER] ✅ Data validation set on', cellAddress, '—', list.length, 'items')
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

        // Clear the label cell above
        const cellAbove = cell.getOffsetRange(-1, 0)
        cellAbove.values = [['']]
        cellAbove.format.font.italic = false

        await ctx.sync()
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
