/**
 * Hidden sheet helpers for storing model query JSON and related CRUD.
 *
 * Uses a hidden worksheet named `_Una_Data_{tenant}` (e.g. `_Una_Data_Acme`)
 * to store model query JSON and named filter data.
 * Each query is written into a cell on that sheet, and an actual
 * worksheet-scoped Named Range is created pointing to that cell.
 * This makes the named range visible in Excel's Name Manager
 * (Formulas > Name Manager) with "Worksheet" scope.
 */
import { countAxisMembers, countMemberSets } from '../../utils/queryUtils'

/**
 * Module-level current tenant. Set once after login via `setCurrentTenant()`.
 * All hidden sheet operations use this to compute the tenant-specific sheet name.
 */
let _currentTenant = ''

/**
 * Set the tenant for all subsequent hidden sheet operations.
 * Must be called after successful login and after any tenant switch.
 */
export const setCurrentTenant = (tenant: string): void => {
    _currentTenant = tenant
    console.log('[ExcelService] Current tenant set to:', tenant)
}

/**
 * Returns the tenant-specific hidden sheet name.
 * Format: `_Una_Data_{tenant}` (e.g. `_Una_Data_Acme`).
 * Falls back to `_Una_Data` if no tenant is set.
 */
export const getHiddenSheetName = (): string =>
    _currentTenant ? `_Una_Data_${_currentTenant}` : '_Una_Data'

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
export const scopedKey = (name: string, sheetName: string): string =>
    `${name}${KEY_SEPARATOR}${sheetName}`

/** Parse a scoped key into { name, sheetName }. Returns null if unscoped (legacy). */
export const parseScopedKey = (key: string): { name: string; sheetName: string } | null => {
    const idx = key.indexOf(KEY_SEPARATOR)
    if (idx === -1) return null
    return { name: key.substring(0, idx), sheetName: key.substring(idx + KEY_SEPARATOR.length) }
}

/**
 * Get or create the hidden data sheet used for storing named range values.
 */
export const getOrCreateHiddenSheet = async (ctx: any): Promise<any> => {
    const sheetName = getHiddenSheetName()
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
export const findRowForName = async (ctx: any, hiddenSheet: any, name: string): Promise<{ row: number, isNew: boolean }> => {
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
export const findRowForNameScoped = async (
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
 * Helper to delete a named range if it exists.
 * @param ctx - Excel request context
 * @param rangeName - The name of the named range to delete
 * @param worksheet - Optional worksheet to scope the lookup. If not provided, uses active worksheet.
 */
export const deleteNamedRangeIfExists = async (ctx: any, rangeName: string, worksheet?: any): Promise<void> => {
    const ws = worksheet || ctx.workbook.worksheets.getActiveWorksheet()
    const item = ws.names.getItemOrNullObject(rangeName)
    item.load('name')
    await ctx.sync()
    if (!item.isNullObject) {
        item.delete()
        await ctx.sync()
    }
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
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHiddenSheetName())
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
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHiddenSheetName())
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
                // The scoping is handled transparently by findRowForNameScoped inside each CRUD function.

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
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHiddenSheetName())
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

        // Also check hidden sheet with scoped key (catches case where named ranges
        // were cleaned up but hidden sheet entry still exists)
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHiddenSheetName())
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

// ─── Overlap Prevention ────────────────────────────────────────────

interface Rect {
    top: number    // 0-based row index (inclusive)
    left: number   // 0-based col index (inclusive)
    bottom: number // exclusive (top + rowCount)
    right: number  // exclusive (left + colCount)
}

const rectsOverlap = (a: Rect, b: Rect): boolean =>
    a.left < b.right && a.right > b.left && a.top < b.bottom && a.bottom > b.top

/**
 * Collect all occupied rectangles on the active sheet: existing grids,
 * the action column (if present), and named filter cells.
 */
const collectObstacles = async (ctx: any, activeSheet: any, sheetName: string): Promise<Rect[]> => {
    const obstacles: Rect[] = []

    // 1. Existing grids — iterate all UNA_ keys for this sheet
    const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHiddenSheetName())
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

                // Load all 3 sub-ranges to find the bounding box
                const ch = activeSheet.names.getItemOrNullObject(`${safeName}_ColHeaders`)
                const rh = activeSheet.names.getItemOrNullObject(`${safeName}_RowHeaders`)
                const dt = activeSheet.names.getItemOrNullObject(`${safeName}_Data`)
                ch.load('name'); rh.load('name'); dt.load('name')
                await ctx.sync()

                // Gather extents from whichever ranges exist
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
        // Full-height column obstacle
        obstacles.push({ top: 0, left: actionRange.columnIndex, bottom: 1048576, right: actionRange.columnIndex + 1 })
    }

    // 3. Filter cells — look for filter entries in the hidden sheet
    //    Filter cells occupy 2 rows (label row above + value cell) × 1 column
    if (!hiddenSheet.isNullObject) {
        const usedRange2 = hiddenSheet.getUsedRangeOrNullObject()
        usedRange2.load('values')
        await ctx.sync()
        if (!usedRange2.isNullObject) {
            const rows2 = usedRange2.values as unknown[][]
            for (const row of rows2) {
                const key = String(row[0] ?? '')
                if (!key.startsWith('NF_')) continue // Named filter keys
                try {
                    const filtersJson = String(row[1] ?? '')
                    if (!filtersJson) continue
                    const filters = JSON.parse(filtersJson) as any[]
                    for (const f of filters) {
                        if (!f.cellAddress) continue
                        // Parse cell address like "B5" to get row/col
                        const cellRange = activeSheet.getRange(f.cellAddress)
                        cellRange.load('rowIndex, columnIndex')
                        await ctx.sync()
                        // Label row above + cell itself = 2 rows
                        const labelRow = Math.max(0, cellRange.rowIndex - 1)
                        obstacles.push({
                            top: labelRow,
                            left: cellRange.columnIndex,
                            bottom: cellRange.rowIndex + 1,
                            right: cellRange.columnIndex + 1,
                        })
                    }
                } catch (_e) {
                    // Skip unparseable filter entries
                }
            }
        }
    }

    return obstacles
}

/**
 * Find a safe grid position that doesn't overlap with any existing content.
 * Returns the adjusted anchor { row, col } and whether repositioning occurred.
 */
export const findSafeGridPosition = async (
    proposedRow: number,
    proposedCol: number,
    gridRows: number,
    gridCols: number
): Promise<{ row: number; col: number; repositioned: boolean }> => {
    return Excel.run(async (ctx: any) => {
        const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
        activeSheet.load('name')
        await ctx.sync()

        const obstacles = await collectObstacles(ctx, activeSheet, activeSheet.name)
        if (obstacles.length === 0) {
            return { row: proposedRow, col: proposedCol, repositioned: false }
        }

        let proposed: Rect = {
            top: proposedRow,
            left: proposedCol,
            bottom: proposedRow + gridRows,
            right: proposedCol + gridCols,
        }

        let repositioned = false
        let maxIterations = 50 // safety limit

        while (maxIterations-- > 0) {
            const overlapping = obstacles.filter(obs => rectsOverlap(proposed, obs))
            if (overlapping.length === 0) break

            // Move right past the rightmost edge of all overlapping obstacles + 1 gap col
            const rightEdge = Math.max(...overlapping.map(o => o.right))
            const width = proposed.right - proposed.left
            proposed = {
                top: proposed.top,
                left: rightEdge + 1,
                bottom: proposed.bottom,
                right: rightEdge + 1 + width,
            }
            repositioned = true
        }

        console.log(`[ExcelService][SAFE_POS] ${repositioned ? 'Repositioned' : 'No change'}: (${proposedRow},${proposedCol}) → (${proposed.top},${proposed.left})`)
        return { row: proposed.top, col: proposed.left, repositioned }
    })
}

export const saveModelQueryAsNamedRange = async (
    name: string,
    modelQueryJson: Record<string, unknown>,
    displayName: string = ''
): Promise<{ repositioned: boolean; newAddress: string }> => {
    console.log('[ExcelService][SAVE] saveModelQueryAsNamedRange called with name:', name)

    // Calculate matrix dimensions from axes
    // In ModelQueryEditor: axes[0] = Columns/Category, axes[1] = Rows/Secondary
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

        // Step 3: Get anchor point (user's selected cell) then check for overlaps
        const totalGridRows = (axes && axes[0] ? countDimsInAxis(axes[0]) : 1) + rowCount
        const totalGridCols = (axes && axes[1] ? countDimsInAxis(axes[1]) : 1) + colCount

        const obstacles = await collectObstacles(ctx, activeSheet, currentSheetName)
        let proposedRect: Rect = {
            top: selection.rowIndex,
            left: selection.columnIndex,
            bottom: selection.rowIndex + totalGridRows,
            right: selection.columnIndex + totalGridCols,
        }
        let repositioned = false
        let maxIter = 50
        while (maxIter-- > 0) {
            const overlapping = obstacles.filter(obs => rectsOverlap(proposedRect, obs))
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
        // Layout:
        //   [corner]     [ColHeaders ...]
        //   [RowHeaders]  [Data ...     ]
        //   [RowHeaders]  [Data ...     ]

        const numHeaderRows = axes && axes[0] ? countDimsInAxis(axes[0]) : 1  // column header rows
        const numHeaderCols = axes && axes[1] ? countDimsInAxis(axes[1]) : 1  // row header columns
        console.log('[ExcelService][SAVE] Header dimensions: headerRows=', numHeaderRows, ', headerCols=', numHeaderCols)

        // ColHeaders: top-right area (excluding corner)
        const colHeadersRange = activeSheet.getRangeByIndexes(
            startRow,                           // same top row
            startCol + numHeaderCols,            // skip corner column(s)
            numHeaderRows,                       // 1 row for col headers
            colCount                             // as many cols as data
        )
        colHeadersRange.load('address')

        // RowHeaders: left area below corner
        const rowHeadersRange = activeSheet.getRangeByIndexes(
            startRow + numHeaderRows,            // below header row(s)
            startCol,                            // leftmost column(s)
            rowCount,                            // as many rows as data
            numHeaderCols                        // 1 col for row headers
        )
        rowHeadersRange.load('address')

        // Data: inner area (excluding headers)
        const dataRange = activeSheet.getRangeByIndexes(
            startRow + numHeaderRows,            // below header row(s)
            startCol + numHeaderCols,             // right of header col(s)
            rowCount,                            // data rows
            colCount                             // data cols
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

        // Build a human-readable address for the new anchor cell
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
        // Extract the grid name (before @@) for named range operations
        const parsed = parseScopedKey(name)
        const gridName = parsed ? parsed.name : name
        const safeName = gridName.replace(/[^a-zA-Z0-9_]/g, '_')

        // Delete all 3 sub-ranges
        await deleteNamedRangeIfExists(ctx, `${safeName}_ColHeaders`)
        await deleteNamedRangeIfExists(ctx, `${safeName}_RowHeaders`)
        await deleteNamedRangeIfExists(ctx, `${safeName}_Data`)
        console.log('[ExcelService][DELETE] ✅ All 3 sub-ranges deleted for:', safeName)

        // Clean up hidden sheet row
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHiddenSheetName())
        hiddenSheet.load('name')
        await ctx.sync()

        if (!hiddenSheet.isNullObject) {
            // If name is already scoped, use it directly; otherwise scope it
            const activeSheet = ctx.workbook.worksheets.getActiveWorksheet()
            activeSheet.load('name')
            await ctx.sync()
            const { row, isNew } = await findRowForNameScoped(ctx, hiddenSheet, gridName, activeSheet.name)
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
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHiddenSheetName())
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
        const hiddenSheet = ctx.workbook.worksheets.getItemOrNullObject(getHiddenSheetName())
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
