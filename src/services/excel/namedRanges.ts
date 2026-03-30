/** Write data to named ranges (single and split 3-range grids). */
import type { ResizeConfig } from './types'
import { buildExcelTextHeaderMatrix, textNumberFormatMatrix } from './utils'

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
            // Drop old values/serials first; previous date formats turn numeric labels (e.g. 2025) into 1905 dates.
            newColHeadersRange.clear('Contents')
            newColHeadersRange.numberFormat = textNumberFormatMatrix(numHeaderRows, targetDataCols)
            await ctx.sync()
            newColHeadersRange.values = buildExcelTextHeaderMatrix(writeColHeaders)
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
            newRowHeadersRange.numberFormat = textNumberFormatMatrix(targetDataRows, numHeaderCols)
            await ctx.sync()
            newRowHeadersRange.values = buildExcelTextHeaderMatrix(writeRowHeaders)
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
