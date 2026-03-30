/** Excel event handlers — selection, change, sheet activation. */

// ─── Event Handlers ────────────────────────────────────────────────

// Multi-callback support: multiple components can register named callbacks
// that all fire from a single underlying Excel selection event.
const _selectionCallbacks: Record<string, (event: any) => void> = {}
let _multiSelectionHandler: any | null = null

/**
 * Register a named cell selection callback. Multiple callbacks can coexist.
 * The underlying Excel event handler is created once and routes to all callbacks.
 */
export const registerCellSelectionCallback = async (
    name: string,
    callback: (event: any) => void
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
        _multiSelectionHandler = ws.onSelectionChanged.add((event: any) => {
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
export const registerCellSelectionHandler = async (callback: (event: any) => void): Promise<void> => {
    await registerCellSelectionCallback('legacy', callback)
}


export const registerCellChangeHandler = async (callback: (event: any) => void): Promise<void> => {
    return Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getActiveWorksheet()
        ws.onChanged.add(callback)
        await ctx.sync()
    })
}

export const registerSheetActivatedHandler = async (callback: (event: any) => void): Promise<void> => {
    return Excel.run(async (ctx) => {
        const allSheets = ctx.workbook.worksheets
        allSheets.onActivated.add(callback)
        await ctx.sync()
    })
}
