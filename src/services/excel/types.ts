/** Shared type definitions for Excel Service modules. */

/**
 * `Excel` is a global variable injected by the Office.js runtime (office.js script tag).
 * It does NOT need to be imported — it exists on `globalThis` at runtime, just like `Office`.
 * The `declare global` block tells TypeScript about it without producing any runtime code
 * (which would break Rollup/Vite production builds that expect real exports).
 */
declare global {
    // eslint-disable-next-line no-var
    var Excel: any
}

export interface WorkbookInfo {
    workbookId: string
    workbookName: string
    worksheetId: string
    worksheetName: string
}

export interface WorksheetInfo {
    worksheetId: string
    worksheetName: string
}

export interface CellAddress {
    full: string
    cellRef: string
    sheet: string
}

export interface RangeAddress {
    full: string
    rangeRef: string
    sheet: string
}

export interface RangeValues {
    address: string
    values: unknown[][]
}

export interface SheetDuplicate {
    copiedSheetId: string
    copiedSheetName: string
}

export interface UsedRangeData {
    address: string
    values: unknown[][]
}

export interface NewSheetInfo {
    name: string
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
}

export interface NamedFilter {
    id: string
    name: string
    namedRangeName?: string
    model: string
    dimension: string
    cellAddress: string
    relationship: string
    members: { id: string; key: string; name: string }[]
}

export interface ExcelLinkStorage {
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
