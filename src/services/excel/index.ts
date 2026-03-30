/**
 * Excel Service — barrel re-export.
 *
 * Every public function / type is re-exported here so that existing
 * consumer code using `import * as ExcelService from '../services/excel'`
 * or `import * as Excel from '../services/excel'` continues to work
 * without any changes.
 */

// ── Types ──────────────────────────────────────────────────────────
export type {
    WorkbookInfo,
    WorksheetInfo,
    CellAddress,
    RangeAddress,
    RangeValues,
    SheetDuplicate,
    UsedRangeData,
    NewSheetInfo,
    ResizeConfig,
    NamedFilter,
    ExcelLinkStorage,
} from './types'

// ── Utils ──────────────────────────────────────────────────────────
export {
    generateUUID,
    expandRange,
    isDateFormat,
    excelSerialToDateString,
    buildExcelTextHeaderMatrix,
    textNumberFormatMatrix,
} from './utils'

// ── Workbook / Worksheet / Cell / Range ────────────────────────────
export {
    getWorkbookInfo,
    getActiveWorksheetInfo,
    getActiveCellAddress,
    selectRange,
    getSelectedRangeAddress,
    getSelectedRangeValues,
    setCellValue,
    setCellValues,
    setCellValidation,
    highlightCells,
    fillCellColor,
    addRowAtSelection,
    deleteRowAtSelection,
    addColumnAtSelection,
    deleteColumnAtSelection,
    duplicateActiveSheet,
    getSheetNames,
    readRangeValues,
    getUsedRangeData,
    readCellFromRange,
    clearActiveSheet,
    createNewSheet,
    readCellValue,
    writeCellValue,
} from './workbook'

// ── Events ─────────────────────────────────────────────────────────
export {
    registerCellSelectionCallback,
    unregisterCellSelectionCallback,
    reattachSelectionHandler,
    registerCellSelectionHandler,
    registerCellChangeHandler,
    registerSheetActivatedHandler,
} from './events'

// ── Visibility / Action Column ─────────────────────────────────────
export {
    hideEmptyRows,
    hideCells,
    showCells,
    ensureActionColumn,
    getActionColumnIndex,
    setActionValue,
    getActionColumnValues,
    clearActionColumn,
} from './visibility'

// ── Link Storage ───────────────────────────────────────────────────
export {
    saveLinkToExcel,
    deleteLinkFromExcel,
    getLinkForCell,
    getAllLinksForSheet,
} from './linkStorage'

// ── Hidden Sheet / Model Query CRUD ────────────────────────────────
export {
    setCurrentTenant,
    getHiddenSheetName,
    getOrCreateHiddenSheet,
    findRowForName,
    findRowForNameScoped,
    scopedKey,
    parseScopedKey,
    deleteNamedRangeIfExists,
    updateModelQueryJson,
    debugListAllNamedRangesAndSheets,
    getAllModelQueriesForSheet,
    findModelQueryForCell,
    gridNameExistsOnSheet,
    saveModelQueryAsNamedRange,
    getModelQueryFromNamedRange,
    updateGridDisplayName,
    renameGridNamedRanges,
    deleteModelQueryNamedRange,
    renameFilterKeysForSheet,
    renameGridKeysForSheet,
    findSafeGridPosition,
} from './hiddenSheet'

// ── Named Ranges (Data Write) ──────────────────────────────────────
export {
    writeDataToNamedRange,
    writeDataToSplitRanges,
} from './namedRanges'

// ── Filters / Data Validation / Cell Styling ───────────────────────
export {
    getOrCreateWorksheetCustomId,
    getAllNamedFiltersAcrossSheets,
    createWorkbookNamedRange,
    deleteWorkbookNamedRange,
    saveNamedFilter,
    getNamedFiltersForSheet,
    deleteNamedFilter,
    setDataValidationDropdown,
    setCellFilterStyle,
    clearCellFilterStyle,
    clearDataValidation,
} from './filters'
