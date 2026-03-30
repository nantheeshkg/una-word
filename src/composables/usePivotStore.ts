/** Pivot Store — reactive state for the entire pivot table functionality. */
import { reactive, ref, computed, type ComputedRef, type Ref } from 'vue'

interface YearOption {
    key: string
    value: string
}

interface MonthOption {
    key: string
    value: string
}

interface Toast {
    id: number
    severity: string
    summary: string
    detail: string
    life: number
}

interface UnaMapping {
    selectedModel: string
    dimensions: Record<string, unknown>
}

interface UnaPendingRestore {
    model?: string
    dimensions?: Record<string, unknown>
    dimensionDetails?: unknown[]
    cellAddress?: string
}

interface PivotState {
    // Workbook / Worksheet
    workbookId: string
    workbookName: string
    worksheetId: string
    worksheetName: string
    prevWorkbookId: string
    prevWorksheetId: string

    // Current user / employer
    currentEmpId: string
    currentEmployerId: string
    currentUser: string

    // UI state
    activeTab: string
    filterChoice: string
    loading: boolean
    busyMessage: string

    // Cube data
    cubeData: unknown[]
    dimensionData: Record<string, unknown>
    measureData: unknown[]
    dLength: number

    // Current mapping selections (traditional PivotXL)
    newMeasure: Record<string, unknown>
    valueMeasure: Record<string, unknown>
    setData: Record<string, unknown>
    showIds: number

    // Filters
    newFilter: Record<string, unknown>
    connect: Record<string, unknown>
    filterArr: number[]
    tagObj: Record<string, unknown>
    versionObj: Record<string, unknown>
    workbookFilterId: unknown[]
    workbookFilterIdSecond: unknown[]
    cellFilter: Record<string, unknown>
    cellFilterSecond: Record<string, unknown>
    allfilterId: unknown[]

    // Specialized time dimension
    showSpecialized: boolean
    specializedData: Record<string, unknown>
    relativeData: Record<string, unknown>
    fixedData: Record<string, unknown>
    specializedytdytg: Record<string, unknown>
    fromspecializedData: Record<string, unknown>
    fromspecializedytdytg: Record<string, unknown>
    showYtdYtgYear: boolean
    ytdYtgYears: Record<string, string[]>
    ytdYtgTypes: string[]
    spcialDimensionMemberData: unknown[]
    workbookTimeFilters: Record<string, unknown>

    // Months/Years for time selection
    months: MonthOption[]
    years: YearOption[]

    // Lock cell
    lockCellUId: string
    lockCell: { onOff: boolean }
    showVersionData: boolean

    // Highlight
    highlightLinks: boolean
    selectedColor: string

    // Template
    newTemplate: Record<string, unknown>
    dimensionName: Record<string, unknown>

    // Re-map
    newReMap: Record<string, unknown>
    newReMapValue: Record<string, unknown>
    newMeasureRemap: Record<string, unknown>
    newFilterRemap: Record<string, unknown>
    newFilterRemapFrom: Record<string, unknown>

    // Pattern mapping
    newMeasureP: Record<string, unknown>
    newPattern: Record<string, unknown>
    newPatternValue: Record<string, unknown>
    patternObj: unknown[]
    dimensionIdConnect: Record<string, unknown>
    measureIdConnect: Record<string, unknown>

    // Preload
    preloadData: { check: boolean }
    dataLoadedOn: { date: string }
    preloadBy: string
    templateGetSendData: Record<string, unknown>

    // Hide/unhide rows
    hideUnhideRowsData: unknown
    hideUnhideRowsRangeAddress: string

    // Download
    downloadData: Record<string, unknown>

    // Excel storage config
    useExcelStorage: boolean
    skipDbStorage: boolean

    // Una API
    unaProxyBase: string
    unaApiToken: string
    unaTenant: string
    unaModels: unknown[]
    unaSelectedModelDimensions: unknown[]
    unaDimensionMembers: Record<string, unknown[]>
    unaDimensionPlacement: Record<string, 'filter' | 'column' | 'row'>
    unaMapping: UnaMapping
    unaLoading: {
        models: boolean
        dimensions: boolean
        members: Record<string, boolean>
    }
    unaErrors: {
        models: string | null
        dimensions: string | null
        members: Record<string, string | null>
    }
    unaPendingRestore: UnaPendingRestore | null

    // Unverified links
    unverifyArr: unknown[]

    // Misc
    reportingTemplate: boolean
    linkExist: number
    selectSearchFilter: { limitValue: number }
}

// ─── Singleton reactive state ──────────────────────────────────────
const state = reactive<PivotState>({
    // Workbook / Worksheet
    workbookId: '',
    workbookName: '',
    worksheetId: '',
    worksheetName: '',
    prevWorkbookId: '',
    prevWorksheetId: '',

    // Current user / employer
    currentEmpId: '',
    currentEmployerId: '',
    currentUser: '',

    // UI state
    activeTab: 'mapdata',
    filterChoice: 'link',
    loading: false,
    busyMessage: '',

    // Cube data
    cubeData: [],
    dimensionData: {},
    measureData: [],
    dLength: 0,

    // Current mapping selections (traditional PivotXL)
    newMeasure: {},
    valueMeasure: {},
    setData: {},
    showIds: 0,

    // Filters
    newFilter: {},
    connect: {},
    filterArr: [],
    tagObj: {},
    versionObj: {},
    workbookFilterId: [],
    workbookFilterIdSecond: [],
    cellFilter: {},
    cellFilterSecond: {},
    allfilterId: [],

    // Specialized time dimension
    showSpecialized: false,
    specializedData: {},
    relativeData: {},
    fixedData: {},
    specializedytdytg: {},
    fromspecializedData: {},
    fromspecializedytdytg: {},
    showYtdYtgYear: true,
    ytdYtgYears: {},
    ytdYtgTypes: ['YTD', 'YTG', 'Q1', 'Q2', 'Q3', 'Q4', 'End Of Year', 'Closure Month'],
    spcialDimensionMemberData: [],
    workbookTimeFilters: {},

    // Months/Years for time selection
    months: Array.from({ length: 12 }, (_, i) => ({ key: String(i + 1), value: String(i + 1) })),
    years: [],

    // Lock cell
    lockCellUId: '',
    lockCell: { onOff: false },
    showVersionData: false,

    // Highlight
    highlightLinks: true,
    selectedColor: '',

    // Template
    newTemplate: {},
    dimensionName: {},

    // Re-map
    newReMap: {},
    newReMapValue: {},
    newMeasureRemap: {},
    newFilterRemap: {},
    newFilterRemapFrom: {},

    // Pattern mapping
    newMeasureP: {},
    newPattern: {},
    newPatternValue: {},
    patternObj: [],
    dimensionIdConnect: {},
    measureIdConnect: {},

    // Preload
    preloadData: { check: false },
    dataLoadedOn: { date: '' },
    preloadBy: '',
    templateGetSendData: {},

    // Hide/unhide rows
    hideUnhideRowsData: null,
    hideUnhideRowsRangeAddress: '',

    // Download
    downloadData: {},

    // Excel storage config
    useExcelStorage: true,
    skipDbStorage: false,

    // Una API — token is set at login (MSAL session) or server-side ENV fallback
    unaProxyBase: '/una_proxy',
    unaApiToken: '',
    unaTenant: '',
    unaModels: [],
    unaSelectedModelDimensions: [],
    unaDimensionMembers: {},
    unaDimensionPlacement: {},
    unaMapping: { selectedModel: '', dimensions: {} },
    unaLoading: { models: false, dimensions: false, members: {} },
    unaErrors: { models: null, dimensions: null, members: {} },
    unaPendingRestore: null,

    // Unverified links
    unverifyArr: [],

    // Misc
    reportingTemplate: false,
    linkExist: 0,
    selectSearchFilter: { limitValue: 15000 },
})

// ─── Computed helpers ──────────────────────────────────────────────
const linkedCellCount: ComputedRef<number> = computed(() => Object.keys(state.setData).length)
const hasLinkedCells: ComputedRef<boolean> = computed(() => linkedCellCount.value > 0)
const isLinkSelected: ComputedRef<boolean> = computed(() => state.filterChoice === 'link')
const isRemapSelected: ComputedRef<boolean> = computed(() => state.filterChoice === 'remap')
const isPatternSelected: ComputedRef<boolean> = computed(() => state.filterChoice === 'pattern')

// ─── Years initialization ──────────────────────────────────────────
const createFixedYears = (): void => {
    const now = new Date()
    const currentYear = now.getFullYear()
    state.years = []
    for (let i = currentYear - 20; i <= currentYear + 15; i++) {
        state.years.push({ key: String(i), value: String(i) })
    }
}

// Initialize years on load
createFixedYears()

// ─── Toast / Notification ──────────────────────────────────────────
const toasts: Ref<Toast[]> = ref([])
let toastId = 0

const showToast = (severity: string, summary: string, detail: string, life = 3000): void => {
    const id = ++toastId
    toasts.value.push({ id, severity, summary, detail, life })
    setTimeout(() => {
        toasts.value = toasts.value.filter((t) => t.id !== id)
    }, life)
}

// ─── Reset state on sheet change ───────────────────────────────────
const resetForSheetChange = (): void => {
    state.newMeasure = {}
    state.dimensionData = {}
    state.measureData = []
    state.relativeData = {}
    state.fixedData = {}
    state.specializedData = {}
    state.specializedytdytg = {}
    state.showSpecialized = false
    state.newFilter = {}
    state.newMeasureP = {}
    state.newPattern = {}
    state.newPatternValue = {}
    state.patternObj = []
    state.connect = {}
    state.filterArr = []
    state.tagObj = {}
    state.newReMap = {}
    state.newReMapValue = {}
    state.newFilterRemap = {}
    state.newFilterRemapFrom = {}
}

// ─── Export ────────────────────────────────────────────────────────
export const usePivotStore = () => {
    return {
        state,
        linkedCellCount,
        hasLinkedCells,
        isLinkSelected,
        isRemapSelected,
        isPatternSelected,
        toasts,
        showToast,
        resetForSheetChange,
        createFixedYears,
    }
}
