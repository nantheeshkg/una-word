/**
 * API Service — all HTTP calls to the Rails backend AND Una API.
 *
 * Una API calls go through the Rails proxy at /una_proxy.
 * Auth headers (x-api-token, x-tenant) are injected from the PivotStore
 * state (which holds the POC defaults) and from the MSAL session when available.
 */
import { useAuth } from '../auth/useAuth'
import { usePivotStore } from '../composables/usePivotStore'

const getCsrfToken = (): string => {
    const meta = document.querySelector('meta[name="csrf-token"]')
    return meta ? meta.getAttribute('content') || '' : ''
}

/**
 * Build headers for Rails backend requests.
 */
const railsHeaders = (extra: Record<string, string> = {}): Record<string, string> => {
    return {
        'Content-Type': 'application/json',
        'X-CSRF-Token': getCsrfToken(),
        Accept: 'application/json',
        ...extra,
    }
}

/**
 * Build headers for Una API requests (via proxy).
 * Sends x-api-token and x-tenant so the Rails proxy forwards them to Una.
 */
const unaHeaders = (extra: Record<string, string> = {}): Record<string, string> => {
    const auth = useAuth()
    const { state } = usePivotStore()

    const base: Record<string, string> = {
        'Content-Type': 'application/json',
        Accept: 'application/json',
    }

    // x-api-token: prefer session value, fall back to store default (POC token)
    const apiToken = auth.state.session?.xApiToken || state.unaApiToken
    if (apiToken) {
        base['x-api-token'] = apiToken
    }

    // x-tenant: use session value only — no fallback to a hardcoded default
    const tenant = auth.state.session?.tenant
    if (tenant) {
        base['x-tenant'] = tenant
    }

    // MSAL Bearer token (if available)
    if (auth.state.session?.accessToken) {
        base['Authorization'] = `Bearer ${auth.state.session.accessToken}`
    }

    // Impersonate header
    if (auth.state.session?.impersonate) {
        base['x-impersonate'] = auth.state.session.impersonate
    }

    // Rails CSRF token (needed when proxying through Rails)
    const csrf = getCsrfToken()
    if (csrf) base['X-CSRF-Token'] = csrf

    return { ...base, ...extra }
}

/**
 * Generic request for Rails backend.
 */
const request = async (method: string, url: string, body: unknown = null): Promise<unknown> => {
    const opts: RequestInit = { method, headers: railsHeaders() }
    if (body) opts.body = JSON.stringify(body)
    const res = await fetch(url, opts)
    if (!res.ok) {
        const text = await res.text()
        throw new Error(`API ${method} ${url} → ${res.status}: ${text}`)
    }
    return res.json()
}

/**
 * Generic request for Una API (via proxy), with auth headers.
 */
const unaRequest = async (method: string, url: string, body: unknown = null): Promise<unknown> => {
    const opts: RequestInit = { method, headers: unaHeaders() }
    if (body) opts.body = JSON.stringify(body)

    // Token refresh: check if token is about to expire and refresh
    const auth = useAuth()
    if (auth.state.session && !auth.state.session.isValid()) {
        console.info('[api] Token expired, refreshing...')
        try {
            await auth.getToken(undefined, false)
            // Rebuild headers with fresh token
            opts.headers = unaHeaders()
        } catch (e) {
            console.warn('[api] Token refresh failed:', e)
        }
    }

    const res = await fetch(url, opts)

    // If 401, try to refresh token and retry once
    if (res.status === 401) {
        console.info('[api] 401 received, attempting token refresh...')
        try {
            await auth.getToken(undefined, false)
            opts.headers = unaHeaders()
            const retryRes = await fetch(url, opts)
            if (!retryRes.ok) {
                const text = await retryRes.text()
                throw new Error(`Una API ${method} ${url} → ${retryRes.status}: ${text}`)
            }
            return retryRes.json()
        } catch (e) {
            console.error('[api] Token refresh and retry failed:', e)
            throw e
        }
    }

    if (!res.ok) {
        const text = await res.text()
        throw new Error(`Una API ${method} ${url} → ${res.status}: ${text}`)
    }
    return res.json()
}

const get = (url: string): Promise<unknown> => request('GET', url)
const post = (url: string, body: unknown): Promise<unknown> => request('POST', url, body)
const put = (url: string, body: unknown): Promise<unknown> => request('PUT', url, body)
const del = (url: string): Promise<unknown> => request('DELETE', url)

// ─── Cube / Dimension / Measure ────────────────────────────────────
export const getCubes = (companyId: string): Promise<unknown> => {
    return get(`/employers/${companyId}/cubes.json`)
}

export const getDimensionData = (cubeId: string, workbook: string, sheetId: string, companyId: string): Promise<unknown> => {
    const params = new URLSearchParams({ cube_id: cubeId, workbook, sheetname: sheetId, company_id: companyId })
    return get(`/employers/get_dimension_data_with_tag_no_dim.json?${params}`)
}

export const getSpecialDimension = (cubeId: string): Promise<unknown> => {
    return get(`/employers/get_special_dimension.json?cube_id=${cubeId}`)
}

export const getSpecialDimensionMember = (cubeId: string, companyId: string): Promise<unknown> => {
    const params = new URLSearchParams({ cube_id: cubeId, company_id: companyId })
    return get(`/employers/get_special_dimension_member.json?${params}`)
}

// ─── Links (Cell Mapping) ──────────────────────────────────────────
export const linkToDB = (data: unknown): Promise<unknown> => {
    return post('/employers/link_to_db.json', data)
}

export const getLinkFromDB = (params: Record<string, string>): Promise<unknown> => {
    const qs = new URLSearchParams(params)
    return get(`/employers/get_link_to_db.json?${qs}`)
}

export const deleteLinkFromDB = (data: unknown): Promise<unknown> => {
    return post('/employers/delete_link_to_db.json', data)
}

export const getUnverifiedLinks = (workbook: string, sheetId: string, companyId: string): Promise<unknown> => {
    const params = new URLSearchParams({ workbook, sheet_id: sheetId, company_id: companyId })
    return get(`/employers/get_un_verified_links.json?${params}`)
}

// ─── Data Operations (Get / Send) ──────────────────────────────────
export const getMapData = (params: unknown): Promise<unknown> => {
    return post('/employers/map_data.json', params)
}

export const sendData = (params: unknown): Promise<unknown> => {
    return post('/employers/send_data.json', params)
}

export const sendDataBulk = (params: unknown): Promise<unknown> => {
    return post('/employers/send_data_bulk.json', params)
}

// ─── Re-Map ────────────────────────────────────────────────────────
export const reMapLink = (data: unknown): Promise<unknown> => {
    return post('/employers/re_map_link.json', data)
}

export const reMapBulk = (data: unknown): Promise<unknown> => {
    return post('/employers/re_map_bulk.json', data)
}

// ─── Template / Duplication ────────────────────────────────────────
export const createDuplicateLinks = (data: unknown): Promise<unknown> => {
    return post('/employers/create_duplicate_links.json', data)
}

// ─── Workbook Filter ───────────────────────────────────────────────
export const getWorkbookFilterId = (workbook: string, sheetId: string, companyId: string): Promise<unknown> => {
    const params = new URLSearchParams({ workbook, sheetname: sheetId, company_id: companyId })
    return get(`/employers/get_workbook_filter_id.json?${params}`)
}

export const saveWorkbookFilter = (data: unknown): Promise<unknown> => {
    return post('/employers/save_workbook_filter_id.json', data)
}

export const deleteWorkbookFilter = (data: unknown): Promise<unknown> => {
    return post('/employers/delete_workbook_filter_id.json', data)
}

export const getWorkbookTimeFilter = (workbook: string, sheetId: string, companyId: string): Promise<unknown> => {
    const params = new URLSearchParams({ workbook, sheetname: sheetId, company_id: companyId })
    return get(`/employers/get_workbook_time_filter.json?${params}`)
}

// ─── Preload / Hide-Unhide ─────────────────────────────────────────
export const checkPreLoadData = (workbook: string, sheetId: string, companyId: string): Promise<unknown> => {
    const params = new URLSearchParams({ workbook, sheetname: sheetId, company_id: companyId })
    return get(`/employers/check_pre_load_data.json?${params}`)
}

export const enablePreLoad = (data: Record<string, string>): Promise<unknown> => {
    return get(`/employers/check_pre_load.json?${new URLSearchParams(data)}`)
}

export const mapDataPreLoad = (data: Record<string, string>): Promise<unknown> => {
    return get(`/employers/map_data_pre_load.json?${new URLSearchParams(data)}`)
}

export const checkPreLoadStatus = (params: Record<string, string>): Promise<unknown> => {
    return get(`/employers/check_pre_load_data_status.json?${new URLSearchParams(params)}`)
}

export const checkDisallowSendGetData = (workbook: string, sheetId: string, companyId: string): Promise<unknown> => {
    const params = new URLSearchParams({ workbook, sheetname: sheetId, company_id: companyId })
    return get(`/employers/check_disallow_send_get_data.json?${params}`)
}

export const saveDisallowSendGetData = (data: unknown): Promise<unknown> => {
    return post('/employers/save_disallow_send_get_data.json', data)
}

export const checkHideUnhideData = (workbook: string, sheetId: string, companyId: string): Promise<unknown> => {
    const params = new URLSearchParams({ workbook, sheetname: sheetId, company_id: companyId })
    return get(`/employers/check_hide_unhide_data.json?${params}`)
}

export const saveHideUnhideData = (data: unknown): Promise<unknown> => {
    return post('/employers/save_hide_unhide_data.json', data)
}

// ─── Lock Cell ─────────────────────────────────────────────────────
export const getLockCell = (uId: string): Promise<unknown> => {
    return get(`/employers/get_lock_cell.json?u_id=${uId}`)
}

export const saveLockCell = (data: unknown): Promise<unknown> => {
    return post('/employers/lock_cell.json', data)
}

// ─── Pattern Mapping ───────────────────────────────────────────────
export const saveTempPatternData = (data: unknown): Promise<unknown> => {
    return post('/employers/temp_pattern_data.json', data)
}

// ─── Download Cube Data ────────────────────────────────────────────
export const downloadCubeData = (data: unknown): Promise<unknown> => {
    const params = new URLSearchParams({ download_data: JSON.stringify(data) })
    return get(`/employers/download_cube_data.json?${params}`)
}

// ─── Version ───────────────────────────────────────────────────────
export const getVersionData = (params: Record<string, string>): Promise<unknown> => {
    return get(`/employers/get_version_data.json?${new URLSearchParams(params)}`)
}

// ═══════════════════════════════════════════════════════════════════
// Una API (via Proxy) — uses x-api-token + x-tenant headers
// ═══════════════════════════════════════════════════════════════════
const UNA_PROXY = '/una_proxy'

export const getUnaModels = (): Promise<unknown> => {
    return unaRequest('GET', `${UNA_PROXY}/models`)
}

export const getUnaDimensions = (modelName: string): Promise<unknown> => {
    return unaRequest('GET', `${UNA_PROXY}/dimensions?model=${encodeURIComponent(modelName)}`)
}

export const getUnaDimensionMembers = (dimensionName: string): Promise<unknown> => {
    return unaRequest('GET', `${UNA_PROXY}/dimension_members/${encodeURIComponent(dimensionName)}`)
}

export const runUnaQuery = (queries: unknown[]): Promise<unknown> => {
    return unaRequest('POST', `${UNA_PROXY}/run_query`, { queries })
}

/**
 * Send data to Una via proxy.
 */
export const sendUnaData = (cells: unknown[]): Promise<unknown> => {
    return unaRequest('POST', `${UNA_PROXY}/send_data`, { cells })
}

/**
 * Send data to Una via the Matrix/UpdateMatrix endpoint (write-back).
 * Uses the same payload format that the Una web app uses:
 * PUT /api/Matrix/UpdateMatrix
 *
 * @param payload - A MatrixWriteRequest-shaped object with model, variables, spaces, etc.
 */
export const updateUnaMatrix = (payload: unknown): Promise<unknown> => {
    return unaRequest('PUT', `${UNA_PROXY}/api/Matrix/UpdateMatrix`, payload)
}

// ─── Una Security (Tenants) ────────────────────────────────────────
export const getMyTenants = (): Promise<unknown> => {
    return unaRequest('GET', `${UNA_PROXY}/security/my-tenants`)
}
