/**
 * Vite Server Plugin — Una API Proxy
 *
 * Replaces the Rails UnaProxyController.
 * Intercepts /una_proxy/* requests during dev and forwards them
 * to the Una API at https://api.dev.unasoft.app/api.
 *
 * Reads env vars from .env file via Vite's loadEnv:
 *   UNA_API_BASE_URL  — Una API base (default: https://api.dev.unasoft.app/api)
 *   UNA_API_TOKEN     — Fallback API token when client doesn't send x-api-token
 *   UNA_DEFAULT_TENANT — Fallback tenant (default: PivotXL)
 */
import type { Plugin, ViteDevServer } from 'vite'
import { loadEnv } from 'vite'

// These are set once when the plugin's config hook runs
let UNA_API_BASE = 'https://api.dev.unasoft.app/api'
let DEFAULT_API_TOKEN = ''
let DEFAULT_TENANT = '' // No hardcoded default — the client must send x-tenant from the authenticated session
let ANTHROPIC_API_KEY = ''

/** Route map: frontend path → Una API path */
const ROUTE_MAP: Record<string, string> = {
    '/una_proxy/models': '/Model/GetModels',
    '/una_proxy/security/my-tenants': '/Security/MyTenants',
}

/** Azure B2C provider config for token exchange */
const B2C_PROVIDERS: Record<string, { clientId: string; authority: string; scope: string }> = {
    google: {
        clientId: '0f3b8ce5-45fc-4c15-9ae6-06080e05d8e2',
        authority: 'https://unasoftdotapp.b2clogin.com/unasoftdotapp.onmicrosoft.com/B2C_1_Google2',
        scope: 'https://unasoftdotapp.onmicrosoft.com/0f3b8ce5-45fc-4c15-9ae6-06080e05d8e2/unaservice openid offline_access',
    },
}

/**
 * Exchange an authorization code for tokens with Azure B2C.
 */
async function exchangeCodeForTokens(
    provider: string,
    code: string,
    codeVerifier: string,
    redirectUri: string,
): Promise<{ status: number; body: string }> {
    const config = B2C_PROVIDERS[provider]
    if (!config) {
        return { status: 400, body: JSON.stringify({ error: `Unknown provider: ${provider}` }) }
    }

    const tokenUrl = `${config.authority}/oauth2/v2.0/token`
    const params = new URLSearchParams({
        grant_type: 'authorization_code',
        client_id: config.clientId,
        code,
        redirect_uri: redirectUri,
        code_verifier: codeVerifier,
        scope: config.scope,
    })

    console.log(`[UnaProxy] Token exchange: POST ${tokenUrl}`)

    try {
        const res = await fetch(tokenUrl, {
            method: 'POST',
            headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
            body: params.toString(),
        })
        const resBody = await res.text()
        console.log(`[UnaProxy] Token exchange response: ${res.status}`)
        return { status: res.status, body: resBody }
    } catch (e: any) {
        console.error(`[UnaProxy] Token exchange error: ${e.message}`)
        return { status: 502, body: JSON.stringify({ error: `Token exchange failed: ${e.message}` }) }
    }
}

/**
 * Read the full request body as a string.
 */
function readBody(req: import('http').IncomingMessage): Promise<string> {
    return new Promise((resolve, reject) => {
        const chunks: Buffer[] = []
        req.on('data', (chunk: Buffer) => chunks.push(chunk))
        req.on('end', () => resolve(Buffer.concat(chunks).toString('utf-8')))
        req.on('error', reject)
    })
}

/**
 * Forward a request to the Una API and pipe the response back.
 */
async function proxyToUna(
    unaPath: string,
    method: string,
    headers: Record<string, string>,
    body: string | null,
    skipDefaultTenant = false,
    skipApiToken = false,
): Promise<{ status: number; headers: Record<string, string>; body: string }> {
    const url = `${UNA_API_BASE}${unaPath}`

    const fetchHeaders: Record<string, string> = {
        'Content-Type': 'application/json',
        Accept: 'application/json',
    }

    // Forward auth headers
    // x-api-token: forward from client, or inject fallback UNA_API_TOKEN.
    // skipApiToken is used ONLY for /Security/MyTenants.
    //
    // IMPORTANT: The Una API prioritises x-api-token over Authorization for
    // identity. When a user logs in via Microsoft (Bearer token), they won't
    // have an x-api-token. Injecting the fallback UNA_API_TOKEN would override
    // their real identity, causing 401 errors for tenants the fallback token
    // can't access. So we only inject the fallback when no Authorization header
    // is present either.
    if (headers['x-api-token']) {
        fetchHeaders['x-api-token'] = headers['x-api-token']
    } else if (DEFAULT_API_TOKEN && !skipApiToken && !headers['authorization']) {
        fetchHeaders['x-api-token'] = DEFAULT_API_TOKEN
    }

    if (headers['x-tenant'] || headers['tenant']) {
        fetchHeaders['tenant'] = headers['x-tenant'] || headers['tenant']
    } else if (!skipDefaultTenant) {
        // Only inject the default tenant when skipDefaultTenant is false.
        // For endpoints like /Security/MyTenants, injecting a default tenant scopes
        // the response to that tenant only — users from other tenants won't be found.
        fetchHeaders['tenant'] = DEFAULT_TENANT
    }

    if (headers['authorization']) {
        fetchHeaders['Authorization'] = headers['authorization']
    }

    const fetchOpts: RequestInit = {
        method: method.toUpperCase(),
        headers: fetchHeaders,
    }

    if (body && ['POST', 'PUT', 'PATCH'].includes(method.toUpperCase())) {
        fetchOpts.body = body
    }

    console.log(`[UnaProxy] ${method.toUpperCase()} ${url}`)

    try {
        const res = await fetch(url, fetchOpts)
        const resBody = await res.text()

        const resHeaders: Record<string, string> = {
            'Content-Type': res.headers.get('content-type') || 'application/json',
        }

        // Match Rails behavior: return {} when body is empty
        const safeBody = resBody && resBody.trim() ? resBody : '{}'

        return { status: res.status, headers: resHeaders, body: safeBody }
    } catch (e: any) {
        console.error(`[UnaProxy] Error: ${e.message}`)
        return {
            status: 502,
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ error: `Failed to connect to Una API: ${e.message}` }),
        }
    }
}

/**
 * Vite plugin that adds the Una API proxy middleware.
 */
export function unaProxyPlugin(): Plugin {
    return {
        name: 'una-proxy',
        config(_config, { mode }) {
            // Load ALL env vars from .env (not just VITE_ prefixed ones)
            const env = loadEnv(mode, process.cwd(), '')
            UNA_API_BASE = env.UNA_API_BASE_URL || UNA_API_BASE
            DEFAULT_API_TOKEN = env.UNA_API_TOKEN || DEFAULT_API_TOKEN
            DEFAULT_TENANT = env.UNA_DEFAULT_TENANT || DEFAULT_TENANT
            ANTHROPIC_API_KEY = env.ANTHROPIC_API_KEY || ''
            console.log(`[UnaProxy] API Base: ${UNA_API_BASE}`)
            console.log(`[UnaProxy] Default Tenant: ${DEFAULT_TENANT}`)
            console.log(`[UnaProxy] Anthropic key: ${ANTHROPIC_API_KEY ? ANTHROPIC_API_KEY.substring(0, 10) + '...' : '(not set)'}`)
            console.log(`[UnaProxy] API Token: ${DEFAULT_API_TOKEN ? DEFAULT_API_TOKEN.substring(0, 8) + '...' : '(not set)'}`)
        },
        configureServer(server: ViteDevServer) {
            server.middlewares.use(async (req, res, next) => {
                const url = req.url || ''
                const method = (req.method || 'GET').toUpperCase()

                // Only handle /una_proxy/* routes
                if (!url.startsWith('/una_proxy/')) {
                    return next()
                }

                // Parse URL without query string for route matching
                const [pathname, queryString] = url.split('?')
                const headers = req.headers as Record<string, string>

                let unaPath: string | null = null

                // ─── /una_proxy/security/my-tenants ────────────────────────
                // Must NOT send a default tenant header — MyTenants must return
                // ALL tenants for the authenticated user, across all Una workspaces.
                // Injecting 'tenant: PivotXL' causes Microsoft native tokens to only
                // return tenants scoped to PivotXL, breaking multi-tenant users.
                if (pathname === '/una_proxy/security/my-tenants') {
                    const result = await proxyToUna('/Security/MyTenants', method, headers, null, true, true)
                    res.writeHead(result.status, result.headers)
                    res.end(result.body)
                    return
                }
                // ─── Static route map ──────────────────────────────────────
                if (ROUTE_MAP[pathname]) {
                    unaPath = ROUTE_MAP[pathname]
                    if (queryString) unaPath += `?${queryString}`
                }
                // ─── /una_proxy/dimensions?model=X ─────────────────────────
                else if (pathname === '/una_proxy/dimensions') {
                    unaPath = `/Meta/GetDimensions`
                    if (queryString) unaPath += `?${queryString}`
                }
                // ─── /una_proxy/dimension_members/:dimension ───────────────
                else if (pathname.startsWith('/una_proxy/dimension_members/')) {
                    const dimension = decodeURIComponent(pathname.replace('/una_proxy/dimension_members/', ''))
                    unaPath = `/Meta/GetDimensionMembers/${encodeURIComponent(dimension)}`
                    if (queryString) unaPath += `?${queryString}`
                }
                // ─── /una_proxy/measures/:model ────────────────────────────
                else if (pathname.startsWith('/una_proxy/measures/')) {
                    const model = decodeURIComponent(pathname.replace('/una_proxy/measures/', ''))
                    unaPath = `/Meta/GetMeasures/${encodeURIComponent(model)}`
                    if (queryString) unaPath += `?${queryString}`
                }
                // ─── /una_proxy/run_query (POST) ───────────────────────────
                else if (pathname === '/una_proxy/run_query') {
                    const body = await readBody(req)
                    let bodyJson: any = {}
                    try { bodyJson = JSON.parse(body) } catch { /* empty */ }

                    // Single query format (model + requestType at top level)
                    if (bodyJson.model && bodyJson.requestType !== undefined) {
                        const { _cellAddress, ...queryParams } = bodyJson
                        const result = await proxyToUna('/Query/RunModelQuery', 'PUT', headers, JSON.stringify(queryParams))
                        res.writeHead(result.status, result.headers)
                        res.end(result.body)
                        return
                    }

                    // Batch queries format
                    if (bodyJson.queries && Array.isArray(bodyJson.queries)) {
                        const results: any[] = []
                        for (let i = 0; i < bodyJson.queries.length; i++) {
                            const query = { ...bodyJson.queries[i] }
                            delete query._cellAddress
                            const modelName = query.model
                            if (!modelName) {
                                results.push({ index: i, error: 'Model name is required' })
                                continue
                            }
                            console.log(`[UnaProxy] Running batch query ${i + 1}/${bodyJson.queries.length} for model '${modelName}'`)
                            const response = await proxyToUna('/Query/RunModelQuery', 'PUT', headers, JSON.stringify(query))
                            let data: any
                            try { data = JSON.parse(response.body) } catch { data = response.body }
                            results.push({ index: i, model: modelName, status: response.status, data })
                        }
                        res.writeHead(200, { 'Content-Type': 'application/json' })
                        res.end(JSON.stringify({ results }))
                        return
                    }

                    res.writeHead(400, { 'Content-Type': 'application/json' })
                    res.end(JSON.stringify({ error: "Invalid query format. Provide full Una query or 'queries' array." }))
                    return
                }
                // ─── /una_proxy/send_data (POST) ───────────────────────────
                else if (pathname === '/una_proxy/send_data') {
                    const body = await readBody(req)
                    let bodyJson: any = {}
                    try { bodyJson = JSON.parse(body) } catch { /* empty */ }

                    if (!bodyJson.cells || !Array.isArray(bodyJson.cells)) {
                        res.writeHead(400, { 'Content-Type': 'application/json' })
                        res.end(JSON.stringify({ error: 'No cells data provided' }))
                        return
                    }

                    // Group cells by model
                    const cellsByModel: Record<string, any[]> = {}
                    for (const cell of bodyJson.cells) {
                        const model = cell.model || ''
                        if (!cellsByModel[model]) cellsByModel[model] = []
                        cellsByModel[model].push(cell)
                    }

                    const results: { success: any[]; errors: any[] } = { success: [], errors: [] }

                    for (const [modelName, modelCells] of Object.entries(cellsByModel)) {
                        if (!modelName) continue
                        const dataItems = modelCells.map(c => ({
                            dimensions: c.dimensions,
                            value: c.value,
                        }))
                        const requestBody = { model: modelName, data: dataItems }
                        const response = await proxyToUna('/Data/Write', 'POST', headers, JSON.stringify(requestBody))
                        if (response.status >= 200 && response.status < 300) {
                            results.success.push({ model: modelName, count: dataItems.length })
                        } else {
                            let errBody: any
                            try { errBody = JSON.parse(response.body) } catch { errBody = response.body }
                            results.errors.push({ model: modelName, error: errBody, status: response.status })
                        }
                    }

                    const statusCode = results.errors.length === 0 ? 200 : 207
                    res.writeHead(statusCode, { 'Content-Type': 'application/json' })
                    res.end(JSON.stringify({
                        success: results.errors.length === 0,
                        results: results.success,
                        ...(results.errors.length > 0 ? { errors: results.errors } : {}),
                    }))
                    return
                }
                // ─── /una_proxy/auth/exchange (POST) ──────────────────────
                else if (pathname === '/una_proxy/auth/exchange') {
                    const body = await readBody(req)
                    let bodyJson: any = {}
                    try { bodyJson = JSON.parse(body) } catch { /* empty */ }

                    const { code, codeVerifier, provider: authProvider } = bodyJson
                    if (!code || !authProvider) {
                        res.writeHead(400, { 'Content-Type': 'application/json' })
                        res.end(JSON.stringify({ error: 'Missing required fields: code, provider' }))
                        return
                    }

                    // Derive redirect_uri from the Origin/Referer header
                    const origin = (headers['origin'] || headers['referer'] || '').replace(/\/$/, '')
                    const redirectUri = (origin ? origin.split('?')[0].replace(/\/[^/]*$/, '') : '') + '/una/oauth/callback'

                    const result = await exchangeCodeForTokens(authProvider, code, codeVerifier || '', redirectUri)
                    res.writeHead(result.status, { 'Content-Type': 'application/json' })
                    res.end(result.body)
                    return
                }
                // ─── /una_proxy/ai/chat (POST) — Claude API proxy ────────
                else if (pathname === '/una_proxy/ai/chat' && method === 'POST') {
                    const body = await readBody(req)
                    let bodyJson: any = {}
                    try { bodyJson = JSON.parse(body) } catch { /* empty */ }

                    if (!ANTHROPIC_API_KEY) {
                        res.writeHead(500, { 'Content-Type': 'application/json' })
                        res.end(JSON.stringify({ error: 'ANTHROPIC_API_KEY not configured in .env' }))
                        return
                    }

                    const { system, message } = bodyJson
                    if (!message) {
                        res.writeHead(400, { 'Content-Type': 'application/json' })
                        res.end(JSON.stringify({ error: 'Missing "message" in request body' }))
                        return
                    }

                    console.log(`[UnaProxy] Claude AI chat: ${message.substring(0, 80)}...`)

                    try {
                        const claudeRes = await fetch('https://api.anthropic.com/v1/messages', {
                            method: 'POST',
                            headers: {
                                'Content-Type': 'application/json',
                                'x-api-key': ANTHROPIC_API_KEY,
                                'anthropic-version': '2023-06-01',
                            },
                            body: JSON.stringify({
                                model: 'claude-sonnet-4-20250514',
                                max_tokens: 4096,
                                system: system || 'You are a helpful assistant.',
                                messages: [{ role: 'user', content: message }],
                            }),
                        })

                        const claudeBody = await claudeRes.text()
                        if (!claudeRes.ok) {
                            console.error(`[UnaProxy] Claude API error: ${claudeRes.status}`, claudeBody)
                            res.writeHead(claudeRes.status, { 'Content-Type': 'application/json' })
                            res.end(claudeBody)
                            return
                        }

                        const claudeData = JSON.parse(claudeBody)
                        const content = claudeData.content?.[0]?.text || ''
                        res.writeHead(200, { 'Content-Type': 'application/json' })
                        res.end(JSON.stringify({ content }))
                        return
                    } catch (e: any) {
                        console.error(`[UnaProxy] Claude API error:`, e.message)
                        res.writeHead(502, { 'Content-Type': 'application/json' })
                        res.end(JSON.stringify({ error: `Claude API failed: ${e.message}` }))
                        return
                    }
                }
                // ─── /una_proxy/api/* (catch-all for NSwag client) ─────────
                else if (pathname.startsWith('/una_proxy/api/')) {
                    const apiPath = pathname.replace('/una_proxy/api', '')
                    unaPath = apiPath
                    if (queryString) unaPath += `?${queryString}`
                }
                // ─── Unknown route ─────────────────────────────────────────
                else {
                    res.writeHead(404, { 'Content-Type': 'application/json' })
                    res.end(JSON.stringify({ error: `Unknown proxy route: ${pathname}` }))
                    return
                }

                // ─── Simple proxy (GET / POST / PUT / PATCH / DELETE) ──────
                if (unaPath) {
                    const body = ['POST', 'PUT', 'PATCH'].includes(method) ? await readBody(req) : null
                    const result = await proxyToUna(unaPath, method, headers, body)
                    res.writeHead(result.status, result.headers)
                    res.end(result.body)
                    return
                }

                next()
            })

            // ─── SPA Fallback Routes ─────────────────────────────────────
            // Serve query_editor.html for /una/query-editor
            // Serve index.html for all other /una/* routes
            server.middlewares.use((req, _res, next) => {
                const url = req.url || ''
                if (url.startsWith('/una/query-editor')) {
                    req.url = '/query_editor.html'
                } else if (url.startsWith('/una/auth-dialog')) {
                    req.url = '/auth_dialog.html'
                } else if (url.startsWith('/una/msal-dialog')) {
                    req.url = '/msal_dialog.html'
                } else if (url.startsWith('/una/oauth/callback')) {
                    req.url = '/oauth_callback.html'
                } else if (url.startsWith('/una/')) {
                    req.url = '/index.html'
                } else if (url === '/una') {
                    req.url = '/index.html'
                }
                next()
            })
        },
    }
}
