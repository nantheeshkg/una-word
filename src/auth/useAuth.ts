/**
 * useAuth — composable for MSAL-based authentication.
 *
 * Supports:
 *  - Microsoft Azure AD login (organizations)
 *  - Google login (via Azure B2C)
 *  - API token login (x-api-token query param)
 *  - Silent token acquisition & refresh
 *  - Multi-tenant support
 */
import { reactive, computed, type ComputedRef } from 'vue'
import { PublicClientApplication, type AuthenticationResult, type AccountInfo, type Configuration } from '@azure/msal-browser'
import IdentityProvider, { type IdentityProviderType } from './identityProviders'
import { getConfig, getTokenFromAuthResult, LOGIN_URL, DIALOG_LOGIN_URL, DEFAULT_TENANT, setLogRocketUser } from './constants'
import { Session } from './models'
import { identityProvider, lastAccount, lastTenant, lastSession } from './localStorage'

const PUBLIC_ROUTES = ['/', '/una', '/una/oauth/callback', '/vue_app']

interface Tenant {
    tenant: string
    [key: string]: unknown
}

interface AuthState {
    isLoaded: boolean
    isAuthenticated: boolean
    msalClient: PublicClientApplication | undefined
    msalConfig: { config: Configuration; extra: Record<string, unknown> } | undefined
    intendedRoute: string | undefined
    session: Session | undefined
    tenants: Tenant[]
    accounts: AccountInfo[]
    provider: string | undefined
    pendingTenantSelection: boolean
    pendingSession: Session | undefined
}

interface TenantValidationResult {
    success: boolean
    error?: string
    needsTenantSelection?: boolean
}

interface IntendedRoute {
    path: string
    query: Record<string, string>
    hash: string
}

interface UrlParams {
    apiToken: string | null
    impersonate: string | null
    tenantName: string
}

// ─── Singleton reactive auth state ─────────────────────────────────
const state = reactive<AuthState>({
    isLoaded: false,
    isAuthenticated: false,
    msalClient: undefined,
    msalConfig: undefined,
    intendedRoute: undefined,
    session: undefined,
    tenants: [],
    accounts: [],
    provider: undefined,
    pendingTenantSelection: false,
    pendingSession: undefined,
})

// ─── Computed helpers ──────────────────────────────────────────────
const userName: ComputedRef<string> = computed(() => {
    return (state.session?.userDetails?.name as string) || state.session?.account?.name || ''
})
const userEmail: ComputedRef<string> = computed(() => {
    return state.session?.account?.username || ''
})
const currentTenant: ComputedRef<string> = computed(() => {
    return state.session?.tenant || ''
})
const isValid: ComputedRef<boolean> = computed(() => {
    return state.session?.isValid() || false
})

// ─── Session Persistence (survives page reload in Office add-in) ──
/**
 * Persist the current session to localStorage so it survives page reloads.
 * Called whenever the session is created or refreshed.
 */
const persistSession = (): void => {
    if (!state.session) return
    try {
        const data = {
            accessToken: state.session.accessToken,
            accessTokenExpiresOn: state.session.accessTokenExpiresOn?.toISOString(),
            tenant: state.session.tenant,
            account: state.session.account ? {
                username: state.session.account.username,
                name: state.session.account.name,
                tenantId: state.session.account.tenantId,
                homeAccountId: state.session.account.homeAccountId,
                localAccountId: state.session.account.localAccountId,
                environment: state.session.account.environment,
            } : undefined,
        }
        lastSession.set(JSON.stringify(data))
        console.info('[auth] Session persisted to localStorage')
    } catch (e) {
        console.warn('[auth] Failed to persist session:', e)
    }
}

/**
 * Restore a persisted session from localStorage.
 * Returns true if a valid session was restored.
 */
const restoreSession = (): boolean => {
    try {
        const raw = lastSession.get()
        if (!raw) return false

        const data = JSON.parse(raw) as Record<string, unknown>
        if (!data.accessToken || !data.accessTokenExpiresOn) return false

        const expiresOn = new Date(data.accessTokenExpiresOn as string)
        if (expiresOn.getTime() <= Date.now()) {
            console.info('[auth] Persisted session expired — discarding')
            lastSession.set(undefined)
            return false
        }

        const session = new Session()
        session.accessToken = data.accessToken as string
        session.accessTokenExpiresOn = expiresOn
        session.tenant = (data.tenant as string) || undefined
        if (data.account) {
            session.account = data.account as AccountInfo
        }

        state.session = session
        state.isAuthenticated = true
        state.isLoaded = true
        console.info('[auth] ✅ Session restored from localStorage, expires:', expiresOn.toISOString())
        return true
    } catch (e) {
        console.warn('[auth] Failed to restore session:', e)
        lastSession.set(undefined)
        return false
    }
}

// =====================
// Authentication Actions
// =====================

/**
 * Initialize the auth system — check for persisted IDP or URL params.
 */
const initialize = async (): Promise<void> => {
    console.info('[auth] Initializing')
    setIntendedRoute(window.location.href)
    console.info(`[auth] Intended route: ${state.intendedRoute}`)

    const idp = identityProvider.get()
    if (idp) {
        console.info(`[auth] Initializing with Identity Provider "${idp}"`)
        await setIdentityProvider(idp)
    } else {
        console.info('[auth] No Identity Provider set')
        const { apiToken, impersonate, tenantName } = checkUrlParams(window.location.href)
        if (apiToken) await handleApiTokenLogin(apiToken, impersonate, tenantName)
    }
    state.isLoaded = true
}

/**
 * Set and configure the MSAL identity provider.
 */
const setIdentityProvider = async (idp: string, forceRefresh = false): Promise<string | undefined> => {
    console.info(`[auth] Setting Identity Provider "${idp}"`)
    state.msalConfig = getConfig(idp)
    const msalClient = new PublicClientApplication(state.msalConfig.config)
    await msalClient.initialize()
    state.msalClient = msalClient
    const accounts = state.msalClient.getAllAccounts()
    state.accounts = accounts
    state.provider = idp

    // Handle redirect (returning from Microsoft/Google login)
    try {
        console.log('[auth] Calling handleRedirectPromise()...')
        const authenticationResult = await state.msalClient.handleRedirectPromise()
        if (authenticationResult) {
            console.info('[auth] ═══ REDIRECT RESULT ═══')
            console.info('[auth] Redirect handled successfully')
            console.info('[auth] Account:', authenticationResult.account?.username)
            console.info('[auth] TenantId:', authenticationResult.account?.tenantId)
            console.info('[auth] Access Token (first 20):', authenticationResult.accessToken ? authenticationResult.accessToken.substring(0, 20) + '...' : 'null')
            console.info('[auth] State:', authenticationResult.state)
            console.info('[auth] ═══════════════════════')
            state.intendedRoute = authenticationResult.state || undefined
            lastAccount.set(authenticationResult.account?.homeAccountId)
            return getToken(authenticationResult.account || undefined, false)
        } else {
            console.log('[auth] handleRedirectPromise() returned null (no pending redirect)')
            console.log('[auth] MSAL cached accounts:', accounts.length)
        }
    } catch (e) {
        console.warn('[auth] Redirect handling failed:', e)
        // Continue
    }

    const tempAccount = !forceRefresh
        ? (accounts.find((a) => a.homeAccountId === lastAccount.get()) || accounts[0])
        : undefined
    const token = await getToken(tempAccount, forceRefresh)
    state.isLoaded = true
    return token
}

/**
 * Reset the identity provider — clear MSAL client and deauthenticate.
 */
const resetIdentityProvider = async (): Promise<void> => {
    identityProvider.set(undefined)
    state.msalClient = undefined
    state.msalConfig = undefined
    deauthenticate()
}

/**
 * Trigger MSAL redirect login.
 */
const msalLogin = async (tempAccount: AccountInfo | undefined): Promise<undefined> => {
    console.info('[auth] MSAL Login')
    if (!state.msalClient) {
        console.error('[auth] MSAL Client not initialized')
        return undefined
    }

    const accounts = state.msalClient.getAllAccounts()
    state.accounts = accounts

    const extra = state.msalConfig?.extra as Record<string, unknown> | undefined
    const loginProps = {
        scopes: (extra?.scopes as string[]) || [],
        extraScopesToConsent: (extra?.extraScopesToConsent as string[]) || [],
        prompt: 'select_account' as const,
        loginHint: tempAccount?.username,
        redirectUri: LOGIN_URL,
        state: state.intendedRoute ?? undefined,
    }

    try {
        await state.msalClient.loginRedirect(loginProps)
    } catch (ex) {
        identityProvider.set(undefined)
        console.error(`[auth] MSAL loginRedirect error: ${(ex as Error).message}`)
        deauthenticate()
        resetIdentityProvider()
        return undefined
    }
}

/**
 * Parse URL query params for auth tokens and tenant info.
 * Returns tenantName = URL param || lastTenant || DEFAULT_TENANT (for silent re-auth paths).
 */
const checkUrlParams = (url: string): UrlParams => {
    const urlObj = new URL(url)
    const urlParams = new URLSearchParams(urlObj.search)
    const tenantName = urlParams.get('tenant') || lastTenant.get() || DEFAULT_TENANT
    const apiToken = urlParams.get('xapitoken')
    const impersonate = urlParams.get('impersonate')
    return { apiToken, impersonate, tenantName }
}

/**
 * Read ONLY the explicit ?tenant= URL query parameter.
 * Returns undefined when not present — used in fresh-login paths so that
 * multi-tenant users always see the tenant picker instead of getting auto-
 * routed to their last-used tenant.
 */
const getExplicitUrlTenant = (): string | undefined => {
    const urlParams = new URLSearchParams(new URL(window.location.href).search)
    return urlParams.get('tenant') || undefined
}

/**
 * Get an access token — handles API tokens, silent acquisition, and login redirect.
 */
const getToken = async (tempAccount: AccountInfo | undefined = undefined, forceRefresh = false): Promise<string | undefined> => {
    const { apiToken, impersonate, tenantName } = checkUrlParams(window.location.href)

    // Use API token if provided in URL params
    if (apiToken) return await handleApiTokenLogin(apiToken, impersonate, tenantName)

    // Trigger login if force refresh is true and no account
    if (forceRefresh && !tempAccount) return await msalLogin(tempAccount)

    // Return existing session token if valid
    if (!forceRefresh && state.session?.isValid()) {
        console.log('==================================[auth][DEBUG] getToken: session valid, tenant:', state.session.tenant, 'tenants#:', state.tenants.length, 'lastTenant:', lastTenant.get())
        // Ensure tenant is loaded (may be missing after ribbon-triggered re-init).
        // Use loadAndSetTenant (not loadAndValidateTenant) to avoid triggering
        // the multi-tenant picker — the tenant is already known from the session.
        if (!state.session.tenant || state.tenants.length === 0) {
            const knownTenant = state.session.tenant || lastTenant.get()
            console.log('=!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!![auth][DEBUG] getToken: loading tenant:', knownTenant)
            if (knownTenant) {
                await loadAndSetTenant(knownTenant)
            }
        }
        return state.session.accessToken
    }

    // Token expired or missing — try to refresh silently.
    // IMPORTANT: Don't auto-logout here. The user may be actively working.
    // Instead, attempt silent refresh and fall back to the existing token.
    if (!state.msalClient) return await handleNoMsalClient()

    // Try to get token silently
    return await trySilentToken(tempAccount, tenantName)
}

/**
 * Handle login via x-api-token query parameter.
 */
const handleApiTokenLogin = async (apiToken: string, impersonate: string | null, tenantName: string): Promise<undefined> => {
    console.info('[auth] Using x-api-token from query params')
    state.session = new Session()
    state.session.xApiToken = apiToken
    if (impersonate) state.session.impersonate = impersonate
    state.isAuthenticated = true

    // Validate tenant access
    const tenantResult = await loadAndValidateTenant(tenantName)
    if (!tenantResult.success) {
        console.error('[auth] API token login rejected — no tenants:', tenantResult.error)
        deauthenticate()
        return undefined
    }
    return undefined
}

/**
 * Handle case where MSAL client is not initialized.
 *
 * IMPORTANT: Do NOT auto-logout here. The user may be actively working in the
 * add-in with a token that just expired. The Una API may still accept the token
 * for a brief grace period, and even if it doesn't, a 401 from the API is a
 * better UX than silently ripping the user out of their session while they're
 * typing. Instead, return the existing (expired) token and let the API layer
 * handle 401 retries.
 */
const handleNoMsalClient = async (): Promise<string | undefined> => {
    console.info('[auth] MSAL Client not initialized — returning existing token (if any)')
    if (state.session?.accessToken) {
        console.info('[auth] Returning expired token as fallback (user is active, avoiding logout)')
        return state.session.accessToken
    }
    // No session at all — user never logged in
    console.info('[auth] No session exists — user needs to log in')
    return undefined
}

/**
 * Try to acquire token silently.
 */
const trySilentToken = async (tempAccount: AccountInfo | undefined, tenantName: string): Promise<string | undefined> => {
    try {
        console.info('[auth] Trying to get token silently')
        if (!state.msalClient) return handleNoMsalClient()

        const extra = state.msalConfig?.extra as Record<string, unknown> | undefined
        const scopes = (extra?.scopes as string[]) || []
        const authResult = await state.msalClient.acquireTokenSilent({
            account: tempAccount,
            scopes,
        })
        const token = getTokenFromAuthResult(authResult)
        if (token) {
            console.info('[auth] Successfully acquired token silently')
            setSession(authResult)
            scheduleTokenRefresh()              // ← schedule next refresh
            console.log('[auth][DEBUG] trySilentToken SUCCESS, tenantName:', tenantName, 'lastTenant:', lastTenant.get(), 'session.tenant:', state.session?.tenant)

            // Silent token acquisition = re-authentication (not first login).
            // Use loadAndSetTenant to auto-pick the tenant without showing the
            // multi-tenant picker. The tenant is already known from lastTenant.
            const knownTenant = lastTenant.get() || tenantName
            if (knownTenant && knownTenant !== DEFAULT_TENANT) {
                await loadAndSetTenant(knownTenant)
            } else {
                // No known tenant — fall back to full validation (may show picker)
                const tenantResult = await loadAndValidateTenant(tenantName)
                if (!tenantResult.success) {
                    console.error('[auth] Tenant validation failed after silent token:', tenantResult.error)
                    deauthenticate()
                    return undefined
                }
                if (tenantResult.needsTenantSelection) {
                    state.pendingSession = state.session
                    state.isAuthenticated = false
                    state.isLoaded = true
                    console.info('[auth] trySilentToken: multiple tenants — awaiting tenant selection')
                    return undefined
                }
            }
            return token
        }
    } catch (e) {
        console.info('[auth] Failed to get token silently:', (e as Error).message)
        // IMPORTANT: Do NOT trigger msalLogin() / loginRedirect() inside an Office add-in.
        // Office.js task panes run in an iframe — navigating the frame to Azure AD's login
        // page destroys the Office.js bridge and shows "Could not communicate with add-in".
        // Instead, return the existing (expired) token and let the API layer handle 401s.
        const isInOffice = typeof Office !== 'undefined' && !!Office.context
        if (isInOffice) {
            console.info('[auth] Inside Office add-in — avoiding redirect login (would break task pane)')
            if (state.session?.accessToken) {
                console.info('[auth][DEBUG] trySilentToken CATCH: fallback, session.tenant:', state.session.tenant, 'lastTenant:', lastTenant.get())
                // Ensure tenant is set so API calls use the correct x-tenant header.
                // Use loadAndSetTenant (not loadAndValidateTenant) to avoid
                // triggering the multi-tenant picker on session restore.
                if (!state.session.tenant || state.tenants.length === 0) {
                    const fallbackTenant = lastTenant.get() || state.session.tenant
                    if (fallbackTenant) {
                        await loadAndSetTenant(fallbackTenant)
                    }
                }
                return state.session.accessToken
            }
            // No in-memory session — try restoring from localStorage
            if (restoreSession()) {
                console.info('[auth] Restored persisted session after silent token failure')
                const restoredTenant = state.session?.tenant
                if (restoredTenant) {
                    // Session has a tenant — auto-pick it (user selected it previously)
                    await loadAndSetTenant(restoredTenant)
                    scheduleTokenRefresh()
                    return state.session?.accessToken
                }
                // Session was persisted before tenant was selected — re-validate
                const tenantResult = await loadAndValidateTenant(lastTenant.get() || undefined)
                if (!tenantResult.success) {
                    deauthenticate()
                    return undefined
                }
                if (tenantResult.needsTenantSelection) {
                    state.pendingSession = state.session
                    state.isAuthenticated = false
                    state.isLoaded = true
                    console.info('[auth] Restored session needs tenant selection')
                    return undefined
                }
                scheduleTokenRefresh()
                return state.session?.accessToken
            }
            return undefined
        }

        // Browser-only (not Office): redirect to login if on a protected route
        const intendedRoute = state.intendedRoute ? parseIntendedRoute(state.intendedRoute) : undefined
        const intendedRoutePathname = intendedRoute?.path
        if (intendedRoutePathname && !PUBLIC_ROUTES.includes(intendedRoutePathname)) {
            return await msalLogin(tempAccount)
        }
    }
    return undefined
}

// =====================
// Tenant Management
// =====================

/**
 * Load user's tenants from the Una API and set the current tenant.
 */
const loadAndSetTenant = async (tenantName: string | undefined): Promise<void> => {
    try {
        // Build headers WITHOUT x-tenant — /my-tenants must return ALL tenants for
        // the authenticated user. Sending x-tenant would filter the response.
        const headers: Record<string, string> = { 'Content-Type': 'application/json' }
        if (state.session?.accessToken) headers['Authorization'] = `Bearer ${state.session.accessToken}`
        if (state.session?.xApiToken) headers['x-api-token'] = state.session.xApiToken

        // Fetch tenants from Una API via our proxy
        const res = await fetch('/una_proxy/security/my-tenants', {
            headers,
        })
        if (res.ok) {
            state.tenants = await res.json() as Tenant[]
        } else {
            state.tenants = []
        }
        setTenant(tenantName)
    } catch (e) {
        console.warn('[auth] Failed to load tenants:', e)
        setTenant(undefined)
    }
}

/**
 * Load user's tenants and VALIDATE that at least one exists.
 * Returns { success: true } if the user has tenants, or
 * { success: false, error: '...' } if not (login should be rejected).
 */
const loadAndValidateTenant = async (tenantName: string | undefined): Promise<TenantValidationResult> => {
    try {
        // Build headers WITHOUT x-tenant — /my-tenants must return ALL tenants for
        // the authenticated user. Sending an old x-tenant would filter the response
        // and could cause the new tenant to appear "missing" after changeTenant.
        const headers: Record<string, string> = { 'Content-Type': 'application/json' }
        if (state.session?.accessToken) headers['Authorization'] = `Bearer ${state.session.accessToken}`
        if (state.session?.xApiToken) headers['x-api-token'] = state.session.xApiToken

        const res = await fetch('/una_proxy/security/my-tenants', { headers })
        if (res.ok) {
            state.tenants = await res.json() as Tenant[]
        } else {
            console.warn('[auth] Tenant API returned status:', res.status)
            state.tenants = []
        }
    } catch (e) {
        console.warn('[auth] Failed to load tenants:', e)
        state.tenants = []
    }

    // ── Validate: user MUST have at least one tenant ──────────
    if (!state.tenants || state.tenants.length === 0) {
        console.error('[auth] User has no tenants — login rejected')
        return {
            success: false,
            error: 'No tenant found for your account. Please contact your administrator to get access to a tenant.',
        }
    }

    console.info(`[auth] User has ${state.tenants.length} tenant(s):`, state.tenants.map(t => t.tenant))

    // ── Multiple tenants → ask user to choose ─────────────────
    if (state.tenants.length > 1) {
        // Check if the requested tenant name is in the list — if so, use it directly
        const requestedTenant = tenantName && state.tenants.find(t => t.tenant === tenantName)
        if (requestedTenant) {
            console.info('[auth] Requested tenant found in list — auto-selecting:', tenantName)
            setTenant(tenantName)
            return { success: true }
        }
        // Otherwise defer to the UI selection step
        console.info('[auth] Multiple tenants — deferring to UI selection')
        state.pendingTenantSelection = true
        return { success: true, needsTenantSelection: true }
    }

    // Single tenant — auto-select
    setTenant(tenantName || state.tenants[0]?.tenant)
    return { success: true }
}


/**
 * Set the current tenant.
 */
const setTenant = (tenantName: string | undefined): void => {
    let newTenantName = tenantName
    if (!state.session) return

    if (tenantName && !state.tenants.find((t) => t.tenant === tenantName)) {
        console.warn(`[auth] Tenant "${tenantName}" not found in the list of tenants`)
        newTenantName = undefined
    }

    if (newTenantName) lastTenant.set(newTenantName)

    state.session = Object.assign(Object.create(Object.getPrototypeOf(state.session)), state.session, {
        tenant: newTenantName,
    })
}

/**
 * Switch the active tenant in-place — NO page reload.
 * Updates the session tenant immediately and persists it to localStorage.
 * The caller (App.vue) is responsible for refreshing API data via loadPostLoginData().
 */
const changeTenant = (tenantName: string): void => {
    console.info('[auth] Switching tenant to:', tenantName)
    lastTenant.set(tenantName)
    setTenant(tenantName)
}

// =====================
// Login / Logout
// =====================

/**
 * Login with a specific account and tenant.
 */
const login = async (account: AccountInfo, tenant: string): Promise<string | undefined> => {
    if (!state.msalClient) {
        console.error('[auth] MSAL Client not initialized')
        return undefined
    }
    setTenant(tenant)
    const token = await getToken(account)
    if (token) {
        console.info('[auth] Successfully logged in with existing session')
        return token
    }
    return await msalLogin(account)
}

/**
 * Login with a specific identity provider using Office.js dialog + backend code exchange.
 *
 * This is the recommended Office add-in auth pattern:
 *   1. Opens an Office dialog via displayDialogAsync
 *   2. Dialog loads /una/auth-dialog → redirects to Azure AD / Google login
 *   3. User signs in → Azure AD redirects to /una/oauth/callback?code=...
 *   4. Callback page extracts the auth code and sends it via messageParent()
 *   5. This handler receives the code
 *   6. Sends the code to our Rails backend (POST /una_proxy/auth/exchange)
 *   7. Rails backend exchanges code for tokens using the PKCE code_verifier
 *      stored in the Rails session (no client-side state needed!)
 *   8. Tokens are returned to the task pane and session is built
 *
 * No MSAL in the dialog. No localStorage/cookie dependency across windows.
 * The token exchange happens entirely server-side.
 */
const loginWithProvider = async (idp: string): Promise<string | undefined> => {
    console.log('[auth] ═══ loginWithProvider ═══')
    console.log('[auth] Provider:', idp)
    identityProvider.set(idp)
    
    // Microsoft app registration is a SPA client. Its auth code must be redeemed
    // client-side (CORS) via MSAL, not via backend token endpoint.
    // So Microsoft uses loginPopup() in the task pane.
    if (idp === IdentityProvider.microsoft || idp === 'microsoft') {
        return loginWithMsalPopup(idp)
    }

    // Check if Office.js is available (we're inside Excel)
    if (typeof Office === 'undefined' || !Office.context || !Office.context.ui) {
        console.warn('[auth] Office.js not available — falling back to MSAL redirect')
        return setIdentityProvider(idp, true)
    }

    // Open the Office dialog and wait for the auth code
    const authResult2 = await openAuthDialog(idp)
    if (!authResult2) {
        console.log('[auth] Dialog was closed without completing auth')
        return undefined
    }

    const { code: authCode, codeVerifier } = authResult2
    console.log('[auth] Auth code received, exchanging via backend...')

    // Exchange the code for tokens via our Rails backend
    const tokenResponse = await fetch('/una_proxy/auth/exchange', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ code: authCode, codeVerifier: codeVerifier || '', provider: idp }),
    })

    if (!tokenResponse.ok) {
        const err = await tokenResponse.json().catch(() => ({})) as Record<string, string>
        console.error('[auth] Token exchange failed:', err)
        throw new Error(err.error_description || err.error || 'Token exchange failed')
    }

    const tokens = await tokenResponse.json() as Record<string, unknown>
    console.log('[auth] ═══ TOKEN EXCHANGE RESULT ═══')
    console.log('[auth] Access Token (first 20):', tokens.access_token ? (tokens.access_token as string).substring(0, 20) + '...' : 'null')
    console.log('[auth] ID Token present:', !!tokens.id_token)
    console.log('[auth] Expires in:', tokens.expires_in, 'seconds')
    console.log('[auth] ═══════════════════════════════')

    const token = (tokens.access_token as string) || (tokens.id_token as string)
    if (!token) {
        throw new Error('No token received from backend exchange')
    }

    // ── Build session ───────────────────────────────────────────
    const session = new Session()
    session.accessToken = token

    // Parse expiration
    const expiresInSeconds = (tokens.expires_in as number) || 3600
    session.accessTokenExpiresOn = new Date(Date.now() + expiresInSeconds * 1000)

    // Parse account info from ID token (JWT)
    try {
        const idToken = (tokens.id_token as string) || token
        const payload = JSON.parse(atob(idToken.split('.')[1])) as Record<string, unknown>
        session.account = {
            username: (payload.preferred_username as string) || (payload.email as string) || (payload.upn as string) || '',
            name: (payload.name as string) || '',
            tenantId: (payload.tid as string) || '',
            homeAccountId: payload.oid ? `${payload.oid}.${payload.tid}` : '',
            localAccountId: (payload.oid as string) || '',
            environment: '',
        }
        console.log('[auth] Account from JWT:', session.account.username, session.account.name)
    } catch (e) {
        console.warn('[auth] Could not parse account from token:', e)
        session.account = undefined
    }

    state.session = session
    state.provider = idp
    state.isLoaded = true
    identityProvider.set(idp)
    if (session.account?.homeAccountId) {
        lastAccount.set(session.account.homeAccountId)
    }

    // Also initialize MSAL client for future silent token refreshes
    try {
        state.msalConfig = getConfig(idp)
        const msalClient = new PublicClientApplication(state.msalConfig.config)
        await msalClient.initialize()
        state.msalClient = msalClient
        state.accounts = msalClient.getAllAccounts()
    } catch (e) {
        console.warn('[auth] MSAL client init (non-fatal):', e)
    }

    // Schedule proactive token refresh before expiry
    scheduleTokenRefresh()

    console.log('[auth] Session created, validating tenant...')

    // ── Validate tenant ─────────────────────────────────────────
    // Use only the explicit URL ?tenant= param (not lastTenant) so that
    // multi-tenant users always see the picker on fresh login.
    const tenantResult = await loadAndValidateTenant(getExplicitUrlTenant())
    if (!tenantResult.success) {
        state.isAuthenticated = false
        state.session = undefined
        state.isLoaded = true
        throw new Error(tenantResult.error)
    }

    // If multiple tenants detected, stash the session but don't fully authenticate yet.
    if (tenantResult.needsTenantSelection) {
        state.pendingSession = state.session
        state.isAuthenticated = false
        state.isLoaded = true
        console.log('[auth] loginWithProvider paused — awaiting tenant selection')
        return token
    }

    state.isAuthenticated = true
    persistSession()
    console.log('[auth] ═══ loginWithProvider COMPLETE ═══')
    console.log('[auth] Tenant:', currentTenant.value)
    return token
}

/**
 * Microsoft login path.
 *
 * In Office add-in context: uses displayDialogAsync (same as Google) because
 * MSAL's loginPopup() relies on BroadcastChannel which is blocked between the
 * Office task pane iframe and window.open popups in Excel Desktop.
 *
 * In browser context: falls back to MSAL loginPopup() which works fine.
 */
const loginWithMsalPopup = async (idp: string): Promise<string | undefined> => {
    state.msalConfig = getConfig(idp)
    const msalClient = new PublicClientApplication(state.msalConfig.config)
    await msalClient.initialize()
    state.msalClient = msalClient
    state.provider = idp

    let authResult: AuthenticationResult

    // ── Office context: use displayDialogAsync (reliable in all Excel versions) ──
    if (typeof Office !== 'undefined' && Office.context && Office.context.ui) {
        console.log('[auth] Using displayDialogAsync for Microsoft login (Office context)')

        const msalPayload = await new Promise<{ accessToken: string; idToken: string; account: AccountInfo; scopes: string[]; expiresOn: string | null; tenantId: string; uniqueId: string } | undefined>((resolve, reject) => {
            const dialogUrl = `${window.location.origin}/una/msal-dialog`
            let settled = false
            const settle = (v: any, isErr = false) => {
                if (settled) return
                settled = true
                if (isErr) reject(v)
                else resolve(v)
            }

            Office.context.ui.displayDialogAsync(
                dialogUrl,
                { height: 60, width: 40, displayInIframe: false },
                (asyncResult: any) => {
                    if (asyncResult.status === Office.AsyncResultStatus.Failed) {
                        return settle(new Error('Could not open Microsoft sign-in dialog: ' + asyncResult.error.message), true)
                    }
                    const dialog = asyncResult.value
                    dialog.addEventHandler(Office.EventType.DialogMessageReceived, (args: any) => {
                        try { dialog.close() } catch (_e) { /* ignore */ }
                        try {
                            const data = JSON.parse(args.message)
                            if (data.type === 'msal-auth-result') {
                                settle(data)
                            } else if (data.type === 'msal-auth-error') {
                                settle(new Error(data.error || 'Microsoft sign-in failed'), true)
                            } else {
                                settle(new Error('Unexpected message from MSAL dialog: ' + data.type), true)
                            }
                        } catch (e) {
                            settle(new Error('Failed to parse MSAL dialog message'), true)
                        }
                    })
                    dialog.addEventHandler(Office.EventType.DialogEventReceived, (_args: any) => {
                        settle(undefined) // user closed dialog
                    })
                }
            )
        })

        if (!msalPayload) throw new Error('Microsoft sign-in was cancelled')

        // Reconstruct a minimal AuthenticationResult from the received payload
        authResult = {
            accessToken: msalPayload.accessToken,
            idToken: msalPayload.idToken,
            account: msalPayload.account,
            scopes: msalPayload.scopes || [],
            expiresOn: msalPayload.expiresOn ? new Date(msalPayload.expiresOn) : new Date(Date.now() + 3600_000),
            tenantId: msalPayload.tenantId || '',
            uniqueId: msalPayload.uniqueId || '',
            tokenType: 'Bearer',
            correlationId: '',
            authority: '',
            cloudGraphHostName: '',
            msGraphHost: '',
            fromCache: false,
            fromNativeBroker: false,
        } as unknown as AuthenticationResult

    } else {
        // ── Browser context: standard MSAL loginPopup ────────────────────
        console.log('[auth] Using MSAL loginPopup for Microsoft login (browser context)')
        const extra = state.msalConfig?.extra as Record<string, unknown> | undefined
        authResult = await msalClient.loginPopup({
            scopes: (extra?.scopes as string[]) || [],
            extraScopesToConsent: (extra?.extraScopesToConsent as string[]) || [],
            prompt: 'select_account' as const,
            redirectUri: LOGIN_URL,
        })
    }

    const token = getTokenFromAuthResult(authResult)
    if (!token) throw new Error('No token received from Microsoft sign-in')

    // Build session from result — but do NOT mark as authenticated yet.
    // Tenant validation below may require the user to pick a tenant first.
    setSession(authResult)
    state.isAuthenticated = false
    lastSession.set(undefined)
    state.provider = idp
    state.isLoaded = true
    identityProvider.set(idp)
    if (authResult.account?.homeAccountId) {
        lastAccount.set(authResult.account.homeAccountId)
    }

    // Tenant validation
    const tenantResult = await loadAndValidateTenant(getExplicitUrlTenant())
    if (!tenantResult.success) {
        deauthenticate()
        throw new Error(tenantResult.error)
    }

    if (tenantResult.needsTenantSelection) {
        state.pendingSession = state.session
        state.isAuthenticated = false
        state.isLoaded = true
        console.log('[auth] loginWithMsalPopup paused — awaiting tenant selection')
        return token
    }

    state.isAuthenticated = true
    persistSession()
    return token
}


/**
 * Open the Office.js auth dialog and return the authorization code.
 * Returns the code string on success, or undefined if the user closed the dialog.
 */
const openAuthDialog = (idp: string): Promise<{ code: string; codeVerifier: string } | undefined> => {
    return new Promise((resolve, reject) => {
        const origin = encodeURIComponent(window.location.origin)
        const dialogUrl = `${DIALOG_LOGIN_URL}?provider=${idp}&origin=${origin}`
        let settled = false
        let dialogTimeout: NodeJS.Timeout | null = null
        let receivedDialogMessage = false

        const settle = (value: { code: string; codeVerifier: string } | undefined | Error, isError = false): void => {
            if (settled) return
            settled = true
            if (dialogTimeout) clearTimeout(dialogTimeout)
            if (isError) reject(value)
            else resolve(value as { code: string; codeVerifier: string } | undefined)
        }

        console.log('[auth] Opening Office dialog:', dialogUrl)

        Office.context.ui.displayDialogAsync(dialogUrl, {
            height: 65,
            width: 55,
            displayInIframe: false,
        }, (asyncResult) => {
            if (asyncResult.status === Office.AsyncResultStatus.Failed) {
                console.error('[auth] displayDialogAsync failed:', asyncResult.error.message)
                settle(new Error(`Dialog failed: ${asyncResult.error.message}`), true)
                return
            }

            const dialog = asyncResult.value
            console.log('[auth] Dialog opened successfully')

            // Safety timeout — 3 minutes
            dialogTimeout = setTimeout(() => {
                if (!settled) {
                    console.error('[auth] Dialog timed out after 3 minutes')
                    try { dialog.close() } catch (e) { /* ignore */ }
                    settle(new Error('Login timed out. Please try again.'), true)
                }
            }, 180000)

            // Handle messages from the dialog (auth code or error)
            dialog.addEventHandler(Office.EventType.DialogMessageReceived, (args: { message: string }) => {
                console.log('[auth] Dialog message received')
                receivedDialogMessage = true
                console.log('[auth] Raw dialog message:', args.message)
                try { dialog.close() } catch (e) { /* ignore */ }

                try {
                    const data = JSON.parse(args.message) as { type: string; code?: string; codeVerifier?: string; error?: string }
                    console.log('[auth] Message type:', data.type)

                    if (data.type === 'auth-code') {
                        console.log('[auth] Authorization code received from dialog')
                        settle({ code: data.code || '', codeVerifier: data.codeVerifier || '' })
                    } else if (data.type === 'auth-error') {
                        console.error('[auth] Auth error from dialog:', data.error)
                        settle(new Error(data.error), true)
                    } else {
                        console.warn('[auth] Unknown message type:', data.type)
                        settle(new Error('Unexpected response from login dialog'), true)
                    }
                } catch (parseErr) {
                    console.error('[auth] Failed to parse dialog message:', parseErr)
                    settle(new Error('Failed to process login response'), true)
                }
            })

            // Handle dialog closed by user
            dialog.addEventHandler(Office.EventType.DialogEventReceived, (args: { error: number }) => {
                console.log('[auth] Dialog event:', args.error)
                if (args.error === 12006) {
                    // 12006 can arrive before DialogMessageReceived in some hosts.
                    // Wait briefly so we don't drop a valid auth response.
                    setTimeout(() => {
                        if (!settled && !receivedDialogMessage) {
                            console.log('[auth] User closed the dialog (no auth message received)')
                            settle(undefined)
                        } else {
                            console.log('[auth] Ignoring close event because auth message already arrived')
                        }
                    }, 500)
                } else {
                    console.error('[auth] Dialog error code:', args.error)
                    settle(new Error('Dialog error (code ' + args.error + '). Please try again.'), true)
                }
            })
        })
    })
}

/**
 * Logout — clear MSAL cache and reset local auth state.
 *
 * We intentionally avoid logoutRedirect() because Office.js task panes
 * run inside an iframe. Navigating the frame to Microsoft's logout
 * endpoint breaks the Office.js bridge, causing the
 * "Could not communicate with add-in" error.
 */
const logout = async (): Promise<void> => {
    lastAccount.set(undefined)
    lastSession.set(undefined)
    if (state.msalClient) {
        try {
            // Clear MSAL token cache without navigating away
            const accounts = state.msalClient.getAllAccounts()
            for (const account of accounts) {
                await state.msalClient.clearCache({ account })
            }
        } catch (e) {
            console.warn('[auth] MSAL cache clear failed:', e)
        }
    }
    // Clear all local auth state — UI will reactively show login screen
    identityProvider.set(undefined)
    lastTenant.set(undefined)
    deauthenticate()
    state.msalClient = undefined
    state.msalConfig = undefined
    state.isLoaded = true
}

// =====================
// Session Management
// =====================

/**
 * Get filtered accounts (matching environment and tenant filters).
 */
const getAccounts = (): AccountInfo[] => {
    if (!state.msalClient) {
        console.error('[auth] MSAL Client not initialized')
        return []
    }
    const accounts = state.msalClient.getAllAccounts()
    return accounts.filter((acc) => {
        const extra = state.msalConfig?.extra as Record<string, string> | undefined
        if (extra?.accountEnvironmentFilter !== '') {
            if (acc.environment !== extra?.accountEnvironmentFilter) return false
        }
        if (extra?.accountTenantIdFilter !== '') {
            if (acc.tenantId !== extra?.accountTenantIdFilter) return false
        }
        return true
    })
}

/**
 * Set the active account and refresh tokens.
 */
const setAccount = (account: AccountInfo): void => {
    console.info('[auth] Setting account:', account)
    lastAccount.set(account.homeAccountId)
    getToken(account, true)
}

/**
 * Set session from MSAL AuthenticationResult.
 */
const setSession = (authResult: AuthenticationResult): void => {
    if (!state.msalClient) {
        console.error('[auth] MSAL Client not initialized')
        deauthenticate()
        return
    }
    state.msalClient.setActiveAccount(authResult.account)
    state.accounts = getAccounts()
    state.session = Session.fromAuthResult(authResult, state.session?.tenant)
    setLogRocketUser(authResult.account || undefined)
    state.isAuthenticated = true

    // Persist session to localStorage so it survives page reloads
    persistSession()

    // Schedule proactive token refresh
    scheduleTokenRefresh()
}

// ─── Proactive Token Refresh ───────────────────────────────────────
let _refreshTimerId: ReturnType<typeof setTimeout> | null = null

/**
 * Schedule a silent token refresh 5 minutes before the current token expires.
 * If the session has no expiration (e.g., x-api-token login), this is a no-op.
 *
 * This prevents the "auto-logout" problem: without proactive refresh the token
 * expires after ~1 hour and the next API call triggers getToken() which, for
 * Google users, cannot do MSAL acquireTokenSilent (the token was obtained via
 * backend exchange). Previously that code path called logout(). Now getToken
 * returns the expired token as a fallback, but proactive refresh avoids the
 * problem altogether by renewing the token while it's still valid.
 */
const scheduleTokenRefresh = (): void => {
    // Clear any existing timer
    if (_refreshTimerId) {
        clearTimeout(_refreshTimerId)
        _refreshTimerId = null
    }

    if (!state.session?.accessTokenExpiresOn) return

    const REFRESH_BUFFER_MS = 5 * 60 * 1000  // 5 minutes before expiry
    const expiresAt = state.session.accessTokenExpiresOn.getTime()
    const now = Date.now()
    const msUntilRefresh = expiresAt - now - REFRESH_BUFFER_MS

    if (msUntilRefresh <= 0) {
        // Already past the refresh window — try immediately
        console.info('[auth][refresh] Token already near/past expiry, refreshing now')
        doSilentRefresh()
        return
    }

    console.info(`[auth][refresh] Scheduling token refresh in ${Math.round(msUntilRefresh / 1000)}s (${Math.round((expiresAt - now) / 1000)}s until expiry)`)
    _refreshTimerId = setTimeout(() => {
        doSilentRefresh()
    }, msUntilRefresh)
}

/**
 * Attempt to refresh the token silently.
 * For Microsoft: uses MSAL acquireTokenSilent
 * For Google: re-uses the existing access token (Google ID tokens can't be
 *   refreshed client-side without a refresh_token, which we don't store).
 *   The Una API validates the token itself — if it's expired the API will 401
 *   and the user will need to re-login manually. But since we call this
 *   5 minutes before expiry, the MSAL path has a high success rate.
 */
const doSilentRefresh = async (): Promise<void> => {
    try {
        if (!state.msalClient) {
            console.info('[auth][refresh] No MSAL client — cannot refresh silently')
            return
        }
        const account = state.msalClient.getActiveAccount() || state.msalClient.getAllAccounts()[0]
        if (!account) {
            console.info('[auth][refresh] No cached account — cannot refresh silently')
            return
        }

        const extra = state.msalConfig?.extra as Record<string, unknown> | undefined
        const scopes = (extra?.scopes as string[]) || []

        const authResult = await state.msalClient.acquireTokenSilent({ account, scopes, forceRefresh: true })
        const token = getTokenFromAuthResult(authResult)
        if (token) {
            console.info('[auth][refresh] ✅ Token refreshed silently')
            // Update session WITHOUT re-validating tenants (just refresh the token)
            state.session = Session.fromAuthResult(authResult, state.session?.tenant)
            state.isAuthenticated = true
            persistSession()
            // Schedule the next refresh
            scheduleTokenRefresh()
        } else {
            console.warn('[auth][refresh] Silent refresh returned no token')
        }
    } catch (e) {
        console.warn('[auth][refresh] Silent refresh failed:', (e as Error).message)
        // Don't logout — the user can keep working with the existing token.
        // The next API call will handle 401 if the token is truly expired.
    }
}

const deauthenticate = (): void => {
    state.isAuthenticated = false
    lastSession.set(undefined)
    closeSession()
}

const closeSession = (): void => {
    state.session = undefined
}

const setIntendedRoute = (url: string): void => {
    const { tenantName } = checkUrlParams(url)
    if (tenantName) {
        lastTenant.set(tenantName)
        const urlObj = new URL(url)
        urlObj.searchParams.delete('tenant')

        // Office.js task panes don't support history API - check before using
        if (window.history && typeof window.history.replaceState === 'function') {
            window.history.replaceState({}, '', urlObj.toString())
        }

        state.intendedRoute = urlObj.toString()
    } else {
        state.intendedRoute = window.location.href
    }
}

// =====================
// User Info
// =====================

/**
 * Set user details on the session.
 */
const setUserDetails = (userDetails: Record<string, unknown>): void => {
    if (state.session) {
        console.info('[auth] Setting user details')
        state.session = Object.assign(Object.create(Object.getPrototypeOf(state.session)), state.session, {
            userDetails,
        })
    } else {
        console.warn('[auth] Session not initialized, cannot set user details')
    }
}

/**
 * Get the user's initials from their name.
 */
const getInitials = (): string | undefined => {
    const name = (state.session?.userDetails?.name as string) || state.session?.account?.name
    if (name) {
        const parts = name.split(' ')
        let initials = ''
        for (let i = 0; i < parts.length; i++) {
            if (parts[i][0]) initials += parts[i][0]
        }
        return initials.toUpperCase()
    }
    return undefined
}

/**
 * Fetch user avatar from Microsoft Graph API.
 * @returns Object URL for the avatar blob
 */
const getAvatar = async (): Promise<string | undefined> => {
    if (state.session?.xApiToken) return undefined
    if (!state.msalClient || state.provider !== IdentityProvider.microsoft) return undefined

    console.info('[auth] Fetching avatar from Microsoft Graph API')
    try {
        const authResult = await state.msalClient.acquireTokenSilent({ scopes: ['User.Read'] })
        let accessToken = authResult?.accessToken
        // For Google, use idToken if accessToken is empty
        if (state.provider === IdentityProvider.google && !accessToken) {
            accessToken = authResult?.idToken
        }
        if (accessToken) {
            const response = await fetch('https://graph.microsoft.com/v1.0/me/photo/$value', {
                headers: { Authorization: 'Bearer ' + accessToken },
            })
            if (response.status === 200) {
                const pictureBlob = await response.blob()
                return URL.createObjectURL(pictureBlob)
            }
        }
    } catch (err) {
        console.error('[auth] Avatar fetch failed:', err)
    }
    return undefined
}

// =====================
// Helpers
// =====================

/**
 * Build auth headers for API calls (used by services).
 */
const buildAuthHeaders = (): Record<string, string> => {
    const headers: Record<string, string> = { 'Content-Type': 'application/json' }
    if (state.session?.accessToken) {
        headers['Authorization'] = `Bearer ${state.session.accessToken}`
    }
    if (state.session?.xApiToken) {
        headers['x-api-token'] = state.session.xApiToken
    }
    if (state.session?.tenant) {
        headers['x-tenant'] = state.session.tenant
    }
    if (state.session?.impersonate) {
        headers['x-impersonate'] = state.session.impersonate
    }
    return headers
}

/**
 * Parse an intended route URL into { path, query, hash }.
 */
const parseIntendedRoute = (url: string): IntendedRoute => {
    try {
        const urlObj = new URL(url)
        return {
            path: urlObj.pathname,
            query: Object.fromEntries(urlObj.searchParams.entries()),
            hash: urlObj.hash,
        }
    } catch {
        return { path: url, query: {}, hash: '' }
    }
}

/**
 * Complete the tenant selection step (called from App.vue when the user picks a tenant).
 * Activates the stashed pending session with the chosen tenant and marks authentication complete.
 */
const completeTenantSelection = (tenantName: string): void => {
    console.info('[auth] completeTenantSelection:', tenantName)
    if (state.pendingSession) {
        state.session = state.pendingSession
        state.pendingSession = undefined
    }
    setTenant(tenantName)
    state.pendingTenantSelection = false
    state.isAuthenticated = true
    state.isLoaded = true
    persistSession()
    console.info('[auth] Tenant selected — authentication complete:', tenantName)
}

// ─── Export Composable ─────────────────────────────────────────────
export const useAuth = () => {
    return {
        // State
        state,

        // Computed
        userName,
        userEmail,
        currentTenant,
        isValid,

        // Auth lifecycle
        initialize,
        setIdentityProvider,
        resetIdentityProvider,
        loginWithProvider,
        login,
        logout,
        getToken,
        msalLogin,

        // Session
        setSession,
        setAccount,
        getAccounts,
        deauthenticate,
        closeSession,
        setIntendedRoute,

        // Tenant
        loadAndSetTenant,
        loadAndValidateTenant,
        setTenant,
        changeTenant,
        completeTenantSelection,

        // User info
        setUserDetails,
        getInitials,
        getAvatar,

        // Helpers
        buildAuthHeaders,
        checkUrlParams,
    }
}
