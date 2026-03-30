/** Auth Constants — MSAL configurations for Microsoft and Google identity providers. */
import type { AuthenticationResult, AccountInfo, Configuration } from '@azure/msal-browser'
import IdentityProvider, { type IdentityProviderType } from './identityProviders'
import { identityProvider } from './localStorage'

export const PORTAL_URL = window.location.origin
export const LOGIN_URL = `${PORTAL_URL}/una/oauth/callback`
export const DIALOG_LOGIN_URL = `${PORTAL_URL}/una/auth-dialog`
export const DEFAULT_TENANT = ''
const API_SCOPE = 'api://3a9ea044-f3dd-48d5-a4e0-a092ff0568ec/una'

interface MsalExtraConfig {
    scopes: string[]
    extraScopesToConsent: string[]
    type: string
    accountEnvironmentFilter: string
    accountTenantIdFilter: string
}

interface FullConfiguration {
    config: Configuration
    extra: MsalExtraConfig
}

// ─── Microsoft MSAL Configuration ──────────────────────────────────
export const MICROSOFT_MSAL_CONFIG: FullConfiguration = Object.freeze({
    config: {
        auth: {
            clientId: '3a9ea044-f3dd-48d5-a4e0-a092ff0568ec',
            authority: 'https://login.microsoftonline.com/organizations',
            redirectUri: LOGIN_URL,
        },
        cache: {
            cacheLocation: 'localStorage',
            storeAuthStateInCookie: true,
        },
    },
    extra: {
        scopes: [API_SCOPE, 'User.Read'],
        extraScopesToConsent: ['User.Read'],
        type: 'microsoft',
        accountEnvironmentFilter: 'login.windows.net',
        accountTenantIdFilter: '',
    },
})

// ─── Google (via Azure B2C) MSAL Configuration  ─────────────────────
export const GOOGLE_MSAL_CONFIG: FullConfiguration = Object.freeze({
    config: {
        auth: {
            clientId: '0f3b8ce5-45fc-4c15-9ae6-06080e05d8e2',
            authority: 'https://unasoftdotapp.b2clogin.com/unasoftdotapp.onmicrosoft.com/B2C_1_Google2',
            redirectUri: LOGIN_URL,
            knownAuthorities: ['unasoftdotapp.b2clogin.com'],
        },
        cache: {
            cacheLocation: 'localStorage',
            storeAuthStateInCookie: true,
        },
    },
    extra: {
        scopes: ['https://unasoftdotapp.onmicrosoft.com/0f3b8ce5-45fc-4c15-9ae6-06080e05d8e2/unaservice'],
        extraScopesToConsent: [],
        type: 'google',
        accountEnvironmentFilter: 'unasoftdotapp.b2clogin.com',
        accountTenantIdFilter: 'B2C_1_Google2',
    },
})

/**
 * Get the MSAL configuration for the given identity provider.
 */
export const getConfig = (idp: IdentityProviderType | string | undefined): FullConfiguration => {
    const type = idp || identityProvider.get() || IdentityProvider.microsoft
    let config: FullConfiguration

    switch (type) {
        case IdentityProvider.google:
            config = GOOGLE_MSAL_CONFIG
            break
        case IdentityProvider.microsoft:
        default:
            config = MICROSOFT_MSAL_CONFIG
            break
    }

    // Persist for next session
    localStorage.setItem('IDP', type.toString())
    return config
}

/**
 * Extract access token or id token from an MSAL AuthenticationResult.
 */
export const getTokenFromAuthResult = (authResult: AuthenticationResult): string | undefined => {
    if (authResult.accessToken) return authResult.accessToken
    if (authResult.idToken) return authResult.idToken
    return undefined
}

/**
 * Set LogRocket user identity (no-op if LogRocket is not available).
 */
export const setLogRocketUser = (account: AccountInfo | undefined): void => {
    try {
        if (typeof LogRocket !== 'undefined' && account?.username && account?.name) {
            LogRocket.identify(account.username, {
                name: account.name,
                email: account.username,
            })
        }
    } catch {
        console.error('[auth] LogRocket integration failed')
    }
}
