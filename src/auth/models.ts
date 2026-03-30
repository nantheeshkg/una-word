/**
 * Auth Models — Session class and related data structures.
 * TypeScript port of Una's models.ts.
 */
import type { AuthenticationResult, AccountInfo } from '@azure/msal-browser'
import { getTokenFromAuthResult } from './constants'

/**
 * Session — holds the current user's auth state.
 */
export class Session {
    accessToken: string | undefined = undefined
    accessTokenExpiresOn: Date | undefined = undefined
    xApiToken: string | undefined = undefined
    impersonate: string | undefined = undefined
    tenant: string | undefined = undefined
    account: AccountInfo | undefined = undefined
    avatar: string | undefined = undefined
    userDetails: Record<string, unknown> | undefined = undefined

    /**
     * Create a Session from an MSAL AuthenticationResult.
     */
    static fromAuthResult(authResult: AuthenticationResult, tenantName: string | undefined): Session {
        const session = new Session()
        const token = getTokenFromAuthResult(authResult)
        session.accessToken = token

        // Parse expiration from the JWT payload
        if (token) {
            try {
                const payload = JSON.parse(atob(token.split('.')[1]))
                session.accessTokenExpiresOn = new Date(payload.exp * 1000)
            } catch (e) {
                console.warn('[Session] Failed to parse token expiration:', e)
            }
        }

        session.account = authResult.account || undefined
        session.tenant = tenantName
        return session
    }

    /**
     * Check if the session's access token is still valid.
     */
    isValid(): boolean {
        return (
            this.accessToken !== undefined &&
            this.accessTokenExpiresOn !== undefined &&
            this.accessTokenExpiresOn.getTime() > new Date().getTime()
        )
    }
}
