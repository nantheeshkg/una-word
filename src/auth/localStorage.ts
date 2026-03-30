/**
 * Local Storage Helpers — typed wrappers for persisting auth state.
 * Matches Una's localStorage utility pattern.
 */

interface StorageItem {
    get(): string | undefined
    set(value: string | undefined | null): void
}

const createStorageItem = (key: string): StorageItem => {
    return {
        get(): string | undefined {
            try {
                return localStorage.getItem(key) || undefined
            } catch (e) {
                console.warn(`[localStorage] Failed to read "${key}":`, e)
                return undefined
            }
        },
        set(value: string | undefined | null): void {
            try {
                if (value === undefined || value === null) {
                    localStorage.removeItem(key)
                } else {
                    localStorage.setItem(key, value)
                }
            } catch (e) {
                console.warn(`[localStorage] Failed to write "${key}":`, e)
            }
        },
    }
}

/** Persisted identity provider (microsoft | google) */
export const identityProvider = createStorageItem('IDP')

/** Last-used MSAL account homeAccountId */
export const lastAccount = createStorageItem('LAST_ACCOUNT')

/** Last-used tenant name */
export const lastTenant = createStorageItem('LAST_TENANT')

/** Persisted session JSON (survives page reload in Office add-in) */
export const lastSession = createStorageItem('LAST_SESSION')
