// Vue 3 + PrimeVue Entry Point — Task Pane with Una MSAL Authentication
import { createApp } from 'vue'
import App from './App.vue'
import { registerAll } from './plugins/registerAll'
import router from './router'
import { useAuth } from './auth/useAuth'
import './assets/main.css'

/**
 * Detect if this page was loaded inside a MSAL loginPopup() redirect.
 *
 * When MSAL's loginPopup() opens a popup, Azure AD redirects back to the
 * redirectUri with the auth response in the URL hash (e.g., #code=...&state=...).
 *
 * If we initialize the full SPA + MSAL in the popup, handleRedirectPromise()
 * will consume the hash before the parent window can read it. This causes
 * the popup to stay open and the task pane to never receive the auth result.
 *
 * Fix: detect the popup context and DON'T initialize Vue or MSAL.
 * MSAL in the parent window polls the popup's URL, reads the hash, and closes it.
 */
const isMsalPopupRedirect = (): boolean => {
    // Must have an opener (opened via window.open from loginPopup)
    if (!window.opener) return false

    // Must have auth-related data in the hash
    const hash = window.location.hash
    if (!hash) return false

    return hash.includes('code=') ||
        hash.includes('id_token=') ||
        hash.includes('access_token=') ||
        hash.includes('error=')
}

if (isMsalPopupRedirect()) {
    // We're inside a MSAL loginPopup redirect.
    // Do NOT initialize Vue/MSAL — just show a message and let the parent handle it.
    console.info('[main] MSAL popup redirect detected — skipping app initialization')
    const el = document.getElementById('app')
    if (el) {
        el.innerHTML = `
            <div style="display:flex;align-items:center;justify-content:center;min-height:100vh;font-family:'Segoe UI',sans-serif;color:#555">
                <div style="text-align:center">
                    <div style="width:32px;height:32px;border:3px solid #e0e0e0;border-top-color:#0078d4;border-radius:50%;animation:spin .8s linear infinite;margin:0 auto 12px"></div>
                    <p>Completingdd sign-in...</p>
                    <style>@keyframes spin{to{transform:rotate(360deg)}}</style>
                </div>
            </div>
        `
    }
    // Don't do anything else — MSAL in the parent reads the hash and closes this popup
} else {
    // Normal app startup
    const bootVueApp = (): void => {
        const app = createApp(App)

        registerAll(app)

        app.use(router).mount('#app')

        const auth = useAuth()
        auth.initialize().then(() => {
            if (auth.state.isAuthenticated) {
              router.push({ name: 'MainPage' })
            }
            console.info('[main] Auth initialization complete, authenticated:', auth.state.isAuthenticated)
        }).catch((err: Error) => {
            console.error('[main] Auth initialization failed:', err)
        })
    }

    if (window.Office) {
        Office.onReady().then(() => {
            console.log('Office ready ✅')
            bootVueApp()
        })
        }
}

