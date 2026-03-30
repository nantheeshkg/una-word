<script setup lang="ts">
import { ref, watch, onMounted, onUnmounted } from 'vue'
import { usePivotStore } from '../composables/usePivotStore'
import { useExcelIntegration } from '../composables/useExcelIntegration'
import { useUnaApi } from '../composables/useUnaApi'
import { useExcelInit } from '../composables/useExcelInit'
import { useAuth } from '../auth/useAuth'
import IdentityProvider from '../auth/identityProviders'
import UnaLogo from '../components/UnaLogo.vue'
import { useRouter } from 'vue-router'


declare const Office: any
declare const Excel: any

const router = useRouter()
const { state, linkedCellCount, toasts, showToast, resetForSheetChange } = usePivotStore()
const excel = useExcelIntegration()
const una = useUnaApi()
const { initializeExcel, checkWorksheetChange, loadSheetLinks } = useExcelInit()
const auth = useAuth()

const showUserMenu = ref(false)
const showTenantDropdown = ref(false)
const isGuest = ref(false)
const loginLoading = ref(false)
const dataLoading = ref(false)
const dataLoadingMessage = ref('')
const showCellMap = ref(false)
const sheetGrids = ref<{ name: string; displayName: string; query: Record<string, unknown>; rangeAddress: string; colHeadersRange: string; rowHeadersRange: string; dataRange: string }[]>([])
const gridListLoading = ref(false)
const editingGridName = ref<string | null>(null)


// ── Toast icon helper ─────────────────────────────────────
const toastIcon = (severity: string) => {
  const icons: Record<string, string> = {
    success: 'pi pi-check-circle',
    error: 'pi pi-times-circle',
    warn: 'pi pi-exclamation-triangle',
    info: 'pi pi-info-circle',
  }
  return icons[severity] || 'pi pi-info-circle'
}

// ── Auth flows ────────────────────────────────────────────
const loginWithMicrosoft = async () => {
  loginLoading.value = true
  try {
    await auth.loginWithProvider(IdentityProvider.microsoft)
    // After successful login, load API data
    if (auth.state.isAuthenticated) {
      // await loadPostLoginData()
    }
  } catch (e: unknown) {
    const err = e as Error
    console.error('[App] Microsoft login failed:', err)
    if (err.message && err.message.includes('No tenant found')) {
      showToast('error', '', err.message)
    } else {
      showToast('error', '', 'Microsoft sign-in failed: ' + err.message)
    }
  } finally {
    loginLoading.value = false
  }
}

const loginWithGoogle = async () => {
  loginLoading.value = true
  try {
    await auth.loginWithProvider(IdentityProvider.google)
    // After successful login, load API data
    if (auth.state.isAuthenticated) {
      // await loadPostLoginData()
    }
  } catch (e: unknown) {
    const err = e as Error
    console.error('[App] Google login failed:', err)
    if (err.message && err.message.includes('No tenant found')) {
      showToast('error', '', err.message)
    } else {
      showToast('error', '', 'Google sign-in failed: ' + err.message)
    }
  } finally {
    loginLoading.value = false
  }
}

/** Load all API data after successful login */
const loadPostLoginData = async () => {

}


const handleLogout = async () => {
  showUserMenu.value = false
  showTenantDropdown.value = false
  await auth.logout()
}

// ── Tenant selection (multi-tenant users) ─────────────────────────
const selectedTenant = ref<string>('')

const onTenantConfirm = async () => {
  if (!selectedTenant.value) return
  loginLoading.value = true
  try {
    auth.completeTenantSelection(selectedTenant.value)
    await loadPostLoginData()
  } catch (e: unknown) {
    const err = e as Error
    console.error('[App] Tenant confirmation failed:', err)
    showToast('error', '', 'Failed to complete sign-in: ' + err.message)
  } finally {
    loginLoading.value = false
    router.push({ name: 'MainPage' })
  }
}

// ── Tenant switcher (already authenticated, switching context) ──────
// Does NOT reload the page — just updates the session tenant in-place
// and reloads API data for the new tenant.
const tenantSwitching = ref(false)

const switchTenant = async (tenantName: string) => {
  if (tenantSwitching.value || tenantName === auth.currentTenant.value) return
  showTenantDropdown.value = false
  showUserMenu.value = false
  tenantSwitching.value = true
  try {
    auth.changeTenant(tenantName)
    await loadPostLoginData()
    showToast('success', '', `Switched to ${tenantName}`)
  } catch (e: unknown) {
    const err = e as Error
    console.error('[App] Tenant switch failed:', err)
    showToast('error', '', 'Failed to switch tenant: ' + err.message)
  } finally {
    tenantSwitching.value = false
  }
}


onMounted(async () => {
  
})

onUnmounted(() => {

})
</script>

<template>
  <div class="min-h-screen bg-white text-surface-900 flex flex-col">
    <!-- ============ Loading Screen (auth initializing) ============ -->
    <template v-if="!auth.state.isLoaded">
      <div class="flex items-center justify-center min-h-screen">
        <UnaLoader message="Initializing..." />
      </div>
    </template>

    <!-- ============ Una Login Screen ============ -->
    <template v-else-if="!auth.state.isAuthenticated && !isGuest">
      <div class="flex items-center justify-center min-h-screen bg-white px-6 py-8">
        <div class="w-full max-w-[360px] text-center px-7 py-10">
          <!-- Una Logo -->
          <div class="flex items-center justify-center gap-2.5 mb-6">
            <UnaLogo class="w-36 h-auto shrink-0" />
          </div>

          <!-- ── State 1: Tenant picker (matches Una web app design) ──── -->
          <template v-if="auth.state.pendingTenantSelection">
            <!-- Personalised greeting -->
            <h2 class="text-xl font-bold text-surface-900 mb-1">
              Welcome, {{ auth.userName.value || 'back' }}!
            </h2>
            <p class="text-sm text-surface-500 mb-7">Sign in to continue</p>

            <div class="flex flex-col gap-4 mb-7 text-left">
              <!-- Read-only account field -->
              <div class="ts-field">
                <label class="ts-field__label">
                  {{ auth.state.provider === 'google' ? 'Google Account' : 'Microsoft Account' }}
                </label>
                <div class="ts-field__display">
                  <span>{{ auth.userEmail.value || auth.userName.value }}</span>
                </div>
              </div>

              <!-- Tenant select dropdown -->
              <div class="ts-field">
                <label class="ts-field__label">Select Tenant</label>
                <div class="ts-field__select-wrap">
                  <select
                    v-model="selectedTenant"
                    class="ts-field__select"
                  >
                    <option value="" disabled>Choose a workspace…</option>
                    <option
                      v-for="t in auth.state.tenants"
                      :key="t.tenant"
                      :value="t.tenant"
                    >{{ t.tenant }}</option>
                  </select>
                  <i class="pi pi-chevron-down ts-field__chevron" />
                </div>
              </div>
            </div>

            <!-- Sign In button -->
            <Button
              label="Sign In"
              class="w-full justify-center ts-signin-btn"
              :disabled="!selectedTenant || loginLoading"
              :loading="loginLoading"
              @click="onTenantConfirm"
            />
          </template>

          <!-- ── State 2: Sign-in buttons ───────────────────────────── -->
          <template v-else-if="!loginLoading">
            <h2 class="text-lg font-semibold text-surface-800 mb-1.5">AI native planning starts here</h2>
            <p class="text-sm text-surface-500 mb-7">Sign in to continue</p>

            <div class="flex flex-col gap-2.5 mb-5">
              <Button severity="secondary" outlined class="w-full justify-center" @click="loginWithMicrosoft">
                <svg class="w-[18px] h-[18px] shrink-0" width="18" height="18" viewBox="0 0 21 21" xmlns="http://www.w3.org/2000/svg">
                  <rect x="1" y="1" width="9" height="9" fill="#F25022"/>
                  <rect x="11" y="1" width="9" height="9" fill="#7FBA00"/>
                  <rect x="1" y="11" width="9" height="9" fill="#00A4EF"/>
                  <rect x="11" y="11" width="9" height="9" fill="#FFB900"/>
                </svg>
                <span class="ml-2">Microsoft</span>
              </Button>

              <Button severity="secondary" outlined class="w-full justify-center" @click="loginWithGoogle">
                <svg class="w-[18px] h-[18px] shrink-0" width="18" height="18" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg">
                  <path d="M22.56 12.25c0-.78-.07-1.53-.2-2.25H12v4.26h5.92a5.06 5.06 0 0 1-2.2 3.32v2.77h3.57c2.08-1.92 3.28-4.74 3.28-8.1z" fill="#4285F4"/>
                  <path d="M12 23c2.97 0 5.46-.98 7.28-2.66l-3.57-2.77c-.98.66-2.23 1.06-3.71 1.06-2.86 0-5.29-1.93-6.16-4.53H2.18v2.84C3.99 20.53 7.7 23 12 23z" fill="#34A853"/>
                  <path d="M5.84 14.09c-.22-.66-.35-1.36-.35-2.09s.13-1.43.35-2.09V7.07H2.18C1.43 8.55 1 10.22 1 12s.43 3.45 1.18 4.93l2.85-2.22.81-.62z" fill="#FBBC05"/>
                  <path d="M12 5.38c1.62 0 3.06.56 4.21 1.64l3.15-3.15C17.45 2.09 14.97 1 12 1 7.7 1 3.99 3.47 2.18 7.07l3.66 2.84c.87-2.6 3.3-4.53 6.16-4.53z" fill="#EA4335"/>
                </svg>
                <span class="ml-2">Google</span>
              </Button>
            </div>
          </template>

          <!-- ── State 3: Signing-in loader ──────────────────────────── -->
          <template v-else>
            <h2 class="text-lg font-semibold text-surface-800 mb-1.5">AI native planning starts here</h2>
            <p class="text-sm text-surface-500 mb-7">Sign in to continue</p>
            <div class="py-6 text-center">
              <UnaLoader message="Signing you in..." />
            </div>
          </template>
        </div>
      </div>
    </template>

    <!-- Toast Notifications (always visible) -->
    <div class="fixed bottom-3 right-3 z-[9999] flex flex-col gap-1.5">
      <transition-group name="toast">
        <div
          v-for="toast in toasts"
          :key="toast.id"
          class="flex items-center gap-2 px-3.5 py-2 rounded text-[13px] font-medium text-white shadow-[0_4px_12px_rgba(0,0,0,0.15)] min-w-[200px]"
          :class="{
            'bg-green-500': toast.severity === 'success',
            'bg-red-500': toast.severity === 'error',
            'bg-amber-500 !text-surface-900': toast.severity === 'warn',
            'bg-blue-500': toast.severity === 'info',
          }"
        >
          <i :class="toastIcon(toast.severity)" />
          <span>{{ toast.detail || toast.summary }}</span>
        </div>
      </transition-group>
    </div>


  </div>
</template>