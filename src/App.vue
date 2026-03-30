<template>
  <router-view></router-view>
</template>

<style>
.una-app {
  font-family: 'Archivo', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
  min-height: 100vh;
  background: #fff;
  color: var(--p-surface-900, #1c1c1c);
  display: flex;
  flex-direction: column;
}

/* ── Una Loading Screen ────────────────────────────────── */
.una-loading-screen {
  display: flex;
  align-items: center;
  justify-content: center;
  min-height: 100vh;
  background: #fff;
}
.una-loading-card {
  text-align: center;
  padding: 40px;
}
.una-loading-logo svg {
  width: 120px;
  height: auto;
  display: block;
  margin: 0 auto 24px;
}
.una-loading-text {
  font-size: 13px;
  color: #8f9397;
  font-weight: 500;
  margin: 0;
}
.una-progress-spinner {
  width: 36px !important;
  height: 36px !important;
  margin: 0 auto 12px;
}

/* ── Una Login Screen (centered single-column) ───────── */
.una-login-screen {
  display: flex;
  align-items: center;
  justify-content: center;
  min-height: 100vh;
  background: #fff;
  padding: 32px 24px;
}
.una-login-card {
  width: 100%;
  max-width: 360px;
  text-align: center;
  padding: 40px 28px 36px;
}
.una-login-wordmark {
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 10px;
  margin-bottom: 24px;
}
.una-login-icon {
  width: 44px;
  height: 44px;
  flex-shrink: 0;
}
.una-login-wordtext {
  font-family: 'Archivo', sans-serif;
  font-size: 40px;
  font-weight: 700;
  color: var(--p-primary-500, #eb6535);
  letter-spacing: -1px;
  line-height: 1;
}
.una-login-title {
  font-size: 18px;
  font-weight: 600;
  color: var(--p-surface-800, #393a3b);
  margin: 0 0 6px;
}
.una-login-subtitle {
  font-size: 14px;
  color: var(--p-surface-500, #8f9397);
  margin: 0 0 28px;
}
.una-login-buttons {
  display: flex;
  flex-direction: column;
  gap: 10px;
  margin-bottom: 20px;
}
.una-login-btn-icon {
  width: 18px;
  height: 18px;
  flex-shrink: 0;
}
.una-login-loader {
  padding: 24px 0;
  text-align: center;
}
.una-loader-text {
  font-size: 14px;
  color: var(--p-surface-500, #8f9397);
  font-weight: 500;
  margin: 0;
}
.una-login-divider {
  display: flex;
  align-items: center;
  gap: 16px;
  margin: 24px 0;
}
.una-login-divider::before,
.una-login-divider::after {
  content: '';
  flex: 1;
  height: 1px;
  background: var(--p-surface-200, #e6ecf3);
}
.una-login-divider span {
  font-size: 13px;
  color: var(--p-surface-400, #acb1b6);
  font-weight: 500;
}


/* ── Una Header (compact) ──────────────────────────────── */
.una-header {
  background: linear-gradient(135deg, var(--p-primary-500, #eb6535) 0%, var(--p-primary-600, #c8562d) 100%);
  color: #fff;
  padding: 12px 16px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  position: relative;
  box-shadow: 0 2px 8px rgba(235, 101, 53, 0.3);
}
.una-header-left {
  display: flex;
  align-items: center;
  gap: 8px;
}
.una-header-logo {
  width: 36px;
  height: 36px;
}
.una-header-title {
  font-size: 16px;
  font-weight: 800;
  letter-spacing: -0.3px;
}
.una-header-right {
  display: flex;
  align-items: center;
  gap: 6px;
}
.una-badge {
  display: inline-flex;
  align-items: center;
  gap: 3px;
  padding: 2px 8px;
  border-radius: 12px;
  font-size: 10px;
  font-weight: 600;
  background: rgba(255, 255, 255, 0.2);
}
.una-badge-guest {
  font-style: italic;
}
.una-user-btn {
  width: 26px;
  height: 26px;
  border-radius: 50%;
  border: 2px solid rgba(255, 255, 255, 0.5);
  background: rgba(255, 255, 255, 0.15);
  color: #fff;
  font-size: 10px;
  font-weight: 700;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
  transition: all 0.2s ease;
}
.una-user-btn:hover {
  background: rgba(255, 255, 255, 0.3);
  border-color: #fff;
}

/* User dropdown */
.una-user-menu {
  position: absolute;
  top: 100%;
  right: 8px;
  background: #fff;
  border-radius: 10px;
  box-shadow: 0 8px 30px rgba(0, 0, 0, 0.15);
  min-width: 200px;
  z-index: 100;
  padding: 6px 0;
  color: var(--p-surface-900, #1c1c1c);
}

/* ── Tenant Switcher (profile dropdown) ─────────────────────── */
.tenant-select-box {
  position: relative;
  border: 1.5px solid #e87040;
  border-radius: 8px;
  padding: 10px 36px 10px 12px;
  cursor: pointer;
  user-select: none;
  background: #fff;
  transition: border-color 0.15s;
}
.tenant-select-box--open {
  border-color: #c9541c;
}
.tenant-select-box__label {
  position: absolute;
  top: -8px;
  left: 10px;
  background: #fff;
  padding: 0 4px;
  font-size: 11px;
  color: #e87040;
  font-weight: 600;
  line-height: 1;
}
.tenant-select-box__value {
  display: block;
  font-size: 13px;
  font-weight: 500;
  color: #1c1c1c;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  max-width: 170px;
}
.tenant-select-box__chevron {
  position: absolute;
  right: 12px;
  top: 50%;
  transform: translateY(-50%);
  color: #e87040;
  font-size: 13px;
  transition: transform 0.15s;
}

.tenant-select-list {
  margin-top: 4px;
  background: #fff;
  border-radius: 8px;
  box-shadow: 0 4px 16px rgba(0,0,0,0.12);
  overflow: hidden;
  border: 1px solid #f0e8e4;
}
.tenant-select-item {
  display: flex;
  align-items: center;
  justify-content: space-between;
  width: 100%;
  padding: 10px 14px;
  font-size: 13px;
  font-weight: 500;
  border: none;
  background: transparent;
  text-align: left;
  cursor: pointer;
  transition: background 0.1s;
  color: #1c1c1c;
}
.tenant-select-item:hover {
  background: #fdf1ec;
}
.tenant-select-item--active {
  background: #fbe0d4;
  color: #c9541c;
  font-weight: 600;
}
.tenant-select-item--active:hover {
  background: #f8cdb8;
}
.tenant-select-item:disabled {
  opacity: 0.6;
  cursor: not-allowed;
}

.una-menu-header {
  padding: 8px 14px;
}
.una-menu-header strong {
  display: block;
  font-size: 13px;
}
.una-menu-email {
  font-size: 11px;
  color: var(--p-surface-500, #8f9397);
}
.una-menu-divider {
  border: none;
  border-top: 1px solid var(--p-surface-100, #f0f4f7);
  margin: 4px 0;
}
.una-menu-section-title {
  display: block;
  padding: 4px 14px;
  font-size: 10px;
  font-weight: 700;
  text-transform: uppercase;
  color: var(--p-surface-400, #acb1b6);
  letter-spacing: 0.5px;
}

.dropdown-enter-active { animation: dropIn 0.2s ease; }
.dropdown-leave-active { animation: dropOut 0.15s ease; }
@keyframes dropIn { from { opacity: 0; transform: translateY(-8px); } to { opacity: 1; transform: translateY(0); } }
@keyframes dropOut { from { opacity: 1; transform: translateY(0); } to { opacity: 0; transform: translateY(-8px); } }

/* ── Main Content ──────────────────────────────────────── */
.una-main {
  flex: 1;
  padding: 16px;
  overflow-y: auto;
  display: flex;
  flex-direction: column;
  gap: 16px;
  position: relative;
}

/* ── Action Bar ────────────────────────────────────────── */
.una-top-actions,
.una-action-bar {
  display: flex;
  gap: 8px;
}

/* ── Status ────────────────────────────────────────────── */
.una-status {
  background: #fff;
  border: 1px solid var(--p-surface-200, #e6ecf3);
  border-radius: 4px;
  padding: 8px 12px;
}
.una-status-row {
  display: flex;
  justify-content: space-between;
  align-items: center;
  padding: 2px 0;
  font-size: 12px;
  line-height: 20px;
}
.una-status-label { color: var(--p-surface-500, #8f9397); font-weight: 500; }
.una-status-value { font-weight: 600; color: var(--p-surface-900, #1c1c1c); }

/* ── Loading Overlay ───────────────────────────────────── */
.una-loading-overlay {
  position: fixed;
  inset: 0;
  background: rgba(255, 255, 255, 0.85);
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 10px;
  z-index: 999;
  font-size: 14px;
  font-weight: 600;
  color: var(--p-primary-500, #eb6535);
}

/* ── Toasts ────────────────────────────────────────────── */
.una-toast-container {
  position: fixed;
  bottom: 12px;
  right: 12px;
  z-index: 9999;
  display: flex;
  flex-direction: column;
  gap: 6px;
}
.una-toast-item {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 8px 14px;
  border-radius: 4px;
  font-size: 13px;
  font-weight: 500;
  color: #fff;
  box-shadow: 0 4px 12px rgba(0, 0, 0, 0.15);
  min-width: 200px;
}
.una-toast-success { background: var(--p-success-500, #46BB6B); }
.una-toast-error { background: var(--p-danger-500, #eb5959); }
.una-toast-warn { background: var(--p-warning-500, #ffaa3f); color: var(--p-surface-900, #1c1c1c); }
.una-toast-info { background: var(--p-info-500, #357eeb); }

.toast-enter-active { animation: slideIn 0.3s ease; }
.toast-leave-active { animation: slideOut 0.3s ease; }
@keyframes slideIn { from { transform: translateX(100%); opacity: 0; } to { transform: translateX(0); opacity: 1; } }
@keyframes slideOut { from { transform: translateX(0); opacity: 1; } to { transform: translateX(100%); opacity: 0; } }

/* ── Tenant Selection Picker ───────────────────────────── */
.tenant-option {
  display: flex;
  align-items: center;
  gap: 10px;
  width: 100%;
  padding: 11px 14px;
  background: #fff;
  border: 1.5px solid var(--p-surface-200, #e6ecf3);
  border-radius: 10px;
  cursor: pointer;
  text-align: left;
  transition: border-color 0.18s ease, background 0.18s ease, box-shadow 0.18s ease;
  font-size: 14px;
  font-weight: 500;
  color: var(--p-surface-800, #2c2c2c);
  outline: none;
}
.tenant-option:hover {
  border-color: var(--p-primary-400, #f0825a);
  background: var(--p-primary-50, #fff5f2);
  box-shadow: 0 0 0 3px var(--p-primary-100, #fde5dc);
}
.tenant-option--selected {
  border-color: var(--p-primary-500, #eb6535);
  background: var(--p-primary-50, #fff5f2);
  box-shadow: 0 0 0 3px var(--p-primary-100, #fde5dc);
}
.tenant-option__icon {
  width: 30px;
  height: 30px;
  border-radius: 8px;
  background: var(--p-surface-100, #f3f5f7);
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 13px;
  color: var(--p-surface-500, #8f9397);
  flex-shrink: 0;
  transition: background 0.18s ease, color 0.18s ease;
}
.tenant-option--selected .tenant-option__icon {
  background: var(--p-primary-100, #fde5dc);
  color: var(--p-primary-600, #d45520);
}
.tenant-option__name {
  flex: 1;
  line-height: 1.3;
}
.tenant-option__check {
  font-size: 15px;
  color: var(--p-primary-500, #eb6535);
  flex-shrink: 0;
}

/* ── Tenant-Select Form Fields (matches Una web app) ─────── */
.ts-field {
  position: relative;
  text-align: left;
}
.ts-field__label {
  position: absolute;
  top: -8px;
  left: 12px;
  background: #fff;
  padding: 0 4px;
  font-size: 11px;
  font-weight: 500;
  color: var(--p-surface-500, #8f9397);
  letter-spacing: 0.01em;
  z-index: 1;
  line-height: 1;
}
.ts-field__display {
  border: 1.5px solid var(--p-surface-200, #e0e5ec);
  border-radius: 8px;
  padding: 12px 16px;
  font-size: 14px;
  font-weight: 500;
  color: var(--p-surface-800, #2c2c2c);
  background: #fff;
  min-height: 48px;
  display: flex;
  align-items: center;
}
.ts-field__select-wrap {
  position: relative;
}
.ts-field__select {
  width: 100%;
  appearance: none;
  -webkit-appearance: none;
  border: 1.5px solid var(--p-surface-200, #e0e5ec);
  border-radius: 8px;
  padding: 12px 42px 12px 16px;
  font-size: 14px;
  font-weight: 500;
  color: var(--p-surface-800, #2c2c2c);
  background: #fff;
  cursor: pointer;
  outline: none;
  transition: border-color 0.15s;
  min-height: 48px;
}
.ts-field__select:focus {
  border-color: var(--p-primary-500, #eb6535);
  box-shadow: 0 0 0 3px var(--p-primary-100, #fde5dc);
}
.ts-field__chevron {
  position: absolute;
  right: 14px;
  top: 50%;
  transform: translateY(-50%);
  font-size: 13px;
  color: var(--p-primary-500, #eb6535);
  pointer-events: none;
}
.ts-signin-btn {
  min-height: 48px;
  font-size: 15px;
  font-weight: 600;
  border-radius: 8px;
}

.addin-buttons {
  min-height: 48px;
  font-size: 12px;
  font-weight: 600;
  border-radius: 8px;
}

/* ── Tenant Selection Modal Overlay ────────────────────── */
.tenant-modal-overlay {
  position: fixed;
  inset: 0;
  background: rgba(10, 15, 30, 0.52);
  backdrop-filter: blur(5px);
  -webkit-backdrop-filter: blur(5px);
  display: flex;
  align-items: center;
  justify-content: center;
  z-index: 10000;
  padding: 16px;
}
.tenant-modal-card {
  background: #ffffff;
  border-radius: 18px;
  box-shadow: 0 32px 72px rgba(0, 0, 0, 0.28), 0 0 0 1px rgba(0,0,0,0.04);
  padding: 28px 24px 24px;
  width: 100%;
  max-width: 340px;
  text-align: center;
}
.tenant-modal-logo {
  display: flex;
  justify-content: center;
  margin-bottom: 20px;
}
.tenant-modal-badge {
  width: 44px;
  height: 44px;
  border-radius: 12px;
  background: linear-gradient(135deg, var(--p-primary-100, #fde5dc), var(--p-primary-50, #fff5f2));
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 18px;
  color: var(--p-primary-600, #d45520);
  margin: 0 auto 14px;
  box-shadow: 0 4px 12px rgba(235, 101, 53, 0.18);
}
.tenant-modal-title {
  font-size: 16px;
  font-weight: 700;
  color: var(--p-surface-900, #1c1c1c);
  margin: 0 0 6px;
  letter-spacing: -0.01em;
}
.tenant-modal-subtitle {
  font-size: 13px;
  color: var(--p-surface-500, #8f9397);
  margin: 0 0 18px;
  line-height: 1.55;
}
.tenant-modal-list {
  display: flex;
  flex-direction: column;
  gap: 8px;
  margin-bottom: 18px;
  text-align: left;
}
.tenant-modal-cta {
  margin-top: 2px;
}

/* Modal entrance/exit animation */
.tenant-modal-enter-active {
  animation: tenantModalIn 0.22s cubic-bezier(0.34, 1.4, 0.64, 1);
}
.tenant-modal-leave-active {
  animation: tenantModalOut 0.16s ease-in;
}
@keyframes tenantModalIn {
  from { opacity: 0; transform: scale(0.92); }
  to   { opacity: 1; transform: scale(1); }
}
@keyframes tenantModalOut {
  from { opacity: 1; transform: scale(1); }
  to   { opacity: 0; transform: scale(0.95); }
}
</style>

