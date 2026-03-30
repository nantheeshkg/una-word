/**
 * Service singletons for the NSwag-generated API client.
 *
 * Base URL defaults to /una_proxy (Rails proxy).
 * Set UNA_API_BASE_URL env var at build time to call the Una API directly.
 */
import axios from 'axios'
import type { AxiosInstance, InternalAxiosRequestConfig } from 'axios'
import { useAuth } from '../auth/useAuth'
import { usePivotStore } from '../composables/usePivotStore'
import {
  AiServiceProxy,
  MetaServiceProxy,
  ModelServiceProxy,
  QueryServiceProxy,
  SecurityServiceProxy,
} from './client'

declare const __UNA_API_BASE_URL__: string
const BASE_URL = __UNA_API_BASE_URL__

const getCsrfToken = (): string => {
  const meta = document.querySelector('meta[name="csrf-token"]')
  return meta ? meta.getAttribute('content') || '' : ''
}

const axiosInstance: AxiosInstance = axios.create()

axiosInstance.interceptors.request.use((config: InternalAxiosRequestConfig) => {
  const auth = useAuth()
  const { state } = usePivotStore()

  const apiToken = auth.state.session?.xApiToken || state.unaApiToken
  if (apiToken) {
    config.headers.set('x-api-token', apiToken)
  }

  // x-tenant: use session value only — no fallback to a hardcoded default
  const tenant = auth.state.session?.tenant
  if (tenant) {
    config.headers.set('x-tenant', tenant)
  }

  if (auth.state.session?.accessToken) {
    config.headers.set('Authorization', `Bearer ${auth.state.session.accessToken}`)
  }

  if (auth.state.session?.impersonate) {
    config.headers.set('x-impersonate', auth.state.session.impersonate)
  }

  const csrf = getCsrfToken()
  if (csrf) {
    config.headers.set('X-CSRF-Token', csrf)
  }

  return config
})

export const AiService = new AiServiceProxy(BASE_URL, axiosInstance)
export const MetaService = new MetaServiceProxy(BASE_URL, axiosInstance)
export const ModelService = new ModelServiceProxy(BASE_URL, axiosInstance)
export const QueryService = new QueryServiceProxy(BASE_URL, axiosInstance)
export const SecurityService = new SecurityServiceProxy(BASE_URL, axiosInstance)
