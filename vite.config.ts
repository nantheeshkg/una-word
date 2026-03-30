// import { defineConfig } from 'vite'
// import vue from '@vitejs/plugin-vue'
// import path from "path";

// // https://vite.dev/config/
// export default defineConfig({
//   plugins: [vue()],
//   server: {
//    host: '0.0.0.0',        // ✅ allow external access (ngrok)
//    port: 5173,        // optional (default already 5173)
//    strictPort: true,   // optional but safer
//    allowedHosts: [
//      'spitefully-superindustrious-gary.ngrok-free.dev'
//    ],
//    hmr: false
//  },
//   resolve: {
//     alias: {
//       "@": path.resolve(__dirname, "./src"),
//     },
//   },
// })

import { defineConfig } from 'vite'
import vue from '@vitejs/plugin-vue'
import basicSsl from '@vitejs/plugin-basic-ssl'
import { fileURLToPath, URL } from 'node:url'
import { resolve } from 'node:path'
import { unaProxyPlugin } from './server/unaProxy'

export default defineConfig({
  plugins: [
    vue(),
    basicSsl(),
    unaProxyPlugin(),
  ],
  define: {
    // Build-time constant used by src/apiclient/services.ts (NSwag client)
    __UNA_API_BASE_URL__: JSON.stringify('/una_proxy'),
  },
  resolve: {
    alias: {
      '@': fileURLToPath(new URL('./src', import.meta.url))
    }
  },
  css: {
    preprocessorOptions: {
      scss: {
        silenceDeprecations: ['import'],
      },
    },
  },
  server: {
    port: 3000,
  },
  build: {
    rollupOptions: {
      input: {
        main: resolve(__dirname, 'index.html'),
        commands: resolve(__dirname, 'commands.html'),
        query_editor: resolve(__dirname, 'query_editor.html'),
        auth_dialog: resolve(__dirname, 'auth_dialog.html'),
        auth_complete: resolve(__dirname, 'auth_complete.html'),
        msal_dialog: resolve(__dirname, 'msal_dialog.html'),
        oauth_callback: resolve(__dirname, 'oauth_callback.html'),
        tenant_select: resolve(__dirname, 'tenant_select.html'),
      },
    },
  },
})
