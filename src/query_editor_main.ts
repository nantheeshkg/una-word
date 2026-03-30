// Vue entry point for the Model Query Editor dialog (Office.js displayDialogAsync)
// Also serves GridEditorApp when ?mode=grid is present in the URL
import { createApp } from 'vue'
import QueryEditorApp from './QueryEditorApp.vue'
import GridEditorApp from './GridEditorApp.vue'
import { registerAll } from './plugins/registerAll'
import { loader } from '@guolao/vue-monaco-editor'

// Load Monaco Editor from CDN instead of bundling workers with esbuild
loader.config({
  paths: {
    vs: 'https://cdn.jsdelivr.net/npm/monaco-editor@0.43.0/min/vs',
  },
})

declare const Office: any

const mountApp = () => {
  const params = new URLSearchParams(window.location.search)
  const mode = params.get('mode')

  // Mount GridEditorApp for ?mode=grid, otherwise default QueryEditorApp
  const AppComponent = mode === 'grid' ? GridEditorApp : QueryEditorApp

  const app = createApp(AppComponent)
  registerAll(app)
  app.mount('#query-editor-app')
}

// Office.js must be initialized before we can use messageParent.
// When running inside an Office dialog, call Office.onReady() first.
// When running standalone (dev/test), mount immediately.
if (typeof Office !== 'undefined' && Office.onReady) {
  Office.onReady(() => {
    console.log('[QueryEditorDialog] Office.onReady fired')
    mountApp()
  })
} else {
  mountApp()
}

