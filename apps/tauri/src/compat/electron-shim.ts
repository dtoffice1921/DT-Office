/**
 * Stand-in for the `electron` module inside the rebuilt preloads (aliased in
 * scripts/build-web.mjs). Exposes the names the preloads import.
 */
import { contextBridge, IpcRendererShim, webFrame, webUtils } from './ipc-renderer'
import { createDocsHandlers } from './docs-handlers'
import { createImageHandlers } from './image-handlers'
import { createJsHandlers } from './js-handlers'
import { tauriTransport } from './tauri-transport'

export const ipcRenderer = new IpcRendererShim(tauriTransport, {
  ...createJsHandlers(),
  ...createDocsHandlers(),
  ...createImageHandlers(),
})

export { contextBridge, webFrame, webUtils }

export default { ipcRenderer, contextBridge, webFrame, webUtils }
