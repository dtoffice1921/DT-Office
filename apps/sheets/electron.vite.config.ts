import react from '@vitejs/plugin-react'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'

export default defineConfig({
  main: {
    // @dtoffice/* workspace packages ship TS source (no build step, no
    // compiled entry point) — externalizing them makes Node's ESM loader try
    // to resolve their relative imports at runtime and fail. Bundle those;
    // externalize everything else (Electron, zod, node builtins).
    plugins: [
      externalizeDepsPlugin({
        exclude: [
          '@dtoffice/ai-provider',
          '@dtoffice/agent-core',
          '@dtoffice/ai-search',
          '@dtoffice/docx-engine',
          '@dtoffice/file-parse',
          '@dtoffice/electron-utils',
          '@dtoffice/i18n',
          '@dtoffice/ui',
          '@dtoffice/pptx-render',
          '@dtoffice/xlsx-gateway',
        ],
      }),
    ],
  },
  preload: {
    // Sandboxed preload scripts cannot require arbitrary npm packages at
    // runtime, so the drop-open bridge must be bundled, not externalized.
    plugins: [externalizeDepsPlugin({ exclude: ['@dtoffice/electron-utils'] })],
  },
  renderer: {
    plugins: [
      react(),
      {
        name: 'strip-dev-ws-csp',
        apply: 'build',
        transformIndexHtml(html: string) {
          return html.replace(/\s+ws:\/\/localhost:\*/g, '').replace(/ws:\/\/localhost:\*\s*/g, '')
        },
      },
    ],
  },
})
