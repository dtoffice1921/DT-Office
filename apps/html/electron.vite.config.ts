import react from '@vitejs/plugin-react'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'

export default defineConfig({
  // @dtoffice/i18n and @dtoffice/electron-utils ship as TS source — must be bundled
  main: {
    plugins: [externalizeDepsPlugin({ exclude: ['@dtoffice/i18n', '@dtoffice/electron-utils'] })],
  },
  preload: {
    plugins: [externalizeDepsPlugin({ exclude: ['@dtoffice/i18n', '@dtoffice/electron-utils'] })],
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
    server: {
      port: Number(process.env.HTML_DEV_PORT) || 5178,
      strictPort: Boolean(process.env.HTML_DEV_PORT),
    },
  },
})
