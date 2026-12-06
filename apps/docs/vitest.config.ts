import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitest/config'

// resolve sibling source packages by path (not via node_modules), so a git
// worktree whose node_modules is linked to another checkout still tests
// against this checkout's edits (same convention as packages/pdf2docx)
const local = (rel: string) => fileURLToPath(new URL(rel, import.meta.url))

export default defineConfig({
  resolve: {
    alias: {
      '@dtoffice/docx-engine/lazy-media': local('../../packages/docx-engine/src/lazy-media.ts'),
      '@dtoffice/docx-engine/zip-splice': local('../../packages/docx-engine/src/zip-splice.ts'),
      '@dtoffice/docx-engine': local('../../packages/docx-engine/src/index.ts'),
      '@dtoffice/font-metrics/resolve': local('../../packages/font-metrics/src/resolve.ts'),
      '@dtoffice/font-metrics/word-faces.json': local(
        '../../packages/font-metrics/word-faces.json',
      ),
      '@dtoffice/font-metrics': local('../../packages/font-metrics/src/index.ts'),
      // subpath before the bare name: string aliases are prefix replacements
      '@dtoffice/electron-utils/headless-export': local(
        '../../packages/electron-utils/src/headless-export.ts',
      ),
      '@dtoffice/electron-utils/atomic-write': local(
        '../../packages/electron-utils/src/atomic-write.ts',
      ),
      '@dtoffice/electron-utils/drop-open': local('../../packages/electron-utils/src/drop-open.ts'),
      '@dtoffice/electron-utils/safe-external-url': local(
        '../../packages/electron-utils/src/safe-external-url.ts',
      ),
      '@dtoffice/electron-utils/print-cups': local(
        '../../packages/electron-utils/src/print-cups.ts',
      ),
      '@dtoffice/electron-utils/print-job': local('../../packages/electron-utils/src/print-job.ts'),
      '@dtoffice/electron-utils/print-printers': local(
        '../../packages/electron-utils/src/print-printers.ts',
      ),
      '@dtoffice/electron-utils/printer-options': local(
        '../../packages/electron-utils/src/printer-options.ts',
      ),
      '@dtoffice/electron-utils/print-selection': local(
        '../../packages/electron-utils/src/print-selection.ts',
      ),
      '@dtoffice/electron-utils/generated-images': local(
        '../../packages/electron-utils/src/generated-images.ts',
      ),
      '@dtoffice/electron-utils/remote-image': local(
        '../../packages/electron-utils/src/remote-image.ts',
      ),
      '@dtoffice/electron-utils/safe-remote-url': local(
        '../../packages/electron-utils/src/safe-remote-url.ts',
      ),
      '@dtoffice/electron-utils': local('../../packages/electron-utils/src/index.ts'),
      '@dtoffice/ai-provider/codex-app-server': local(
        '../../packages/ai-provider/src/codex-app-server.ts',
      ),
      '@dtoffice/ai-provider/trace': local('../../packages/ai-provider/src/trace.ts'),
      '@dtoffice/ai-provider/custom-models': local(
        '../../packages/ai-provider/src/custom-models.ts',
      ),
      '@dtoffice/ai-provider/browser': local('../../packages/ai-provider/src/browser.ts'),
      '@dtoffice/ai-provider': local('../../packages/ai-provider/src/index.ts'),
      '@dtoffice/i18n': local('../../packages/i18n/src/index.ts'),
      '@dtoffice/ui': local('../../packages/ui/src/index.ts'),
    },
  },
  test: {
    include: ['tests/**/*.test.ts'],
    // the engine's display-only `effective` keys stay out of saved-model toEqual
    setupFiles: [local('../../packages/docx-engine/tests/setup-equality.ts')],
    environment: 'jsdom',
    testTimeout: 20000,
  },
})
