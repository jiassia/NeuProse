import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitest/config'

const local = (rel: string) => fileURLToPath(new URL(rel, import.meta.url))

export default defineConfig({
  resolve: {
    alias: {
      '@neuprose/docx-engine/lazy-media': local('../../packages/docx-engine/src/lazy-media.ts'),
      '@neuprose/docx-engine/zip-splice': local('../../packages/docx-engine/src/zip-splice.ts'),
      '@neuprose/docx-engine': local('../../packages/docx-engine/src/index.ts'),
      '@neuprose/font-metrics/resolve': local('../../packages/font-metrics/src/resolve.ts'),
      '@neuprose/font-metrics/word-faces.json': local(
        '../../packages/font-metrics/word-faces.json',
      ),
      '@neuprose/font-metrics': local('../../packages/font-metrics/src/index.ts'),

      '@neuprose/electron-utils/headless-export': local(
        '../../packages/electron-utils/src/headless-export.ts',
      ),
      '@neuprose/electron-utils/atomic-write': local(
        '../../packages/electron-utils/src/atomic-write.ts',
      ),
      '@neuprose/electron-utils/safe-external-url': local(
        '../../packages/electron-utils/src/safe-external-url.ts',
      ),
      '@neuprose/electron-utils/print-cups': local(
        '../../packages/electron-utils/src/print-cups.ts',
      ),
      '@neuprose/electron-utils/print-job': local(
        '../../packages/electron-utils/src/print-job.ts',
      ),
      '@neuprose/electron-utils/generated-images': local(
        '../../packages/electron-utils/src/generated-images.ts',
      ),
      '@neuprose/electron-utils/remote-image': local(
        '../../packages/electron-utils/src/remote-image.ts',
      ),
      '@neuprose/electron-utils/safe-remote-url': local(
        '../../packages/electron-utils/src/safe-remote-url.ts',
      ),
      '@neuprose/electron-utils': local('../../packages/electron-utils/src/index.ts'),
      '@neuprose/ai-provider/codex-app-server': local(
        '../../packages/ai-provider/src/codex-app-server.ts',
      ),
      '@neuprose/ai-provider/trace': local('../../packages/ai-provider/src/trace.ts'),
      '@neuprose/ai-provider/custom-models': local(
        '../../packages/ai-provider/src/custom-models.ts',
      ),
      '@neuprose/ai-provider/browser': local('../../packages/ai-provider/src/browser.ts'),
      '@neuprose/ai-provider': local('../../packages/ai-provider/src/index.ts'),
      '@neuprose/i18n': local('../../packages/i18n/src/index.ts'),
      '@neuprose/ui/ai-review': local('../../packages/ui/src/ai-review/review.ts'),
      '@neuprose/ui': local('../../packages/ui/src/index.ts'),
    },
  },
  test: {
    maxWorkers: 4,
    include: ['tests/**/*.test.ts'],

    setupFiles: [local('../../packages/docx-engine/tests/setup-equality.ts')],
    environment: 'jsdom',
    testTimeout: 20000,
  },
})
