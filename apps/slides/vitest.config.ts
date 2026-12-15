import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitest/config'

const here = dirname(fileURLToPath(import.meta.url))

export default defineConfig({

  resolve: {
    alias: {
      konva: resolve(here, '../../node_modules/konva/lib/index.js'),

      '@neuprose/pptx-engine/table-grid': resolve(
        here,
        '../../packages/pptx-engine/src/table-grid.ts',
      ),
      '@neuprose/pptx-engine/identity': resolve(
        here,
        '../../packages/pptx-engine/src/identity.ts',
      ),
      '@neuprose/pptx-engine/named-action': resolve(
        here,
        '../../packages/pptx-engine/src/named-action.ts',
      ),
      '@neuprose/pptx-engine/background-promote': resolve(
        here,
        '../../packages/pptx-engine/src/background-promote.ts',
      ),
      '@neuprose/pptx-engine/custgeom': resolve(
        here,
        '../../packages/pptx-engine/src/custgeom.ts',
      ),
      '@neuprose/pptx-engine/model3d': resolve(here, '../../packages/pptx-engine/src/model3d.ts'),
      '@neuprose/pptx-engine/chart-workbook': resolve(
        here,
        '../../packages/pptx-engine/src/chart-workbook.ts',
      ),
      '@neuprose/pptx-engine': resolve(here, '../../packages/pptx-engine/src/index.ts'),
      '@neuprose/pptx-ops/op-docs': resolve(here, '../../packages/pptx-ops/src/op-docs.ts'),
      '@neuprose/pptx-ops/font-size': resolve(here, '../../packages/pptx-ops/src/font-size.ts'),
      '@neuprose/pptx-ops': resolve(here, '../../packages/pptx-ops/src/index.ts'),
      '@neuprose/pptx-render/preset-geometry': resolve(
        here,
        '../../packages/pptx-render/src/preset-geometry.ts',
      ),
      '@neuprose/pptx-render': resolve(here, '../../packages/pptx-render/src/index.ts'),
      '@neuprose/pipelines/slides/layout-audit': resolve(
        here,
        '../../packages/pipelines/src/slides/layout-audit.ts',
      ),
      '@neuprose/pipelines/slides/speaking-plan': resolve(
        here,
        '../../packages/pipelines/src/slides/speaking-plan.ts',
      ),
      '@neuprose/pipelines/slides': resolve(here, '../../packages/pipelines/src/slides/index.ts'),
      '@neuprose/docx-engine/metafile': resolve(
        here,
        '../../packages/docx-engine/src/metafile.ts',
      ),
    },
  },
  test: {
    maxWorkers: 4,
    include: ['tests/**/*.test.ts'],
    environment: 'jsdom',
    testTimeout: 20000,
  },
})
