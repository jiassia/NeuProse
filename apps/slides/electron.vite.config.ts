import { exactAliases } from '../../tools/vite-exact-alias'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'

const here = dirname(fileURLToPath(import.meta.url))

const workspaceAlias = {
  '@neuprose/standalone-agent-runtime': resolve(here, '../shell/src/main/standalone-agent-runtime.ts'),

  '@neuprose/pptx-engine/table-grid': resolve(
    here,
    '../../packages/pptx-engine/src/table-grid.ts',
  ),
  '@neuprose/pptx-engine/identity': resolve(here, '../../packages/pptx-engine/src/identity.ts'),
  '@neuprose/pptx-engine/named-action': resolve(
    here,
    '../../packages/pptx-engine/src/named-action.ts',
  ),
  '@neuprose/pptx-engine/custgeom': resolve(here, '../../packages/pptx-engine/src/custgeom.ts'),
  '@neuprose/pptx-engine/background-promote': resolve(
    here,
    '../../packages/pptx-engine/src/background-promote.ts',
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
  '@neuprose/pipelines/slides': resolve(here, '../../packages/pipelines/src/slides/index.ts'),

  '@neuprose/docx-engine/metafile': resolve(here, '../../packages/docx-engine/src/metafile.ts'),
  '@neuprose/docx-engine/math': resolve(here, '../../packages/docx-engine/src/math.ts'),
}

export default defineConfig({

  main: {
    resolve: { alias: exactAliases(workspaceAlias) },

    build: { externalizeDeps: false, rollupOptions: { external: ['node:sqlite'] } },
  },
  preload: {

    plugins: [externalizeDepsPlugin({ exclude: ['@neuprose/electron-utils'] })],
  },
  renderer: {
    resolve: { alias: exactAliases(workspaceAlias) },
    plugins: [react()],
    server: {
      port: Number(process.env.SLIDES_DEV_PORT) || 5175,
      strictPort: Boolean(process.env.SLIDES_DEV_PORT),
    },
  },
})
