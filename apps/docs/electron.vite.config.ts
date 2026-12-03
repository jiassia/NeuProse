import { exactAliases } from '../../tools/vite-exact-alias'
import { resolve } from 'node:path'
import react from '@vitejs/plugin-react'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'

const localAlias = {
  '@neuprose/standalone-agent-runtime': resolve(__dirname, '../shell/src/main/standalone-agent-runtime.ts'),
  '@neuprose/docx-engine/lazy-media': resolve(
    __dirname,
    '../../packages/docx-engine/src/lazy-media.ts',
  ),
  '@neuprose/docx-engine/zip-splice': resolve(
    __dirname,
    '../../packages/docx-engine/src/zip-splice.ts',
  ),
  '@neuprose/docx-engine': resolve(__dirname, '../../packages/docx-engine/src/index.ts'),
}

export default defineConfig({

  main: {

    build: { externalizeDeps: false, rollupOptions: { external: ['node:sqlite'] } },
    resolve: { alias: exactAliases(localAlias) },
  },
  preload: {

    plugins: [externalizeDepsPlugin({ exclude: ['@neuprose/electron-utils'] })],
  },
  renderer: {
    plugins: [react()],
    resolve: { alias: exactAliases(localAlias) },
    server: {

      port: Number(process.env.DOCS_DEV_PORT) || 5173,
      strictPort: Boolean(process.env.DOCS_DEV_PORT),
    },
  },
})
