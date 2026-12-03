import { exactAliases } from '../../tools/vite-exact-alias'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'
import { dirname, join } from 'node:path'
import react from '@vitejs/plugin-react'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'
import { normalizePath } from 'vite'
import { viteStaticCopy } from 'vite-plugin-static-copy'

const require = createRequire(import.meta.url)
const pdfjsRoot = dirname(dirname(require.resolve('pdfjs-dist/package.json')))

const pdfjsDir = (sub: string) => normalizePath(join(pdfjsRoot, 'pdfjs-dist', sub))

export default defineConfig({

  main: {
    resolve: { alias: exactAliases({ '@neuprose/standalone-agent-runtime': fileURLToPath(new URL('../shell/src/main/standalone-agent-runtime.ts', import.meta.url)) }) },

    build: { externalizeDeps: false, rollupOptions: { external: ['node:sqlite'] } },
  },
  preload: {

    plugins: [externalizeDepsPlugin({ exclude: ['@neuprose/i18n', '@neuprose/electron-utils'] })],
  },
  renderer: {
    plugins: [
      react(),
      viteStaticCopy({
        targets: [
          { src: pdfjsDir('cmaps'), dest: 'pdfjs' },
          { src: pdfjsDir('standard_fonts'), dest: 'pdfjs' },
          { src: pdfjsDir('wasm'), dest: 'pdfjs' },
        ],
      }),
    ],
    server: {
      port: Number(process.env.PDF_DEV_PORT) || 5176,
      strictPort: Boolean(process.env.PDF_DEV_PORT),
    },
  },
})
