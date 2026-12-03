import { createRequire } from 'node:module'
import { dirname, join, resolve } from 'node:path'
import react from '@vitejs/plugin-react'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'
import { normalizePath } from 'vite'
import { viteStaticCopy } from 'vite-plugin-static-copy'

const require = createRequire(import.meta.url)
const pdfjsRoot = dirname(dirname(require.resolve('pdfjs-dist/package.json')))
const pdfjsDir = (sub: string) => normalizePath(join(pdfjsRoot, 'pdfjs-dist', sub))

export default defineConfig({
  main: {
    build: { lib: { entry: resolve('src/main/latex-main.ts') }, externalizeDeps: false },
  },
  preload: {
    plugins: [
      externalizeDepsPlugin({
        exclude: [
          '@neuprose/ai-provider',
          '@neuprose/electron-utils',
          '@neuprose/i18n',
          '@neuprose/ui',
          '@neuprose/zip-gate',
        ],
      }),
    ],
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
      port: Number(process.env.LATEX_DEV_PORT) || 5178,
      strictPort: Boolean(process.env.LATEX_DEV_PORT),
    },
  },
})
