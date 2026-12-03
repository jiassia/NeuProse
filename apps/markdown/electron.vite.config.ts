import { exactAliases } from '../../tools/vite-exact-alias'
import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'

const TIPTAP_DEDUPE = [
  '@tiptap/core',
  '@tiptap/pm',
  '@tiptap/react',
  '@tiptap/extensions',
  '@tiptap/extension-list',
  '@tiptap/extension-table',
  '@tiptap/extension-image',
  '@tiptap/suggestion',
  '@tiptap/markdown',
  '@tiptap/extension-highlight',
  '@tiptap/extension-code-block',
]

export default defineConfig({

  main: {
    resolve: { alias: exactAliases({ '@neuprose/standalone-agent-runtime': fileURLToPath(new URL('../shell/src/main/standalone-agent-runtime.ts', import.meta.url)) }) },

    build: { externalizeDeps: false, rollupOptions: { external: ['node:sqlite'] } },
  },
  preload: {

    plugins: [externalizeDepsPlugin({ exclude: ['@neuprose/i18n', '@neuprose/electron-utils'] })],
  },
  renderer: {
    plugins: [react()],
    resolve: { dedupe: TIPTAP_DEDUPE },
    server: {
      port: Number(process.env.MARKDOWN_DEV_PORT) || 5177,
      strictPort: Boolean(process.env.MARKDOWN_DEV_PORT),
    },
  },
})
