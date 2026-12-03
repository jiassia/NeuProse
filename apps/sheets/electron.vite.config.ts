import { exactAliases } from '../../tools/vite-exact-alias'
import react from '@vitejs/plugin-react'
import { resolve } from 'node:path'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'

export default defineConfig({
  main: {
    resolve: { alias: exactAliases({ '@neuprose/standalone-agent-runtime': resolve(__dirname, '../shell/src/main/standalone-agent-runtime.ts') }) },

    build: { externalizeDeps: false, rollupOptions: { external: ['node:sqlite'] } },
  },
  preload: {

    plugins: [externalizeDepsPlugin({ exclude: ['@neuprose/electron-utils'] })],
  },
  renderer: {
    plugins: [react()],
  },
})
