import { resolve } from 'node:path'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'electron-vite'

// Desktop binaries (including local dev builds) are distributable. Never put OAuth
// secrets in Vite's compile-time define: runtime settings/environment handle them.
function zhihuOAuthConfig() {
  return {
    appId: process.env.NEUPROSE_ZHIHU_OAUTH_APP_ID?.trim() ?? '',
    redirectUri: process.env.NEUPROSE_ZHIHU_OAUTH_REDIRECT_URI?.trim() ?? '',
    appKey: '',
    accessSecret: '',
  }
}

export default defineConfig({
  main: {
    define: { __NEUPROSE_ZHIHU_OAUTH__: JSON.stringify(zhihuOAuthConfig()) },
    build: { rollupOptions: { external: ['node:sqlite'] } },
  },
  preload: {
    build: {
      rollupOptions: {
        input: {
          index: resolve(__dirname, 'src/preload/index.ts'),
          'pdf-password': resolve(__dirname, 'src/preload/pdf-password.ts'),
        },
      },
    },
  },
  renderer: {
    plugins: [react()],
    build: {
      rollupOptions: {
        input: {
          index: resolve(__dirname, 'src/renderer/index.html'),
          'extensions-overlay': resolve(__dirname, 'src/renderer/extensions-overlay.html'),
          'pdf-password': resolve(__dirname, 'src/renderer/pdf-password.html'),
        },
      },
    },
    server: {
      port: Number(process.env.SHELL_DEV_PORT) || 5199,
      strictPort: Boolean(process.env.SHELL_DEV_PORT),
    },
  },
})
