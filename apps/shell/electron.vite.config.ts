import { existsSync, readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'electron-vite'

/**
 * Zhihu OAuth app config for the main bundle. Sources, highest first: build-time env vars, then the
 * gitignored `zhihu-oauth.local.json` (template: `zhihu-oauth.example.json`) for development builds.
 * Public builds read only the environment variables. Missing values stay empty.
 */
function zhihuOAuthConfig() {
  const file = resolve(__dirname, 'zhihu-oauth.local.json')
  let local: Record<string, unknown> = {}
  if (process.env.NEUPROSE_PUBLIC_BUILD !== '1' && existsSync(file)) {
    try {
      const parsed: unknown = JSON.parse(readFileSync(file, 'utf8'))
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) local = parsed as Record<string, unknown>
    } catch {
      throw new Error('apps/shell/zhihu-oauth.local.json is not valid JSON')
    }
  }
  const value = (env: string, key: string) => {
    const raw = process.env[env] ?? local[key]
    return typeof raw === 'string' ? raw.trim() : ''
  }
  return {
    appId: value('NEUPROSE_ZHIHU_OAUTH_APP_ID', 'appId'),
    appKey: value('NEUPROSE_ZHIHU_OAUTH_APP_KEY', 'appKey'),
    redirectUri: value('NEUPROSE_ZHIHU_OAUTH_REDIRECT_URI', 'redirectUri'),
    accessSecret: value('NEUPROSE_ZHIHU_ACCESS_SECRET', 'accessSecret'),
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
