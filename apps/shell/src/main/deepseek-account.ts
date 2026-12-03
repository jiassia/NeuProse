import { app, ipcMain, safeStorage, shell } from 'electron'
import { createHash, randomUUID } from 'node:crypto'
import { mkdir, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { registerDeepSeekAccountChat, type AiChatResponse } from '@neuprose/ai-provider'
import { RuntimeError } from '@neuprose/agent-runtime'
import type { DeepSeekAccountState } from '../shared/deepseek-account'

const platformOrigin = 'https://platform.deepseek.com'
const grantKey = 'deepseek-account-platform/default'
const deviceKey = 'deepseek-account-platform/device'
type Client = { version: string; locale: string; timezoneOffsetSeconds: number }
type State = Omit<DeepSeekAccountState, 'attempt'> & {
  attempt: (NonNullable<DeepSeekAccountState['attempt']> & { authorizeUrl?: string }) | null
}
type Service = {
  state(): Promise<State>
  start(client: Client): Promise<State>
  cancel(id: string): Promise<State>
  signOut(client: Client): Promise<State>
  token(): Promise<string | undefined>
  reject(token: string): Promise<unknown>
  models(): Promise<Array<{ id: string; name: string }>>
  chat(input: { model: string; system: string; user: string; signal: AbortSignal }): Promise<string>
  close(): Promise<void>
}

function validateAuthorizePage(value: string): URL {
  const url = new URL(value)
  if (url.origin !== platformOrigin || url.pathname !== '/dsh/authorize' || url.username || url.password)
    throw new Error('Invalid DeepSeek authorization page')
  return url
}

export type DeepSeekAccountService = ReturnType<typeof installDeepSeekAccount>

export function installDeepSeekAccount(runtimeDirectory: string, userData: string) {
  const folder = join(userData, 'provider-credentials')
  let generation = randomUUID()
  let starting: Promise<Service> | undefined
  let browserTask: Promise<DeepSeekAccountState> | undefined
  let openedAttempt: string | undefined
  const client = () => ({ version: app.getVersion(), locale: app.getLocale(),
    timezoneOffsetSeconds: -new Date().getTimezoneOffset() * 60 })

  const recordPath = (key: string) => {
    if (key === grantKey) return join(folder, 'deepseek-account.bin')
    if (key === deviceKey) return join(folder, 'deepseek-device.bin')
    throw new Error('Invalid DeepSeek credential record')
  }
  const requireEncryption = () => {
    if (!safeStorage.isEncryptionAvailable() ||
      (process.platform === 'linux' && safeStorage.getSelectedStorageBackend() === 'basic_text'))
      throw new Error('DeepSeek account sign-in requires the operating system credential store')
  }
  const load = async (): Promise<Service> => {
    requireEncryption()
    const name = 'deepseek-account.mjs'
    const file = join(runtimeDirectory, name)
    const manifest = JSON.parse(await readFile(join(runtimeDirectory, 'manifest.json'), 'utf8'))
    if (manifest.files?.[name] !== createHash('sha256').update(await readFile(file)).digest('hex'))
      throw new Error('DeepSeek account runtime integrity check failed')
    const module = await import(/* @vite-ignore */ pathToFileURL(file).href)
    return module.createDeepSeekAccount({
      platform: process.platform === 'win32' || process.platform === 'darwin' ? process.platform : null,
      async read(key: string) {
        const bytes = await readFile(recordPath(key)).catch((error: NodeJS.ErrnoException) => {
          if (error.code === 'ENOENT') return undefined
          throw error
        })
        return bytes && JSON.parse(safeStorage.decryptString(bytes))
      },
      async write(key: string, value: unknown) {
        const file = recordPath(key)
        if (value === undefined) await rm(file, { force: true })
        else {
          await mkdir(folder, { recursive: true, mode: 0o700 })
          const tmp = `${file}.${randomUUID()}.tmp`
          try {
            await writeFile(tmp, safeStorage.encryptString(JSON.stringify(value)), { flag: 'wx', mode: 0o600 })
            await rename(tmp, file)
          } finally {
            await rm(tmp, { force: true })
          }
        }
        if (key === grantKey) generation = randomUUID()
      },
    })
  }
  const service = () => starting ??= load().catch(error => { starting = undefined; throw error })
  const publicState = (state: State): DeepSeekAccountState => ({
    status: state.status,
    attempt: state.attempt && {
      id: state.attempt.id, phase: state.attempt.phase, errorCode: state.attempt.errorCode,
    },
  })
  const startInBrowser = () => browserTask ??= (async () => {
    const backend = await service()
    let current = await backend.state()
    if (current.status === 'credential-stored') return publicState(current)
    current = await backend.start(client())
    while (current.attempt?.phase === 'initializing') {
      await new Promise(resolve => setTimeout(resolve, 150))
      current = await backend.state()
    }
    const attempt = current.attempt
    if (attempt?.phase === 'waiting-browser' && attempt.authorizeUrl && openedAttempt !== attempt.id) {
      try {
        await shell.openExternal(validateAuthorizePage(attempt.authorizeUrl).href)
        openedAttempt = attempt.id
      } catch {
        await backend.cancel(attempt.id)
        throw new Error('Could not open DeepSeek authorization in the system browser')
      }
    }
    return publicState(current)
  })().finally(() => { browserTask = undefined })
  const bind = (name: string, fn: () => Promise<unknown>) => ipcMain.handle(name, (event) => {
    if (!event.senderFrame || event.senderFrame !== event.sender.mainFrame) throw new Error('Unauthorized settings frame')
    return fn().catch(() => {
      throw new Error('DeepSeek account service unavailable. Check the network and operating system credential store.')
    })
  })
  bind('ai:deepseek-account-state', async () => publicState(await (await service()).state()))
  bind('ai:deepseek-account-start', startInBrowser)
  bind('ai:deepseek-account-cancel', async () => {
    const backend = await service()
    const attempt = (await backend.state()).attempt
    return publicState(attempt ? await backend.cancel(attempt.id) : await backend.state())
  })
  bind('ai:deepseek-account-sign-out', async () => publicState(await (await service()).signOut(client())))
  bind('ai:deepseek-account-models', async () => (await service()).models())

  const unregisterChat = registerDeepSeekAccountChat(async (input): Promise<AiChatResponse> => {
    try {
      const backend = await service()
      if (!await backend.token()) return { ok: false, error: '请先登录 DeepSeek 账号。' }
      const model = input.model === 'deep-seek-v4.1-flash' ? 'deepseek-flash' : input.model
      if (!model.trim()) return { ok: false, error: '请选择 DeepSeek 模型。' }
      const timeout = AbortSignal.timeout(45_000)
      const signal = input.signal ? AbortSignal.any([input.signal, timeout]) : timeout
      return { ok: true, content: await backend.chat({ ...input, model, signal }) }
    } catch {
      const backend = await starting?.catch(() => undefined)
      if (backend && !await backend.token().catch(() => undefined))
        return { ok: false, error: 'DeepSeek 登录已失效，请重新登录。' }
      return { ok: false, error: 'DeepSeek 账号调用失败，请检查模型权限、账号余额或网络。' }
    }
  })
  return {
    async session() {
      let ready: boolean
      try { ready = Boolean(await (await service()).token()) }
      catch { throw new RuntimeError('MODEL_UNAVAILABLE', '无法读取 DeepSeek 登录状态，请检查系统凭证存储。') }
      if (!ready) throw new RuntimeError('ACCOUNT_SIGN_IN_REQUIRED', '请在模型供应商设置中登录 DeepSeek 账号。')
      return generation
    },
    async getToken(session: string) {
      if (session !== generation || !starting) return undefined
      const token = await (await starting).token()
      return session === generation ? token : undefined
    },
    async rejectToken(session: string, token: string) {
      if (session === generation && starting) await (await starting).reject(token)
    },
    async close() {
      unregisterChat()
      for (const name of ['state', 'start', 'cancel', 'sign-out', 'models']) ipcMain.removeHandler(`ai:deepseek-account-${name}`)
      await (await starting?.catch(() => undefined))?.close()
    },
  }
}
