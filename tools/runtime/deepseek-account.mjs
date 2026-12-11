import { Context } from '@deepseek-ai/cordis'
import { CredentialProvider, credentialKey } from '@deepseek-ai/dsh-credentials'
import Authorization from '@deepseek-ai/dsh-authorization'
import PlatformAccount from '@deepseek-ai/dsh-deepseek-account-platform'
import WebServer from '@deepseek-ai/dsh-host-webserver'
import Llm from '@deepseek-ai/dsh-llm'
import * as accountLlm from '@deepseek-ai/dsh-llm-deepseek-account'

export const inferenceOrigin = 'https://api.deepseek.com'
const allowed = new Set([
  credentialKey('deepseek-account-platform', 'default'),
  credentialKey('deepseek-account-platform', 'device'),
])

// Only account-owned records reach the app's encrypted credential store.
export async function createDeepSeekAccount({ read, write, platform, fixture }) {
  class Credentials extends CredentialProvider {
    queue = Promise.resolve()
    resolve = async () => undefined
    describe = async () => ({ configured: false, writable: false })
    set = async () => { throw new Error('Unsupported credential write') }
    unset = this.set
    listRecords = async () => []
    async describeRecord(key) {
      const record = await this.readRecord(key)
      return { configured: Boolean(record), writable: allowed.has(key), kind: record?.kind }
    }
    async readRecord(key) {
      if (allowed.has(key)) return read(key)
    }
    enqueue(operation) {
      const result = this.queue.then(operation)
      this.queue = result.catch(() => {})
      return result
    }
    modifyRecord(key, mutate) {
      return this.enqueue(async () => {
        if (!allowed.has(key)) throw new Error('Unsupported account credential record')
        const previous = await read(key)
        const next = await mutate(previous)
        if (next === undefined) return previous
        await write(key, next)
        this.notifyRecordUpdated(key)
        return next
      })
    }
    deleteRecord(key) {
      return this.enqueue(async () => {
        if (!allowed.has(key) || !await read(key)) return
        await write(key, undefined)
        this.notifyRecordUpdated(key)
      })
    }
  }
  const ctx = new Context()
  const scopes = [
    ctx.plugin(Credentials), ctx.plugin(Authorization),
    ctx.plugin(WebServer, { host: '127.0.0.1', port: 0 }),
    ctx.plugin(PlatformAccount, { desktopPlatform: platform, ...(fixture ? {
      platformOrigin: fixture.origin, inferenceOrigin: fixture.origin, allowLoopbackHttp: true,
    } : {}) }),
    ctx.plugin(Llm),
    ctx.plugin(accountLlm, { baseURL: fixture ? fixture.origin + '/anthropic' : inferenceOrigin + '/anthropic', modelsTimeoutMs: 3000 }),
  ]
  const close = async () => {
    for (const scope of [...scopes].reverse()) await scope.dispose()
  }
  try {
    for (const scope of scopes) await scope.inertia
    if (!ctx.deepseekAccount || !ctx.webServer?.port || !ctx.llm) throw new Error('DeepSeek account services failed to initialize')
  } catch (error) {
    await close()
    throw error
  }
  const account = ctx.deepseekAccount
  return {
    state: () => account.getState(),
    start: client => account.startSignIn(client, ctx.webServer.getOrigin(), 'desktop'),
    cancel: id => account.cancelSignIn(id),
    signOut: client => account.signOut(client),
    token: () => account.resolveToken(fixture?.origin ?? inferenceOrigin),
    reject: token => account.rejectToken(token),
    models: async () => (await ctx.llm.listModels('deepseek-account')).map(({ id, name }) => ({ id, name })),
    async chat({ model, system, user, signal }) {
      let text = ''
      let finish
      for await (const chunk of ctx.llm.stream({ provider: 'deepseek-account', model,
        system, messages: [{ role: 'user', content: [{ type: 'text', text: user }] }],
        reasoningEffort: 'off', maxTokens: 512, signal })) {
        if (chunk.type === 'text-delta') text += chunk.text
        if (chunk.type === 'finish') finish = chunk.reason.kind
      }
      if (!text.trim() || !finish || ['error', 'aborted'].includes(finish)) throw new Error('DeepSeek returned no test response')
      return text
    },
    close,
  }
}


