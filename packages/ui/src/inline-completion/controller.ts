import { CompletionLifecycle } from '@neuprose/ai-provider/browser'

/** `prompt` predicts the rest of an Agent composer draft from its typed prefix only. */
export type InlineCompletionMode = 'markdown' | 'word' | 'prompt'

export interface InlineCompletionApi {
  getStatus(): Promise<{ enabled: boolean; configKey: string; promptEnabled?: boolean; acceptKey?: 'Tab' | 'Alt+Enter' }>
  request(request: {
    requestId: string
    prefix: string
    suffix: string
    context: string
    mode: InlineCompletionMode
  }): Promise<{ text: string; configKey?: string }>
  cancel(requestId: string): void | Promise<unknown>
  onSettingsChanged?(handler: () => void): () => void
}

export interface InlineCompletionSnapshot {
  /** Full textarea value, or the bounded prefix/suffix text window for rich text. */
  text: string
  /** Textarea offset or ProseMirror document position, respectively. */
  pos: number
  prefix: string
  suffix: string
  context: string
  documentKey: string
}

export interface InlineCompletionHandle {
  invalidate(): void
  destroy(): void
}

export interface InlineCompletionOptions {
  api: InlineCompletionApi
  mode: InlineCompletionMode
  getDocumentKey?: () => string | null | undefined
  hasPriorityInteraction?: () => boolean
  normalizeSuggestion?: (raw: string, snapshot: InlineCompletionSnapshot) => string
  debounceMs?: number
  allowMultiline?: boolean
}

export interface InlineCompletionHost {
  capture(): InlineCompletionSnapshot | null
  current(snapshot: InlineCompletionSnapshot): boolean
  show(text: string, snapshot: InlineCompletionSnapshot): void
  clear(): void
  visible?(): boolean
  insert(text: string, snapshot: InlineCompletionSnapshot): boolean
}

interface Candidate {
  snapshot: InlineCompletionSnapshot
  text: string
  configKey: string
  acceptKey: 'Tab' | 'Alt+Enter'
}

let requestSequence = 0

/** Request coordination is independent of the editor and its document model. */
export function createInlineCompletionController(options: InlineCompletionOptions, host: InlineCompletionHost) {
  const lifecycle = new CompletionLifecycle<string>((id) => {
    try { void Promise.resolve(options.api.cancel(id)).catch(() => {}) } catch { /* Already invalidated locally. */ }
  })
  let epoch = 0
  let scopeVersion = 0
  let timer: ReturnType<typeof setTimeout> | undefined
  let wanted: InlineCompletionSnapshot | null = null
  let candidate: Candidate | null = null
  let configKey = ''
  let suppressed = ''
  let destroyed = false

  const keyOf = (snapshot: InlineCompletionSnapshot, config: string) => JSON.stringify([
    options.mode, config, snapshot.documentKey, snapshot.prefix, snapshot.suffix, snapshot.context,
  ])
  const valid = (snapshot: InlineCompletionSnapshot) => !destroyed && host.current(snapshot)
  const priority = () => {
    try { return !!options.hasPriorityInteraction?.() } catch { return true }
  }
  const clear = () => { candidate = null; host.clear() }
  const stop = () => {
    epoch++
    if (timer !== undefined) clearTimeout(timer)
    timer = undefined
    wanted = null
    lifecycle.cancel()
  }
  const invalidate = () => {
    scopeVersion++
    stop()
    clear()
    configKey = ''
    suppressed = ''
    lifecycle.clearCache()
  }
  const show = (snapshot: InlineCompletionSnapshot, text: string, key: string, acceptKey: Candidate['acceptKey']) => {
    if (!text || !valid(snapshot) || priority()) return false
    candidate = { snapshot, text, configKey: key, acceptKey }
    host.show(text, snapshot)
    return true
  }
  const normalize = (raw: string, snapshot: InlineCompletionSnapshot) => {
    if (typeof raw !== 'string') return ''
    let result = raw.replace(/\r\n?/g, '\n')
    if (options.normalizeSuggestion) result = options.normalizeSuggestion(result, snapshot)
    if (typeof result !== 'string') return ''
    result = options.allowMultiline ? result : (result.split('\n', 1)[0] ?? '')
    if (result.length > (options.allowMultiline ? 4000 : 240)) return ''
    // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
    result = result.replace(/[\u0000-\u0008\u000b-\u001f\u007f]/g, '')
    return result.trim() ? result : ''
  }
  const run = async (snapshot: InlineCompletionSnapshot, generation: number) => {
    if (generation !== epoch) return
    timer = undefined
    try {
      if (!valid(snapshot) || priority()) return
      const status = await options.api.getStatus()
      if (generation !== epoch || !valid(snapshot) || priority() || !status.enabled || !status.configKey) return
      configKey = status.configKey
      const cacheKey = keyOf(snapshot, configKey)
      if (cacheKey === suppressed) return
      const cached = lifecycle.get(cacheKey)
      if (cached !== undefined) {
        // Structural checks can depend on text outside the bounded request window.
        show(snapshot, normalize(cached, snapshot), configKey, status.acceptKey ?? 'Tab')
        return
      }
      const id = `${options.mode}-${Date.now().toString(36)}-${(++requestSequence).toString(36)}`
      const ticket = lifecycle.begin(id)
      const response = await options.api.request({ requestId: id, prefix: snapshot.prefix, suffix: snapshot.suffix,
        context: snapshot.context, mode: options.mode })
      if (!lifecycle.finish(ticket) || generation !== epoch || !valid(snapshot) || !response.text ||
          (response.configKey !== undefined && response.configKey !== status.configKey)) return
      // Electron checks the config again before returning a signed configKey.
      const fresh = response.configKey && options.api.onSettingsChanged ? status : await options.api.getStatus()
      if (generation !== epoch || !valid(snapshot) || priority() || !fresh.enabled || fresh.configKey !== status.configKey) return
      const text = normalize(response.text, snapshot)
      if (!text) return
      if (response.text.length <= 24_000) lifecycle.remember(cacheKey, response.text)
      show(snapshot, text, status.configKey, fresh.acceptKey ?? 'Tab')
    } catch {
      // Completion is optional; a failed request does not change editor input.
    } finally {
      if (generation === epoch) {
        wanted = null
        if (lifecycle.pending) lifecycle.cancel()
      }
    }
  }
  const typed = (previous?: Candidate | null, inserted?: string | null, settledMs = 0) => {
    const existing = wanted ?? candidate?.snapshot
    if (existing && valid(existing) && !priority()) return
    stop()
    clear()
    const snapshot = host.capture()
    if (!snapshot || !valid(snapshot) || priority()) return
    if (previous && inserted && previous.configKey === configKey && previous.text.startsWith(inserted) &&
        snapshot.documentKey === previous.snapshot.documentKey && snapshot.pos === previous.snapshot.pos + inserted.length &&
        snapshot.prefix === (previous.snapshot.prefix + inserted).slice(-4000) && snapshot.suffix === previous.snapshot.suffix) {
      const remaining = previous.text.slice(inserted.length)
      if (remaining) show(snapshot, remaining, previous.configKey, previous.acceptKey)
      return
    }
    wanted = snapshot
    const generation = epoch
    timer = setTimeout(() => void run(snapshot, generation), Math.max(0, (options.debounceMs ?? 200) - settledMs))
  }
  const accept = () => {
    const selected = candidate
    if (!selected || !valid(selected.snapshot) || selected.configKey !== configKey || priority() || host.visible?.() === false) {
      if (selected) { stop(); clear() }
      return false
    }
    stop()
    clear()
    try { return host.insert(selected.text, selected.snapshot) } catch { return false }
  }
  const dismiss = () => {
    if (!candidate) {
      if (wanted) stop()
      return false
    }
    suppressed = keyOf(candidate.snapshot, candidate.configKey)
    stop()
    clear()
    return true
  }
  const check = () => {
    const snapshot = candidate?.snapshot ?? wanted
    if (snapshot && (!valid(snapshot) || priority())) { stop(); clear() }
  }
  const settingsUnsubscribe = options.api.onSettingsChanged?.(invalidate)
  return {
    typed, accept, dismiss, check, invalidate,
    get scopeVersion() { return scopeVersion },
    interrupt() { stop(); clear() },
    candidate: () => candidate,
    destroy() {
      if (destroyed) return
      destroyed = true
      invalidate()
      settingsUnsubscribe?.()
    },
  }
}

export type InlineCompletionController = ReturnType<typeof createInlineCompletionController>
