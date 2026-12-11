import { useEffect, useLayoutEffect, useRef } from 'react'
import type { InlineCompletionApi, InlineCompletionHandle, InlineCompletionSnapshot } from './controller'
import { attachSourceInlineCompletion } from './source'

export interface PromptPredictionOptions {
  /** The composer textarea. */
  readonly ref: { readonly current: HTMLTextAreaElement | null }
  /** Attach only when the composer can use prediction at all. Defaults to true. */
  readonly enabled?: boolean | undefined
  /** Transient states (running task, disabled send, open tool picker) that clear and suppress suggestions. */
  readonly blocked?: boolean | undefined
  /** Stable per-composer scope, such as a conversation id. A change invalidates the current candidate. */
  readonly scopeKey: string
}

const MIN_TRIMMED_CHARS = 2
const MAX_DRAFT_CHARS = 2000
const IDLE_MS = 500

function promptBridge(): InlineCompletionApi | undefined {
  if (typeof window === 'undefined') return undefined
  return (window as Window & { inlineCompletion?: InlineCompletionApi }).inlineCompletion
}

/** Suggest only with the caret at the end of a non-empty, bounded draft that is not a slash command. */
export function canPredictPrompt(text: string, pos: number): boolean {
  const trimmed = text.trim()
  return pos === text.length && text.length <= MAX_DRAFT_CHARS && trimmed.length >= MIN_TRIMMED_CHARS &&
    !trimmed.startsWith('/')
}

/** Drops an exact echo of the typed draft; the controller then keeps one short line. */
export function normalizePromptSuggestion(raw: string, snapshot: InlineCompletionSnapshot): string {
  return snapshot.prefix && raw.startsWith(snapshot.prefix) ? raw.slice(snapshot.prefix.length) : raw
}

/** Light gray Agent prompt prediction after the caret, through the optional `window.inlineCompletion` bridge. */
export function usePromptPrediction({ ref, enabled = true, blocked = false, scopeKey }: PromptPredictionOptions): void {
  const blockedRef = useRef(blocked)
  const scopeRef = useRef(scopeKey)
  const handleRef = useRef<InlineCompletionHandle | null>(null)

  useLayoutEffect(() => {
    blockedRef.current = blocked
    if (blocked) handleRef.current?.invalidate()
  }, [blocked])

  useLayoutEffect(() => {
    if (scopeRef.current === scopeKey) return
    scopeRef.current = scopeKey
    handleRef.current?.invalidate()
  }, [scopeKey])

  useEffect(() => {
    const element = ref.current
    const source = promptBridge()
    if (!enabled || !element || !source) return
    // Only the typed prefix leaves the composer: no suffix, context, history or attachments.
    const api: InlineCompletionApi = {
      getStatus: async () => {
        const status = await source.getStatus()
        return { ...status, enabled: status.promptEnabled === true }
      },
      request: (request) => source.request({ requestId: request.requestId, prefix: request.prefix, suffix: '',
        context: '', mode: 'prompt' }),
      cancel: (id) => source.cancel(id),
      ...(source.onSettingsChanged ? { onSettingsChanged: (handler: () => void) => source.onSettingsChanged!(handler) } : {}),
    }
    const handle = attachSourceInlineCompletion({
      element,
      api,
      mode: 'prompt',
      debounceMs: IDLE_MS,
      getDocumentKey: () => scopeRef.current,
      hasPriorityInteraction: () => blockedRef.current,
      canSuggest: canPredictPrompt,
      normalizeSuggestion: normalizePromptSuggestion,
    })
    handleRef.current = handle
    return () => {
      if (handleRef.current === handle) handleRef.current = null
      handle.destroy()
    }
  }, [enabled, ref])
}
