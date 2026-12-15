import { completionStatus, hasNextSnippetField } from '@codemirror/autocomplete'
import { Prec, StateEffect, type EditorState, type Extension } from '@codemirror/state'
import { EditorView, ViewPlugin, keymap, type ViewUpdate } from '@codemirror/view'
import { CompletionLifecycle } from '@neuprose/ai-provider/browser'
import type { CompletionTicket } from '@neuprose/ai-provider/browser'
import { dismissGhost, getActiveGhost, getExternalGhost, isLatexComposing, setExternalGhost } from './ghost-completion'
import { normalizeLatexAiSuggestion, type LatexAiSnapshot } from './ai-completion-context'

export interface LatexAiStatus { enabled: boolean; ready: boolean; configKey: string }
export interface LatexAiRequest {
  requestId: string; prefix: string; suffix: string; context?: string
  mode?: 'source' | 'prose'; length?: 'short' | 'long'
}
export type LatexAiResponse = { ok: true; text: string; configKey: string } | { ok: false; error: string }
export interface LatexAiProgress { requestId: string; configKey: string; text: string }
export interface LatexAiAdapter {
  status(): LatexAiStatus
  dependencyKey(): string
  snapshot(state: EditorState, manual: boolean, allowStaleFallback: boolean): LatexAiSnapshot | null
  request(request: LatexAiRequest): Promise<LatexAiResponse>
  cancel(requestId: string): void
  subscribeProgress?(handler: (event: LatexAiProgress) => void): () => void
  paused(): boolean
}
export const requestLongLatexCompletion = StateEffect.define<void>()
/** 设置、项目或暂停状态发生变化时，清除可见候选并中止旧请求。 */
export const invalidateLatexCompletion = StateEffect.define<void>()

const DELAY = 200
let requestSequence = 0

export function createLatexAiCompletion(adapter: LatexAiAdapter): Extension {
  const plugin = ViewPlugin.fromClass(class {
    private readonly lifecycle = new CompletionLifecycle<string>(id => adapter.cancel(id))
    private readonly unsubscribe: (() => void) | undefined
    private progress: { ticket: CompletionTicket; configKey: string; snapshot: LatexAiSnapshot; lastRaw: string; shown: string;
      valid: () => boolean; show: (text: string) => boolean } | null = null
    private timer: ReturnType<typeof setTimeout> | undefined
    private destroyed = false
    private wanted = false
    private suppressed = ''
    private retry = 0
    constructor(readonly view: EditorView) {
      this.unsubscribe = adapter.subscribeProgress?.(event => this.onProgress(event))
    }
    private onProgress(event: LatexAiProgress) {
      const progress = this.progress
      if (!progress || event.requestId !== progress.ticket.id || event.configKey !== progress.configKey ||
          !this.lifecycle.matches(progress.ticket) || !progress.valid() || typeof event.text !== 'string' ||
          !event.text.startsWith(progress.lastRaw) || event.text.length <= progress.lastRaw.length) return
      progress.lastRaw = event.text
      const candidate = normalizeLatexAiSuggestion(event.text, progress.snapshot)
      if (!candidate || !candidate.startsWith(progress.shown) || candidate === progress.shown) return
      if (progress.show(candidate)) progress.shown = candidate
    }
    private cancel() {
      clearTimeout(this.timer)
      this.timer = undefined
      this.progress = null
      this.lifecycle.cancel()
    }
    private ready(): boolean {
      const state = this.view.state, status = adapter.status()
      return !this.destroyed && this.view.hasFocus && !adapter.paused() && status.enabled && status.ready &&
        !!status.configKey && !state.readOnly && state.facet(EditorView.editable) && !isLatexComposing(this.view) &&
        state.selection.ranges.length === 1 && state.selection.main.empty && !completionStatus(state) && !hasNextSnippetField(state)
    }
    private queue(manual = false, delay = DELAY) {
      clearTimeout(this.timer)
      this.timer = setTimeout(() => void this.run(manual), delay)
    }
    private contextKey(snapshot: LatexAiSnapshot, configKey: string, dependency: string, manual: boolean): string {
      return JSON.stringify([configKey, dependency, manual, snapshot.mode, snapshot.prefix, snapshot.suffix, snapshot.context])
    }
    private async run(manual: boolean) {
      this.timer = undefined
      if (!this.ready()) return
      const state = this.view.state, status = adapter.status(), dependency = adapter.dependencyKey()
      const snapshot = adapter.snapshot(state, manual, this.retry >= 3)
      if (!snapshot) {
        if (this.retry++ < 3) this.queue(manual, 300)
        return
      }
      this.retry = 0
      const key = this.contextKey(snapshot, status.configKey, dependency, manual)
      if (!manual && key === this.suppressed) return
      if (manual) this.suppressed = ''
      const expectedDoc = state.doc, pos = state.selection.main.head
      const valid = () => !this.destroyed && adapter.status().ready && adapter.status().enabled &&
        adapter.status().configKey === status.configKey && !adapter.paused() && adapter.dependencyKey() === dependency
      const show = (text: string): boolean => {
        if (!this.ready() || !valid() || this.view.state.doc !== expectedDoc || this.view.state.selection.main.head !== pos) return false
        this.view.dispatch({ effects: setExternalGhost.of({ pos, text, validate: valid }) })
        return true
      }
      const clearProgress = (shown: string) => {
        if (shown && !this.destroyed && this.view.state.doc === expectedDoc && this.view.state.selection.main.head === pos &&
            getExternalGhost(this.view.state)?.text === shown) this.view.dispatch({ effects: dismissGhost.of() })
      }
      const cached = this.lifecycle.get(key)
      if (cached !== undefined) { this.wanted = false; show(cached); return }
      this.cancel()
      const id = `latex-${Date.now().toString(36)}-${(++requestSequence).toString(36)}`
      const ticket = this.lifecycle.begin(id)
      if (manual) this.progress = { ticket, configKey: status.configKey, snapshot, lastRaw: '', shown: '', valid, show }
      try {
        const response = await adapter.request({ requestId: id, prefix: snapshot.prefix, suffix: snapshot.suffix,
          context: snapshot.context, mode: snapshot.mode, length: manual ? 'long' : 'short' })
        if (!this.lifecycle.finish(ticket)) return
        this.wanted = false
        const progress = this.progress
        this.progress = null
        if (!valid() || !response.ok || response.configKey !== status.configKey ||
            (progress?.lastRaw && !response.text.startsWith(progress.lastRaw))) {
          clearProgress(progress?.shown ?? '')
          return
        }
        const text = normalizeLatexAiSuggestion(response.text, snapshot)
        if (!text || (progress?.shown && !text.startsWith(progress.shown))) {
          clearProgress(progress?.shown ?? '')
          return
        }
        this.lifecycle.remember(key, text)
        show(text)
      } catch {
        if (this.lifecycle.finish(ticket)) {
          const shown = this.progress?.shown ?? ''
          this.progress = null; this.wanted = false
          clearProgress(shown)
        }
      }
    }
    update(update: ViewUpdate) {
      let manual = false, invalidated = false, dismissed = false
      for (const tr of update.transactions) for (const effect of tr.effects) {
        if (effect.is(requestLongLatexCompletion)) manual = true
        if (effect.is(invalidateLatexCompletion)) invalidated = true
        if (effect.is(dismissGhost)) dismissed = true
      }
      if (invalidated) { this.cancel(); this.suppressed = ''; this.wanted = false; this.retry = 0; this.lifecycle.clearCache() }
      if (dismissed && !invalidated) {
        const snapshot = adapter.snapshot(update.startState, false, true)
        if (snapshot) this.suppressed = this.contextKey(snapshot, adapter.status().configKey, adapter.dependencyKey(), false)
        this.cancel(); this.wanted = false
      }
      if (manual) {
        if (this.progress?.valid() && !update.docChanged && !update.selectionSet) return
        this.cancel(); this.retry = 0; this.wanted = true; this.queue(true, 0); return
      }
      if (update.focusChanged && !update.view.hasFocus) { this.cancel(); this.wanted = false; return }
      if (update.docChanged || update.selectionSet) {
        this.cancel()
        if (update.docChanged) {
          const typed = update.transactions.some(tr => tr.isUserEvent('input.type'))
          this.wanted = typed && !getActiveGhost(update.state)
          this.retry = 0
        } else this.wanted = false
      }
      if (this.lifecycle.pending && (completionStatus(update.state) || hasNextSnippetField(update.state) || isLatexComposing(update.view))) this.cancel()
      if (this.wanted && !this.lifecycle.pending && !this.timer && this.ready()) this.queue()
    }
    interrupt() { this.cancel(); this.wanted = false; this.retry = 0 }
    compositionEnd() { if (this.wanted) this.queue(false, DELAY) }
    destroy() { this.destroyed = true; this.cancel(); this.unsubscribe?.() }
  }, {
    eventObservers: {
      compositionstart(_event, view) { view.plugin(plugin)?.interrupt() },
      compositionend(_event, view) { view.plugin(plugin)?.compositionEnd() },
      keydown(event, view) {
        if ((event.key === 'Escape' || event.key === 'Tab') && !event.isComposing && event.keyCode !== 229 &&
            !event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey &&
            !isLatexComposing(view) && !getActiveGhost(view.state) && !completionStatus(view.state))
          view.plugin(plugin)?.interrupt()
      },
    },
  })
  return [plugin, Prec.high(keymap.of([{
    key: 'Alt-\\', run(view) {
      if (!adapter.status().ready || adapter.paused() || isLatexComposing(view)) return false
      view.dispatch({ effects: requestLongLatexCompletion.of() })
      return true
    },
  }]))]
}
