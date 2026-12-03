interface RevealWindow {
  readonly start: number
  readonly end: number
  readonly startedAt: number
}

interface TextSegment {
  readonly node: Text
  readonly start: number
  readonly end: number
  readonly text: string
}

const REVEAL_DURATION_MS = 220
const MAX_BURST_TAIL = 240
const SKIP_ANCESTOR_TAGS = new Set(['SVG', 'MATH', 'STYLE', 'SCRIPT'])

function prefersReducedMotion(): boolean {
  if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return false
  try {
    return window.matchMedia('(prefers-reduced-motion: reduce)').matches
  } catch {
    return false
  }
}

function safeSplitOffset(text: string, index: number): number {
  if (index <= 0) return 0
  if (index >= text.length) return text.length
  const prevCode = text.charCodeAt(index - 1)

  if (prevCode >= 0xd800 && prevCode <= 0xdbff) {
    return index - 1
  }
  return index
}

function collectTextSegments(root: Node): { segments: TextSegment[]; totalLen: number } {
  const segments: TextSegment[] = []
  let totalLen = 0

  const visit = (node: Node) => {
    if (node.nodeType === 1) {
      const el = node as Element
      if (SKIP_ANCESTOR_TAGS.has(el.tagName.toUpperCase())) return
      if (el.classList?.contains('ai-stream-caret') || el.classList?.contains('ai-stream-delta')) {
        return
      }
    } else if (node.nodeType === 3) {
      const textNode = node as Text
      const text = textNode.nodeValue ?? ''
      if (text.length > 0) {
        segments.push({ node: textNode, start: totalLen, end: totalLen + text.length, text })
        totalLen += text.length
      }
      return
    }
    const children = node.childNodes
    for (let i = 0; i < children.length; i += 1) {
      const child = children[i]
      if (child) visit(child)
    }
  }

  visit(root)
  return { segments, totalLen }
}

export class StreamDeltaAnimator {
  private callId = ''
  private prevLen = 0
  private windows: RevealWindow[] = []

  reset(): void {
    this.callId = ''
    this.prevLen = 0
    this.windows = []
  }

  apply(fragment: DocumentFragment, callId: string, now = Date.now()): void {
    if (prefersReducedMotion()) return

    if (callId !== this.callId) {
      this.callId = callId
      this.prevLen = 0
      this.windows = []
    }

    const doc = fragment.ownerDocument ?? (typeof document !== 'undefined' ? document : null)
    if (!doc) return

    const { segments, totalLen } = collectTextSegments(fragment)
    if (totalLen < this.prevLen) {
      this.windows = this.windows.filter((w) => w.end <= totalLen)
      this.prevLen = totalLen
    }

    if (totalLen > this.prevLen) {
      const animStart = Math.max(this.prevLen, totalLen - MAX_BURST_TAIL)
      this.windows.push({ start: animStart, end: totalLen, startedAt: now })
      this.prevLen = totalLen
    }

    this.windows = this.windows.filter((w) => now - w.startedAt < REVEAL_DURATION_MS)
    if (this.windows.length === 0) return

    for (const seg of segments) {
      const overlapping = this.windows.filter((w) => w.end > seg.start && w.start < seg.end)
      if (overlapping.length === 0) continue

      const parent = seg.node.parentNode
      if (!parent) continue

      const replacement = doc.createDocumentFragment()
      let localCursor = 0

      for (const win of overlapping) {
        const relStart = safeSplitOffset(seg.text, Math.max(localCursor, win.start - seg.start))
        const relEnd = safeSplitOffset(seg.text, Math.min(seg.text.length, win.end - seg.start))
        if (relEnd <= relStart) continue

        if (relStart > localCursor) {
          replacement.appendChild(doc.createTextNode(seg.text.slice(localCursor, relStart)))
        }
        const span = doc.createElement('span')
        span.className = 'ai-stream-delta'
        const delayMs = Math.min(0, Math.round(win.startedAt - now))
        span.style.animationDelay = `${delayMs}ms`
        span.textContent = seg.text.slice(relStart, relEnd)
        replacement.appendChild(span)
        localCursor = relEnd
      }

      if (localCursor < seg.text.length) {
        replacement.appendChild(doc.createTextNode(seg.text.slice(localCursor)))
      }

      parent.replaceChild(replacement, seg.node)
    }
  }
}

export interface SmoothStreamPacerOptions {

  readonly mode?: 'html' | 'text'

  readonly minCharsPerSec?: number

  readonly catchUpFactor?: number
}

export class SmoothStreamPacer {
  private readonly mode: 'html' | 'text'
  private readonly minCharsPerSec: number
  private readonly catchUpFactor: number
  private callId = ''
  private target = ''
  private closed = false
  private displayedLen = 0
  private rafId: number | null = null
  private lastTs = 0
  private onFrame: ((slice: string, done: boolean) => void) | null = null

  constructor(options: SmoothStreamPacerOptions = {}) {
    this.mode = options.mode ?? 'text'
    this.minCharsPerSec = options.minCharsPerSec ?? 95
    this.catchUpFactor = options.catchUpFactor ?? 0.14
  }

  push(
    callId: string,
    targetText: string,
    closed: boolean,
    onFrame: (slice: string, done: boolean) => void,
  ): void {
    const isNewCall = callId !== this.callId
    if (isNewCall) {
      this.cancelRaf()
      this.callId = callId
      this.target = ''
      this.displayedLen = 0
    } else if (
      this.displayedLen > targetText.length ||
      !targetText.startsWith(this.target.slice(0, this.displayedLen))
    ) {

      this.displayedLen = Math.min(this.displayedLen, targetText.length)
      while (this.displayedLen > 0 && targetText[this.displayedLen - 1] !== this.target[this.displayedLen - 1]) {
        this.displayedLen -= 1
      }
    }

    this.target = targetText
    this.closed = closed
    this.onFrame = onFrame

    if (prefersReducedMotion() || typeof requestAnimationFrame !== 'function') {
      this.cancelRaf()
      this.displayedLen = targetText.length
      onFrame(targetText, closed)
      return
    }

    if (this.displayedLen >= targetText.length) {
      this.cancelRaf()
      onFrame(targetText, closed)
      return
    }

    if (this.displayedLen === 0) {
      this.advanceByBudget(16.67)
      onFrame(this.target.slice(0, this.displayedLen), this.closed && this.displayedLen >= this.target.length)
    }

    if (this.displayedLen < this.target.length) {
      this.ensureLoop()
    }
  }

  flushNow(): void {
    this.cancelRaf()
    if (!this.onFrame || !this.target) return
    if (this.displayedLen < this.target.length) {
      this.displayedLen = this.target.length
      this.onFrame(this.target, this.closed)
    }
  }

  reset(): void {
    this.cancelRaf()
    this.callId = ''
    this.target = ''
    this.closed = false
    this.displayedLen = 0
    this.lastTs = 0
    this.onFrame = null
  }

  private cancelRaf(): void {
    if (this.rafId !== null && typeof cancelAnimationFrame === 'function') {
      cancelAnimationFrame(this.rafId)
    }
    this.rafId = null
  }

  private ensureLoop(): void {
    if (this.rafId !== null || typeof requestAnimationFrame !== 'function') return
    this.lastTs = typeof performance !== 'undefined' ? performance.now() : Date.now()
    const tick = (now: number) => {
      this.rafId = null
      if (!this.onFrame) return
      const dt = Math.min(48, Math.max(4, now - this.lastTs))
      this.lastTs = now
      const prevLen = this.displayedLen
      this.advanceByBudget(dt)
      const reachedEnd = this.displayedLen >= this.target.length
      const progressed = this.displayedLen !== prevLen
      if (progressed || reachedEnd) {
        this.onFrame(this.target.slice(0, this.displayedLen), this.closed && reachedEnd)
      }

      if (!reachedEnd && progressed) {
        this.rafId = requestAnimationFrame(tick)
      }
    }
    this.rafId = requestAnimationFrame(tick)
  }

  private advanceByBudget(dtMs: number): void {
    const remaining = this.target.length - this.displayedLen
    if (remaining <= 0) return

    const frameScale = dtMs / 16.67
    const baseStep = (this.minCharsPerSec * dtMs) / 1000
    const factor = this.closed ? Math.min(0.32, this.catchUpFactor * 2) : this.catchUpFactor

    const budget = Math.max(1, Math.round(baseStep + remaining * factor * frameScale))

    let cursor = this.displayedLen
    let consumedVisible = 0
    const len = this.target.length

    while (cursor < len && consumedVisible < budget) {
      const ch = this.target[cursor]!
      if (this.mode === 'html') {
        if (ch === '<') {
          const closeIdx = this.target.indexOf('>', cursor + 1)
          if (closeIdx === -1) {

            break
          }
          cursor = closeIdx + 1
          continue
        }
        if (ch === '&') {
          const semi = this.target.indexOf(';', cursor + 1)
          if (semi > cursor && semi - cursor <= 10) {
            cursor = semi + 1
            consumedVisible += 1
            continue
          }
        }
      }
      const code = this.target.charCodeAt(cursor)
      cursor += code >= 0xd800 && code <= 0xdbff && cursor + 1 < len ? 2 : 1
      consumedVisible += 1
    }

    if (this.mode === 'html') {
      while (cursor < len && this.target[cursor] === '<' && this.target[cursor + 1] === '/') {
        const closeIdx = this.target.indexOf('>', cursor + 2)
        if (closeIdx === -1) break
        cursor = closeIdx + 1
      }
    }

    if (cursor === this.displayedLen && this.closed) {
      cursor = len
    }
    this.displayedLen = Math.min(len, cursor)
  }
}
