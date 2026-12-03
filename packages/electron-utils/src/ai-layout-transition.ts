interface CapturedBlockSnapshot {
  readonly parent: Element | null
  readonly index: number
  readonly el: HTMLElement
  readonly left: number
  readonly top: number
  readonly width: number
  readonly height: number
  readonly fontSize: string
  readonly fontFamily: string
  readonly textAlign: string
  readonly tagName: string
}

const MORPH_STYLE_ID = 'as-ai-layout-morph-style'
const MORPH_CLASS = 'as-ai-morphing'
const MORPH_CSS = `
.${MORPH_CLASS} .ProseMirror > *,
.${MORPH_CLASS} .ProseMirror p,
.${MORPH_CLASS} .ProseMirror h1,
.${MORPH_CLASS} .ProseMirror h2,
.${MORPH_CLASS} .ProseMirror h3,
.${MORPH_CLASS} .ProseMirror h4,
.${MORPH_CLASS} .ProseMirror h5,
.${MORPH_CLASS} .ProseMirror h6,
.${MORPH_CLASS} .ProseMirror li,
.${MORPH_CLASS} .ProseMirror blockquote,
.${MORPH_CLASS} .ProseMirror span,
.${MORPH_CLASS} .ProseMirror td,
.${MORPH_CLASS} .ProseMirror th {
  transition:
    font-size 340ms cubic-bezier(0.22, 1, 0.36, 1),
    line-height 340ms cubic-bezier(0.22, 1, 0.36, 1),
    letter-spacing 320ms cubic-bezier(0.22, 1, 0.36, 1),
    color 260ms ease,
    background-color 260ms ease,
    margin 340ms cubic-bezier(0.22, 1, 0.36, 1),
    padding 340ms cubic-bezier(0.22, 1, 0.36, 1),
    text-indent 340ms cubic-bezier(0.22, 1, 0.36, 1),
    border-color 260ms ease !important;
}
`

let morphTimer: number | undefined

function ensureMorphStyles(): void {
  if (typeof document === 'undefined' || !document.head) return
  if (document.getElementById(MORPH_STYLE_ID)) return
  const style = document.createElement('style')
  style.id = MORPH_STYLE_ID
  style.textContent = MORPH_CSS
  document.head.appendChild(style)
}

function captureVisibleBlocks(): CapturedBlockSnapshot[] {
  if (typeof document === 'undefined' || typeof window === 'undefined') return []
  const candidates = document.querySelectorAll<HTMLElement>('.ProseMirror > *')
  const vh = window.innerHeight || 900
  const result: CapturedBlockSnapshot[] = []
  for (let i = 0; i < candidates.length && result.length < 80; i++) {
    const el = candidates[i]!
    const rect = el.getBoundingClientRect()
    if (rect.width <= 0 || rect.height <= 0) continue
    if (rect.bottom < -120 || rect.top > vh + 120) continue
    const cs = window.getComputedStyle(el)
    const parent = el.parentElement
    const index = parent ? Array.prototype.indexOf.call(parent.children, el) : -1
    result.push({
      parent,
      index,
      el,
      left: rect.left,
      top: rect.top,
      width: rect.width,
      height: rect.height,
      fontSize: cs.fontSize,
      fontFamily: cs.fontFamily,
      textAlign: cs.textAlign,
      tagName: el.tagName,
    })
  }
  return result
}

export function animateDomLayoutTransition<T>(commit: () => T): T {
  if (
    typeof document === 'undefined' ||
    typeof window === 'undefined' ||
    typeof requestAnimationFrame === 'undefined' ||
    window.matchMedia?.('(prefers-reduced-motion: reduce)').matches
  ) {
    return commit()
  }

  ensureMorphStyles()
  const before = captureVisibleBlocks()
  const root = document.documentElement
  root.classList.add(MORPH_CLASS)
  if (morphTimer !== undefined) window.clearTimeout(morphTimer)
  morphTimer = window.setTimeout(() => {
    morphTimer = undefined
    root.classList.remove(MORPH_CLASS)
  }, 540)

  const committed = commit()

  if (before.length > 0) {
    requestAnimationFrame(() => {
      for (const snap of before) {
        let target: HTMLElement | null = snap.el.isConnected ? snap.el : null
        if (!target && snap.parent?.isConnected && snap.index >= 0) {
          const fallback = snap.parent.children[snap.index]
          if (fallback instanceof HTMLElement) target = fallback
        }
        if (!target || typeof target.animate !== 'function') continue
        const nextRect = target.getBoundingClientRect()
        if (nextRect.width <= 0 || nextRect.height <= 0) continue
        const dx = snap.left - nextRect.left
        const dy = snap.top - nextRect.top
        const sx = snap.width / nextRect.width
        const sy = snap.height / nextRect.height
        const geometryChanged =
          Math.abs(dx) > 1.5 ||
          Math.abs(dy) > 1.5 ||
          Math.abs(sx - 1) > 0.025 ||
          Math.abs(sy - 1) > 0.025
        if (geometryChanged && sx > 0.4 && sx < 2.5 && sy > 0.4 && sy < 2.5) {
          target.animate(
            [
              {
                transform: `translate(${dx.toFixed(1)}px, ${dy.toFixed(1)}px) scale(${sx.toFixed(3)}, ${sy.toFixed(3)})`,
                transformOrigin: 'top left',
                opacity: 0.86,
              },
              {
                transform: 'none',
                transformOrigin: 'top left',
                opacity: 1,
              },
            ],
            { duration: 360, easing: 'cubic-bezier(0.22, 1, 0.36, 1)' },
          )
          continue
        }
        const cs = window.getComputedStyle(target)
        const typographyChanged =
          cs.fontSize !== snap.fontSize ||
          cs.fontFamily !== snap.fontFamily ||
          cs.textAlign !== snap.textAlign ||
          target.tagName !== snap.tagName
        if (typographyChanged) {
          target.animate(
            [
              { opacity: 0.72, transform: 'translateY(2px) scale(0.994)' },
              { opacity: 1, transform: 'none' },
            ],
            { duration: 300, easing: 'cubic-bezier(0.22, 1, 0.36, 1)' },
          )
        }
      }
    })
  }

  return committed
}
