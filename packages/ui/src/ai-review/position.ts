import type { EditorView } from '@tiptap/pm/view'

// The browser lays out only the revision text. Controls live outside the
// page and prefer unused space at the end of the adjacent line.
export function positionReview(view: EditorView, bar: HTMLElement, local: HTMLElement | undefined,
  select: (index: number) => void) {
  const root = view.dom
  const viewport = root.closest<HTMLElement>('.editor-scroll') ?? root.parentElement
  const win = root.ownerDocument.defaultView
  if (!win || !viewport) return () => {}
  const blocks = Array.from(root.querySelectorAll<HTMLElement>('.ai-review-block'))
  // A pure insertion has only inline decorations. Position against its
  // paragraph so the previous line and the full text width are measured.
  const mark = blocks[0] ?? root.querySelector('.ai-compare-added, .ai-original-text, .ai-new-text')
  const first = mark?.closest('.ai-review-block, p, h1, h2, h3, h4, h5, h6, pre, li') ?? mark
  let active = blocks[0]
  let frame = 0
  const events = new AbortController()
  const { signal } = events
  const footer = root.ownerDocument.querySelector('.status-bar')
  const width = bar.offsetWidth
  const height = bar.offsetHeight
  const compactWidth = Math.max(...Array.from(bar.children, el => el.getBoundingClientRect().width))
  const overlaps = (node: Element | null, x: number, y: number, w: number, h: number) => {
    if (!node) return false
    const range = root.ownerDocument.createRange()
    range.selectNodeContents(node)
    return Array.from(range.getClientRects()).some(r =>
      r.bottom > y && r.top < y + h && r.left < x + w && r.right > x)
  }
  function layout() {
    frame = 0
    if (!first || !viewport || !root.isConnected) return
    const clip = viewport.getBoundingClientRect()
    const top = Math.max(0, clip.top) + 6
    const right = clip.right - 20
    const box = first.getBoundingClientRect()
    const left = Math.max(clip.left + 6, Math.min(right, box.right) - width)
    const above = (anchor: Element, rect: DOMRect) => {
      const y = rect.top - height - 12
      if (y >= top && y + height < clip.bottom && !overlaps(anchor.previousElementSibling, left, y, width, height)) return y
    }
    let yBar = above(first, box)
    if (yBar === undefined && active && active !== first) yBar = above(active, active.getBoundingClientRect())
    // If the heading has scrolled away, use the page gutter. Never pin
    // the toolbar over the first lines of a long paragraph.
    const gutter = yBar === undefined && box.right + compactWidth + 10 <= right
    const docked = yBar === undefined && !gutter
    // Tight zoom and narrow windows can leave no page margin. Keep the
    // batch actions reachable over the status strip, outside the text.
    const strip = docked ? footer?.getBoundingClientRect() : undefined
    const dockY = strip?.height ? strip.top + (strip.height - height) / 2 : clip.bottom - height
    const dockX = Math.max(clip.left + 6, clip.left + (clip.width - width) / 2)
    bar.classList.toggle('is-stacked', gutter)
    bar.style.left = (gutter ? right - compactWidth : docked ? dockX : left) + 'px'
    bar.style.top = (yBar ?? (gutter ? top : dockY)) + 'px'
    bar.hidden = !clip.width || !clip.height
    if (!local || !active) return
    const rect = active.getBoundingClientRect()
    local.hidden = rect.bottom < top || rect.top > clip.bottom - 12 || !clip.width
    if (local.hidden) return
    const w = local.offsetWidth
    const h = local.offsetHeight
    let x = Math.min(rect.right + 10, right) - w
    let y = rect.bottom - 6
    if (y + h > clip.bottom - 6 || overlaps(active, x, y, w, h) ||
        overlaps(active.nextElementSibling, x, y, w, h)) {
      if (rect.right + w + 10 < right) {
        x = rect.right + 10
        y = Math.min(rect.bottom - h, clip.bottom - h - 6)
      } else {
        y = Math.min(clip.bottom - h - 6, rect.bottom + 6)
      }
    }
    local.style.left = Math.max(clip.left + 6, x) + 'px'
    const barRect = bar.getBoundingClientRect()
    if (!bar.hidden && x + w > barRect.left && x < barRect.right && y < barRect.bottom && y + h > barRect.top) {
      y = docked ? barRect.top - h - 6 : barRect.bottom + 6
    }
    local.style.top = Math.max(top, y) + 'px'
  }
  const schedule = () => { if (!frame) frame = win.requestAnimationFrame(layout) }
  const choose = (event: Event) => {
    if (!(event.target instanceof Element)) return
    const block = event.target.closest<HTMLElement>('.ai-review-block')
    if (!block || block === active) return
    const index = blocks.indexOf(block)
    if (index < 0) return
    active = block
    select(index)
    schedule()
  }
  root.addEventListener('pointerover', choose, { signal })
  root.addEventListener('pointerdown', choose, { signal })
  viewport.addEventListener('scroll', schedule, { signal, passive: true })
  win.addEventListener('resize', schedule, { signal })
  const resize = typeof ResizeObserver === 'undefined' ? undefined : new ResizeObserver(schedule)
  resize?.observe(root)
  resize?.observe(viewport)
  layout()
  return () => {
    events.abort()
    resize?.disconnect()
    win.cancelAnimationFrame(frame)
  }
}
