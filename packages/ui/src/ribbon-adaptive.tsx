import React, { useCallback, useLayoutEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { MenuPopover, clampAnchorMenuPosition } from './menu'
import { useDismissablePopover, useEscapeToClose } from './popover-dismiss'
import { V2Icon, hasV2Icon } from './v2-sprite'

const GROUP = '.ribbon-group,.table-tool-group'
const MENU = '[role="menu"],[role="listbox"],.gs-dd-pop,.as-v2-menu,.rb-drop,.rb-menu,.gcp-palette'
const SECONDARY = `${MENU},[role="dialog"]`
const TRIGGER_WIDTH = 64
const px = (s: string) => Number.parseFloat(s) || 0

// One width source per host. The first notification and height-only changes
// must not replay the synchronous mount measurement.
export function observeRibbonWidth(
  host: HTMLElement,
  onWidth: (width: number) => void,
  readWidth = () => host.clientWidth,
) {
  let width = -1
  const update = () => {
    const next = readWidth()
    if (next === width) return
    width = next
    if (width) onWidth(width)
  }
  update()
  if (typeof ResizeObserver === 'undefined') {
    window.addEventListener('resize', update)
    return () => window.removeEventListener('resize', update)
  }
  const observer = new ResizeObserver(update)
  observer.observe(host, { box: 'border-box' })
  return () => observer.disconnect()
}

function affectsLayout(change: MutationRecord) {
  const target = change.target
  if (!(target instanceof Element)) return true
  if (target.closest(MENU) || target instanceof SVGElement) return false
  if (change.attributeName === 'aria-label') return target.matches(GROUP + ',.ribbon-tab')
  if (change.attributeName !== 'class' || target.matches('.ribbon-tab')) return true
  // Formatting state changes paint only. Keep structural class changes,
  // including compact/collapsed density and contextual controls.
  const sizing = (value: string | null) => (value ?? '').split(/\s+/)
    .filter(name => name && !['active', 'on', 'is-active', 'ribbon-group-is-open', 'ribbon-group-collapsed',
      'sheet-tabs-adaptive', 'sheet-quick-compact', 'sheet-tabs-wrapped'].includes(name)).join(' ')
  return sizing(change.oldValue) !== sizing(target.getAttribute('class'))
}

export function observeRibbonLayout(host: HTMLElement, contents: HTMLElement, measure: (width: number) => void) {
  let frame = 0
  const run = (width: number) => {
    cancelAnimationFrame(frame)
    frame = 0
    if (width) measure(width)
    // Sheets temporarily toggles group classes to read intrinsic widths.
    mutations.takeRecords()
  }
  const schedule = () => { if (!frame) frame = requestAnimationFrame(() => run(host.clientWidth)) }
  const mutations = new MutationObserver(records => { if (records.some(affectsLayout)) schedule() })
  const stop = observeRibbonWidth(host, run)
  mutations.observe(contents, { childList: true, subtree: true, characterData: true, attributeOldValue: true, attributeFilter: ['class', 'aria-selected', 'aria-label', 'data-ribbon-priority', 'data-ribbon-label', 'data-ribbon-icon'] })
  if (host !== contents && host.parentElement) mutations.observe(host.parentElement, { attributeOldValue: true, attributeFilter: ['class'] })
  document.fonts?.addEventListener('loadingdone', schedule)
  return () => { stop(); mutations.disconnect(); cancelAnimationFrame(frame); document.fonts?.removeEventListener('loadingdone', schedule) }
}

const icons: readonly [RegExp, string][] = [
  [/剪贴|clipboard/i,'paste'], [/字体|文字|font|text/i,'font'], [/对齐|align/i,'align-left'],
  [/段落|样式|格式|paragraph|style|format/i,'paragraph'], [/编译|播放|compile|play/i,'play'],
  [/文件|项目|file|project/i,'folder'], [/视图|view/i,'split-vertical'], [/插入|insert/i,'plus'],
  [/图像|图片|picture|image/i,'image'], [/绘图|批注|draw|annotat/i,'pen'], [/搜索|编辑|find|edit/i,'search'],
  [/布局|设计|layout|design/i,'layers'], [/缩放|zoom/i,'zoom-in'], [/工具|tools/i,'settings'],
]
type Group = { node: HTMLElement; label: string; icon: string; index: number }
function describe(node: HTMLElement, index: number, fallback: string): Group {
  const label = node.dataset.ribbonLabel || node.querySelector('.ribbon-group-label,.table-tool-group-label,.table-tool-label')?.textContent?.trim() || node.getAttribute('aria-label') || `${fallback} ${index + 1}`
  const icon = node.dataset.ribbonIcon || icons.find(([pattern]) => pattern.test(label))?.[1] || 'grid'
  return { node, index, label, icon: hasV2Icon(icon) ? icon : 'grid' }
}
function sameGroups(a: Group[], b: Group[]) { return a.length === b.length && a.every((v,i) => v.node === b[i]?.node && v.label === b[i]?.label && v.icon === b[i]?.icon && v.index === b[i]?.index) }
type Stage = 'full' | 'tight' | 'compact' | 'collapsed' | 'overflow'
export interface AdaptiveRibbonBodyProps extends React.HTMLAttributes<HTMLDivElement> {
  tabKey?: string; moreLabel?: string; innerRef?: React.Ref<HTMLDivElement>
}
export function AdaptiveRibbonBody({ tabKey, moreLabel = '更多', innerRef, children, className = '', ...props }: AdaptiveRibbonBodyProps) {
  const body = useRef<HTMLDivElement>(null), track = useRef<HTMLDivElement>(null), moreBtn = useRef<HTMLButtonElement>(null)
  const attach = useCallback((el: HTMLDivElement | null) => { body.current = el; if (typeof innerRef === 'function') innerRef(el); else if (innerRef) (innerRef as React.MutableRefObject<HTMLDivElement | null>).current = el }, [innerRef])
  const [layout, setLayout] = useState<{groups: Group[]; count: number; stage: Stage}>({ groups: [], count: 0, stage: 'full' })
  const [panel, setPanel] = useState<{ group: Group; anchor: HTMLElement } | null>(null)
  const [more, setMore] = useState(false)
  useLayoutEffect(() => {
    const deck = body.current!, row = track.current!
    setPanel(null); setMore(false)
    let priorWidth = 0
    function measure(clientWidth: number) {
      if (deck.closest('.ribbon-collapsed')) return
      // 只有在恢复方向跨过余量才展开，避免边界上的往返跳动。
      if (!priorWidth || clientWidth < priorWidth || clientWidth >= priorWidth + 8) priorWidth = clientWidth
      const threshold = priorWidth
      const nodes = Array.from(row.querySelectorAll<HTMLElement>(GROUP)).filter(n => !n.parentElement?.closest(GROUP))
      const expanded = row.querySelector<HTMLElement>('[data-np-open]')
      if (expanded) delete expanded.dataset.npOpen
      row.querySelectorAll<HTMLElement>('[data-np-hidden-sep],[data-np-collapsed]').forEach(n => { delete n.dataset.npHiddenSep; delete n.dataset.npCollapsed })
      deck.classList.remove('np-ribbon-tight', 'np-ribbon-compact-labels')
      let stage: Stage = 'full', first = nodes.length, count = 0
      // Read geometry only after a change to the row. The overflow button
      // replaces triggers outside that row, so its budget is plain arithmetic.
      const css = getComputedStyle(deck)
      const available = () => threshold - px(css.paddingLeft) - px(css.paddingRight) - 2
      const rowWidth = () => row.getBoundingClientRect().width
      let innerWidth = available()
      let width = rowWidth()
      if (width > innerWidth) {
        stage = 'tight'
        deck.classList.add('np-ribbon-tight')
        innerWidth = available()
        width = rowWidth()
      }
      const triggerWidth = TRIGGER_WIDTH + px(css.columnGap)
      if (width > innerWidth) {
        stage = 'compact'
        deck.classList.add('np-ribbon-compact-labels')
        width = rowWidth()
      }
      if (width > innerWidth && first) {
        const candidates = [
          ...nodes.filter(n => n.dataset.ribbonPriority === 'high'),
          ...nodes.filter(n => n.dataset.ribbonPriority !== 'high'),
        ]
        stage = 'collapsed'
        // Read all compact widths together. Commit a batch before checking
        // actual fit (nested table/header tracks can have their own gaps).
        const gap = px(css.columnGap)
        const sizes = candidates.map(node => {
          const prev = node.previousElementSibling
          const sep = prev instanceof HTMLElement && prev.matches('.ribbon-sep') ? prev : null
          const saved = node.getBoundingClientRect().width + gap +
            (sep ? sep.getBoundingClientRect().width + gap : 0)
          return {node, sep, saved}
        })
        while (width + count * triggerWidth > innerWidth && first > 0) {
          do {
            const {node, sep, saved} = sizes[--first]!
            node.dataset.npCollapsed = 'true'
            if (sep) sep.dataset.npHiddenSep = 'true'
            count++
            width -= saved
          } while (width + count * triggerWidth > innerWidth && first > 0)
          width = rowWidth()
        }
        if (width + count * triggerWidth > innerWidth) {
          stage = 'overflow'
          count = Math.max(0, Math.floor((innerWidth - width) / triggerWidth) - 1)
        }
      }
      if (expanded && expanded.dataset.npCollapsed) expanded.dataset.npOpen = 'true'
      const groups = nodes.flatMap((node,i) => node.dataset.npCollapsed ? [describe(node,i, moreLabel === 'More' ? 'Tools' : '工具')] : [])
      if (!groups.length || stage !== 'overflow') setMore(false)
      setPanel(old => old && groups.some(g => g.node === old.group.node) && old.anchor.isConnected ? old : null)
      setLayout(old => old.stage === stage && old.count === count && sameGroups(old.groups, groups) ? old : {groups, count, stage})
    }
    return observeRibbonLayout(deck,row,measure)
  }, [tabKey,moreLabel])
  useLayoutEffect(() => {
    if (!panel) return
    const {node} = panel.group, anchor = panel.anchor
    node.dataset.npOpen = 'true'
    const position = () => {
      const box = clampAnchorMenuPosition(anchor.getBoundingClientRect(), {width: node.offsetWidth || node.getBoundingClientRect().width, height: node.offsetHeight || node.getBoundingClientRect().height}, {width: window.innerWidth,height:window.innerHeight}, {gap:6})
      for (const [key,value] of Object.entries({left:box.left,top:box.top,'max-w':box.maxWidth,'max-h':box.maxHeight})) node.style.setProperty(`--np-pop-${key}`, `${value}px`)
    }
    position(); const frame = requestAnimationFrame(position)
    const handle = (e: MouseEvent) => {
      const button = e.target instanceof Element ? e.target.closest('button') : null
      if (!button || button.matches('[aria-haspopup],.gs-dd-btn,.rb-caret,[aria-expanded],[data-menu-trigger]') || button.closest('[role="menu"],.color-picker')) return
      // 允许原组件在点击中挂载二级菜单，然后再决定是否收起分组。
      queueMicrotask(() => { if (!node.querySelector('[aria-expanded="true"]') && !document.querySelector(MENU)) setPanel(null) })
    }
    node.addEventListener('click',handle); window.addEventListener('resize',position)
    if (document.activeElement === anchor || document.activeElement === document.body) node.querySelector<HTMLElement>('button:not(:disabled),select:not(:disabled),input:not(:disabled)')?.focus({preventScroll:true})
    return () => {
      cancelAnimationFrame(frame); node.removeEventListener('click',handle); window.removeEventListener('resize',position)
      const restore = node.contains(document.activeElement)
      delete node.dataset.npOpen
      // 等待 React 提交结束再还焦；如果命令打开了其他面板，不抢走新焦点。
      if (restore) queueMicrotask(() => {
        if (anchor.isConnected && (node.contains(document.activeElement) || document.activeElement === document.body)) anchor.focus({preventScroll:true})
      })
    }
  }, [panel])
  useEscapeToClose(!!panel, () => {
    panel?.anchor.focus({ preventScroll: true })
    setPanel(null)
  })
  useDismissablePopover(!!panel, () => setPanel(null), { inside: () => [panel?.group.node, panel?.anchor, ...document.querySelectorAll(SECONDARY)] })
  const show = (g: Group, anchor: HTMLElement) => { setMore(false); setPanel(p => p?.group.node === g.node ? null : {group:g,anchor}) }
  return <div {...props} className={`ribbon-body np-adaptive-ribbon ${className}`} data-ribbon-body="" data-np-ribbon-stage={layout.stage} ref={attach}>
    <div ref={track} className="np-ribbon-track">{children}</div>
    {layout.groups.length > 0 && <div className="np-ribbon-triggers" role="group">
      {layout.groups.slice(0,layout.count).map(g => <button key={g.index} type="button" className="np-rg-trigger" data-np-trigger-index={g.index} aria-label={g.label} aria-haspopup="dialog" aria-expanded={panel?.group.node === g.node} data-tip={g.label} onClick={e => show(g,e.currentTarget)}><V2Icon name={g.icon} size={20}/><span className="np-rg-trigger-label"><span>{g.label}</span> ▾</span></button>)}
      {layout.count < layout.groups.length && <button type="button" ref={moreBtn} className="np-rg-trigger np-rg-more" data-testid="ribbon-overflow-more" aria-haspopup="menu" aria-expanded={more} onClick={() => {setPanel(null); setMore(!more)}}><span aria-hidden="true">···</span><span className="np-rg-trigger-label">{moreLabel}</span></button>}
    </div>}
    {more && createPortal(<MenuPopover open anchorEl={moreBtn.current} ariaLabel={moreLabel} className="np-ribbon-more-menu" onClose={() => setMore(false)} items={layout.groups.slice(layout.count).map(g => ({label:g.label,onSelect:() => moreBtn.current && show(g,moreBtn.current)}))}/>,document.body)}
  </div>
}

// The track owns a single highlight. CSS retargets it from its current
// position on rapid switches, without remounting buttons or moving focus.
export function syncRibbonSelection(bar: HTMLElement) {
  const track = bar.querySelector<HTMLElement>('.ribbon-tab-track:not(.ribbon-tab-track-ctx)')
  if (!track) return
  const active = track.querySelector<HTMLElement>(':scope > button.ribbon-tab.active')
  const width = active?.offsetWidth
  if (!active || !width) {
    track.removeAttribute('data-np-selection')
    track.style.removeProperty('--np-selection-transform')
    return
  }
  const x = active.offsetLeft
  track.toggleAttribute('data-np-selection', true)
  // Scale a fixed reference box instead of animating layout properties.
  const transform = `translateX(${x}px) scaleX(${width / 64})`
  if (track.style.getPropertyValue('--np-selection-transform') !== transform)
    track.style.setProperty('--np-selection-transform', transform)
}

export interface HiddenRibbonTab { element: HTMLButtonElement; label: string }
export function useAdaptiveRibbonTabs(ref: React.RefObject<HTMLDivElement | null>, activeKey?: string) {
  const [hidden,setHidden] = useState<HiddenRibbonTab[]>([])
  useLayoutEffect(() => {
    const bar = ref.current; if (!bar) return
    const measure = (width: number) => {
      const buttons = Array.from(bar.querySelectorAll<HTMLButtonElement>('.ribbon-tab-track:not(.ribbon-tab-track-ctx) > button.ribbon-tab'))
      const more = bar.querySelector<HTMLButtonElement>('.np-tabs-more-btn')
      for (const b of buttons) if (b.dataset.npTabHidden) delete b.dataset.npTabHidden
      delete bar.dataset.npTabsTight; bar.dataset.npTabsMeasure = 'true'
      if (more) more.hidden = true
      const excess = () => bar.scrollWidth - width - 1
      const next: HiddenRibbonTab[] = []
      if (excess() > 0) bar.dataset.npTabsTight = 'true'
      if (bar.dataset.npTabsTight && excess() > 0) {
        if (more) more.hidden = false
        const track = buttons[0]?.parentElement
        const gap = track ? px(getComputedStyle(track).columnGap) : 0
        const candidates = buttons.filter(b => !b.matches('.active,[aria-selected="true"],.ribbon-tab-file,[aria-haspopup]'))
          .map(element => ({element, saved: element.getBoundingClientRect().width + gap}))
        let remaining = excess()
        while (remaining > 0 && candidates.length) {
          do {
            const {element, saved} = candidates.pop()!
            element.dataset.npTabHidden = 'true'
            next.unshift({element, label: element.getAttribute('aria-label') || element.textContent?.trim() || ''})
            remaining -= saved
          } while (remaining > 0 && candidates.length)
          remaining = excess()
        }
      }
      if (more) more.hidden = !next.length
      delete bar.dataset.npTabsMeasure
      syncRibbonSelection(bar)
      setHidden(old => old.length === next.length && old.every((t,i) => t.element === next[i]?.element && t.label === next[i]?.label) ? old : next)
    }
    return observeRibbonLayout(bar,bar,measure)
  },[ref,activeKey])
  return hidden
}
export interface RibbonTabsOverflowProps { hiddenTabs: HiddenRibbonTab[]; moreLabel?: string }
export function RibbonTabsOverflow({hiddenTabs,moreLabel = '更多'}: RibbonTabsOverflowProps) {
  const anchor = useRef<HTMLButtonElement>(null), [open,setOpen] = useState(false)
  useLayoutEffect(() => { if (!hiddenTabs.length) setOpen(false) },[hiddenTabs])
  return <><button ref={anchor} type="button" hidden={!hiddenTabs.length} className="np-tabs-more-btn" aria-label={moreLabel} aria-haspopup="menu" aria-expanded={open} onClick={() => setOpen(!open)}>···</button>
    {open && createPortal(<MenuPopover open anchorEl={anchor.current} ariaLabel={moreLabel} className="np-ribbon-tabs-menu" onClose={() => setOpen(false)} items={hiddenTabs.map(t => ({label:t.label,disabled:t.element.disabled,onSelect:() => {t.element.click(); requestAnimationFrame(() => t.element.focus({preventScroll:true}))}}))}/>,document.body)}</>
}
