import { Extension } from '@tiptap/core'
import type { Editor } from '@tiptap/core'
import { Fragment } from '@tiptap/pm/model'
import type { Node as PmNode } from '@tiptap/pm/model'
import { NodeSelection, Plugin, PluginKey, TextSelection } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import {
  VIEWPORT_SAFE_MARGIN,
  clampAnchorMenuPosition,
  installPopoverDismiss,
  resolveV2SymbolId,
  type V2IconName,
} from '@neuprose/ui'
import { t } from '../i18n/locale'
import { moveSelectedBlocks, uiOp } from './ops'

export const BlockDragHandle = Extension.create({
  name: 'blockDragHandle',

  addProseMirrorPlugins() {
    return [dragHandlePlugin(this.editor)]
  },
})

function isEmptyParagraph(node: PmNode): boolean {
  return node.type.name === 'paragraph' && node.childCount === 0
}

function isListItem(node: PmNode | null): boolean {
  return node?.type.name === 'listItem' || node?.type.name === 'taskItem'
}

function blockPosAt(view: EditorView, pos: number): number | null {
  const { doc } = view.state
  if (pos < 0 || pos > doc.content.size) return null
  if (isListItem(doc.nodeAt(pos))) return pos
  const $pos = doc.resolve(pos)
  for (let depth = $pos.depth; depth > 0; depth--) {
    if (isListItem($pos.node(depth))) return $pos.before(depth)
  }
  if ($pos.depth > 0) return $pos.before(1)
  if ($pos.nodeAfter) return pos
  return $pos.nodeBefore ? pos - $pos.nodeBefore.nodeSize : null
}

function v2IconSvg(name: V2IconName, size = 15): SVGSVGElement {
  const ns = 'http://www.w3.org/2000/svg'
  const svg = document.createElementNS(ns, 'svg')
  svg.setAttribute('width', String(size))
  svg.setAttribute('height', String(size))
  svg.setAttribute('viewBox', '0 0 24 24')
  svg.setAttribute('fill', 'none')
  svg.setAttribute('aria-hidden', 'true')
  const use = document.createElementNS(ns, 'use')
  use.setAttribute('href', `#${resolveV2SymbolId(name)}`)
  svg.appendChild(use)
  return svg
}

const GRIP_SVG =
  '<svg width="10" height="16" viewBox="0 0 10 16" aria-hidden="true">' +
  '<circle cx="2.5" cy="3" r="1.4" fill="currentColor"/><circle cx="7.5" cy="3" r="1.4" fill="currentColor"/>' +
  '<circle cx="2.5" cy="8" r="1.4" fill="currentColor"/><circle cx="7.5" cy="8" r="1.4" fill="currentColor"/>' +
  '<circle cx="2.5" cy="13" r="1.4" fill="currentColor"/><circle cx="7.5" cy="13" r="1.4" fill="currentColor"/>' +
  '</svg>'

const PLUS_SVG =
  '<svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" ' +
  'stroke-width="1.4" stroke-linecap="round" aria-hidden="true"><path d="M8 3v10M3 8h10"/></svg>'

function dragHandlePlugin(editor: Editor): Plugin {
  return new Plugin({
    key: new PluginKey('blockDragHandle'),
    view(view) {
      const handle = document.createElement('div')
      handle.className = 'md-block-gutter'
      handle.style.display = 'none'
      handle.setAttribute('contenteditable', 'false')

      const plus = document.createElement('button')
      plus.type = 'button'
      plus.className = 'md-gutter-btn md-gutter-plus'
      plus.innerHTML = PLUS_SVG

      const grip = document.createElement('button')
      grip.type = 'button'
      grip.className = 'md-gutter-btn md-gutter-grip'
      grip.draggable = true
      grip.innerHTML = GRIP_SVG
      grip.dataset.tip = t('blockGripHint')
      grip.setAttribute('aria-label', t('blockGripHint'))

      handle.append(plus, grip)

      const menu = document.createElement('div')
      menu.className = 'as-v2-menu as-v2-menu--fixed md-block-menu'
      menu.setAttribute('role', 'menu')
      menu.style.display = 'none'

      let container: HTMLElement | null = null
      let previousContainerPosition = ''
      let setContainerPosition = false
      let resizeObserver: ResizeObserver | null = null

      const currentContainer = (): HTMLElement | null => {
        const next = view.dom.parentElement
        if (next === container) return container
        if (container) {
          resizeObserver?.unobserve(container)
          if (setContainerPosition && container.style.position === 'relative') {
            container.style.position = previousContainerPosition
          }
        }
        container = next
        setContainerPosition = false
        if (container) {
          previousContainerPosition = container.style.position
          if (window.getComputedStyle(container).position === 'static') {
            container.style.position = 'relative'
            setContainerPosition = true
          }
          if (handle.parentElement !== container || menu.parentElement !== container) {
            container.append(handle, menu)
          }
          resizeObserver?.observe(container)
        }
        return container
      }
      currentContainer()

      let hoverPos: number | null = null
      let hoverNode: PmNode | null = null
      let menuPos: number | null = null
      let menuNode: PmNode | null = null

      const hideHandle = () => {
        handle.style.display = 'none'
        hoverPos = null
        hoverNode = null
      }

      let offDismiss: (() => void) | null = null

      const hideMenu = () => {
        menu.style.display = 'none'
        menuPos = null
        menuNode = null
        offDismiss?.()
        offDismiss = null
      }

      const placeHandle = (pos: number | null) => {
        const container = currentContainer()
        if (!view.editable || !container || pos === null) return hideHandle()
        const node = view.state.doc.nodeAt(pos)
        if (!node) return hideHandle()
        const dom = view.nodeDOM(pos)
        if (!(dom instanceof HTMLElement)) return hideHandle()
        const blockRect = dom.getBoundingClientRect()

        const $pos = view.state.doc.resolve(pos)
        const listDom =
          isListItem(node) && $pos.depth > 0 ? view.nodeDOM($pos.before($pos.depth)) : null
        const leftRect =
          listDom instanceof HTMLElement ? listDom.getBoundingClientRect() : blockRect
        const containerRect = container.getBoundingClientRect()

        const scale = container.offsetWidth ? containerRect.width / container.offsetWidth : 1
        hoverPos = pos
        hoverNode = node
        const plusLabel = t(isEmptyParagraph(node) ? 'ribbonInsertGroup' : 'blockAddBelow')
        if (plus.dataset.tip !== plusLabel) {
          plus.dataset.tip = plusLabel
          plus.setAttribute('aria-label', plusLabel)
        }
        handle.style.display = 'flex'
        handle.style.top = `${(blockRect.top - containerRect.top) / scale + container.scrollTop + 2}px`
        handle.style.left = `${(leftRect.left - containerRect.left) / scale - 52}px`
      }

      const placeAtSelection = () => {
        const { selection } = view.state
        const pos =
          selection instanceof NodeSelection ? selection.from : blockPosAt(view, selection.head)
        placeHandle(pos)
      }

      const onMouseMove = (event: MouseEvent) => {
        if (!view.editable || menuPos !== null) return
        const found = view.posAtCoords({ left: event.clientX, top: event.clientY })
        if (found) placeHandle(blockPosAt(view, found.pos))
      }

      const selectHovered = (): NodeSelection | null => {
        const pos = menuPos ?? hoverPos
        const node = menuPos !== null ? menuNode : hoverNode
        if (pos === null || pos >= view.state.doc.content.size) return null
        if (!node || view.state.doc.nodeAt(pos) !== node || !NodeSelection.isSelectable(node))
          return null
        try {
          return NodeSelection.create(view.state.doc, pos)
        } catch {
          return null
        }
      }

      const onDragStart = (event: DragEvent) => {
        hideMenu()
        if (!event.dataTransfer) return
        const selection = selectHovered()
        if (!selection) return event.preventDefault()
        view.dispatch(view.state.tr.setSelection(selection))
        view.dragging = { slice: selection.content(), move: true }
        event.dataTransfer.effectAllowed = 'move'
        event.dataTransfer.setData('text/plain', ' ')
        const dom = view.nodeDOM(selection.from)
        if (dom instanceof HTMLElement) event.dataTransfer.setDragImage(dom, 0, 0)
      }

      const openSlashForBlock = (reuseEmpty: boolean) => {
        const selection = selectHovered()
        hideMenu()
        if (!selection) return
        let tr = view.state.tr
        let caret = selection.from + 1
        if (!reuseEmpty || !isEmptyParagraph(selection.node)) {
          const paragraph = editor.schema.nodes.paragraph!.create()

          const inserted = isListItem(selection.node)
            ? selection.node.type.createAndFill(null, paragraph)
            : paragraph
          if (!inserted) return
          tr = tr.insert(selection.to, inserted)
          caret = selection.to + (isListItem(inserted) ? 2 : 1)
        }
        view.dispatch(tr.setSelection(TextSelection.near(tr.doc.resolve(caret))))
        view.focus()
        editor.commands.insertContent('/')
      }
      const onPlusClick = () => openSlashForBlock(true)
      const onAddBelowClick = () => openSlashForBlock(false)

      const menuAction = (run: (selection: NodeSelection) => void) => () => {
        const selection = selectHovered()
        hideMenu()
        if (!selection) return
        view.dispatch(view.state.tr.setSelection(selection))
        run(selection)
        view.focus()
      }

      const listItemAction = (
        selection: NodeSelection,
        action: 'duplicate' | 'delete' | 'up' | 'down',
      ) => {
        const { doc } = view.state
        const $pos = doc.resolve(selection.from)
        const parent = $pos.parent
        const index = $pos.index()
        let tr = view.state.tr
        if (action === 'duplicate') {
          tr = tr.insert(selection.to, selection.node)
        } else if (action === 'delete') {
          if (parent.childCount === 1) {
            const from = $pos.before($pos.depth)
            const to = $pos.after($pos.depth)
            tr =
              from === 0 && to === doc.content.size
                ? tr.replaceWith(from, to, editor.schema.nodes.paragraph!.create())
                : tr.delete(from, to)
          } else {
            tr = tr.delete(selection.from, selection.to)
          }
        } else {
          const otherIndex = index + (action === 'up' ? -1 : 1)
          if (otherIndex < 0 || otherIndex >= parent.childCount) return
          const other = parent.child(otherIndex)
          const from = action === 'up' ? selection.from - other.nodeSize : selection.from
          const to = action === 'up' ? selection.to : selection.to + other.nodeSize
          const reordered = action === 'up' ? [selection.node, other] : [other, selection.node]
          tr = tr.replaceWith(from, to, Fragment.fromArray(reordered))
        }
        view.dispatch(tr)
      }

      const MENU_ITEMS: Array<{
        labelKey: Parameters<typeof t>[0]
        icon: V2IconName
        danger?: boolean
        separatorBefore?: boolean
        run: (selection: NodeSelection) => void
      }> = [
        { labelKey: 'blockAddBelow', icon: 'plus', run: onAddBelowClick },
        {
          labelKey: 'blockDuplicate',
          icon: 'duplicate',
          run: (selection) =>
            isListItem(selection.node)
              ? listItemAction(selection, 'duplicate')
              : void uiOp(editor, { op: 'duplicateBlocks', target: 'selection' }),
        },
        {
          labelKey: 'blockMoveUp',
          icon: 'arrow-up',
          run: (selection) =>
            isListItem(selection.node)
              ? listItemAction(selection, 'up')
              : void moveSelectedBlocks(editor, -1),
        },
        {
          labelKey: 'blockMoveDown',
          icon: 'arrow-down',
          run: (selection) =>
            isListItem(selection.node)
              ? listItemAction(selection, 'down')
              : void moveSelectedBlocks(editor, 1),
        },
        {
          labelKey: 'blockDelete',
          icon: 'trash',
          danger: true,
          separatorBefore: true,
          run: (selection) =>
            isListItem(selection.node)
              ? listItemAction(selection, 'delete')
              : void uiOp(editor, { op: 'deleteBlocks', target: 'selection' }),
        },
      ]

      const openMenu = () => {
        if (hoverPos === null || !currentContainer()) return
        menuPos = hoverPos
        menuNode = hoverNode
        const children: Node[] = []
        for (const item of MENU_ITEMS) {
          if (item.separatorBefore) {
            const sep = document.createElement('div')
            sep.setAttribute('role', 'separator')
            sep.className = 'as-v2-menu-sep'
            children.push(sep)
          }
          const btn = document.createElement('button')
          btn.type = 'button'
          btn.setAttribute('role', 'menuitem')
          btn.className = `as-v2-menu-item md-block-menu-item${item.danger ? ' is-danger danger' : ''}`
          const iconSlot = document.createElement('span')
          iconSlot.className = 'as-v2-menu-icon'
          iconSlot.setAttribute('aria-hidden', 'true')
          iconSlot.appendChild(v2IconSvg(item.icon, 15))
          const labelSlot = document.createElement('span')
          labelSlot.className = 'as-v2-menu-label'
          labelSlot.textContent = t(item.labelKey)
          btn.append(iconSlot, labelSlot)
          btn.addEventListener(
            'click',
            item.labelKey === 'blockAddBelow' ? onAddBelowClick : menuAction(item.run),
          )
          children.push(btn)
        }
        menu.replaceChildren(...children)
        menu.style.display = 'flex'
        const anchorRect = handle.getBoundingClientRect()
        const menuRect = menu.getBoundingClientRect()
        const vw = window.innerWidth > 0 ? window.innerWidth : 1024
        const vh = window.innerHeight > 0 ? window.innerHeight : 768
        const clamped = clampAnchorMenuPosition(
          anchorRect,
          { width: menuRect.width || 184, height: menuRect.height || 180 },
          { width: vw, height: vh },
          { gap: 4, margin: VIEWPORT_SAFE_MARGIN },
        )
        menu.style.left = `${clamped.left}px`
        menu.style.top = `${clamped.top}px`
        menu.style.maxWidth = `${clamped.maxWidth}px`
        menu.style.maxHeight = `${clamped.maxHeight}px`
        menu.style.transformOrigin = clamped.transformOrigin

        offDismiss ??= installPopoverDismiss(
          () => {
            hideMenu()
            hideHandle()
          },
          { inside: () => [menu, handle] },
        )
      }

      const onGripClick = () => {
        if (menu.style.display !== 'none') hideMenu()
        else openMenu()
      }

      const onScroll = () => {
        hideMenu()
        if (view.hasFocus()) placeAtSelection()
        else hideHandle()
      }

      let hideTimer: number | null = null
      const cancelHide = () => {
        if (hideTimer !== null) window.clearTimeout(hideTimer)
        hideTimer = null
      }
      const scheduleHide = () => {
        cancelHide()
        hideTimer = window.setTimeout(() => {
          hideTimer = null
          if (menu.style.display !== 'none') return
          if (view.hasFocus()) placeAtSelection()
          else hideHandle()
        }, 250)
      }

      let positionFrame: number | null = null
      const schedulePosition = () => {
        if (positionFrame !== null) window.cancelAnimationFrame(positionFrame)
        positionFrame = window.requestAnimationFrame(() => {
          positionFrame = null
          if (menuPos !== null) return
          if (hoverPos !== null && view.state.doc.nodeAt(hoverPos) === hoverNode)
            placeHandle(hoverPos)
          else if (view.hasFocus()) placeAtSelection()
        })
      }
      const onFocus = () => {
        if (positionFrame !== null) window.cancelAnimationFrame(positionFrame)
        positionFrame = window.requestAnimationFrame(() => {
          positionFrame = null
          if (view.hasFocus() && menuPos === null) placeAtSelection()
        })
      }
      resizeObserver =
        typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(schedulePosition)
      if (resizeObserver) {
        resizeObserver.observe(view.dom)
        if (container) resizeObserver.observe(container)
      }

      const onHandleMouseMove = (event: MouseEvent) => event.stopPropagation()
      view.dom.addEventListener('mousemove', onMouseMove)
      view.dom.addEventListener('mouseenter', cancelHide)
      view.dom.addEventListener('mouseleave', scheduleHide)
      view.dom.addEventListener('focus', onFocus)
      handle.addEventListener('mousemove', onHandleMouseMove)
      handle.addEventListener('mouseenter', cancelHide)
      handle.addEventListener('mouseleave', scheduleHide)
      grip.addEventListener('dragstart', onDragStart)
      grip.addEventListener('click', onGripClick)
      plus.addEventListener('click', onPlusClick)
      document.addEventListener('scroll', onScroll, true)
      window.addEventListener('resize', schedulePosition)

      return {
        update(_view, prevState) {
          const docChanged = !prevState.doc.eq(view.state.doc)
          if (docChanged) hideMenu()
          if (docChanged || !prevState.selection.eq(view.state.selection)) {
            if (view.hasFocus()) placeAtSelection()
            else if (docChanged) hideHandle()
          }
        },
        destroy() {
          cancelHide()
          if (positionFrame !== null) window.cancelAnimationFrame(positionFrame)
          resizeObserver?.disconnect()
          hideMenu()
          view.dom.removeEventListener('mousemove', onMouseMove)
          view.dom.removeEventListener('mouseenter', cancelHide)
          view.dom.removeEventListener('mouseleave', scheduleHide)
          view.dom.removeEventListener('focus', onFocus)
          handle.removeEventListener('mousemove', onHandleMouseMove)
          handle.removeEventListener('mouseenter', cancelHide)
          handle.removeEventListener('mouseleave', scheduleHide)
          grip.removeEventListener('dragstart', onDragStart)
          grip.removeEventListener('click', onGripClick)
          plus.removeEventListener('click', onPlusClick)
          document.removeEventListener('scroll', onScroll, true)
          window.removeEventListener('resize', schedulePosition)
          handle.remove()
          menu.remove()
          if (container && setContainerPosition && container.style.position === 'relative') {
            container.style.position = previousContainerPosition
          }
        },
      }
    },
  })
}
