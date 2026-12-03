import { useCallback, useEffect, useRef, useState } from 'react'
import { ColorPicker, ContextMenu, type MenuEntry } from '@neuprose/ui'

import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'
import type { SheetTabActions, SheetTabInfo } from './sheet-tab-actions'
import {
  insertIndex,
  moveTargets,
  tabRange,
  unhideCandidates,
  visibleAfterRemoving,
} from './sheet-tab-menu'

const TAB_SELECTOR = '#univer-container [data-u-comp="slide-tab-item"]'
const TAB_BAR_SELECTOR = '#univer-container [data-u-comp="slide-tab-bar"]'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')

type Dialog = 'insert' | 'move' | 'unhide' | null

const tabIdAt = (target: EventTarget | null): string | null => {
  if (!(target instanceof Element)) return null
  const tab = target.closest<HTMLElement>(TAB_SELECTOR)
  return tab?.dataset.id ?? null
}

export function SheetTabContextMenu({
  actions,
  getSheetProtected,
  getWorkbookLocked,
  onProtectSheet,
}: {
  readonly actions: SheetTabActions | null

  readonly getSheetProtected: () => boolean | null

  readonly getWorkbookLocked: () => boolean | null
  readonly onProtectSheet: () => void
}): React.JSX.Element | null {
  const { t } = useI18n()
  const [menuAt, setMenuAt] = useState<{ x: number; y: number } | null>(null)
  const [group, setGroup] = useState<readonly string[]>([])
  const [dialog, setDialog] = useState<Dialog>(null)
  const [sheets, setSheets] = useState<readonly SheetTabInfo[]>([])

  const [activeId, setActiveId] = useState<string | null>(null)
  const [protection, setProtection] = useState<{ sheet: boolean | null; locked: boolean }>({
    sheet: null,
    locked: false,
  })
  const getSheetProtectedRef = useRef(getSheetProtected)
  getSheetProtectedRef.current = getSheetProtected
  const getWorkbookLockedRef = useRef(getWorkbookLocked)
  getWorkbookLockedRef.current = getWorkbookLocked
  const groupRef = useRef(group)
  groupRef.current = group
  const actionsRef = useRef(actions)
  actionsRef.current = actions

  const refresh = useCallback((): SheetTabInfo[] => {
    const list = actionsRef.current?.listSheets() ?? []
    setSheets(list)
    return list
  }, [])

  useEffect(() => {
    const paint = (): void => {
      for (const tab of document.querySelectorAll<HTMLElement>(TAB_SELECTOR)) {
        if (group.includes(tab.dataset.id ?? '')) tab.dataset.grouped = 'true'
        else delete tab.dataset.grouped
      }
    }
    paint()
    const bar = document.querySelector(TAB_BAR_SELECTOR)
    if (!bar) return
    const observer = new MutationObserver(paint)
    observer.observe(bar, { childList: true, subtree: true })
    return () => observer.disconnect()
  }, [group])

  useEffect(() => {
    const onContextMenu = (event: MouseEvent): void => {
      const id = tabIdAt(event.target)
      const current = actionsRef.current
      if (!id || !current) return
      event.preventDefault()
      event.stopPropagation()
      if (!groupRef.current.includes(id)) setGroup([])
      void current.activate(id).then(() => {
        const ids = new Set(refresh().map((sheet) => sheet.id))
        setActiveId(current.activeSheetId() ?? id)
        setGroup((tabs) => tabs.filter((tab) => ids.has(tab)))
        setProtection({
          sheet: getSheetProtectedRef.current(),
          locked: getWorkbookLockedRef.current() === true,
        })
        setMenuAt({ x: event.clientX, y: event.clientY })
      })
    }
    const onPointerDown = (event: PointerEvent): void => {
      const id = tabIdAt(event.target)
      const current = actionsRef.current
      if (!id || !current || event.button !== 0) return
      const modifier = IS_MAC ? event.metaKey : event.ctrlKey
      if (IS_MAC && event.ctrlKey && !modifier) return
      if (!modifier && !event.shiftKey) {
        if (!groupRef.current.includes(id)) setGroup([])
        return
      }
      event.preventDefault()
      event.stopPropagation()
      const active = current.activeSheetId()
      if (event.shiftKey) {
        setGroup(active ? tabRange(current.listSheets(), active, id) : [id])
        return
      }
      const base = groupRef.current.length > 0 ? groupRef.current : active ? [active] : []
      setGroup(base.includes(id) ? base.filter((tab) => tab !== id) : [...base, id])
    }
    document.addEventListener('contextmenu', onContextMenu, true)
    document.addEventListener('pointerdown', onPointerDown, true)
    return () => {
      document.removeEventListener('contextmenu', onContextMenu, true)
      document.removeEventListener('pointerdown', onPointerDown, true)
    }
  }, [refresh])

  if (!actions) return null
  const targets = group.length > 0 ? group : activeId ? [activeId] : []
  const targetSet = new Set(targets)
  const visibleLeft = visibleAfterRemoving(sheets, targetSet)
  const canHideOrDelete = targets.length > 0 && visibleLeft >= 1
  const locked = protection.locked
  const hiddenSheets = unhideCandidates(sheets)
  const activeColor = sheets.find((sheet) => sheet.id === activeId)?.tabColor ?? null
  const close = (): void => setMenuAt(null)
  const guarded = (): boolean => {
    if (canHideOrDelete) return true
    actions.notify(t('dlgSheetKeepVisible'))
    return false
  }

  const menuEntries: MenuEntry[] = [
    {
      id: 'insert',
      label: t('dlgSheetTabInsert'),
      disabled: locked,
      ariaHasPopup: 'dialog',
      onSelect: () => setDialog('insert'),
    },
    {
      id: 'delete',
      label: t('dlgSheetTabDelete'),
      disabled: locked || targets.length === 0,
      onSelect: () => {
        if (!guarded()) return
        void actions.remove(targets).then((removed) => {
          if (removed) setGroup([])
        })
      },
    },
    {
      id: 'rename',
      label: t('dlgSheetTabRename'),
      disabled: locked,
      onSelect: () => {
        if (activeId) actions.rename(activeId)
      },
    },
    {
      id: 'move-copy',
      label: t('dlgSheetTabMoveCopy'),
      disabled: locked,
      ariaHasPopup: 'dialog',
      onSelect: () => setDialog('move'),
    },
    { type: 'separator', id: 'sep-protect' },
    {
      id: 'protect',
      label: protection.sheet
        ? t('dlgSheetTabUnprotect')
        : `${t('dlgSheetTabProtect').replace(/…$/, '')}…`,
      ariaHasPopup: protection.sheet ? undefined : 'dialog',
      onSelect: () => onProtectSheet(),
    },
    {
      type: 'submenu',
      id: 'tab-color',
      label: t('dlgSheetTabColor'),
      disabled: locked,
      submenu: [
        {
          type: 'custom',
          id: 'tab-color-picker',
          render: (closeMenu) => (
            <ColorPicker
              value={activeColor}
              strings={{
                auto: t('dlgSheetTabNoColor'),
                themeColors: t('appThemeColors'),
                standardColors: t('appStandardColors'),
                moreColors: t('appMoreColors'),
              }}
              onPick={(hex) => {
                closeMenu()
                void actions.setTabColor(targets, hex)
              }}
            />
          ),
        },
      ],
    },
    { type: 'separator', id: 'sep-visibility' },
    {
      id: 'hide',
      label: t('dlgSheetTabHide'),
      disabled: locked || targets.length === 0,
      onSelect: () => {
        if (!guarded()) return
        void actions.hide(targets).then(() => setGroup([]))
      },
    },
    {
      id: 'unhide',
      label: t('dlgSheetTabUnhide'),
      disabled: locked || hiddenSheets.length === 0,
      ariaHasPopup: 'dialog',
      onSelect: () => setDialog('unhide'),
    },
    { type: 'separator', id: 'sep-group' },
    {
      id: 'select-all',
      label: t('dlgSheetTabSelectAll'),
      onSelect: () => setGroup(sheets.filter((sheet) => !sheet.hidden).map((sheet) => sheet.id)),
    },
    ...(group.length > 0
      ? [
          {
            id: 'ungroup',
            label: t('dlgSheetTabUngroup'),
            onSelect: () => setGroup([]),
          } satisfies MenuEntry,
        ]
      : []),
  ]

  return (
    <>
      {menuAt && (
        <ContextMenu
          x={menuAt.x}
          y={menuAt.y}
          keepFocus
          className="sheet-tab-menu"
          items={menuEntries}
          onClose={close}
        />
      )}
      {dialog === 'insert' && activeId && (
        <InsertSheetDialog
          onInsert={() => void actions.insertBefore(activeId)}
          onClose={() => setDialog(null)}
        />
      )}
      {dialog === 'move' && activeId && (
        <MoveCopySheetDialog
          sheets={moveTargets(sheets)}
          activeId={activeId}
          onApply={(beforeId, copy) => {
            void actions.moveOrCopy(targets, beforeId, copy).then(() => {
              if (copy) setGroup([])
            })
          }}
          onClose={() => setDialog(null)}
        />
      )}
      {dialog === 'unhide' && (
        <UnhideSheetDialog
          sheets={hiddenSheets}
          onApply={(ids) => void actions.show(ids)}
          onClose={() => setDialog(null)}
        />
      )}
    </>
  )
}

function DialogFrame({
  title,
  children,
  onClose,
  onOk,
  okDisabled,
}: {
  readonly title: string
  readonly children: React.ReactNode
  readonly onClose: () => void
  readonly onOk: () => void
  readonly okDisabled?: boolean
}): React.JSX.Element {
  const { t } = useI18n()
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog sheet-tab-dialog"
        role="dialog"
        {...modal}
        aria-label={title}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{title}</header>
        <section className="dialog-body">{children}</section>
        <div className="dialog-actions">
          <button className="secondary" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button className="primary-action" disabled={okDisabled} onClick={onOk}>
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

function InsertSheetDialog({
  onInsert,
  onClose,
}: {
  readonly onInsert: () => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const ok = (): void => {
    onInsert()
    onClose()
  }
  return (
    <DialogFrame title={t('dlgSheetInsertTitle')} onClose={onClose} onOk={ok}>
      <div className="sheet-tab-list" role="listbox" aria-label={t('dlgSheetInsertTitle')}>
        <button
          type="button"
          role="option"
          aria-selected="true"
          className="selected"
          autoFocus
          onDoubleClick={ok}
          onKeyDown={(event) => {
            if (event.key === 'Enter') ok()
          }}
        >
          {t('dlgSheetInsertWorksheet')}
        </button>
      </div>
      <p className="dialog-note">{t('dlgSheetInsertNote')}</p>
    </DialogFrame>
  )
}

const END = '__move-to-end__'

function MoveCopySheetDialog({
  sheets,
  activeId,
  onApply,
  onClose,
}: {
  readonly sheets: readonly SheetTabInfo[]
  readonly activeId: string
  readonly onApply: (beforeId: string | null, copy: boolean) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const order = sheets.map((sheet) => sheet.id)
  const [before, setBefore] = useState<string>(order[insertIndex(order, activeId)] ?? END)
  const [copy, setCopy] = useState(false)
  const ok = (): void => {
    onApply(before === END ? null : before, copy)
    onClose()
  }
  return (
    <DialogFrame title={t('dlgSheetMoveTitle')} onClose={onClose} onOk={ok}>
      <label className="dialog-span sheet-tab-label">
        {t('dlgSheetMoveBefore')}
        <select
          autoFocus
          size={Math.min(10, Math.max(4, sheets.length + 1))}
          className="sheet-tab-select"
          value={before}
          onChange={(event) => setBefore(event.target.value)}
          onDoubleClick={ok}
        >
          {sheets.map((sheet) => (
            <option key={sheet.id} value={sheet.id}>
              {sheet.name}
            </option>
          ))}
          <option value={END}>{t('dlgSheetMoveToEnd')}</option>
        </select>
      </label>
      <label className="dialog-check">
        <input type="checkbox" checked={copy} onChange={(event) => setCopy(event.target.checked)} />
        {t('dlgSheetMoveCreateCopy')}
      </label>
      <p className="dialog-note">{t('dlgSheetMoveNote')}</p>
    </DialogFrame>
  )
}

function UnhideSheetDialog({
  sheets,
  onApply,
  onClose,
}: {
  readonly sheets: readonly SheetTabInfo[]
  readonly onApply: (ids: readonly string[]) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [picked, setPicked] = useState<readonly string[]>(sheets[0] ? [sheets[0].id] : [])
  const ok = (): void => {
    if (picked.length === 0) return
    onApply(picked)
    onClose()
  }
  return (
    <DialogFrame
      title={t('dlgSheetUnhideTitle')}
      onClose={onClose}
      onOk={ok}
      okDisabled={picked.length === 0}
    >
      <label className="dialog-span sheet-tab-label">
        {t('dlgSheetUnhideList')}
        <select
          autoFocus
          multiple
          size={Math.min(10, Math.max(4, sheets.length))}
          className="sheet-tab-select"
          value={picked as string[]}
          onChange={(event) =>
            setPicked(Array.from(event.target.selectedOptions, (option) => option.value))
          }
          onDoubleClick={ok}
        >
          {sheets.map((sheet) => (
            <option key={sheet.id} value={sheet.id}>
              {sheet.name}
            </option>
          ))}
        </select>
      </label>
    </DialogFrame>
  )
}
