import type { App, ContextMenuParams, MenuItemConstructorOptions, WebContents } from 'electron'
import { saveImageFromUrl } from './save-image'

export const VIEW_IMAGE_CHANNEL = 'neuprose:view-image'

export interface ContextMenuLabels {
  cut: string
  copy: string
  paste: string
  selectAll: string
  viewImage: string
  copyImage: string
  saveImageAs: string
}

const EN: ContextMenuLabels = {
  cut: 'Cut',
  copy: 'Copy',
  paste: 'Paste',
  selectAll: 'Select All',
  viewImage: 'View Image',
  copyImage: 'Copy Image',
  saveImageAs: 'Save Image As…',
}

const LABELS: Record<string, ContextMenuLabels> = {
  zh: {
    cut: '剪切',
    copy: '复制',
    paste: '粘贴',
    selectAll: '全选',
    viewImage: '查看图片',
    copyImage: '复制图片',
    saveImageAs: '图片另存为…',
  },
  en: EN,
  'zh-TW': {
    cut: '剪下',
    copy: '複製',
    paste: '貼上',
    selectAll: '全選',
    viewImage: '檢視圖片',
    copyImage: '複製圖片',
    saveImageAs: '另存圖片為…',
  },
}

export const baseLang = (lang: string): string => lang.split('-')[0] ?? lang

export function contextMenuLabels(lang: string): ContextMenuLabels {
  return LABELS[lang] ?? LABELS[baseLang(lang)] ?? EN
}

export type ContextMenuItem =
  | { type: 'separator' }
  | { action: 'replaceMisspelling'; label: string }
  | { action: 'cut' | 'copy' | 'paste' | 'selectAll'; label: string; enabled: boolean }
  | { action: 'viewImage' | 'copyImage' | 'saveImageAs'; label: string }

type BuildParams = Pick<
  ContextMenuParams,
  'isEditable' | 'selectionText' | 'misspelledWord' | 'dictionarySuggestions' | 'editFlags'
> &
  Partial<Pick<ContextMenuParams, 'mediaType' | 'srcURL'>>

export function buildContextMenuItems(
  params: BuildParams,
  labels: ContextMenuLabels,
): ContextMenuItem[] {
  const rest = buildEditItems(params, labels)
  if (params.mediaType !== 'image' || !params.srcURL) return rest
  const image: ContextMenuItem[] = [
    { action: 'viewImage', label: labels.viewImage },
    { action: 'copyImage', label: labels.copyImage },
    { action: 'saveImageAs', label: labels.saveImageAs },
  ]
  return rest.length ? [...image, { type: 'separator' }, ...rest] : image
}

function buildEditItems(params: BuildParams, labels: ContextMenuLabels): ContextMenuItem[] {
  const flags = params.editFlags
  if (params.isEditable) {
    const items: ContextMenuItem[] = []
    if (params.misspelledWord && params.dictionarySuggestions.length) {
      for (const word of params.dictionarySuggestions)
        items.push({ action: 'replaceMisspelling', label: word })
      items.push({ type: 'separator' })
    }
    items.push(
      { action: 'cut', label: labels.cut, enabled: flags.canCut },
      { action: 'copy', label: labels.copy, enabled: flags.canCopy },
      { action: 'paste', label: labels.paste, enabled: flags.canPaste },
      { type: 'separator' },
      { action: 'selectAll', label: labels.selectAll, enabled: flags.canSelectAll },
    )
    return items
  }
  if (params.selectionText.trim()) {
    return [
      { action: 'copy', label: labels.copy, enabled: flags.canCopy },
      { action: 'selectAll', label: labels.selectAll, enabled: flags.canSelectAll },
    ]
  }
  return []
}

const INSTALLED = Symbol.for('neuprose.context-menu-installed')
const INTERCEPTORS = Symbol.for('neuprose.context-menu-interceptors')

export type ContextMenuInterceptor = (
  contents: WebContents,
  params: ContextMenuParams,
) => Promise<boolean>

function interceptorMap(app: App): Map<number, ContextMenuInterceptor> {
  const holder = app as unknown as Record<symbol, Map<number, ContextMenuInterceptor> | undefined>
  return (holder[INTERCEPTORS] ??= new Map())
}

export function setContextMenuInterceptor(
  app: App,
  contents: WebContents,
  interceptor: ContextMenuInterceptor | null,
): void {
  const map = interceptorMap(app)
  if (interceptor) map.set(contents.id, interceptor)
  else map.delete(contents.id)
}

export function installContextMenu(app: App, getLabels: () => ContextMenuLabels): void {
  const holder = app as unknown as Record<symbol, boolean | undefined>
  if (holder[INSTALLED]) return
  holder[INSTALLED] = true
  app.on('web-contents-created', (_event, contents) => {
    contents.on('context-menu', async (_e, params) => {

      try {
        const intercept = interceptorMap(app).get(contents.id)
        if (intercept && (await intercept(contents, params))) return
      } catch {

      }
      void popupMenu(contents, params, getLabels()).catch(() => {})
    })
  })
}

async function popupMenu(
  contents: WebContents,
  params: ContextMenuParams,
  labels: ContextMenuLabels,
): Promise<void> {
  const items = buildContextMenuItems(params, labels)
  if (!items.length) return

  const { Menu } = await import('electron')
  const template = items.map((item): MenuItemConstructorOptions => {
    if ('type' in item) return { type: 'separator' }
    if (item.action === 'replaceMisspelling')
      return { label: item.label, click: () => contents.replaceMisspelling(item.label) }
    if (!('enabled' in item)) {
      if (item.action === 'viewImage')
        return { label: item.label, click: () => contents.send(VIEW_IMAGE_CHANNEL, params.srcURL) }
      if (item.action === 'copyImage')
        return { label: item.label, click: () => contents.copyImageAt(params.x, params.y) }
      return {
        label: item.label,
        click: async () => {
          const { BrowserWindow } = await import('electron')
          await saveImageFromUrl(BrowserWindow.fromWebContents(contents), params.srcURL, {
            title: item.label.replace(/…$/, ''),
          })
        },
      }
    }
    const action = item.action
    return { label: item.label, enabled: item.enabled, click: () => contents[action]() }
  })
  Menu.buildFromTemplate(template).popup()
}
