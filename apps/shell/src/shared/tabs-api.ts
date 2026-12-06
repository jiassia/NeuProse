export type TabKind = 'home' | 'docs' | 'sheets' | 'slides' | 'pdf' | 'markdown' | 'latex'

export type DocumentTabKind = Exclude<TabKind, 'home'>
/** Why a tab's editor view is not showing: renderer crashed, main-frame load failed, or no DOM yet. */
export type TabFailure = 'crashed' | 'load-failed' | 'stalled'

export interface TabSummary {
  id: string
  kind: TabKind
  title: string
  closable: boolean
  active: boolean

  filePath?: string

  dormant?: boolean

  pinned?: boolean

  dirty?: boolean
  failure?: TabFailure
}

export interface OpenDocumentTab {
  id: string
  kind: DocumentTabKind
  title: string
  filePath?: string
  active: boolean
  dirty: boolean
}

export interface TabsApi {
  list(): Promise<TabSummary[]>
  activate(id: string): Promise<void>
  close(id: string): Promise<void>
  /** Reload a tab whose view crashed, failed to load, or stalled. */
  reloadFailed(id: string): Promise<void>

  showMenu(x: number, y: number): Promise<void>

  showNewMenu(x: number, y: number): Promise<void>

  showTabMenu(id: string, x: number, y: number): Promise<void>

  detach(id: string): Promise<void>

  tearOff(id: string, screenX: number, screenY: number): Promise<boolean>

  dragTornWindow(screenX: number, screenY: number): void

  dockTornWindow(index: number): Promise<void>

  endTornDrag(): Promise<void>

  onDockPreview(handler: (preview: { x: number } | null) => void): () => void

  reportDockIndex(index: number): void

  showAppMenu(x: number, y: number): Promise<void>

  reorder(id: string, toIndex: number): Promise<void>

  onChanged(handler: (tabs: TabSummary[]) => void): () => void

  notifyChromePressed(): void

  onChromePressed(handler: () => void): () => void

  onStartRename?(handler: (id: string) => void): () => void
}

export const TABS_CHANNELS = {
  list: 'tabs:list',
  activate: 'tabs:activate',
  close: 'tabs:close',
  reloadFailed: 'tabs:reload-failed',
  showMenu: 'tabs:show-menu',
  showNewMenu: 'tabs:show-new-menu',
  showTabMenu: 'tabs:show-tab-menu',
  detach: 'tabs:detach',
  tearOff: 'tabs:tear-off',
  dragTornWindow: 'tabs:drag-torn-window',
  dockTornWindow: 'tabs:dock-torn-window',
  endTornDrag: 'tabs:end-torn-drag',
  dockPreview: 'tabs:dock-preview',
  dockIndex: 'tabs:dock-index',
  showAppMenu: 'tabs:show-app-menu',
  reorder: 'tabs:reorder',
  changed: 'tabs:changed',
  chromePressed: 'tabs:chrome-pressed',
  startRename: 'tabs:start-rename',
} as const
