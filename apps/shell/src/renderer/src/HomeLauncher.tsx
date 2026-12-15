import { type RefObject } from 'react'
import { ChevronDown, FilePlus2, Folder, FolderOpen, Plus, Sparkles } from 'lucide-react'
import type { MenuEntry } from '@neuprose/ui'
import { FileBadge, type HomeModule } from './file-badge'
import { HomeMenuButton, workspaceMenuItems, type CreateItem, type WorkspaceMenuProps } from './HomeStudio'
import { tHome } from './i18n/strings-home-studio'
import { HomeBackground } from './HomeBackground'
import { BannerDate } from './Daylight'
import { useI18n } from './locale'

const previews: Record<HomeModule, string> = {
  docs: 'M10 9h22M10 15h15M10 23h22M10 29h22M10 35h12',
  slides: 'M20 10a12 12 0 1 0 12 12H20ZM25 6v11h11A11 11 0 0 0 25 6Z',
  sheets: 'M9 9h24q2 0 2 2v20q0 2-2 2H9q-2 0-2-2V11q0-2 2-2ZM8 17h26M8 25h26M17 17v15',
  markdown: 'M6 31V12l8 11 8-11v19M32 12v18m-5-5 5 6 5-6',
  latex: 'M31 13V8H11l11 13-11 13h20v-5',
  pdf: 'M7 31C15 40 30 3 20 7C12 10 27 37 35 28C40 21 10 22 7 31Z',
}

const descriptions = {
  docs: 'createDocument', slides: 'createSlides', sheets: 'createSheet',
  markdown: 'createNotes', latex: 'createTypeset', pdf: 'createPdf',
} as const

function DocumentPreview({ item }: { item: CreateItem }) {
  return (
    <span className="launch-preview" aria-hidden="true">
      <span className="launch-paper">
        <svg viewBox="0 0 48 56" fill="currentColor">
          <path d="M9 9h14v3H9zM9 16h30v2H9z" />
          {item.moduleId === 'slides' ? <path d="M25 23a11 11 0 1 0 11 11H25ZM28 21v10h10A10 10 0 0 0 28 21Z" />
            : item.moduleId === 'sheets' ? <path d="M10 23H23V30H10ZM25 23H38V30H25ZM10 32H23V39H10ZM25 32H38V39H25ZM10 41H23V48H10ZM25 41H38V48H25Z" />
            : <path d="M9 24h30v2.5H9zm0 7h26v2.5H9zm0 7h30v2.5H9zm0 7h21v2.5H9z" />}
        </svg>
      </span>
      <span className="launch-badge">
        <svg viewBox="0 0 42 42" fill="none">
          <path d={previews[item.moduleId]} stroke="currentColor" strokeWidth="3"
            strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      </span>
    </span>
  )
}

interface LauncherProps {
  view: 'home' | 'recent' | 'starred'
  launchRef: RefObject<HTMLElement | null>
  workspace: WorkspaceMenuProps
  items: CreateItem[]
  onAgent: (origin: HTMLButtonElement | null) => void
}

export function HomeLauncher({ view, launchRef, workspace, items, onAgent }: LauncherProps) {
  const { t, lang } = useI18n()
  const create: MenuEntry[] = [
    ...items.map(item => ({
      id: item.ext, label: item.title, hint: `.${item.ext}`,
      icon: <FileBadge ext={item.ext} size={17} />,
      onSelect: () => void item.action(),
    })),
    { type: 'separator', id: 'assist' },
    { id: 'agent', label: tHome(lang, 'composerLabel'), icon: <Sparkles size={17} />, onSelect: () => onAgent(null) },
  ]
  const isHome = view === 'home'
  const openFile = (
    <button type="button" className={isHome ? 'studio-command is-primary' : 'studio-command'}
      data-testid="home-open-local" data-tour="open" onClick={() => void window.aiOffice.browse()}>
      <FolderOpen size={17} aria-hidden="true" />{tHome(lang, 'openFile')}
    </button>
  )
  return (
    <section className="studio-launch" aria-label={t('secQuickStart')} ref={launchRef}>
      <div className={isHome ? 'launch-landscape' : 'launch-library-heading'}>
        {isHome && <><HomeBackground /><BannerDate /></>}
        <h1>{isHome ? tHome(lang, 'launchTitle') : t(view === 'recent' ? 'secRecent' : 'secStarred')}</h1>
        {isHome && <p className="studio-drop-hint">{tHome(lang, 'dropHint')}</p>}
        <div className="studio-launch-actions">
          {isHome && openFile}
          <HomeMenuButton className={isHome ? 'studio-command is-new' : 'studio-command is-primary is-new'}
            testId="home-new" tour="create" label={tHome(lang, 'secCreate')} items={create}>
            <FilePlus2 size={17} aria-hidden="true" />{tHome(lang, 'secCreate')}
            <ChevronDown size={14} aria-hidden="true" />
          </HomeMenuButton>
          {!isHome && openFile}
          <div className="studio-launch-folder">
            <button type="button" className="studio-command" data-testid="home-open-folder"
              data-tour="workspace-open" onClick={workspace.onOpenFolder}>
              <Folder size={17} aria-hidden="true" />{tHome(lang, 'openFolder')}
            </button>
            {!workspace.scope.current && (
              <HomeMenuButton className="studio-command is-folder-menu" testId="home-folders-menu"
                label={tHome(lang, workspace.scope.workspaces.length ? 'recentFolders' : 'switcherAria')}
                items={workspaceMenuItems(workspace)}>
                <ChevronDown size={15} aria-hidden="true" />
              </HomeMenuButton>
            )}
          </div>
          {!isHome && (
            <button type="button" className="studio-command is-agent" data-testid="home-quick-agent"
              aria-label={tHome(lang, 'askAgent')} data-tip={tHome(lang, 'askAgent')}
              onClick={event => onAgent(event.currentTarget)}>
              <Sparkles size={16} aria-hidden="true" />
            </button>
          )}
        </div>
      </div>
      {isHome && (
        <>
          <div className="launch-heading">
            <h2>{t('secQuickStart')}</h2>
            <button type="button" className="studio-command is-agent" data-testid="home-quick-agent"
              onClick={event => onAgent(event.currentTarget)}>
              <Sparkles size={16} aria-hidden="true" />{tHome(lang, 'askAgent')}
            </button>
          </div>
          <div className="launch-grid">
            {items.map(item => (
              <button type="button" key={item.ext} className="studio-create-tile quick-card" data-module={item.moduleId}
                aria-label={item.title} data-testid={`home-create-${item.moduleId}`} onClick={() => void item.action()}>
                <DocumentPreview item={item} />
                <span className="launch-label">{item.title}
                  <small>{tHome(lang, descriptions[item.moduleId])}</small>
                </span>
                <Plus className="launch-plus" size={15} aria-hidden="true" />
              </button>
            ))}
          </div>
        </>
      )}
    </section>
  )
}
