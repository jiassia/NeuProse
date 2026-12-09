import { formatPublicProductVersion } from '@neuprose/electron-utils/product-version'
import { useCallback, useEffect, useState, type CSSProperties } from 'react'
import type { Lang } from '@neuprose/i18n'
import { V2Icon } from '@neuprose/ui'
import { tUpdater } from './i18n/strings-app-updater'
import type { AppUpdaterController } from './use-app-updater'
import './app-updater.css'

const PROMPT_KEY = 'neuprose.updatePromptSeq'

function handledPrompt(): number {
  try {
    return Number(window.sessionStorage.getItem(PROMPT_KEY)) || 0
  } catch {
    return 0
  }
}

function markPromptHandled(seq: number): void {
  try {
    window.sessionStorage.setItem(PROMPT_KEY, String(seq))
  } catch {
    // storage unavailable: a renderer reload may show the prompt once more
  }
}

/**
 * Whether Home should show the update dialog. Opens on each new prompt from main (`promptSeq`) and
 * stays deferred while `blocked` (the first-run onboarding tour is showing or about to show).
 * The handled sequence lives in sessionStorage so a renderer reload does not replay old prompts.
 */
export function useUpdatePrompt(updater: AppUpdaterController, blocked: boolean) {
  const seq = updater.status?.promptSeq ?? 0
  const [open, setOpen] = useState(false)
  useEffect(() => {
    if (blocked || seq <= handledPrompt()) return
    markPromptHandled(seq)
    setOpen(true)
  }, [seq, blocked])
  const show = useCallback(() => setOpen(true), [])
  const hide = useCallback(() => setOpen(false), [])
  return { open: open && !blocked, show, hide }
}

/**
 * Home top-bar pill: a progress ring while a download runs in the background, then "vX ready ·
 * restart to update". Clicking it opens the update dialog.
 */
export function UpdatePill({
  lang,
  updater,
  onOpen,
}: {
  lang: Lang
  updater: AppUpdaterController
  onOpen: () => void
}) {
  const state = updater.status?.state
  if (state?.kind === 'downloading') {
    const percent = Math.round(state.percent)
    const label = tUpdater(lang, 'pillDownloading', { percent })
    return (
      <button
        type="button"
        className="studio-update-pill is-downloading"
        data-testid="home-update-pill"
        data-state="downloading"
        aria-label={label}
        aria-haspopup="dialog"
        data-tip={label}
        onClick={onOpen}
      >
        <span
          className="studio-update-ring"
          style={{ '--update-progress': `${Math.max(2, percent)}%` } as CSSProperties}
          aria-hidden="true"
        />
        <span className="studio-update-pill-text">{percent}%</span>
      </button>
    )
  }
  if (state?.kind !== 'downloaded') return null
  return (
    <button
      type="button"
      className="studio-update-pill is-ready"
      data-testid="home-update-pill"
      data-state="downloaded"
      aria-haspopup="dialog"
      onClick={onOpen}
    >
      <V2Icon name="sparkles" size={13} />
      <span className="studio-update-pill-text">{tUpdater(lang, 'pillReady', { version: formatPublicProductVersion(state.version) })}</span>
    </button>
  )
}
