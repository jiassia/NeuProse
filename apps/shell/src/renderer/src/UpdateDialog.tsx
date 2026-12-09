import { formatPublicProductVersion } from '@neuprose/electron-utils/product-version'
import { useEffect, useId, useRef, useState, type CSSProperties, type ReactNode } from 'react'
import { createPortal } from 'react-dom'
import { htmlLang, type Lang } from '@neuprose/i18n'
import { Markdown, ModalDialog, RibbonCheckbox, V2Icon } from '@neuprose/ui'
import '@neuprose/ui/markdown.css'
import type { UpdaterStatus } from '../../shared/app-updater'
import appIcon from './assets/app-icon.png'
import { tUpdater, type AppUpdaterKey } from './i18n/strings-app-updater'
import { formatBytes, type AppUpdaterController } from './use-app-updater'
import './app-updater.css'

const EXIT_MS = 160
const GITHUB_PREFIX = 'https://github.com/'

type Phase = 'offer' | 'downloading' | 'ready'

/** Which face of the dialog a status shows, or null when there is nothing to show. */
export function dialogPhase(status: UpdaterStatus | undefined): Phase | null {
  if (!status?.release) return null
  const { state } = status
  if (state.kind === 'downloading') return 'downloading'
  if (state.kind === 'downloaded') return 'ready'
  // A background re-check or a failed check keeps the offer up; the download can still start.
  if (state.kind === 'available' || state.kind === 'checking' || state.kind === 'error') return 'offer'
  return null
}

export function formatReleaseDate(lang: Lang, iso: string): string {
  const time = Date.parse(iso)
  if (!Number.isFinite(time)) return ''
  try {
    return new Intl.DateTimeFormat(htmlLang(lang), { year: 'numeric', month: 'long', day: 'numeric' }).format(time)
  } catch {
    return new Date(time).toLocaleDateString()
  }
}

/**
 * The update dialog: offer (notes, skip / remind later / update now), download progress (keep
 * downloading in the background / cancel) and ready (restart and install / install on next launch).
 * Rendered into `document.body` so it stacks above the Settings modal when opened from there.
 */
export function UpdateDialog({
  lang,
  updater,
  onClose,
}: {
  lang: Lang
  updater: AppUpdaterController
  /** Hides the dialog (the parent unmounts it). The update state itself lives in main. */
  onClose: () => void
}) {
  const { status } = updater
  const phase = dialogPhase(status)
  const [closing, setClosing] = useState(false)
  const closeTimer = useRef(0)
  const primaryRef = useRef<HTMLButtonElement>(null)
  const notesId = useId()
  const t = (key: AppUpdaterKey, params?: Record<string, string | number>) => tUpdater(lang, key, params)

  useEffect(() => () => window.clearTimeout(closeTimer.current), [])
  // ModalDialog focuses the first control; the primary action is the better landing spot.
  useEffect(() => {
    primaryRef.current?.focus()
  }, [phase])
  // Nothing left to show (e.g. a cancelled download raced with a re-check): close quietly.
  useEffect(() => {
    if (!phase) onClose()
  }, [phase, onClose])

  if (!status || !status.release || !phase) return null
  const { release, state } = status

  const close = (after?: () => void) => {
    if (closing) return
    after?.()
    setClosing(true)
    closeTimer.current = window.setTimeout(onClose, EXIT_MS)
  }
  // Esc and the backdrop: "remind me later" while offering, otherwise keep the current state.
  const dismiss = () => close(phase === 'offer' ? updater.remindLater : undefined)

  const releaseDate = formatReleaseDate(lang, release.releaseDate)
  const releaseLabel = formatPublicProductVersion(release.version)
  const currentLabel = formatPublicProductVersion(status.currentVersion)
  const title = phase === 'ready' ? t('readyTitle') : t('dialogTitle', { version: releaseLabel })
  const subtitle =
    phase === 'ready'
      ? t('readySubtitle', { version: releaseLabel })
      : releaseDate
        ? t('dialogSubtitle', { current: currentLabel, date: releaseDate })
        : t('dialogSubtitleNoDate', { current: currentLabel })
  const downloadError = state.kind === 'error' && state.during === 'download' ? state.message : null

  let footer: ReactNode
  if (phase === 'offer') {
    footer = (
      <>
        <button
          type="button"
          className="as-v2-btn upd-btn-quiet"
          data-testid="update-skip"
          onClick={() => close(() => updater.skipVersion(release.version))}
        >
          {t('skip')}
        </button>
        <span className="upd-foot-spacer" />
        <button type="button" className="as-v2-btn" data-testid="update-later" onClick={() => close(updater.remindLater)}>
          {t('later')}
        </button>
        <button
          ref={primaryRef}
          type="button"
          className="as-v2-btn is-primary upd-btn-primary"
          data-testid="update-now"
          onClick={updater.download}
        >
          <V2Icon name="download" size={15} />
          {t('updateNow')}
        </button>
      </>
    )
  } else if (phase === 'downloading') {
    footer = (
      <>
        <span className="upd-foot-spacer" />
        {status.canCancel && (
          <button type="button" className="as-v2-btn" data-testid="update-cancel" onClick={updater.cancelDownload}>
            {t('cancel')}
          </button>
        )}
        <button
          ref={primaryRef}
          type="button"
          className="as-v2-btn is-primary"
          data-testid="update-background"
          onClick={() => close()}
        >
          {t('background')}
        </button>
      </>
    )
  } else {
    footer = (
      <>
        <span className="upd-foot-spacer" />
        <button type="button" className="as-v2-btn" data-testid="update-install-later" onClick={() => close()}>
          {t('installLater')}
        </button>
        <button
          ref={primaryRef}
          type="button"
          className="as-v2-btn is-primary upd-btn-primary"
          data-testid="update-restart"
          onClick={updater.quitAndInstall}
        >
          <V2Icon name="refresh" size={15} />
          {t('restartInstall')}
        </button>
      </>
    )
  }

  const progress = state.kind === 'downloading' ? state : null
  const percent = progress ? Math.round(progress.percent) : phase === 'ready' ? 100 : 0

  return createPortal(
    // The portal still bubbles React events to the opener (the Settings modal); keep them here.
    <div className="upd-portal" onKeyDown={(e) => e.stopPropagation()} onClick={(e) => e.stopPropagation()}>
      <ModalDialog
        open
        flush
        size="auto"
        role="dialog"
        ariaLabel={title}
        onClose={dismiss}
        backdropClassName={`upd-backdrop${closing ? ' is-closing' : ''}`}
        className={`upd-dialog is-${phase}${closing ? ' is-closing' : ''}`}
      >
        <div className="upd-card" data-testid="update-dialog" data-phase={phase}>
          <header className="upd-head">
            <span className="upd-icon-wrap" aria-hidden="true">
              <img className="upd-icon" src={appIcon} alt="" draggable={false} />
              {phase === 'ready' && (
                <span className="upd-icon-badge">
                  <V2Icon name="check" size={11} />
                </span>
              )}
            </span>
            <div className="upd-heading">
              <h2 className="upd-title" data-testid="update-title">
                {title}
              </h2>
              <p className="upd-subtitle" data-testid="update-subtitle">
                {subtitle}
              </p>
            </div>
            <span className="upd-version-chip" aria-hidden="true">
              <span>v{currentLabel}</span>
              <V2Icon name="arrow-right" size={12} />
              <strong>v{releaseLabel}</strong>
            </span>
          </header>

          <section className="upd-notes-wrap" aria-label={t('notesTitle')}>
            <div className="upd-notes-label">{t('notesTitle')}</div>
            <div
              className="upd-notes as-v2-scroll"
              id={notesId}
              tabIndex={0}
              data-testid="update-notes"
            >
              {release.notes ? (
                <Markdown
                  text={release.notes}
                  nav={{ scheme: GITHUB_PREFIX, onNavigate: (href) => updater.openLink(href) }}
                />
              ) : (
                <p className="upd-notes-empty">{t('notesEmpty')}</p>
              )}
            </div>
          </section>

          {downloadError !== null && (
            <div className="upd-alert" role="alert" data-testid="update-error">
              <V2Icon name="warning" size={16} />
              <span className="upd-alert-copy">
                <strong>{t('errorDownload')}</strong>
                <span>{downloadError}</span>
              </span>
              <span className="upd-alert-actions">
                <button type="button" className="as-v2-btn as-v2-btn--sm" data-testid="update-retry" onClick={updater.download}>
                  {t('retry')}
                </button>
                <button
                  type="button"
                  className="as-v2-btn as-v2-btn--sm is-ghost"
                  data-testid="update-open-page"
                  onClick={() => updater.openReleases('latest')}
                >
                  {t('openDownloadPage')}
                  <V2Icon name="external-link" size={13} />
                </button>
              </span>
            </div>
          )}

          {phase === 'offer' ? (
            <div className="upd-options">
              <RibbonCheckbox
                variant="form"
                checked={status.autoCheck}
                onChange={updater.setAutoCheck}
                label={t('autoCheck')}
                className="upd-autocheck"
              />
            </div>
          ) : (
            <div className="upd-progress" data-testid="update-progress">
              <div className="upd-progress-row">
                <span className="upd-progress-label">
                  {phase === 'ready' ? t('downloadedLabel') : t('downloadingTitle', { version: releaseLabel })}
                </span>
                <span className="upd-progress-percent" data-testid="update-percent">
                  {percent}%
                </span>
              </div>
              <span
                className="upd-track"
                role="progressbar"
                aria-label={t('progressLabel')}
                aria-valuemin={0}
                aria-valuemax={100}
                aria-valuenow={percent}
              >
                <span
                  className={`upd-fill${phase === 'ready' ? ' is-done' : ''}`}
                  style={{ '--upd-progress': Math.max(0.015, percent / 100) } as CSSProperties}
                />
              </span>
              <div className="upd-progress-meta" data-testid="update-progress-meta">
                {progress
                  ? progress.total > 0
                    ? t('progressDetail', {
                        done: formatBytes(progress.transferred),
                        total: formatBytes(progress.total),
                        speed: formatBytes(progress.bytesPerSecond),
                      })
                    : t('preparing')
                  : t('readyMeta')}
              </div>
            </div>
          )}

          <footer className="upd-foot">{footer}</footer>
        </div>
      </ModalDialog>
    </div>,
    document.body,
  )
}
