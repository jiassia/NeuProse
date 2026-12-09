import { formatPublicProductVersion } from '@neuprose/electron-utils/product-version'
import { useCallback, useState, type CSSProperties, type ReactNode } from 'react'
import { htmlLang, type Lang } from '@neuprose/i18n'
import { InsetRow, InsetSection, SwitchToggle, V2Icon, type V2IconName } from '@neuprose/ui'
import type { UpdaterStatus } from '../../shared/app-updater'
import { tUpdater, type AppUpdaterKey } from './i18n/strings-app-updater'
import { UpdateDialog } from './UpdateDialog'
import { formatBytes, type AppUpdaterController } from './use-app-updater'
import './app-updater.css'

type Tone = 'neutral' | 'busy' | 'success' | 'action' | 'error'

interface StatusView {
  tone: Tone
  icon: V2IconName
  title: string
  detail?: string
  progress?: number
}

function checkedTime(lang: Lang, at: number): string {
  try {
    return new Intl.DateTimeFormat(htmlLang(lang), { hour: '2-digit', minute: '2-digit' }).format(at)
  } catch {
    return new Date(at).toLocaleTimeString()
  }
}

function statusView(lang: Lang, status: UpdaterStatus): StatusView {
  const t = (key: AppUpdaterKey, params?: Record<string, string | number>) => tUpdater(lang, key, params)
  if (!status.supported) return { tone: 'neutral', icon: 'info', title: t('statusUnsupported') }
  const { state } = status
  switch (state.kind) {
    case 'idle':
      return { tone: 'neutral', icon: 'info', title: t('statusIdle') }
    case 'checking':
      return { tone: 'busy', icon: 'refresh', title: t('statusChecking') }
    case 'not-available':
      return {
        tone: 'success',
        icon: 'check',
        title: t('statusUpToDate'),
        detail: t('statusCheckedAt', { time: checkedTime(lang, state.checkedAt) }),
      }
    case 'available':
      return {
        tone: 'action',
        icon: 'download',
        title: t('statusAvailable', { version: formatPublicProductVersion(state.version) }),
        detail: status.skippedVersion === state.version ? t('statusSkipped') : t('statusAvailableDesc'),
      }
    case 'downloading':
      return {
        tone: 'action',
        icon: 'download',
        title: t('statusDownloading', { version: formatPublicProductVersion(state.version), percent: Math.round(state.percent) }),
        progress: state.percent,
        detail:
          state.total > 0
            ? t('progressDetail', {
                done: formatBytes(state.transferred),
                total: formatBytes(state.total),
                speed: formatBytes(state.bytesPerSecond),
              })
            : t('preparing'),
      }
    case 'downloaded':
      return {
        tone: 'success',
        icon: 'sparkles',
        title: t('statusDownloaded', { version: formatPublicProductVersion(state.version) }),
        detail: t('statusDownloadedDesc'),
      }
    case 'error':
      return {
        tone: 'error',
        icon: 'warning',
        title: state.during === 'download' ? t('errorDownload') : t('statusCheckError'),
        detail: state.message,
      }
  }
}

/** Settings → About: live update status, update commands and the automatic-check preference. */
export function AppUpdateSettings({ lang, updater }: { lang: Lang; updater: AppUpdaterController }) {
  const { status } = updater
  const [dialogOpen, setDialogOpen] = useState(false)
  const closeDialog = useCallback(() => setDialogOpen(false), [])
  if (!status) return null
  const view = statusView(lang, status)
  const kind = status.state.kind
  const t = (key: AppUpdaterKey) => tUpdater(lang, key)

  let action: ReactNode = null
  if (status.supported) {
    if (kind === 'downloaded') {
      action = (
        <button
          type="button"
          className="as-v2-btn as-v2-btn--sm is-primary set-btn"
          data-testid="updater-restart"
          onClick={updater.quitAndInstall}
        >
          {t('restart')}
        </button>
      )
    } else if (kind === 'available' || kind === 'downloading') {
      action = (
        <button
          type="button"
          className={`as-v2-btn as-v2-btn--sm set-btn${kind === 'available' ? ' is-primary' : ''}`}
          data-testid="updater-view"
          onClick={() => setDialogOpen(true)}
        >
          {t('view')}
        </button>
      )
    } else if (kind === 'error') {
      action = (
        <button
          type="button"
          className="as-v2-btn as-v2-btn--sm set-btn"
          data-testid="updater-retry"
          onClick={() => {
            if (status.state.kind === 'error' && status.state.during === 'download') {
              updater.download()
              setDialogOpen(true)
            } else updater.check(true)
          }}
        >
          {t('retry')}
        </button>
      )
    } else {
      action = (
        <button
          type="button"
          className="as-v2-btn as-v2-btn--sm set-btn"
          data-testid="updater-check"
          disabled={kind === 'checking'}
          onClick={() => updater.check(true)}
        >
          {t('checkNow')}
        </button>
      )
    }
  }

  return (
    <InsetSection title={t('section')}>
      <InsetRow
        className={`set-field set-update-row is-${view.tone}`}
        icon={
          <span className={`set-update-badge is-${view.tone}`}>
            <V2Icon name={view.icon} size={15} />
          </span>
        }
        label={
          <span role="status" aria-live="polite" data-testid="updater-status" data-state={kind}>
            {view.title}
          </span>
        }
        description={
          view.detail !== undefined || view.progress !== undefined ? (
            <span className="set-update-detail">
              {view.progress !== undefined && (
                <span
                  className="set-update-track"
                  role="progressbar"
                  aria-label={t('progressLabel')}
                  aria-valuemin={0}
                  aria-valuemax={100}
                  aria-valuenow={Math.round(view.progress)}
                >
                  <span
                    className="set-update-fill"
                    style={{ '--upd-progress': Math.max(0.02, view.progress / 100) } as CSSProperties}
                  />
                </span>
              )}
              {view.detail !== undefined && (
                <span className="set-update-detail-text" data-testid="updater-detail">
                  {view.detail}
                </span>
              )}
            </span>
          ) : undefined
        }
        control={action ?? undefined}
      />
      {status.supported && (
        <InsetRow
          className="set-field"
          label={t('autoCheck')}
          description={t('autoCheckDesc')}
          control={
            <SwitchToggle
              className="set-switch"
              checked={status.autoCheck}
              ariaLabel={t('autoCheck')}
              onChange={updater.setAutoCheck}
            />
          }
        />
      )}
      <InsetRow
        className="set-field"
        label={t('releaseNotes')}
        icon="external-link"
        onClick={() => updater.openReleases('all')}
        chevron={false}
      />
      {dialogOpen && <UpdateDialog lang={lang} updater={updater} onClose={closeDialog} />}
    </InsetSection>
  )
}
