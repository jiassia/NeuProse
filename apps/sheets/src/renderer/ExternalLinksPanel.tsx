import { V2Icon } from '@neuprose/ui'
import { useState, type ReactElement } from 'react'
import { useI18n } from './i18n/locale'
import type { ExternalLinkRow } from '../shared/desktop-api'

export function ExternalLinksPanel({
  links,
  busy,
  notice,
  onUpdate,
  onReveal,
  onBreak,
  onChangeSource,
  onClose,
}: {
  readonly links: readonly ExternalLinkRow[]
  readonly busy: boolean

  readonly notice?: 'unsaved' | null
  readonly onUpdate: () => void

  readonly onReveal: (index: number) => void
  readonly onBreak: (index: number) => void
  readonly onChangeSource: (index: number) => void
  readonly onClose: () => void
}): ReactElement {
  const { t } = useI18n()
  const [confirming, setConfirming] = useState<number | null>(null)
  return (
    <section className="watch-window" role="dialog" aria-label={t('appLinksPanel')}>
      <header>
        <span className="watch-title">{t('appLinksPanel')}</span>
        <button className="watch-add" disabled={busy} onClick={onUpdate}>
          {t('appLinksUpdate')}
        </button>
        <button className="watch-close" data-tip={t('appClose')} onClick={onClose}>
          <V2Icon name="close" size={14} />
        </button>
      </header>
      {links.length === 0 ? (
        <p className="watch-empty">
          {notice === 'unsaved' ? t('appLinksUnsaved') : t('appLinksNone')}
        </p>
      ) : (
        <table className="watch-table">
          <thead>
            <tr>
              <th>{t('appLinksSource')}</th>
              <th>{t('appLinksStatus')}</th>
              <th>{t('appLinksSheets')}</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {links.map((link) => (
              <tr key={link.index}>
                <td className="watch-formula">
                  {link.rawTarget}
                  {link.source !== null && link.source !== link.rawTarget ? (
                    <span className="watch-gone"> → {link.source}</span>
                  ) : null}
                </td>
                <td>
                  {link.reachable === undefined
                    ? '—'
                    : link.reachable
                      ? t('appLinksReachable')
                      : t('appLinksBroken')}
                </td>
                <td>{link.sheetNames.join(', ')}</td>
                <td>
                  {link.reachable === true && link.source !== null ? (
                    <button
                      className="watch-remove"
                      data-tip={t('appLinksLocate')}
                      onClick={() => onReveal(link.index)}
                    >
                      <V2Icon name="folder-open" size={14} />
                    </button>
                  ) : null}
                  {link.source !== null ? (
                    <button
                      className="watch-remove"
                      data-tip={t('appLinksChangeSource')}
                      disabled={busy}
                      onClick={() => onChangeSource(link.index)}
                    >
                      <V2Icon name="link" size={14} />
                    </button>
                  ) : null}
                  {confirming === link.index ? (
                    <button
                      className="watch-remove"
                      disabled={busy}
                      onClick={() => {
                        setConfirming(null)
                        onBreak(link.index)
                      }}
                    >
                      {t('appLinksBreakConfirm')}
                    </button>
                  ) : (
                    <button
                      className="watch-remove"
                      data-tip={t('appLinksBreak')}
                      disabled={busy}
                      onClick={() => setConfirming(link.index)}
                    >
                      <V2Icon name="unlink" size={14} />
                    </button>
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      )}
    </section>
  )
}
