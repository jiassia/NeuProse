import { useEffect, useState } from 'react'
import type { ReactElement } from 'react'
import { V2Icon } from '@neuprose/ui'
import { useI18n } from '../i18n/locale'
import type { WikiBacklink } from '../../shared/ipc'

export function BacklinksPane({
  path,
  onOpen,
}: {

  path: string | null
  onOpen: (path: string) => void
}): ReactElement {
  const { t } = useI18n()
  const [links, setLinks] = useState<WikiBacklink[] | null>(null)
  const [reload, setReload] = useState(0)

  useEffect(() => {
    let cancelled = false
    setLinks(null)

    if (!path || typeof window.markdownApi?.wikiBacklinks !== 'function') {
      setLinks([])
      return
    }
    window.markdownApi
      .wikiBacklinks(path)
      .then((result) => {
        if (!cancelled) setLinks(result)
      })
      .catch(() => {
        if (!cancelled) setLinks([])
      })
    return () => {
      cancelled = true
    }
  }, [path, reload])

  const name = (source: string): string => {
    const file = source.replaceAll('\\', '/').split('/').pop() ?? source
    const dot = file.lastIndexOf('.')
    return dot > 0 ? file.slice(0, dot) : file
  }

  return (
    <aside className="md-backlinks" aria-label={t('backlinks')}>
      <div className="md-backlinks-head">
        <span className="md-backlinks-title">{t('backlinks')}</span>
        <button
          type="button"
          className="md-backlinks-refresh"
          data-tip={t('backlinksRefresh')}
          aria-label={t('backlinksRefresh')}
          onClick={() => setReload((n) => n + 1)}
        >
          <V2Icon name="refresh" size={14} />
        </button>
      </div>
      {links === null ? (
        <div className="as-v2-empty md-backlinks-empty">{t('loading')}</div>
      ) : links.length === 0 ? (
        <div className="as-v2-empty md-backlinks-empty">
          <V2Icon name="backlinks" size={22} />
          <span>{t('backlinksEmpty')}</span>
        </div>
      ) : (
        <nav className="md-backlinks-list as-v2-scroll">
          {links.map((link, index) => (
            <button
              key={`${link.source}-${link.target}-${index}`}
              type="button"
              className="md-backlinks-item"
              title={link.source}
              onClick={() => onOpen(link.source)}
            >
              <span className="md-backlinks-name">{name(link.source)}</span>
              <span className="md-backlinks-target">{link.target}</span>
            </button>
          ))}
        </nav>
      )}
    </aside>
  )
}
