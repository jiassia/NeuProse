import { useEffect, useState } from 'react'
import type { ReactElement } from 'react'
import { V2Icon } from '@neuprose/ui'
import { useI18n } from '../i18n/locale'

export function TagsPane({ onOpen }: { onOpen: (path: string) => void }): ReactElement {
  const { t } = useI18n()
  const [tags, setTags] = useState<{ tag: string; files: string[] }[] | null>(null)
  const [openTag, setOpenTag] = useState<string | null>(null)
  const [reload, setReload] = useState(0)

  useEffect(() => {
    let cancelled = false
    setTags(null)

    if (typeof window.markdownApi?.wikiTags !== 'function') {
      setTags([])
      return
    }
    window.markdownApi
      .wikiTags()
      .then((result) => {
        if (!cancelled) setTags(result)
      })
      .catch(() => {
        if (!cancelled) setTags([])
      })
    return () => {
      cancelled = true
    }
  }, [reload])

  const name = (source: string): string => {
    const file = source.replaceAll('\\', '/').split('/').pop() ?? source
    const dot = file.lastIndexOf('.')
    return dot > 0 ? file.slice(0, dot) : file
  }

  return (
    <aside className="md-backlinks" aria-label={t('tags')}>
      <div className="md-backlinks-head">
        <span className="md-backlinks-title">{t('tags')}</span>
        <button
          type="button"
          className="md-backlinks-refresh"
          data-tip={t('backlinksRefresh')}
          aria-label={t('backlinksRefresh')}
          onClick={() => setReload((v) => v + 1)}
        >
          <V2Icon name="refresh" size={14} />
        </button>
      </div>
      {tags === null ? (
        <div className="as-v2-empty md-backlinks-empty">{t('loading')}</div>
      ) : tags.length === 0 ? (
        <div className="as-v2-empty md-backlinks-empty">
          <V2Icon name="tag" size={22} />
          <span>{t('tagsEmpty')}</span>
        </div>
      ) : (
        <ul className="md-backlinks-list md-tags-list as-v2-scroll">
          {tags.map(({ tag, files }) => {
            const expanded = openTag === tag
            return (
              <li key={tag}>
                <button
                  type="button"
                  aria-expanded={expanded}
                  className="md-backlinks-item md-tag-row"
                  onClick={() => setOpenTag((v) => (v === tag ? null : tag))}
                >
                  <span className="md-tag-row-main">
                    <V2Icon name={expanded ? 'chevron-down' : 'chevron-right'} size={12} />
                    <span className="md-backlinks-name">#{tag}</span>
                  </span>
                  <span className="md-tag-count">{files.length}</span>
                </button>
                {expanded && (
                  <ul className="md-backlinks-list md-tags-notes">
                    {files.map((file) => (
                      <li key={file}>
                        <button
                          type="button"
                          className="md-backlinks-item"
                          title={file}
                          onClick={() => onOpen(file)}
                        >
                          <span className="md-backlinks-name">{name(file)}</span>
                        </button>
                      </li>
                    ))}
                  </ul>
                )}
              </li>
            )
          })}
        </ul>
      )}
    </aside>
  )
}
