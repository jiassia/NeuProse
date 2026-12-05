import { V2Icon } from '@neuprose/ui'
import type { TFunc } from './i18n/locale'
import type { CompareResult, PageDiff } from './compare-text'

export function ComparePanel({
  t,
  result,
  otherName,
  busy,
  onPick,
  onSwap,
  onGoToPage,
  swapped,
  onExport,
  isReviewed,
  toggleReviewed,
}: {
  t: TFunc
  result: CompareResult | null
  otherName: string | null
  busy: boolean
  onPick: () => void

  onSwap: () => void
  onGoToPage: (page: number) => void
  swapped: boolean
  onExport: () => void
  isReviewed: (page: PageDiff) => boolean
  toggleReviewed: (page: PageDiff) => void
}): React.JSX.Element {
  const differing = result?.pages.filter((p) => p.change !== 'same') ?? []
  return (
    <div className="pdf-compare">
      <button
        type="button"
        className="as-v2-btn is-primary as-v2-btn--sm pdf-compare-pick"
        onClick={onPick}
        disabled={busy}
      >
        <V2Icon name="compare" size={14} />
        <span>{busy ? t('loading') : t('comparePick')}</span>
      </button>
      {otherName && (
        <button type="button" className="pdf-compare-swap" onClick={onSwap}>
          <V2Icon name="switch-row-column" size={13} />
          <span>{t('compareSwap')}</span>
        </button>
      )}
      {!result && !busy && (
        <div className="pdf-outline-empty" role="status">
          {t('comparePick')}
        </div>
      )}
      {result && (
        <div className="pdf-compare-summary">
          <div>
            {result.equal
              ? t('compareIdentical')
              : t('compareReviewCount', { count: differing.length })}
          </div>
          {otherName && <div className="pdf-compare-other">{otherName}</div>}
        </div>
      )}
      {result && <button type="button" className="as-v2-btn as-v2-btn--sm" onClick={onExport}>
        {t('compareExportList')}
      </button>}
      <ul className="pdf-compare-list">
        {differing.map(page => {
          const target = swapped ? page.revisedPage : page.originalPage
          return <li key={JSON.stringify([page.originalPage, page.revisedPage])}>
            <button type="button" className="pdf-compare-row" disabled={target === null}
              onClick={() => { if (target !== null) onGoToPage(target) }}>
              <span>{page.originalPage === null ? '–' : t('comparePage', { page: page.originalPage })} → {page.revisedPage === null ? '–' : t('comparePage', { page: page.revisedPage })}</span>
              <span>
                {page.needsVisualReview ? t('compareNoLayer') : page.change === 'moved' ? t('compareMovedPage')
                  : page.truncated ? t('compareTruncated') : <>
                      {page.addedCount > 0 && <span className="pdf-compare-added">{t('compareAdded', { count: page.addedCount })} </span>}
                      {page.removedCount > 0 && <span className="pdf-compare-removed">{t('compareRemoved', { count: page.removedCount })}</span>}
                    </>}
              </span>
            </button>
            {(page.added.length > 0 || page.removed.length > 0) && <details>
              <summary>{t('rgContent')}</summary>
              {page.removed.map(line => <div key={'-' + line.index}>− {line.line}</div>)}
              {page.added.map(line => <div key={'+' + line.index}>+ {line.line}</div>)}
            </details>}
            <label><input type="checkbox" checked={isReviewed(page)} onChange={() => toggleReviewed(page)} /> {t('compareReviewed')}</label>
          </li>
        })}
      </ul>
    </div>
  )
}
