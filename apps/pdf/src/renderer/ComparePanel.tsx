import { V2Icon } from '@neuprose/ui'
import type { TFunc } from './i18n/locale'
import type { CompareResult } from './compare-text'

export function ComparePanel({
  t,
  result,
  otherName,
  busy,
  onPick,
  onSwap,
  onGoToPage,
}: {
  t: TFunc
  result: CompareResult | null
  otherName: string | null
  busy: boolean
  onPick: () => void

  onSwap: () => void
  onGoToPage: (pageIndex: number) => void
}): React.JSX.Element {
  const differing = result?.pages.filter((p) => p.addedCount > 0 || p.removedCount > 0) ?? []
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
              : t('compareDiffPages', { count: differing.length })}
          </div>
          {otherName && <div className="pdf-compare-other">{otherName}</div>}
        </div>
      )}
      <ul className="pdf-compare-list">
        {differing.map((page) => (
          <li key={page.pageIndex}>
            <button
              type="button"
              className="pdf-compare-row"
              onClick={() => onGoToPage(page.pageIndex + 1)}
            >
              <span className="pdf-compare-page">
                {t('comparePage', { page: page.pageIndex + 1 })}
              </span>
              <span className="pdf-compare-badges">
                {page.truncated ? (
                  <span className="pdf-compare-truncated">{t('compareTruncated')}</span>
                ) : (
                  <>
                    {page.addedCount > 0 && (
                      <span className="pdf-compare-added">
                        {t('compareAdded', { count: page.addedCount })}
                      </span>
                    )}
                    {page.removedCount > 0 && (
                      <span className="pdf-compare-removed">
                        {t('compareRemoved', { count: page.removedCount })}
                      </span>
                    )}
                  </>
                )}
              </span>
            </button>
          </li>
        ))}
      </ul>
    </div>
  )
}
