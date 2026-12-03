import React from 'react'
import { V2Icon } from '@neuprose/ui'
import type { OutlinePreviewSnapshot, StyleDirectionPreview } from './deck-progress-view'
import type { TFunc } from '../i18n/locale'

export interface StyleDirectionCardsProps {
  directions: readonly StyleDirectionPreview[]
  onSelectDirection?: (id: string) => void
  t: TFunc
}

export function StyleDirectionCards({
  directions,
  onSelectDirection,
  t,
}: StyleDirectionCardsProps): React.JSX.Element | null {
  if (directions.length === 0) return null

  return (
    <div className="slides-style-section">
      <div className="slides-progress-subhead">
        <V2Icon name="palette" size={13} />
        <span>{t('aiStyleDirectionsTitle')}</span>
      </div>
      <div className="slides-style-grid">
        {directions.slice(0, 3).map((dir) => {
          const bgColor = dir.palette.background
          const surfaceColor = dir.palette.surface || dir.palette.background
          const accentColor = dir.palette.accent
          return (
            <button
              key={dir.id}
              type="button"
              className={`slides-style-card${dir.selected ? ' is-selected' : ''}`}
              onClick={() => onSelectDirection?.(dir.id)}
              aria-pressed={!!dir.selected}
            >
              <div className="slides-style-card-top">
                <span className="slides-style-card-name">{dir.name}</span>
                {dir.selected ? (
                  <span className="slides-style-badge is-selected">
                    <V2Icon name="check" size={12} />
                    {t('aiStyleSelected')}
                  </span>
                ) : dir.recommended ? (
                  <span className="slides-style-badge is-recommended">
                    {t('aiStyleRecommended')}
                  </span>
                ) : null}
              </div>

              <div
                className="slides-style-mini-slide"
                data-doc-content="true"
                aria-hidden="true"
                style={{ backgroundColor: bgColor }}
              >
                <span
                  className="slides-mini-accent-bar"
                  style={{ backgroundColor: accentColor }}
                />
                <div className="slides-mini-layout">
                  <span
                    className="slides-mini-card"
                    style={{ backgroundColor: surfaceColor }}
                  />
                  <span
                    className="slides-mini-card is-secondary"
                    style={{ backgroundColor: surfaceColor }}
                  />
                </div>
                <div className="slides-style-swatches">
                  <span className="slides-swatch-60" style={{ backgroundColor: bgColor }} title={bgColor} />
                  <span className="slides-swatch-30" style={{ backgroundColor: surfaceColor }} title={surfaceColor} />
                  <span className="slides-swatch-10" style={{ backgroundColor: accentColor }} title={accentColor} />
                </div>
              </div>
              {(dir.titleFontStyle || dir.aestheticDirection) && (
                <div className="slides-style-meta">
                  {dir.titleFontStyle || dir.aestheticDirection}
                </div>
              )}
            </button>
          )
        })}
      </div>
    </div>
  )
}

export interface OutlinePreviewCardProps {
  outline: OutlinePreviewSnapshot
  onJumpToSlide?: (pageIndex: number) => void
  t: TFunc
}

export function OutlinePreviewCard({
  outline,
  onJumpToSlide,
  t,
}: OutlinePreviewCardProps): React.JSX.Element {
  return (
    <div className="slides-outline-card">
      <div className="slides-progress-subhead">
        <V2Icon name="outline-tree" size={13} />
        <span>{t('aiOutlineCardTitle', { n: outline.totalPages || outline.pages.length })}</span>
      </div>
      {outline.coreHook && <p className="slides-outline-hook">{outline.coreHook}</p>}
      {outline.pages.length > 0 && (
        <div className="slides-outline-list">
          {outline.pages.slice(0, 8).map((page) => (
            <button
              key={page.pageIndex}
              type="button"
              className="slides-outline-row"
              onClick={() => onJumpToSlide?.(page.pageIndex)}
            >
              <span className="slides-outline-idx as-tabular">{page.pageIndex + 1}</span>
              <span className="slides-outline-title">{page.conclusion || page.title}</span>
              {(page.pageType || page.layoutVariant) && (
                <span className="slides-outline-tag">
                  {page.pageType || page.layoutVariant}
                </span>
              )}
            </button>
          ))}
        </div>
      )}
    </div>
  )
}
