import React, { useState } from 'react'
import { V2Icon } from '@neuprose/ui'
import { useI18n } from '../i18n/locale'
import type { CustomShow } from '../slideshow-utils'
import { useModalDialog } from './modal-dialog'

function newShowId(): string {
  return `cs-${Date.now().toString(36)}-${Math.floor(Math.random() * 1e6).toString(36)}`
}

export function isShowSlideIndex(i: unknown, slideCount: number): i is number {
  return typeof i === 'number' && Number.isInteger(i) && i >= 0 && i < slideCount
}

export function CustomShowDialog({
  shows,
  slideCount,
  onChange,
  onPlay,
  onClose,
}: {
  shows: CustomShow[]

  slideCount: number
  onChange: (shows: CustomShow[]) => void
  onPlay: (show: CustomShow) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const { titleId, dialogProps } = useModalDialog(onClose)
  const [selId, setSelId] = useState<string | null>(shows[0]?.id ?? null)
  const sel = shows.find((s) => s.id === selId) ?? null

  const selIndices = sel ? sel.slideIndices.filter((i) => isShowSlideIndex(i, slideCount)) : []

  const patchSel = (patch: Partial<CustomShow>) => {
    if (sel) onChange(shows.map((s) => (s.id === sel.id ? { ...s, ...patch } : s)))
  }

  const addShow = () => {
    const show: CustomShow = {
      id: newShowId(),
      name: t('paneCsdDefaultName', { n: shows.length + 1 }),
      slideIndices: [],
    }
    onChange([...shows, show])
    setSelId(show.id)
  }

  const removeShow = () => {
    if (!sel) return
    const rest = shows.filter((s) => s.id !== sel.id)
    onChange(rest)
    setSelId(rest[0]?.id ?? null)
  }

  const togglePage = (i: number) => {
    if (!sel) return
    patchSel({
      slideIndices: selIndices.includes(i) ? selIndices.filter((x) => x !== i) : [...selIndices, i],
    })
  }

  const movePage = (posInShow: number, dir: -1 | 1) => {
    const next = posInShow + dir
    if (!sel || next < 0 || next >= selIndices.length) return
    const arr = selIndices.slice()
    ;[arr[posInShow], arr[next]] = [arr[next]!, arr[posInShow]!]
    patchSel({ slideIndices: arr })
  }

  return (
    <div className="modal-backdrop as-v2-backdrop" onClick={onClose}>
      <div
        className="modal csd as-v2-modal as-v2-modal--lg"
        {...dialogProps}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 id={titleId} className="as-v2-modal-title">
          {t('paneCsdTitle')}
        </h2>
        <div className="csd-body">
          <div className="csd-shows">
            <div
              className="csd-list"
              role="listbox"
              aria-label={t('paneCsdTitle')}
              onKeyDown={(e) => {

                if (e.key !== 'ArrowDown' && e.key !== 'ArrowUp') return
                e.preventDefault()
                const ids = shows.map((s) => s.id)
                const at = ids.indexOf(selId ?? '')
                const next = e.key === 'ArrowDown' ? at + 1 : at - 1
                if (next < 0 || next >= ids.length) return
                setSelId(ids[next]!)
                const options = e.currentTarget.querySelectorAll<HTMLElement>('[role="option"]')
                options[next]?.focus()
              }}
            >
              {shows.length === 0 && <div className="csd-empty">{t('paneCsdEmpty')}</div>}
              {shows.map((s) => (
                <button
                  key={s.id}
                  role="option"
                  aria-selected={s.id === selId}
                  className={`csd-item${s.id === selId ? ' active' : ''}`}
                  onClick={() => setSelId(s.id)}
                >
                  {s.name}
                  <span className="csd-item-count">
                    {t('paneCsdPageCount', {
                      n: s.slideIndices.filter((i) => isShowSlideIndex(i, slideCount)).length,
                    })}
                  </span>
                </button>
              ))}
            </div>
            <div className="csd-list-actions">
              <button onClick={addShow}>{t('paneCsdNew')}</button>
              <button disabled={!sel} onClick={removeShow}>
                {t('paneCsdDelete')}
              </button>
            </div>
          </div>
          {sel ? (
            <div className="csd-detail">
              <label>
                {t('paneCsdName')}
                <input
                  type="text"
                  value={sel.name}
                  onChange={(e) => patchSel({ name: e.target.value })}
                  placeholder={t('paneCsdNamePlaceholder')}
                />
              </label>
              <div className="csd-columns">
                <div className="csd-col">
                  <div className="csd-col-title">{t('paneCsdAllSlides')}</div>
                  <div className="csd-list csd-pages">
                    {Array.from({ length: slideCount }, (_, i) => (
                      <label key={i} className="csd-page">
                        <input
                          type="checkbox"
                          checked={selIndices.includes(i)}
                          onChange={() => togglePage(i)}
                        />
                        {t('paneCsdSlideN', { n: i + 1 })}
                      </label>
                    ))}
                  </div>
                </div>
                <div className="csd-col">
                  <div className="csd-col-title">{t('paneCsdOrder')}</div>
                  <div className="csd-list csd-pages">
                    {selIndices.length === 0 && (
                      <div className="csd-empty">{t('paneCsdOrderEmpty')}</div>
                    )}
                    {selIndices.map((slideIdx, posInShow) => (
                      <div key={`${slideIdx}-${posInShow}`} className="csd-order-item">
                        <span>
                          {posInShow + 1}. {t('paneCsdSlideN', { n: slideIdx + 1 })}
                        </span>
                        <span className="csd-order-btns">
                          <button
                            disabled={posInShow === 0}
                            onClick={() => movePage(posInShow, -1)}
                            data-tip={t('paneMoveUp')}
                            aria-label={t('paneMoveUp')}
                          >
                            <V2Icon name="chevron-up" size={12} />
                          </button>
                          <button
                            disabled={posInShow === selIndices.length - 1}
                            onClick={() => movePage(posInShow, 1)}
                            data-tip={t('paneMoveDown')}
                            aria-label={t('paneMoveDown')}
                          >
                            <V2Icon name="chevron-down" size={12} />
                          </button>
                        </span>
                      </div>
                    ))}
                  </div>
                </div>
              </div>
            </div>
          ) : (
            <div className="csd-detail csd-empty">{t('paneCsdCreateHint')}</div>
          )}
        </div>
        <div className="modal-actions as-v2-modal-footer">
          <button className="as-v2-btn" onClick={onClose}>
            {t('paneCsdClose')}
          </button>
          <button
            className="primary as-v2-btn is-primary"
            disabled={!sel || selIndices.length === 0}
            onClick={() => sel && onPlay(sel)}
          >
            {t('paneCsdPlay')}
          </button>
        </div>
      </div>
    </div>
  )
}
