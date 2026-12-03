import React, { useEffect, useRef, useState } from 'react'
import type { NativeDraftPreview as NativeDraftPreviewData } from '../../shared/ipc'
import { SlideThumb } from '../SlideThumb'
import { collectSlideImageUrls, createImageLoader } from '../image-loader'
import { useI18n } from '../i18n/locale'
import './native-draft-preview.css'

export function NativeDraftPreview({
  preview,
  onClose,
}: {
  preview: NativeDraftPreviewData
  onClose: () => void
}) {
  const { lang } = useI18n()
  const labels = lang === 'zh'
    ? { title: '生成草稿 · 只读预览', detail: '页面仍在生成、检查和精修，尚未发布到编辑器。', close: '关闭预览', page: '第 {n} 页', draft: '待检查', refine: '待精修', checked: '检查通过', earlier: '先前版本检查通过' }
    : lang === 'zh-TW'
      ? { title: '生成草稿 · 唯讀預覽', detail: '頁面仍在生成、檢查和精修，尚未發布到編輯器。', close: '關閉預覽', page: '第 {n} 頁', draft: '待檢查', refine: '待精修', checked: '檢查通過', earlier: '先前版本檢查通過' }
      : { title: 'Draft · read-only preview', detail: 'Pages are being generated, reviewed, and refined. They have not been published to the editor.', close: 'Close preview', page: 'Slide {n}', draft: 'Not yet checked', refine: 'Needs refinement', checked: 'Checks passed', earlier: 'Previously checked version' }
  const [selectedId, setSelectedId] = useState(preview.updatedSlideId)
  const [manualSelection, setManualSelection] = useState(false)
  const [width, setWidth] = useState(320)
  const [images, setImages] = useState<Map<string, HTMLImageElement>>(new Map())
  const hostRef = useRef<HTMLDivElement>(null)
  const loaderRef = useRef<ReturnType<typeof createImageLoader> | null>(null)
  const selected = preview.pages.find((page) => page.slideId === selectedId) ?? preview.pages.at(-1)!

  useEffect(() => {
    setManualSelection(false)
    setSelectedId(preview.updatedSlideId)
  }, [preview.draftId])
  useEffect(() => {
    if (!manualSelection) setSelectedId(preview.updatedSlideId)
  }, [manualSelection, preview.updatedSlideId])
  useEffect(() => {
    const host = hostRef.current
    if (!host) return
    const update = () => {
      const aspect = selected.slide.widthPx / Math.max(1, selected.slide.heightPx)
      const next = Math.min(host.clientWidth - 32, (host.clientHeight - 24) * aspect, 1000)
      setWidth(Math.max(1, next))
    }
    update()
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(update)
    observer?.observe(host)
    window.addEventListener('resize', update)
    return () => { observer?.disconnect(); window.removeEventListener('resize', update) }
  }, [selected.slide.widthPx, selected.slide.heightPx])
  useEffect(() => {
    if (!loaderRef.current)
      loaderRef.current = createImageLoader((entries) => setImages((previous) => {
        const next = new Map(previous)
        for (const [key, value] of entries) next.set(key, value)
        return next
      }))
    loaderRef.current.load(collectSlideImageUrls(preview.pages.map((page) => page.slide)))
  }, [preview.pages])
  useEffect(() => () => { loaderRef.current?.dispose(); loaderRef.current = null }, [])

  const checkedCount = preview.pages.filter((page) => page.status === 'checked').length

  return (
    <section className="native-draft-preview" aria-label={labels.title}>
      <header className="native-draft-preview__header">
        <div className="native-draft-preview__heading">
          <div className="native-draft-preview__title-row">
            <span className="native-draft-preview__live-dot" aria-hidden="true" />
            <strong>{labels.title}</strong>
            <span className="native-draft-preview__counter as-tabular">
              {checkedCount} / {preview.pages.length}
            </span>
          </div>
          <p>{labels.detail}</p>
        </div>
        <button type="button" className="native-draft-preview__close" onClick={onClose}>
          {labels.close}
        </button>
      </header>
      <div className="native-draft-preview__page" ref={hostRef}>
        <div key={selected.slideId} className="native-draft-preview__sheet">
          <SlideThumb slide={selected.slide} images={images} width={width} />
        </div>
      </div>
      <nav className="native-draft-preview__pages" aria-label={labels.title}>
        {preview.pages.map((page) => {
          const stateClass =
            page.status === 'draft'
              ? 'is-draft'
              : page.status === 'needs-refinement'
                ? 'is-refine'
                : 'is-checked'
          return (
            <button
              type="button"
              key={page.slideId}
              className={`native-draft-preview__pill ${stateClass}`}
              aria-pressed={page.slideId === selected.slideId}
              onClick={() => { setManualSelection(true); setSelectedId(page.slideId) }}
            >
              <span className={`native-draft-preview__status-dot ${stateClass}`} aria-hidden="true" />
              <span className="native-draft-preview__page-num as-tabular">
                {labels.page.replace('{n}', String(page.pageIndex + 1))}
              </span>
              <span className="native-draft-preview__page-state">
                {' '}· {page.status === 'draft'
                  ? labels.draft
                  : page.status === 'needs-refinement' ? labels.refine
                  : page.checkedRevision !== undefined && page.checkedRevision < preview.revision
                    ? labels.earlier : labels.checked}
              </span>
            </button>
          )
        })}
      </nav>
    </section>
  )
}
