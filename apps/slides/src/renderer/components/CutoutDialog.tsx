import React, { useCallback, useEffect, useRef, useState } from 'react'
import { useModalDialog } from './modal-dialog'
import { removeBackground, sampleBackgroundColors, type PixelImage, type RGB } from '../cutout'
import { useI18n, type StringKey } from '../i18n/locale'
import { setImageSource } from '../image-loader'

const PREVIEW_MAX = 520
const DEFAULT_TOLERANCE = 30

const CHECKERBOARD: React.CSSProperties = {
  background:
    'repeating-conic-gradient(var(--border) 0% 25%, var(--surface) 0% 50%) 0 0 / 16px 16px',
}

interface Props {

  dataUrl: string

  onApply: (pngDataUrl: string) => void
  onCancel: () => void
}

export function CutoutDialog({ dataUrl, onApply, onCancel }: Props) {
  const { titleId, dialogProps } = useModalDialog(onCancel)
  const { t } = useI18n()
  const [tolerance, setTolerance] = useState(DEFAULT_TOLERANCE)
  const [loaded, setLoaded] = useState(false)
  const [error, setError] = useState<StringKey | null>(null)
  const [removedPct, setRemovedPct] = useState(0)
  const [applying, setApplying] = useState(false)

  const canvasRef = useRef<HTMLCanvasElement>(null)

  const fullRef = useRef<PixelImage | null>(null)

  const previewRef = useRef<PixelImage | null>(null)

  const bgColorsRef = useRef<RGB[]>([])
  const rafRef = useRef<number | null>(null)

  const renderPreview = useCallback((tol: number) => {
    const pv = previewRef.current
    const canvas = canvasRef.current
    if (!pv || !canvas) return
    const result = removeBackground(pv, tol, bgColorsRef.current)
    canvas.getContext('2d')!.putImageData(new ImageData(result.data, pv.width, pv.height), 0, 0)
    setRemovedPct(Math.round((result.removedCount / (pv.width * pv.height)) * 100))
  }, [])

  useEffect(() => {
    let cancelled = false
    const img = new Image()
    img.onload = () => {
      if (cancelled) return
      const w = img.naturalWidth
      const h = img.naturalHeight
      if (!w || !h) {
        setError('paneCutoutDecodeFail')
        return
      }
      const grab = (dw: number, dh: number): PixelImage => {
        const c = document.createElement('canvas')
        c.width = dw
        c.height = dh
        const ctx = c.getContext('2d')!
        ctx.drawImage(img, 0, 0, dw, dh)
        const d = ctx.getImageData(0, 0, dw, dh)
        return { data: d.data, width: dw, height: dh }
      }
      const full = grab(w, h)
      const scale = Math.min(1, PREVIEW_MAX / Math.max(w, h))
      const preview =
        scale < 1
          ? grab(Math.max(1, Math.round(w * scale)), Math.max(1, Math.round(h * scale)))
          : full
      fullRef.current = full
      previewRef.current = preview
      bgColorsRef.current = sampleBackgroundColors(full)
      const canvas = canvasRef.current
      if (canvas) {
        canvas.width = preview.width
        canvas.height = preview.height
      }
      setLoaded(true)
      renderPreview(DEFAULT_TOLERANCE)
    }
    img.onerror = () => {
      if (!cancelled) setError('paneCutoutLoadFail')
    }
    setImageSource(img, dataUrl)
    return () => {
      cancelled = true
    }
  }, [dataUrl, renderPreview])

  const onTolerance = (v: number) => {
    setTolerance(v)
    if (rafRef.current != null) cancelAnimationFrame(rafRef.current)
    rafRef.current = requestAnimationFrame(() => {
      rafRef.current = null
      renderPreview(v)
    })
  }
  useEffect(
    () => () => {
      if (rafRef.current != null) cancelAnimationFrame(rafRef.current)
    },
    [],
  )

  const apply = () => {
    const full = fullRef.current
    if (!full || applying) return
    setApplying(true)

    window.setTimeout(() => {
      try {
        const result = removeBackground(full, tolerance, bgColorsRef.current)
        const c = document.createElement('canvas')
        c.width = full.width
        c.height = full.height
        c.getContext('2d')!.putImageData(new ImageData(result.data, full.width, full.height), 0, 0)
        onApply(c.toDataURL('image/png'))
      } catch {
        setApplying(false)
        setError('paneCutoutApplyFail')
      }
    }, 30)
  }

  return (
    <div className="modal-backdrop as-v2-backdrop" onClick={onCancel}>
      <div
        className="modal as-v2-modal as-v2-modal--md"
        style={{ maxWidth: PREVIEW_MAX + 48 }}
        {...dialogProps}
        onClick={(e) => e.stopPropagation()}
      >
        <h2 id={titleId} className="as-v2-modal-title">
          {t('paneCutoutTitle')}
        </h2>
        <div
          style={{
            ...CHECKERBOARD,
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            minHeight: 160,
            maxHeight: PREVIEW_MAX,
            borderRadius: 'var(--as-radius-row)',
            overflow: 'hidden',
          }}
        >
          {error ? (
            <span
              style={{
                color: 'var(--danger)',
                background: 'var(--surface)',
                padding: '4px 10px',
                borderRadius: 'var(--as-radius-field)',
              }}
            >
              {t(error)}
            </span>
          ) : (
            <canvas
              ref={canvasRef}
              style={{
                maxWidth: '100%',
                maxHeight: PREVIEW_MAX,
                display: loaded ? 'block' : 'none',
              }}
            />
          )}
          {!loaded && !error && (
            <span style={{ color: 'var(--text-secondary)' }}>{t('paneCutoutLoading')}</span>
          )}
        </div>
        <label style={{ display: 'flex', alignItems: 'center', gap: 8, marginTop: 12 }}>
          <span style={{ whiteSpace: 'nowrap' }}>{t('paneCutoutTolerance')}</span>
          <input
            type="range"
            min={0}
            max={100}
            step={1}
            value={tolerance}
            disabled={!loaded || applying}
            onChange={(e) => onTolerance(Number(e.target.value))}
            style={{ flex: 1 }}
          />
          <span style={{ width: 32, textAlign: 'right' }}>{tolerance}</span>
        </label>
        <div style={{ fontSize: 'var(--as-text-caption)', color: 'var(--text-secondary)', marginTop: 4 }}>
          {t('paneCutoutHint', { pct: removedPct })}
        </div>
        <div className="modal-actions as-v2-modal-footer">
          <button className="as-v2-btn" onClick={onCancel} disabled={applying}>
            {t('paneCancel')}
          </button>
          <button
            className="primary as-v2-btn is-primary"
            onClick={apply}
            disabled={!loaded || !!error || applying}
          >
            {applying ? t('paneCutoutApplying') : t('paneCutoutApply')}
          </button>
        </div>
      </div>
    </div>
  )
}
