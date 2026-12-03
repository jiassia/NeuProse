import { useCallback, useEffect, useRef, useState } from 'react'
import type { CSSProperties, MouseEvent as ReactMouseEvent, ReactElement, ReactNode } from 'react'
import { usePdfCanvasColors } from './canvas-colors'
import { removeBackground, sampleBackgroundColors, type PixelImage, type RGB } from './cutout'
import { DEFAULT_CUTOUT_TOLERANCE, type CropFractions } from './image-bake'
import type { StringKey, TFunc } from './i18n/locale'
import { PdfModal } from './PdfModal'

const PREVIEW_MAX = 520

const fitPreview = (
  naturalWidth: number,
  naturalHeight: number,
  maxWidth: number,
  maxHeight: number,
): { w: number; h: number } => {
  const scale = Math.min(1, maxWidth / naturalWidth, maxHeight / naturalHeight)
  return {
    w: Math.max(1, Math.round(naturalWidth * scale)),
    h: Math.max(1, Math.round(naturalHeight * scale)),
  }
}

const toDataUrl = (b64: string): string => `data:image/png;base64,${b64}`
const toBase64 = (dataUrl: string): string => dataUrl.split(',')[1] ?? ''

export function cropImagePng(img: HTMLImageElement, crop: CropFractions): string {
  const w = img.naturalWidth
  const h = img.naturalHeight
  const sx = Math.round(crop.l * w)
  const sy = Math.round(crop.t * h)
  const sw = Math.max(1, Math.round((crop.r - crop.l) * w))
  const sh = Math.max(1, Math.round((crop.b - crop.t) * h))
  const c = document.createElement('canvas')
  c.width = sw
  c.height = sh
  c.getContext('2d')!.drawImage(img, sx, sy, sw, sh, 0, 0, sw, sh)
  return toBase64(c.toDataURL('image/png'))
}

export function CutoutDialog({
  t,
  image,
  onApply,
  onCancel,
}: {
  t: TFunc

  image: string

  onApply: (png: string) => void
  onCancel: () => void
}): ReactElement {
  const [tolerance, setTolerance] = useState(DEFAULT_CUTOUT_TOLERANCE)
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
        setError('imageLoadFail')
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
      renderPreview(DEFAULT_CUTOUT_TOLERANCE)
    }
    img.onerror = () => {
      if (!cancelled) setError('imageLoadFail')
    }
    img.src = toDataUrl(image)
    return () => {
      cancelled = true
    }
  }, [image, renderPreview])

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
        onApply(toBase64(c.toDataURL('image/png')))
      } catch {
        setApplying(false)
        setError('imageProcessFail')
      }
    }, 30)
  }

  return (
    <PdfModal
      size="lg"
      title={t('imageCutout')}
      ariaLabel={t('imageCutout')}
      onClose={onCancel}
      className="pdf-imgdlg-modal"
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onCancel} disabled={applying}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="as-v2-btn is-primary"
            onClick={apply}
            disabled={!loaded || !!error || applying}
          >
            {applying ? t('imageProcessing') : t('imageApply')}
          </button>
        </>
      }
    >
      <div className="pdf-checkerboard">
        {error ? (
          <span role="alert" className="pdf-imgdlg-error">
            {t(error)}
          </span>
        ) : (
          <canvas
            ref={canvasRef}
            className={`pdf-imgdlg-canvas${loaded ? '' : ' is-hidden'}`}
          />
        )}
        {!loaded && !error && <span className="pdf-imgdlg-loading">{t('imageLoading')}</span>}
      </div>
      <label className="pdf-imgdlg-slider">
        <span>{t('imageCutoutTolerance')}</span>
        <input
          type="range"
          min={0}
          max={100}
          step={1}
          value={tolerance}
          style={{ '--pdf-range-pct': `${tolerance}%` } as CSSProperties}
          disabled={!loaded || applying}
          onChange={(e) => onTolerance(Number(e.target.value))}
        />
        <span className="pdf-imgdlg-slider-val">{tolerance}</span>
      </label>
      <div className="pdf-sign-hint">{t('imageCutoutHint', { pct: removedPct })}</div>
    </PdfModal>
  )
}

type CropHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w' | 'move'

const MIN_CROP_PX = 16

export function CropDialog({
  t,
  image,
  onApply,
  onCancel,
  title,
  extraFooter,
}: {
  t: TFunc

  image: string

  onApply: (png: string, crop: CropFractions) => void
  onCancel: () => void

  title?: string

  extraFooter?: ReactNode
}): ReactElement {
  const canvasColors = usePdfCanvasColors()
  const [loaded, setLoaded] = useState(false)
  const [error, setError] = useState<StringKey | null>(null)
  const [crop, setCrop] = useState<CropFractions>({ l: 0, t: 0, r: 1, b: 1 })

  const [view, setView] = useState<{ w: number; h: number } | null>(null)
  const imgRef = useRef<HTMLImageElement | null>(null)
  const dragRef = useRef<{
    handle: CropHandle
    startX: number
    startY: number
    start: CropFractions
  } | null>(null)

  const updateView = useCallback(() => {
    const img = imgRef.current
    if (!img) return
    const maxWidth = Math.max(80, Math.min(PREVIEW_MAX, window.innerWidth - 92))
    const maxHeight = Math.max(80, Math.min(PREVIEW_MAX, window.innerHeight - 220))
    setView(fitPreview(img.naturalWidth, img.naturalHeight, maxWidth, maxHeight))
  }, [])

  useEffect(() => {
    window.addEventListener('resize', updateView)
    return () => window.removeEventListener('resize', updateView)
  }, [updateView])

  useEffect(() => {
    let cancelled = false
    const img = new Image()
    img.onload = () => {
      if (cancelled) return
      if (!img.naturalWidth || !img.naturalHeight) {
        setError('imageLoadFail')
        return
      }
      imgRef.current = img
      updateView()
      setLoaded(true)
    }
    img.onerror = () => {
      if (!cancelled) setError('imageLoadFail')
    }
    img.src = toDataUrl(image)
    return () => {
      cancelled = true
    }
  }, [image, updateView])

  const apply = useCallback(() => {
    const img = imgRef.current
    if (!img) return
    try {
      onApply(cropImagePng(img, crop), crop)
    } catch {
      setError('imageProcessFail')
    }
  }, [crop, onApply])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Enter' && loaded && !error && !e.defaultPrevented) {
        e.preventDefault()
        apply()
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [apply, loaded, error])

  const startDrag = (handle: CropHandle) => (e: ReactMouseEvent) => {
    e.preventDefault()
    e.stopPropagation()
    dragRef.current = { handle, startX: e.clientX, startY: e.clientY, start: crop }
  }

  useEffect(() => {
    if (!view) return
    const minW = MIN_CROP_PX / view.w
    const minH = MIN_CROP_PX / view.h
    const onMove = (e: MouseEvent) => {
      const drag = dragRef.current
      if (!drag) return
      const dx = (e.clientX - drag.startX) / view.w
      const dy = (e.clientY - drag.startY) / view.h
      const s = drag.start
      let { l, t: top, r, b } = s
      if (drag.handle === 'move') {
        const w = s.r - s.l
        const h = s.b - s.t
        l = Math.min(Math.max(0, s.l + dx), 1 - w)
        top = Math.min(Math.max(0, s.t + dy), 1 - h)
        r = l + w
        b = top + h
      } else {
        if (drag.handle.includes('w')) l = Math.min(Math.max(0, s.l + dx), s.r - minW)
        if (drag.handle.includes('e')) r = Math.max(Math.min(1, s.r + dx), s.l + minW)
        if (drag.handle.includes('n')) top = Math.min(Math.max(0, s.t + dy), s.b - minH)
        if (drag.handle.includes('s')) b = Math.max(Math.min(1, s.b + dy), s.t + minH)
      }
      setCrop({ l, t: top, r, b })
    }
    const onUp = () => {
      dragRef.current = null
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', onUp)
    return () => {
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', onUp)
    }
  }, [view])

  const handleStyle = (pos: CropHandle): CSSProperties => {
    const cursors: Record<string, string> = {
      nw: 'nwse-resize',
      se: 'nwse-resize',
      ne: 'nesw-resize',
      sw: 'nesw-resize',
      n: 'ns-resize',
      s: 'ns-resize',
      e: 'ew-resize',
      w: 'ew-resize',
    }
    const base: CSSProperties = {
      background: canvasColors.handleFill,
      borderColor: canvasColors.handleStroke,
      cursor: cursors[pos],
    }
    if (pos.includes('n')) base.top = -5
    if (pos.includes('s')) base.bottom = -5
    if (pos.includes('w')) base.left = -5
    if (pos.includes('e')) base.right = -5
    if (pos === 'n' || pos === 's') {
      base.left = '50%'
      base.marginLeft = -5
    }
    if (pos === 'e' || pos === 'w') {
      base.top = '50%'
      base.marginTop = -5
    }
    return base
  }

  const HANDLES: CropHandle[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']

  return (
    <PdfModal
      size="lg"
      title={title ?? t('imageCrop')}
      ariaLabel={t('imageCrop')}
      onClose={onCancel}
      className="pdf-imgdlg-modal"
      leadingFooter={extraFooter}
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="as-v2-btn is-primary"
            onClick={apply}
            disabled={!loaded || !!error}
          >
            {t('imageApply')}
          </button>
        </>
      }
    >
      <div className="pdf-checkerboard pdf-imgdlg-stage-crop">
        {error ? (
          <span role="alert" className="pdf-imgdlg-error">
            {t(error)}
          </span>
        ) : loaded && view ? (
          <div className="pdf-crop-frame" style={{ width: view.w, height: view.h }}>
            <img
              src={toDataUrl(image)}
              width={view.w}
              height={view.h}
              draggable={false}
              className="pdf-crop-img"
              alt=""
            />

            {(() => {
              const px = (v: number, total: number) => Math.round(v * total)
              const shadeBg = canvasColors.cropShade
              return (
                <>
                  <div
                    className="pdf-crop-shade"
                    style={{
                      background: shadeBg,
                      left: 0,
                      top: 0,
                      width: '100%',
                      height: px(crop.t, view.h),
                    }}
                  />
                  <div
                    className="pdf-crop-shade"
                    style={{
                      background: shadeBg,
                      left: 0,
                      bottom: 0,
                      width: '100%',
                      height: view.h - px(crop.b, view.h),
                    }}
                  />
                  <div
                    className="pdf-crop-shade"
                    style={{
                      background: shadeBg,
                      left: 0,
                      top: px(crop.t, view.h),
                      width: px(crop.l, view.w),
                      height: px(crop.b, view.h) - px(crop.t, view.h),
                    }}
                  />
                  <div
                    className="pdf-crop-shade"
                    style={{
                      background: shadeBg,
                      right: 0,
                      top: px(crop.t, view.h),
                      width: view.w - px(crop.r, view.w),
                      height: px(crop.b, view.h) - px(crop.t, view.h),
                    }}
                  />
                </>
              )
            })()}

            <div
              className="pdf-crop-box"
              style={{
                left: `${crop.l * 100}%`,
                top: `${crop.t * 100}%`,
                width: `${(crop.r - crop.l) * 100}%`,
                height: `${(crop.b - crop.t) * 100}%`,
                borderColor: canvasColors.selectionStroke,
              }}
              onMouseDown={startDrag('move')}
            >
              {HANDLES.map((pos) => (
                <div
                  key={pos}
                  className="pdf-crop-handle"
                  style={handleStyle(pos)}
                  onMouseDown={startDrag(pos)}
                />
              ))}
            </div>
          </div>
        ) : (
          <span className="pdf-imgdlg-loading">{t('imageLoading')}</span>
        )}
      </div>
      <div className="pdf-sign-hint">{t('imageCropHint')}</div>
    </PdfModal>
  )
}
