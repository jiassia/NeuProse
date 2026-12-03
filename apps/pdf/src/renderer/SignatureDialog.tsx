import { useEffect, useMemo, useRef, useState } from 'react'
import type { ChangeEvent, PointerEvent as ReactPointerEvent, ReactElement } from 'react'
import { RibbonCheckbox, V2Icon } from '@neuprose/ui'
import { cssRgb } from './DrawLayer'
import type { TFunc } from './i18n/locale'
import type { SavedSignature, SignatureData, SignatureStrokes } from '../shared/ipc'
import { PdfModal } from './PdfModal'

export type { SignatureData, SignatureStrokes }

const PAD_W = 420
const PAD_H = 150

const MAX_IMG = 1600
const DARK_PAD_INK: [number, number, number] = [245 / 255, 245 / 255, 247 / 255]

function isDarkUiTheme(): boolean {
  const attr = document.documentElement.getAttribute('data-theme')
  if (attr === 'dark') return true
  if (attr === 'light') return false
  return window.matchMedia?.('(prefers-color-scheme: dark)').matches ?? false
}

function padInkColor(
  color: [number, number, number],
  darkTheme: boolean,
): [number, number, number] {
  if (!darkTheme) return color
  const lum = 0.299 * color[0] + 0.587 * color[1] + 0.114 * color[2]
  return lum < 0.3 ? DARK_PAD_INK : color
}

const SIGN_FONTS: { id: string; family: string; italic?: boolean }[] = [
  {
    id: 'script',
    family: `"Snell Roundhand", "Segoe Script", "Brush Script MT", cursive`,
    italic: true,
  },
  { id: 'xingkai', family: `"Xingkai SC", "STXingkai", "KaiTi", "Kaiti SC", cursive` },
  { id: 'kaiti', family: `"Kaiti SC", "STKaiti", "KaiTi", "DFKai-SB", serif` },
  { id: 'songti', family: `"Songti SC", "SimSun", "Times New Roman", serif` },
]

const TYPE_FONT_PX = 200

export async function fileToCanvas(
  file: File,
  maxDim: number = MAX_IMG,
): Promise<HTMLCanvasElement | null> {
  const url = URL.createObjectURL(file)
  try {
    const img = new Image()
    await new Promise<void>((resolve, reject) => {
      img.onload = () => resolve()
      img.onerror = () => reject(new Error('decode'))
      img.src = url
    })
    const k = Math.min(1, maxDim / Math.max(img.naturalWidth, img.naturalHeight, 1))
    const canvas = document.createElement('canvas')
    canvas.width = Math.max(1, Math.round(img.naturalWidth * k))
    canvas.height = Math.max(1, Math.round(img.naturalHeight * k))
    canvas.getContext('2d')?.drawImage(img, 0, 0, canvas.width, canvas.height)
    return canvas
  } catch {
    return null
  } finally {
    URL.revokeObjectURL(url)
  }
}

function toBlackAndWhite(src: HTMLCanvasElement): HTMLCanvasElement {
  const out = document.createElement('canvas')
  out.width = src.width
  out.height = src.height
  const ctx = out.getContext('2d', { willReadFrequently: true })
  const srcCtx = src.getContext('2d', { willReadFrequently: true })
  if (!ctx || !srcCtx) return src
  const img = srcCtx.getImageData(0, 0, src.width, src.height)
  const d = img.data
  for (let i = 0; i < d.length; i += 4) {
    const lum = 0.299 * d[i]! + 0.587 * d[i + 1]! + 0.114 * d[i + 2]!
    const a = lum > 200 ? 0 : lum < 120 ? 255 : Math.round(((200 - lum) / 80) * 255)
    d[i] = 0
    d[i + 1] = 0
    d[i + 2] = 0
    d[i + 3] = Math.round((a * d[i + 3]!) / 255)
  }
  ctx.putImageData(img, 0, 0)
  return out
}

function textToImage(
  text: string,
  f: (typeof SIGN_FONTS)[number],
  color: [number, number, number],
): Extract<SignatureData, { kind: 'image' }> | null {
  const canvas = document.createElement('canvas')
  const ctx = canvas.getContext('2d')
  if (!ctx) return null
  const font = `${f.italic ? 'italic ' : ''}${TYPE_FONT_PX}px ${f.family}`
  ctx.font = font
  const m = ctx.measureText(text)

  const pad = Math.ceil(TYPE_FONT_PX * 0.08)
  const left = Math.ceil(m.actualBoundingBoxLeft) + pad
  const ascent = Math.ceil(m.actualBoundingBoxAscent) + pad
  canvas.width = left + Math.ceil(m.actualBoundingBoxRight) + pad
  canvas.height = ascent + Math.ceil(m.actualBoundingBoxDescent) + pad
  if (canvas.width < 2 || canvas.height < 2) return null

  ctx.font = font
  ctx.fillStyle = cssRgb(color)
  ctx.fillText(text, left, ascent)
  const base64 = canvas.toDataURL('image/png').split(',')[1]
  return base64
    ? { kind: 'image', image: base64, width: canvas.width, height: canvas.height }
    : null
}

function StrokesThumb({
  sig,
  color,
}: {
  sig: SignatureStrokes
  color: [number, number, number]
}): ReactElement {
  return (
    <svg viewBox={`0 0 ${sig.width} ${sig.height}`} preserveAspectRatio="xMidYMid meet">
      {sig.paths.map((p, i) => {
        let d = `M ${p[0]} ${p[1]}`
        for (let j = 2; j < p.length; j += 2) d += ` L ${p[j]} ${p[j + 1]}`
        return (
          <path
            key={i}
            d={d}
            fill="none"
            stroke={cssRgb(color)}
            strokeWidth={2.4}
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        )
      })}
    </svg>
  )
}

export function SignatureDialog({
  color,
  t,
  onCancel,
  onConfirm,
}: {
  color: [number, number, number]
  t: TFunc
  onCancel: () => void
  onConfirm: (sig: SignatureData) => void
}): ReactElement {
  const [mode, setMode] = useState<'draw' | 'type' | 'image'>('draw')
  const [typed, setTyped] = useState('')
  const [fontIdx, setFontIdx] = useState(0)
  const [imgCanvas, setImgCanvas] = useState<HTMLCanvasElement | null>(null)
  const [bw, setBw] = useState(false)

  const [saved, setSaved] = useState<SavedSignature[]>([])
  const [saveForReuse, setSaveForReuse] = useState(true)
  const [darkTheme, setDarkTheme] = useState(isDarkUiTheme)
  const previewColor = useMemo(() => padInkColor(color, darkTheme), [color, darkTheme])
  const fileRef = useRef<HTMLInputElement>(null)
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const pathsRef = useRef<number[][]>([])
  const curRef = useRef<number[] | null>(null)

  useEffect(() => {
    const update = () => setDarkTheme(isDarkUiTheme())
    const observer = new MutationObserver(update)
    observer.observe(document.documentElement, {
      attributes: true,
      attributeFilter: ['data-theme'],
    })
    const media = window.matchMedia?.('(prefers-color-scheme: dark)')
    media?.addEventListener?.('change', update)
    return () => {
      observer.disconnect()
      media?.removeEventListener?.('change', update)
    }
  }, [])

  useEffect(() => {
    let alive = true
    window.pdfApi
      .listSavedSignatures()
      .then((list) => {
        if (alive) setSaved(list)
      })
      .catch(() => {})
    return () => {
      alive = false
    }
  }, [])

  const removeSaved = (id: string) => {
    setSaved((prev) => prev.filter((s) => s.id !== id))
    window.pdfApi.removeSavedSignature(id).catch(() => {})
  }

  const processedImg = useMemo(() => {
    if (!imgCanvas) return null
    const canvas = bw ? toBlackAndWhite(imgCanvas) : imgCanvas
    return { canvas, url: canvas.toDataURL('image/png') }
  }, [imgCanvas, bw])

  const pickImage = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]
    e.target.value = ''
    if (!file) return
    const canvas = await fileToCanvas(file)
    if (canvas) setImgCanvas(canvas)
  }

  const redraw = () => {
    const canvas = canvasRef.current
    const ctx = canvas?.getContext('2d')
    if (!canvas || !ctx) return
    ctx.clearRect(0, 0, canvas.width, canvas.height)
    ctx.strokeStyle = cssRgb(previewColor)
    ctx.lineWidth = 2.4
    ctx.lineCap = 'round'
    ctx.lineJoin = 'round'
    for (const p of pathsRef.current) {
      ctx.beginPath()
      ctx.moveTo(p[0]!, p[1]!)
      for (let i = 2; i < p.length; i += 2) ctx.lineTo(p[i]!, p[i + 1]!)
      ctx.stroke()
    }
  }

  useEffect(redraw, [previewColor, mode])

  const pos = (e: ReactPointerEvent): [number, number] => {
    const box = e.currentTarget.getBoundingClientRect()
    return [e.clientX - box.left, e.clientY - box.top]
  }

  const down = (e: ReactPointerEvent) => {
    e.currentTarget.setPointerCapture(e.pointerId)
    curRef.current = pos(e)
    pathsRef.current = [...pathsRef.current, curRef.current]
  }
  const move = (e: ReactPointerEvent) => {
    if (!curRef.current) return
    const [x, y] = pos(e)
    curRef.current.push(x, y)
    redraw()
  }
  const up = () => {
    curRef.current = null
  }

  const clear = () => {
    pathsRef.current = []
    redraw()
  }

  const finish = (sig: SignatureData) => {
    if (saveForReuse) window.pdfApi.addSavedSignature(sig).catch(() => {})
    onConfirm(sig)
  }

  const confirm = () => {
    if (mode === 'draw') {
      const paths = pathsRef.current.filter((p) => p.length >= 4)
      if (paths.length > 0) finish({ kind: 'strokes', paths, width: PAD_W, height: PAD_H })
      return
    }
    if (mode === 'image') {
      if (!processedImg) return
      const base64 = processedImg.canvas.toDataURL('image/png').split(',')[1]
      if (base64) {
        finish({
          kind: 'image',
          image: base64,
          width: processedImg.canvas.width,
          height: processedImg.canvas.height,
        })
      }
      return
    }
    const text = typed.trim()
    if (!text) return
    const sig = textToImage(text, SIGN_FONTS[fontIdx] ?? SIGN_FONTS[0]!, color)
    if (sig) finish(sig)
  }

  const canConfirm =
    mode === 'draw' || (mode === 'image' ? processedImg !== null : typed.trim().length > 0)

  const clearAction =
    mode === 'draw' ? (
      <button type="button" className="as-v2-btn" onClick={clear}>
        {t('signClear')}
      </button>
    ) : mode === 'image' && imgCanvas ? (
      <button
        type="button"
        className="as-v2-btn"
        onClick={() => {
          setImgCanvas(null)
          setBw(false)
        }}
      >
        {t('signClear')}
      </button>
    ) : undefined

  return (
    <PdfModal
      size="md"
      title={t('signTitle')}
      ariaLabel={t('signTitle')}
      onClose={onCancel}
      leadingFooter={clearAction}
      footer={
        <>
          <button type="button" className="as-v2-btn" onClick={onCancel}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="as-v2-btn is-primary"
            disabled={!canConfirm}
            onClick={confirm}
          >
            {t('signPlace')}
          </button>
        </>
      }
    >
      {saved.length > 0 && (
        <>
          <div className="pdf-sign-saved-label">{t('signSaved')}</div>
          <div className="pdf-sign-saved">
            {saved.map((s) => (
              <div key={s.id} className="pdf-sign-saved-item">
                <button
                  type="button"
                  className="pdf-sign-saved-pick"
                  title={t('signPlace')}
                  onClick={() => onConfirm(s.data)}
                >
                  {s.data.kind === 'image' ? (
                    <img src={`data:image/png;base64,${s.data.image}`} alt="" />
                  ) : (
                    <StrokesThumb sig={s.data} color={previewColor} />
                  )}
                </button>
                <button
                  type="button"
                  className="pdf-sign-saved-del"
                  title={t('signSavedDelete')}
                  aria-label={t('signSavedDelete')}
                  onClick={() => removeSaved(s.id)}
                >
                  <V2Icon name="close" size={11} />
                </button>
              </div>
            ))}
          </div>
        </>
      )}
      <div className="pdf-sign-tabs">
        <button
          type="button"
          className={`pdf-sign-tab${mode === 'draw' ? ' active' : ''}`}
          onClick={() => setMode('draw')}
        >
          {t('signDraw')}
        </button>
        <button
          type="button"
          className={`pdf-sign-tab${mode === 'type' ? ' active' : ''}`}
          onClick={() => setMode('type')}
        >
          {t('signType')}
        </button>
        <button
          type="button"
          className={`pdf-sign-tab${mode === 'image' ? ' active' : ''}`}
          onClick={() => setMode('image')}
        >
          {t('signImage')}
        </button>
      </div>
      {mode === 'draw' && (
        <canvas
          ref={canvasRef}
          className="pdf-sign-pad"
          width={PAD_W}
          height={PAD_H}
          onPointerDown={down}
          onPointerMove={move}
          onPointerUp={up}
          onPointerCancel={up}
        />
      )}
      {mode === 'type' && (
        <>
          <input
            className="pdf-modal-input"
            value={typed}
            placeholder={t('signTypePlaceholder')}
            autoFocus
            onChange={(e) => setTyped(e.target.value)}
            onKeyDown={(e) => e.key === 'Enter' && confirm()}
          />
          <div className="pdf-sign-fontgrid">
            {SIGN_FONTS.map((f, i) => (
              <button
                type="button"
                key={f.id}
                className={`pdf-sign-fontcard${i === fontIdx ? ' active' : ''}`}
                style={{
                  color: cssRgb(previewColor),
                  fontFamily: f.family,
                  fontStyle: f.italic ? 'italic' : 'normal',
                }}
                onClick={() => setFontIdx(i)}
              >
                {typed || t('signTypePlaceholder')}
              </button>
            ))}
          </div>
        </>
      )}
      {mode === 'image' && (
        <>
          <input
            ref={fileRef}
            type="file"
            accept="image/*"
            hidden
            onChange={(e) => void pickImage(e)}
          />
          {processedImg ? (
            <button
              type="button"
              className="pdf-sign-imgbox"
              title={t('signAddImage')}
              onClick={() => fileRef.current?.click()}
            >
              <img
                className={`pdf-sign-img${bw && darkTheme ? ' pdf-sign-img-bw-dark' : ''}`}
                src={processedImg.url}
                alt=""
              />
            </button>
          ) : (
            <button
              type="button"
              className="pdf-sign-imgbox pdf-sign-imgbox-empty"
              onClick={() => fileRef.current?.click()}
            >
              <span className="pdf-sign-imgplus" aria-hidden="true">
                <V2Icon name="plus" size={22} />
              </span>
              {t('signAddImage')}
            </button>
          )}
          <RibbonCheckbox
            variant="form"
            checked={bw}
            disabled={!imgCanvas}
            onChange={setBw}
            label={t('signBw')}
          />
        </>
      )}
      <RibbonCheckbox
        variant="form"
        checked={saveForReuse}
        onChange={setSaveForReuse}
        label={t('signSave')}
      />
      <div className="pdf-sign-hint">{t('signHint')}</div>
    </PdfModal>
  )
}
