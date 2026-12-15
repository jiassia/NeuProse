import React, { memo, useLayoutEffect, useMemo, useRef, useState } from 'react'
import {
  ChevronLeft,
  ChevronRight,
  FoldHorizontal,
  Layers,
  UnfoldHorizontal,
  X,
} from 'lucide-react'
import { Layer, Stage } from 'react-konva'
import { format } from '@neuprose/i18n'
import type { RenderNode, RenderSlide } from '@neuprose/pptx-render'
import { StaticNode } from '../NodeBody'
import { SlideThumb } from '../SlideThumb'
import { CANVAS_COLORS } from '../canvas-colors'
import { useEscOverlay } from '../esc-overlay'
import { useI18n } from '../i18n/locale'
import { slideLayerPreviewStrings } from '../i18n/strings-slide-layer-preview'
import { canSelectLayerNode, layerKind, layerLayout, planSlideLayers } from './slide-layer-preview'
import './slide-layer-preview.css'

interface Props {
  slide: RenderSlide
  images: Map<string, HTMLImageElement>
  onClose: () => void
  onSelect: (sourceId: string) => void
}

// Only the back sheet paints paper and the actual slide fill. All other stages
// are transparent, so returning every sheet to identity restores the page.
const Sheet = memo(function Sheet({
  slide,
  images,
  nodes,
  base,
  width,
}: Pick<Props, 'slide' | 'images'> & { nodes: RenderNode[]; base: boolean; width: number }) {
  const scale = width / slide.widthPx
  if (base) return <SlideThumb slide={{ ...slide, nodes }} images={images} width={width} />
  return (
    <Stage width={width} height={slide.heightPx * scale} listening={false}>
      <Layer scaleX={scale} scaleY={scale} listening={false}>
        {nodes.map((node) => (
          <StaticNode key={node.id} node={node} images={images} />
        ))}
      </Layer>
    </Stage>
  )
})

function caption(node: RenderNode) {
  if (node.redact) return ''
  if (node.type === 'picture') {
    const name = node.name?.trim()
    return name && name.length <= 80 && !/[:/\\]/.test(name) ? name : ''
  }
  if (node.type === 'chart') return node.styleInfo?.title?.slice(0, 60)
  if (node.type === 'shape' || node.type === 'text') {
    return node.text?.lines[0]?.runs
      .slice(0, 12)
      .map((run) => (run.redact ? '' : run.text.slice(0, 60)))
      .join('')
      .trim()
      .slice(0, 60)
  }
  return ''
}

export function SlideLayerPreview({ slide, images, onClose, onSelect }: Props) {
  const { lang } = useI18n()
  const labels = slideLayerPreviewStrings[lang]
  const root = useRef<HTMLElement>(null)
  const scene = useRef<HTMLDivElement>(null)
  const [size, setSize] = useState({ w: 0, h: 0 })
  const [expanded, setExpanded] = useState(true)
  const [cursor, setCursor] = useState(-1)
  const { planes, selectable, limited, singleImage } = useMemo(
    () => planSlideLayers(slide),
    [slide],
  )
  const multiple = planes.length > 1
  const spread = multiple && expanded
  const current = selectable[cursor] ?? selectable[0]
  const index = selectable[cursor] ? cursor : 0
  const layout =
    planes.length && size.w > 16 && size.h > 16
      ? layerLayout(slide, size.w, size.h, planes.length, window.devicePixelRatio)
      : null
  useEscOverlay(true, () => {
    if (document.activeElement === document.body) onClose()
  })

  useLayoutEffect(() => {
    const host = scene.current!
    const overlay = root.current!
    const previous = document.activeElement
    overlay.focus({ preventScroll: true })
    const measure = () => {
      const w = host.clientWidth,
        h = host.clientHeight
      setSize((previous) => (previous.w === w && previous.h === h ? previous : { w, h }))
    }
    measure()
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(measure)
    observer?.observe(host)
    window.addEventListener('resize', measure)
    return () => {
      observer?.disconnect()
      window.removeEventListener('resize', measure)
      if (overlay.contains(document.activeElement) && previous instanceof HTMLElement) {
        previous.focus({ preventScroll: true })
      }
    }
  }, [])

  useLayoutEffect(() => {
    setExpanded(true)
    setCursor(-1)
  }, [slide.partPath])

  function toggle() {
    setExpanded(!expanded)
    setCursor(-1)
  }
  function move(to: number) {
    if (selectable.length) setCursor((to + selectable.length) % selectable.length)
  }
  function handleKey(event: React.KeyboardEvent<HTMLElement>) {
    // Keep editor shortcuts (including Delete and character-to-replace) out of the preview.
    event.stopPropagation()
    if (event.nativeEvent.isComposing) return
    const key = event.key
    if (key === 'Escape') onClose()
    else if (event.altKey || event.ctrlKey || event.metaKey) return
    else if (key === 'ArrowLeft' || key === 'ArrowUp') move(index - 1)
    else if (key === 'ArrowRight' || key === 'ArrowDown') move(index + 1)
    else if (key === 'Home') move(0)
    else if (key === 'End') move(selectable.length - 1)
    else if (event.target !== event.currentTarget) return
    else if (key === 'Enter' && current) onSelect(current.sourceId)
    else if (key === ' ' && multiple && !event.repeat) toggle()
    else return
    event.preventDefault()
    if (key.startsWith('Arrow') || key === 'Home' || key === 'End') root.current?.focus()
  }

  const note = singleImage
    ? labels.singleImage
    : !current
      ? labels.empty
      : !multiple && !limited
        ? labels.single
        : ''
  const action = spread ? labels.collapse : labels.expand
  const name =
    current && (caption(current) || labels[limited ? current.type : layerKind([current])])

  return (
    <section
      ref={root}
      className="slide-layer-preview"
      aria-label={labels.title}
      aria-description={labels.keys}
      tabIndex={-1}
      onKeyDown={handleKey}
    >
      <header className="slp-header">
        <Layers size={17} aria-hidden />
        <strong>{labels.title}</strong>
        {multiple && <span>{format(labels.count, { n: planes.length })}</span>}
        {multiple && (
          <button
            type="button"
            className="slp-toggle"
            title={action}
            aria-label={action}
            aria-expanded={spread}
            onClick={toggle}
          >
            {spread ? <FoldHorizontal size={16} /> : <UnfoldHorizontal size={16} />}
            <span>{action}</span>
          </button>
        )}
        <button
          type="button"
          className="slp-close"
          aria-label={labels.close}
          title={labels.close + ' (Esc)'}
          onClick={onClose}
        >
          <X size={17} />
        </button>
      </header>
      <div className="slp-scene" ref={scene} data-spread={spread}>
        {limited && <p role="status">{labels.limited}</p>}
        {layout &&
          planes.map((nodes, i) => (
            <div
              key={i}
              aria-hidden
              className="slp-sheet"
              style={
                {
                  width: layout.width,
                  height: layout.height,
                  '--slp-pose': layout.sheets[i].transform,
                  backgroundColor: i === 0 ? CANVAS_COLORS.slidePageFill : undefined,
                } as React.CSSProperties
              }
            >
              <Sheet
                slide={slide}
                nodes={nodes}
                images={images}
                base={i === 0}
                width={layout.width}
              />
              {nodes.filter(canSelectLayerNode).map((node) => {
                const { x, y, w, h, rotationDeg } = node.box
                return (
                  <div
                    key={node.id}
                    className="slp-hit"
                    data-active={cursor >= 0 && node === current}
                    onClick={() => onSelect(node.sourceId)}
                    style={{
                      left: (x + w / 2) * layout.fit,
                      top: (y + h / 2) * layout.fit,
                      width: Math.max(8, w * layout.fit),
                      height: Math.max(8, h * layout.fit),
                      transform: `translate(-50%, -50%) rotate(${rotationDeg}deg)`,
                    }}
                  />
                )
              })}
            </div>
          ))}
        {layout?.labels &&
          multiple &&
          planes.map((nodes, i) => {
            const { pinX, pinY, labelX, labelY, labelWidth } = layout.sheets[i]
            const target = nodes.find(canSelectLayerNode)
            const kind = layerKind(nodes)
            const pictureName =
              nodes.length === 1 && nodes[0].type === 'picture' && caption(nodes[0])
            const text = pictureName || labels[kind]
            const title = format(labels.browse, { n: i + 1 })
            return (
              <div
                key={i}
                className="slp-tag"
                aria-hidden={!spread}
                data-active={cursor >= 0 && nodes.includes(current)}
              >
                <svg width="100%" height="100%" aria-hidden>
                  <line x1={labelX} y1={labelY} x2={pinX} y2={pinY} />
                  <circle cx={pinX} cy={pinY} r="2.75" />
                </svg>
                <button
                  type="button"
                  disabled={!target}
                  tabIndex={spread ? 0 : -1}
                  style={{ left: labelX, top: labelY, maxWidth: labelWidth }}
                  title={target ? title : text}
                  aria-label={target ? title + ' · ' + text : text}
                  onClick={() => {
                    if (!target) return
                    setCursor(selectable.indexOf(target))
                    root.current?.focus({ preventScroll: true })
                  }}
                >
                  <b>{String(i + 1).padStart(2, '0')}</b>
                  <span>
                    {text}
                    {nodes.length > 1 && ` ×${nodes.length}`}
                  </span>
                </button>
              </div>
            )
          })}
      </div>
      {note && (
        <p className="slp-note" role="status">
          {note}
        </p>
      )}
      {current && (
        <footer className="slp-picker">
          {selectable.length > 1 && (
            <button
              type="button"
              title={labels.previous}
              aria-label={labels.previous}
              onClick={() => move(index - 1)}
            >
              <ChevronLeft size={16} />
            </button>
          )}
          <div aria-live="polite" aria-atomic="true">
            <b>
              {index + 1} / {selectable.length}
            </b>
            <span title={name}>{name}</span>
          </div>
          {selectable.length > 1 && (
            <button
              type="button"
              title={labels.next}
              aria-label={labels.next}
              onClick={() => move(index + 1)}
            >
              <ChevronRight size={16} />
            </button>
          )}
          <button className="slp-select" type="button" onClick={() => onSelect(current.sourceId)}>
            {labels.select}
          </button>
        </footer>
      )}
    </section>
  )
}
