import React from 'react'
import { Layer, Stage } from 'react-konva'
import type { RenderNode } from '@neuprose/pptx-render'
import { StaticNode } from '../NodeBody'
import { normalizeColor } from '../konva-adapter'
import { selectedPreviewNodes, type SlideTextPreviewData } from './selection-preview'

export function SlidePreviewUnavailable({ excerpt }: { excerpt?: string } = {}): React.JSX.Element {
  return excerpt?.trim()
    ? <div style={{ whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>{excerpt}</div>
    : <span>选区预览不可用</span>
}


class SlidePreviewBoundary extends React.Component<
  { children: React.ReactNode; resetToken: readonly RenderNode[]; hasText: boolean },
  { failed: boolean }
> {
  state = { failed: false }
  static getDerivedStateFromError(): { failed: boolean } { return { failed: true } }
  componentDidUpdate(previous: Readonly<{ children: React.ReactNode; resetToken: readonly RenderNode[]; hasText: boolean }>): void {
    if (previous.resetToken !== this.props.resetToken && this.state.failed) this.setState({ failed: false })
  }
  render(): React.ReactNode {
    return this.state.failed ? (this.props.hasText ? null : <SlidePreviewUnavailable />) : this.props.children
  }
}

export function SlideTextPreview({ preview, background }: { preview: SlideTextPreviewData; background?: string | undefined }): React.JSX.Element {
  return (
    <>
      <div style={{ maxWidth: 240, maxHeight: 110, overflow: 'hidden', padding: 8, background: background ? normalizeColor(background) : '#fff', whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>
        {preview.runs.map((run, index) => <span key={index} style={{ fontFamily: run.fontFamily, fontSize: run.fontSize, fontWeight: run.fontWeight, fontStyle: run.fontStyle, color: run.color, textDecoration: run.textDecoration }}>{run.text}</span>)}
      </div>
      {preview.notice && <div style={{ whiteSpace: 'pre-wrap' }}>{preview.notice}</div>}
    </>
  )
}

export function SlideObjectPreview({ nodes, ids, images, excerpt }: {
  nodes: readonly RenderNode[]
  ids: readonly string[]
  images: Map<string, HTMLImageElement>
  excerpt: string
}): React.JSX.Element {
  const hasText = !!excerpt.trim()
  const text = hasText ? <div style={{ whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>{excerpt}</div> : null
  const selected = selectedPreviewNodes(nodes, ids)
  if (!selected) return <SlidePreviewUnavailable excerpt={excerpt} />
  const boxes = selected.map(({ box }) => {
    const radians = (box.rotationDeg * Math.PI) / 180
    const width = Math.abs(box.w * Math.cos(radians)) + Math.abs(box.h * Math.sin(radians))
    const height = Math.abs(box.w * Math.sin(radians)) + Math.abs(box.h * Math.cos(radians))
    return { left: box.x + box.w / 2 - width / 2, top: box.y + box.h / 2 - height / 2, width, height }
  })
  if (boxes.some((box) => !Object.values(box).every(Number.isFinite))) return <SlidePreviewUnavailable excerpt={excerpt} />
  const left = Math.min(...boxes.map((box) => box.left)) - 8
  const top = Math.min(...boxes.map((box) => box.top)) - 8
  const right = Math.max(...boxes.map((box) => box.left + box.width)) + 8
  const bottom = Math.max(...boxes.map((box) => box.top + box.height)) + 8
  const width = Math.max(1, right - left)
  const height = Math.max(1, bottom - top)
  const scale = Math.min(176 / width, 108 / height, 4)
  return (
    <>
      <SlidePreviewBoundary key={JSON.stringify(ids)} resetToken={nodes} hasText={hasText}>
        <div role="img" aria-label="选区缩略图">
          <Stage width={width * scale} height={height * scale} listening={false} style={{ background: '#fff', pointerEvents: 'none' }}>
            <Layer x={-left * scale} y={-top * scale} scaleX={scale} scaleY={scale} listening={false}>
              {selected.map((node) => <StaticNode key={node.id} node={node} images={images} />)}
            </Layer>
          </Stage>
        </div>
      </SlidePreviewBoundary>
      {text}
    </>
  )
}
