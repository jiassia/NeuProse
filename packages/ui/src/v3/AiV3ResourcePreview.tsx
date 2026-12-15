import { useEffect, useRef } from 'react'
import { createPortal } from 'react-dom'
import { X } from 'lucide-react'
import type { Lang } from '@neuprose/i18n'
import type { AgentUiReply } from '../../../agent-runtime/src/ui-contracts'
import { ImageViewer } from '../image-viewer'
import '../image-viewer.css'
import { tV3Panel } from './i18n/strings-panel'

type Preview = NonNullable<Extract<AgentUiReply, { ok: true }>['resourcePreview']>

export function AiV3ResourcePreview({ preview, lang, onClose }: {
  preview: Preview
  lang: Lang
  onClose(): void
}) {
  const dialog = useRef<HTMLDialogElement>(null)
  useEffect(() => {
    const node = dialog.current
    if (!node) return
    node.showModal()
    return () => node.close()
  }, [preview])
  const close = tV3Panel(lang, 'attachmentClose')
  if (preview.dataUrl && /^data:image\/(?:png|jpeg|gif|webp);base64,/.test(preview.dataUrl)) {
    return createPortal(
      <ImageViewer src={preview.dataUrl} alt={preview.title} lang={lang} onClose={onClose}
        ariaLabel={tV3Panel(lang, 'attachmentImagePreview')}
        labels={{
          zoomIn: tV3Panel(lang, 'attachmentZoomIn'),
          zoomOut: tV3Panel(lang, 'attachmentZoomOut'),
          actualSize: tV3Panel(lang, 'attachmentActual'),
          fitToWindow: tV3Panel(lang, 'attachmentFit'),
          save: tV3Panel(lang, 'attachmentSave'),
          close,
        }} />,
      document.body,
    )
  }
  return (
    <dialog ref={dialog} className="ai-v3-legacy-dialog agent-text-preview"
      aria-label={preview.title} onCancel={onClose}>
      <header className="ai-v3-legacy-header">
        <h3>{preview.title}</h3>
        <button type="button" className="ai-v3-icon-btn" aria-label={close} onClick={onClose}>
          <X size={16} />
        </button>
      </header>
      {'text' in preview && preview.text ? <>
        <pre>{preview.text}</pre>
        {preview.truncated && <small>{tV3Panel(lang, 'attachmentTruncated')}</small>}
      </> : <p>{tV3Panel(lang, 'attachmentNoPreview')}</p>}
    </dialog>
  )
}
