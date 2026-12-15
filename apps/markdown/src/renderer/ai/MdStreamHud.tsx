import React, { useEffect, useState } from 'react'
import { useTokenPacemaker } from '@neuprose/ui'
import { useI18n } from '../i18n/locale'
import { subscribeMarkdownSourcePreview, type MarkdownSourcePreviewState } from './stream-preview'

export function MdStreamHud(): React.JSX.Element | null {
  const { t } = useI18n()
  const [preview, setPreview] = useState<MarkdownSourcePreviewState | null>(null)
  useEffect(() => subscribeMarkdownSourcePreview(setPreview), [])
  const pacedText = useTokenPacemaker(preview?.text ?? '', Boolean(preview && !preview.closed))
  if (!preview) return null

  return (
    <aside className="md-stream-hud" role="status" aria-live="polite">
      <div className="md-stream-hud-header">
        <span className="md-stream-dot" aria-hidden="true" />
        <span>{t('sourceStreaming')}</span>
      </div>
      <pre className="md-stream-body">
        {pacedText}
        {!preview.closed && <span className="ai-stream-caret" aria-hidden="true" />}
      </pre>
    </aside>
  )
}
