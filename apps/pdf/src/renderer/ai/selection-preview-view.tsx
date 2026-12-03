import type { ReactElement } from 'react'
import type { PdfPreviewExcerpt } from './selection-preview'

export function PdfSelectionPreview({ image, safe, quote }: {
  image?: string | undefined
  safe: boolean
  quote: PdfPreviewExcerpt
}): ReactElement {
  if (!safe) return <><span>选区预览不可用</span>{quote.notice && <div style={{ whiteSpace: 'pre-wrap' }}>{quote.notice}</div>}</>
  if (image && !quote.truncated) return <>
    <img data-pdf-selection-preview src={image} width={176} alt={quote.excerpt || 'PDF 选中内容预览'} />
    {quote.pageNotice && <div>{quote.pageNotice}</div>}
  </>
  return <><span>选区预览不可用</span><div style={{ whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>{quote.excerpt}</div></>
}
