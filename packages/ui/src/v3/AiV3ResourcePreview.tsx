import { useEffect, useRef } from 'react'

export function AiV3ResourcePreview({
  title,
  dataUrl,
  onClose,
}: {
  title: string
  dataUrl: string
  onClose(): void
}) {
  const dialog = useRef<HTMLDialogElement>(null)
  useEffect(() => {
    const node = dialog.current
    if (!node) return
    if (typeof node.showModal === 'function') node.showModal()
    else node.setAttribute('open', '')
  }, [])
  const supported = /^data:image\/(?:png|jpeg|gif|webp);base64,/.test(dataUrl)
  return (
    <dialog
      ref={dialog}
      className="ai-v3-legacy-dialog"
      aria-label="引用图片预览"
      onCancel={(event) => {
        event.preventDefault()
        onClose()
      }}
    >
      <header className="ai-v3-legacy-header">
        <h3>{title}</h3>
        <button type="button" className="ai-v3-icon-btn" onClick={onClose}>
          关闭
        </button>
      </header>
      {supported ? (
        <img
          src={dataUrl}
          alt={title}
          style={{ display: 'block', maxWidth: '100%', maxHeight: '65vh', objectFit: 'contain' }}
        />
      ) : (
        <p role="alert">此图片格式无法预览</p>
      )}
    </dialog>
  )
}
