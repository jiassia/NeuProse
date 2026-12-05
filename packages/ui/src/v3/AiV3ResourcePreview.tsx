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
    const opener = document.activeElement
    if (typeof node.showModal === 'function') node.showModal()
    else node.setAttribute('open', '')
    return () => {
      if (node.open) node.close()
      if (opener instanceof HTMLElement && opener.isConnected) opener.focus()
    }
  }, [])
  const supported = /^data:image\/(?:png|jpeg|gif|webp);base64,/.test(dataUrl)
  return (
    <dialog
      ref={dialog}
      className="ai-v3-legacy-dialog"
      aria-label="引用图片预览"
      onClick={event => {
        if (event.target !== event.currentTarget) return
        const bounds = event.currentTarget.getBoundingClientRect()
        if (event.clientX < bounds.left || event.clientX > bounds.right ||
            event.clientY < bounds.top || event.clientY > bounds.bottom) onClose()
      }}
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
