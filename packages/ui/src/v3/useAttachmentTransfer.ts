import { useEffect, useRef, useState, type ClipboardEvent, type DragEvent } from 'react'
import type { Lang } from '@neuprose/i18n'
import {
  AGENT_ATTACHMENT_MAX_BYTES, AGENT_ATTACHMENT_MAX_FILES, type AgentAttachmentFile,
} from '../../../agent-runtime/src/ui-contracts'
import { tV3Panel } from './i18n/strings-panel'
import type { AiV3PanelProps } from './types'

const hasFiles = (data: DataTransfer) =>
  data.types.includes('Files') || data.files.length > 0 || Array.from(data.items).some(item => item.kind === 'file')
const imageExtensions: Record<string, string> = {
  'image/png': 'png', 'image/jpeg': 'jpg', 'image/webp': 'webp', 'image/gif': 'gif',
}

async function readFile(file: File): Promise<AgentAttachmentFile> {
  const ext = imageExtensions[file.type]
  const name = ext && !file.name.includes('.') ? `${file.name || 'image'}.${ext}` : file.name
  return { name, bytes: new Uint8Array(await file.arrayBuffer()) }
}

export function useAttachmentTransfer(
  lang: Lang, conversationId: string, open: boolean, sendFiles: AiV3PanelProps['onImportAttachments'],
) {
  const [hover, setHover] = useState(false)
  const [pending, setPending] = useState(0)
  const [error, setError] = useState('')
  const queue = useRef(Promise.resolve())
  const depth = useRef(0)
  const clear = () => {
    depth.current = 0
    setHover(false)
  }

  useEffect(() => {
    if (!open || !hover) return
    window.addEventListener('blur', clear)
    window.addEventListener('dragend', clear)
    window.addEventListener('drop', clear, true)
    return () => {
      window.removeEventListener('blur', clear)
      window.removeEventListener('dragend', clear)
      window.removeEventListener('drop', clear, true)
    }
  }, [open, hover])

  useEffect(() => {
    clear()
    setError('')
  }, [conversationId, open])

  useEffect(() => {
    if (!error) return
    const timer = setTimeout(() => setError(''), 6000)
    return () => clearTimeout(timer)
  }, [error])

  function receive(data: DataTransfer) {
    if (!sendFiles || !conversationId) return setError(tV3Panel(lang, 'agentAttachUnavailable'))
    // DataTransfer is protected once the event returns. Keep only actual File objects.
    const items = Array.from(data.items).filter(item => item.kind === 'file')
    if (items.some(item => item.webkitGetAsEntry?.()?.isDirectory))
      return setError(tV3Panel(lang, 'agentAttachFolder'))
    const fromItems = items.map(item => item.getAsFile()).filter((file): file is File => !!file)
    const files = fromItems.length >= data.files.length ? fromItems : Array.from(data.files)
    if (!files.length)
      return setError(tV3Panel(lang, 'agentAttachReadError'))
    const accepted = files.filter(file => file.size > 0 && file.size <= AGENT_ATTACHMENT_MAX_BYTES)
    const skipped = files.filter(file => file.size > AGENT_ATTACHMENT_MAX_BYTES).length
    setError(skipped ? tV3Panel(lang, 'agentAttachLimit', {
      count: String(skipped), size: String(AGENT_ATTACHMENT_MAX_BYTES / 1024 / 1024),
    }) : accepted.length !== files.length ? tV3Panel(lang, 'agentAttachReadError') : '')
    if (!accepted.length) return
    setPending(n => n + 1)
    // Serialize rapid pastes to preserve order and bound the amount of data in IPC.
    queue.current = queue.current.then(async () => {
      // IPC bounds the in-flight copy, not the user's selection.
      const flush = async (batch: File[]) => {
        const ready = await Promise.all(batch.map(file => readFile(file).catch(() => undefined)))
        const valid = ready.filter(file => file !== undefined)
        if (valid.length !== batch.length) setError(tV3Panel(lang, 'agentAttachReadError'))
        if (valid.length) await sendFiles(valid)
      }
      let batch: File[] = [], bytes = 0
      for (const file of accepted) {
        if (batch.length === AGENT_ATTACHMENT_MAX_FILES || bytes + file.size > AGENT_ATTACHMENT_MAX_BYTES) {
          await flush(batch)
          batch = []
          bytes = 0
        }
        batch.push(file)
        bytes += file.size
      }
      await flush(batch)
    }).catch(() => setError(tV3Panel(lang, 'agentAttachReadError')))
      .finally(() => setPending(n => n - 1))
  }

  return {
    pending: pending > 0,
    error,
    hover: hover && open && !!sendFiles,
    handlers: {
      onPasteCapture(event: ClipboardEvent<HTMLElement>) {
        const target = event.target
        // The folder composer forwards its draft to the mounted panel before opening it.
        if (!open && target !== event.currentTarget) return
        if (!(target instanceof Element) || !event.currentTarget.contains(target)) return
        const data = event.clipboardData
        if (!hasFiles(data)) return
        const input = event.currentTarget.querySelector<HTMLTextAreaElement>('.asp-input')
        if (!input || (target !== input && target.closest('input, textarea, [contenteditable]'))) return

        // Let Chromium insert plain text at the caret (with native undo), even
        // when a screenshot in the same clipboard payload fails to import.
        if (target !== input || !data.getData('text/plain')) event.preventDefault()
        event.stopPropagation()
        input.focus({ preventScroll: true })
        receive(data)
      },
      onDragEnter(event: DragEvent<HTMLElement>) {
        if (!hasFiles(event.dataTransfer)) return
        event.preventDefault()
        if (++depth.current === 1) setHover(true)
      },
      onDragOver(event: DragEvent<HTMLElement>) {
        if (!hasFiles(event.dataTransfer)) return
        event.preventDefault()
        event.stopPropagation()
        event.dataTransfer.dropEffect = sendFiles ? 'copy' : 'none'
      },
      onDragLeave() {
        if (depth.current && --depth.current === 0) setHover(false)
      },
      onDrop(event: DragEvent<HTMLElement>) {
        if (!hasFiles(event.dataTransfer)) return
        event.preventDefault()
        event.stopPropagation()
        clear()
        event.currentTarget.querySelector<HTMLTextAreaElement>('.asp-input')?.focus({ preventScroll: true })
        receive(event.dataTransfer)
      },
    },
  }
}
