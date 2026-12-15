import { ipcRenderer } from 'electron'
import { AGENT_UI_CHANNELS } from '../../agent-runtime/src/ui-contracts'

// Kept in the isolated preload. Page scripts cannot request a clipboard read.
// Chromium normally provides the file itself. Some Windows image formats
// produce an empty paste, or only the keyboard gesture.
export function installAgentImagePaste(): void {
  if (typeof window === 'undefined') return
  let timer: ReturnType<typeof setTimeout> | undefined
  let revision = 0
  const focused = (event: Event) => {
    const input = event.target
    if (!event.isTrusted || !(input instanceof HTMLTextAreaElement) || input !== document.activeElement ||
        !input.matches('.asp-panel[data-open="true"] .asp-input, .studio-composer-input')) return
    return input
  }

  function fallback(input: HTMLTextAreaElement, delay: number) {
    const id = revision
    const panel = input.closest('.asp-panel')
    const scope = panel?.getAttribute('data-agent-conversation')
    const current = () => id === revision && input === document.activeElement &&
      input.isConnected && document.hasFocus() && panel?.getAttribute('data-agent-conversation') === scope
    timer = setTimeout(async () => {
      if (!current()) return
      const bytes: Uint8Array | undefined = await ipcRenderer.invoke(AGENT_UI_CHANNELS.pasteImage).catch(() => undefined)
      if (!bytes?.length || !current()) return
      const data = new DataTransfer()
      data.items.add(new File([new Uint8Array(bytes)], 'image.png', { type: 'image/png' }))
      input.dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }))
    }, delay)
  }

  window.addEventListener('keydown', event => {
    if (event.isComposing || event.altKey || event.repeat) return
    if (!((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'v') &&
        !(event.shiftKey && event.key === 'Insert')) return
    let input = focused(event)
    if (!input && event.isTrusted && event.target instanceof HTMLButtonElement) {
      const panel = event.target.closest('.asp-panel[data-open="true"]')
      input = panel?.querySelector<HTMLTextAreaElement>('.asp-input') ?? undefined
      input?.focus({ preventScroll: true })
    }
    if (!input) return
    clearTimeout(timer)
    revision++
    fallback(input, 90)
  }, true)

  window.addEventListener('paste', event => {
    const input = focused(event)
    if (!input) return
    clearTimeout(timer)
    revision++
    const data = event.clipboardData
    if (data?.files.length || Array.from(data?.items ?? []).some(item => item.kind === 'file' && item.getAsFile())) return
    if (!data?.getData('text/plain') || data.types.some(type => type.startsWith('image/')))
      fallback(input, 0)
  }, true)
}
