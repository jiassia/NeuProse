export interface DestroyableSender {
  isDestroyed(): boolean
  once(event: 'destroyed', listener: () => void): unknown
  removeListener(event: 'destroyed', listener: () => void): unknown
}

export function abortOnDestroyed(
  sender: DestroyableSender,
  controller: AbortController,
): () => void {
  if (sender.isDestroyed()) {
    controller.abort()
    return () => {}
  }
  const onDestroyed = () => controller.abort()
  sender.once('destroyed', onDestroyed)
  return () => sender.removeListener('destroyed', onDestroyed)
}
