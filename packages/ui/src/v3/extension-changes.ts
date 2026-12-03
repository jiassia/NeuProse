export function onExtensionChanges(listener: () => void): (() => void) | undefined {
  if (typeof window === 'undefined') return undefined
  const bridge = (
    window as Window & { agentExtensions?: { onChanged?(listener: () => void): () => void } }
  ).agentExtensions
  return bridge?.onChanged?.(listener)
}
