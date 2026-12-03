export interface PasteCascade {

  sourceKey: string | null

  counts: Map<string, number>
}

export function newPasteCascade(sourceKey: string | null): PasteCascade {
  return { sourceKey, counts: new Map() }
}

export function pageKey(webContentsId: number, slideIndex: number): string {
  return `${webContentsId}:${slideIndex}`
}

export function pasteShiftPx(clip: PasteCascade, targetKey: string): number {
  const landed = (clip.counts.get(targetKey) ?? 0) + (targetKey === clip.sourceKey ? 1 : 0)
  return 16 * landed
}

export function recordPaste(clip: PasteCascade, targetKey: string): void {
  clip.counts.set(targetKey, (clip.counts.get(targetKey) ?? 0) + 1)
}
