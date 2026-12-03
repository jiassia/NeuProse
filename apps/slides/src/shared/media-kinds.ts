export const VIDEO_EXTS = ['mp4', 'm4v', 'mov', 'webm', 'avi'] as const
export const AUDIO_EXTS = ['mp3', 'wav', 'm4a', 'aac', 'ogg'] as const

export type DroppedFileKind = 'image' | 'video' | 'audio' | 'other'

export function fileExt(name: string): string {
  const dot = name.lastIndexOf('.')
  return dot < 0 ? '' : name.slice(dot + 1).toLowerCase()
}

export function classifyDroppedFile(name: string, mime: string): DroppedFileKind {
  const ext = fileExt(name)
  if ((VIDEO_EXTS as readonly string[]).includes(ext)) return 'video'
  if ((AUDIO_EXTS as readonly string[]).includes(ext)) return 'audio'
  if (mime.startsWith('image/')) return 'image'
  return 'other'
}
