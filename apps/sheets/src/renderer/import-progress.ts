import { useEffect, useState } from 'react'

export interface ImportProgress {
  readonly phase: 'read' | 'write'
  readonly fraction: number
}

export const IMPORT_READ_SHARE = 0.05

export function importPercent(progress: ImportProgress): number {
  const fraction = Math.max(0, Math.min(progress.fraction, 1))
  const percent =
    progress.phase === 'read'
      ? fraction * IMPORT_READ_SHARE
      : IMPORT_READ_SHARE + fraction * (1 - IMPORT_READ_SHARE)
  return Math.max(0, Math.min(percent, 1))
}

export function useImportProgress(): ImportProgress | null {
  const [progress, setProgress] = useState<ImportProgress | null>(null)
  useEffect(() => {
    const stop = window.desktopApi?.onImportProgress?.((next) => {
      setProgress(next)
    })
    return () => stop?.()
  }, [])
  return progress
}
