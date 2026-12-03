import { useEffect, useRef } from 'react'

export const AUTOSAVE_INTERVAL_MS = 30_000

export interface PdfAutosaveGateState {
  savedOnce: boolean
  ordinaryDirty: boolean
  saveInFlight: boolean
  agentRunActive: boolean
  agentNativeSaveHeld: boolean
  hasFilePath: boolean
  readOnly: boolean
  saveAsFlow: boolean
  redactionRequestInFlight: boolean
}

export function canRunPdfAutosave(state: PdfAutosaveGateState): boolean {
  return (
    state.savedOnce &&
    state.ordinaryDirty &&
    !state.saveInFlight &&
    !state.agentRunActive &&
    !state.agentNativeSaveHeld &&
    state.hasFilePath &&
    !state.readOnly &&
    !state.saveAsFlow &&
    !state.redactionRequestInFlight
  )
}

export function startAutosave(
  shouldSave: () => boolean,
  save: () => void,
  intervalMs: number = AUTOSAVE_INTERVAL_MS,
): () => void {
  const tick = () => {
    if (shouldSave()) save()
  }
  const id = window.setInterval(tick, intervalMs)
  window.addEventListener('blur', tick)
  return () => {
    window.clearInterval(id)
    window.removeEventListener('blur', tick)
  }
}

export function useAutosave(shouldSave: () => boolean, save: () => void): void {
  const latest = useRef({ shouldSave, save })
  latest.current = { shouldSave, save }
  useEffect(
    () =>
      startAutosave(
        () => latest.current.shouldSave(),
        () => latest.current.save(),
      ),
    [],
  )
}
