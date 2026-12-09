/** Confirmation applies only to the failed view the user was shown. */
export async function confirmTabRecovery(
  confirm: () => Promise<boolean>, stillFailed: () => boolean, reload: () => boolean,
): Promise<boolean> {
  if (!stillFailed() || !(await confirm()) || !stillFailed()) return false
  return reload()
}

/** Only reset reload bookkeeping for an already-clean view; never discard pending edits. */
export function refreshCleanView(isDirty: () => boolean, reset: () => void, reload: () => void): boolean {
  if (isDirty()) return false
  reset()
  reload()
  return true
}
