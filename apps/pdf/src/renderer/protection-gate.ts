export function mayChangeProtection(
  readOnly: boolean,
  lock: { unlockedAsOwner: boolean } | null,
): boolean {

  if (readOnly) return false

  return lock === null || lock.unlockedAsOwner
}
