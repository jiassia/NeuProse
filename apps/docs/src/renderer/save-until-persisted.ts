export interface SaveUntilPersistedDeps {

  save: () => Promise<boolean>

  wasIncomplete: () => boolean

  hasPath: () => boolean

  maxPasses?: number
}

export function createSaveSerializer(): (
  runSave: () => Promise<boolean>,
  canReuse: () => boolean,
) => Promise<boolean> {
  let tail: Promise<boolean> | null = null
  return (runSave, canReuse) => {

    const prior = tail
    const pass = (async () => {
      if (prior) {
        const ok = await prior.catch(() => false)
        if (ok && canReuse()) return true
      }
      return runSave()
    })()
    tail = pass
    pass
      .catch(() => false)
      .then(() => {
        if (tail === pass) tail = null
      })
    return pass
  }
}

export async function saveUntilPersisted(deps: SaveUntilPersistedDeps): Promise<boolean> {
  const { save, wasIncomplete, hasPath, maxPasses = 3 } = deps
  for (let pass = 0; pass < maxPasses; pass++) {
    if (!(await save())) return false
    if (!wasIncomplete()) return true
    if (!hasPath()) return true
  }
  return false
}

/** A published file is not safe to publish again until the renderer is reconciled. */
export function createCommittedWordSaveFence(): {
  record(result: { ok: boolean; committed?: true; path?: string }, knownPath?: string | null): void
  blockedPath(): string | null
  reset(): void
} {
  let path: string | null = null
  return {
    record(result, knownPath) {
      if (!result.ok && result.committed && (result.path || knownPath))
        path = result.path || knownPath || null
    },
    blockedPath: () => path,
    reset: () => { path = null },
  }
}
