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
