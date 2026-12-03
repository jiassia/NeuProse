export interface RenamableSession {
  readonly path: string
  readonly suggestSaveAs?: string
  readonly csvSourcePath?: string
  readonly restoreTarget?: string
}

export function xlsxSiblingOf(path: string): string {
  return path.replace(/\.[^.]+$/, '.xlsx')
}

export function sessionAfterRename<S extends RenamableSession>(
  session: S,
  oldPath: string,
  newPath: string,
): S | null {
  let next: S | null = null
  const patch = (fields: Partial<RenamableSession>): void => {
    next = { ...(next ?? session), ...fields }
  }
  if (session.path === oldPath) patch({ path: newPath })
  if (session.csvSourcePath === oldPath) patch({ csvSourcePath: newPath })
  if (session.restoreTarget === oldPath) patch({ restoreTarget: newPath })

  if (
    session.suggestSaveAs !== undefined &&
    session.path !== oldPath &&
    session.suggestSaveAs === xlsxSiblingOf(oldPath)
  ) {
    patch({ suggestSaveAs: xlsxSiblingOf(newPath) })
  }
  return next
}
