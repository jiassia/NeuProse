import { statSync } from 'node:fs'
import { isAbsolute, relative, resolve, sep } from 'node:path'
import type { HomeDeliveryInput, HomeDeliveryResult } from '../shared/home-delivery'
import { createAccessPolicy } from './agent-access-policy'
import { createNewFile } from './atomic-write'
import { prepareProjectDelivery } from './project-delivery'
import { readSavedProjectFile } from './project-saved-file'

/** User-initiated Home action. Pin the directory that was selected for preview. */
export async function homeDelivery(input: HomeDeliveryInput, isRoot: (root: string) => boolean, signal: AbortSignal): Promise<HomeDeliveryResult> {
  if (!input || typeof input.root !== 'string' || !isAbsolute(input.root) || !isRoot(input.root))
    throw new Error('Select an available workspace folder.')
  const root = resolve(input.root)
  const rootId = () => {
    if (!isRoot(root)) throw new Error('Workspace folder is unavailable.')
    const info = statSync(root, { bigint: true })
    if (!info.isDirectory()) throw new Error('Workspace folder is unavailable.')
    return [info.dev, info.ino, info.birthtimeNs].join(':')
  }
  const rootVersion = rootId()
  if (input.mode === 'create' && input.rootVersion !== rootVersion) throw new Error('The workspace changed. Preview the selection again.')
  const policy = createAccessPolicy({ authorizedRoots: () => [root] })
  const checkRoot = () => {
    if (rootId() !== rootVersion || signal.aborted) throw new Error('The selected workspace changed or closed.')
  }
  const result = await prepareProjectDelivery({ ...input }, async path => {
    const actual = policy.check(resolve(root, path), 'read').path
    const bytes = await readSavedProjectFile(actual, () => {
      checkRoot()
      if (policy.check(resolve(root, path), 'read').path !== actual) throw new Error('The source moved.')
    })
    return { path: relative(root, actual).split(sep).join('/'), bytes }
  }, signal)
  const reply = { files: result.manifest.files, references: result.manifest.references, rootVersion, issues: result.issues }
  if (result.status !== 'prepared') return { ...reply, status: result.status }
  const name = input.output!
  // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
  if (isAbsolute(name) || name.split(/[\\/]/).some(part => !part || part.startsWith('.') || /[<>:"|?*\x00-\x1f]/.test(part)))
    throw new Error('Choose a new ZIP filename within the workspace.')
  const target = resolve(root, name)
  const actual = policy.check(target, 'create').path
  await createNewFile(actual, result.bytes, () => {
    checkRoot()
    if (policy.check(target, 'create').path !== actual) throw new Error('The output folder moved.')
  })
  return { ...reply, status: 'saved', savedPath: actual }
}
