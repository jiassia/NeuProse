import { createHash } from 'node:crypto'
import { existsSync, statSync } from 'node:fs'
import { isAbsolute, resolve } from 'node:path'
import type { HomeFormatCopy, HomeFormatReport } from '../shared/home-format-copy'
import { createAccessPolicy } from './agent-access-policy'
import { createNewFile } from './atomic-write'
import { convertProjectCopy } from './project-format-copy'
import { readSavedProjectFile } from './project-saved-file'

export async function homeFormatCopy(command: HomeFormatCopy, isRoot: (path: string) => boolean,
  isOpen: (path: string) => boolean, signal: AbortSignal): Promise<HomeFormatReport> {
  const { root, path, output, version } = command
  if (typeof root !== 'string' || !isAbsolute(root) || !isRoot(root) ||
      [path, output].some(p => typeof p !== 'string' || !p || isAbsolute(p) ||
        // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
        p.split(/[\\/]/).some(part => !part || part.startsWith('.') || /[<>:"|?*\x00-\x1f]/.test(part))))
    throw new Error('Choose a manuscript and a new filename within the workspace.')
  const policy = createAccessPolicy({ authorizedRoots: () => [root] })
  const source = policy.check(resolve(root, path), 'read').path
  const target = policy.check(resolve(root, output), 'create').path
  const identity = (p: string, folder = false) => {
    const s = statSync(p, { bigint: true })
    return [s.dev, s.ino, folder ? s.birthtimeNs : s.ctimeNs].join(':')
  }
  const workspace = identity(root, true), stamp = identity(source)
  const validate = () => {
    if (signal.aborted || !isRoot(root) || identity(root, true) !== workspace ||
        policy.check(resolve(root, path), 'read').path !== source || identity(source) !== stamp ||
        policy.check(resolve(root, output), 'create').path !== target)
      throw new Error('The source or workspace changed. Preview again.')
    if (isOpen(source)) throw new Error('请先保存并关闭源稿，然后重新预览。')
    if (existsSync(target) || isOpen(target)) throw new Error('目标文件已存在，请使用新的文件名。')
  }
  const bytes = await readSavedProjectFile(source, validate)
  const actual = 'disk:' + createHash('sha256').update(bytes).digest('hex')
  const receipt = createHash('sha256').update(JSON.stringify([workspace, source, target, actual])).digest('hex')
  if (version !== undefined && receipt !== version) throw new Error('源稿已改动，请重新预览。')
  const { bytes: result, ...report } = await convertProjectCopy(bytes, path, output, actual, signal)
  validate()
  if (version === undefined) return { ...report, version: receipt }
  await createNewFile(target, result, validate)
  return { ...report, version: receipt, savedPath: target }
}
