import { createHash } from 'node:crypto'
import { lstatSync, statSync, unlinkSync } from 'node:fs'
import { dirname, isAbsolute, relative, resolve, sep } from 'node:path'
import type { MarkdownOrganizerCommand, MarkdownOrganizerPreview, MarkdownOrganizerRequest, MarkdownOrganizerResult } from '../shared/markdown-organizer'
import { createAccessPolicy } from './agent-access-policy'
import { createNewFile } from './atomic-write'
import { organizeMarkdown } from './markdown-organizer'
import { readSavedProjectFile } from './project-saved-file'

const codeOf = (error: unknown) => (error as NodeJS.ErrnoException).code
const hash = (content: Buffer | string) => createHash('sha256').update(content).digest('hex')
const md = /\.(?:md|markdown)$/i

function pathInput(input: string, empty = false) {
  if (empty && input === '') return input
  if (typeof input !== 'string' || !input || input.length > 1024) throw new Error('Choose a project-relative path.')
  const path = input.replaceAll('\\', '/')
  if (path.split('/').some(part => !part || part.length > 150 || part.startsWith('.') || part.startsWith('~$') ||
      // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
      /[<>:"|?*\x00-\x1f]/.test(part) || /[. ]$/.test(part) ||
      /^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)/i.test(part)))
    throw new Error('Invalid Markdown project path: ' + path)
  return path
}

function readStatus(path: string) {
  try { return lstatSync(path, { bigint: true }) }
  catch (error) { if (codeOf(error) !== 'ENOENT') throw error }
}

function pinRoot(root: string, isRoot: (path: string) => boolean) {
  if (typeof root !== 'string' || !isAbsolute(root) || !isRoot(root)) throw new Error('Choose an available workspace folder.')
  const identity = () => {
    const status = statSync(root, { bigint: true })
    if (!isRoot(root) || !status.isDirectory()) throw new Error('The selected folder is unavailable.')
    return [status.dev, status.ino, status.birthtimeNs].join(':')
  }
  const version = identity()
  const policy = createAccessPolicy({ authorizedRoots: () => [root] })
  const location = (path: string, right: 'read' | 'create') => {
    const actual = policy.check(resolve(root, path), right).path
    const child = relative(root, actual).split(sep).join('/')
    if ((process.platform === 'win32' ? child.toLowerCase() !== path.toLowerCase() : child !== path) || identity() !== version)
      throw new Error('The selected project path changed: ' + path)
    return actual
  }
  return { root, version, location }
}

async function plan(input: MarkdownOrganizerRequest, isRoot: (path: string) => boolean, cancelled: () => boolean) {
  if (!input || (input.mode !== 'merge' && input.mode !== 'split') || !Array.isArray(input.files) ||
      input.files.length > 20 || (input.mode === 'split' ? input.files.length !== 1 : input.files.length < 2))
    throw new Error('Choose one Markdown file for splitting or 2 to 20 files for merging.')
  if (!Number.isSafeInteger(input.level) || input.level < 1 || input.level > 6) throw new Error('Choose a valid Markdown heading level.')
  const root = pinRoot(input.root, isRoot)
  const directory = pathInput(input.directory, true)
  const name = input.mode === 'merge' ? pathInput(input.name) : ''
  if (name && (!md.test(name) || name.includes('/'))) throw new Error('Use a new Markdown filename for the merged draft.')
  if (directory && !readStatus(root.location(directory, 'create'))?.isDirectory())
    throw new Error('Choose an existing subfolder for the results: ' + directory)
  const sources: { path: string; text: string }[] = []
  let total = 0
  const unique = new Set<string>()
  for (const source of input.files) {
    const path = pathInput(source)
    const key = path.normalize('NFC').toLowerCase()
    if (!md.test(path) || unique.has(key)) throw new Error('Choose distinct Markdown source files.')
    unique.add(key)
    const actual = root.location(path, 'read')
    const assertCurrent = () => {
      if (cancelled() || root.location(path, 'read') !== actual) throw new Error('The Markdown preview was cancelled.')
    }
    if ((readStatus(actual)?.size ?? 0n) > 2n * 1024n * 1024n) throw new Error('Choose Markdown source files up to 2 MiB each.')
    const bytes = await readSavedProjectFile(actual, assertCurrent)
    total += bytes.length
    if (total > 8 * 1024 * 1024) throw new Error('Choose up to 8 MiB of Markdown sources.')
    const text = new TextDecoder('utf-8', { fatal: true }).decode(bytes)
    if (text.includes('\0')) throw new Error('Markdown sources must be text files.')
    sources.push({ path, text })
  }
  const organized = organizeMarkdown(sources, { ...input, directory, name })
  const issues: MarkdownOrganizerPreview['issues'] = [...organized.issues]
  const outputs = organized.outputs.map(output => {
    const path = pathInput(output.path)
    const actual = root.location(path, 'create')
    if (readStatus(actual)) issues.unshift({ path, kind: 'collision', detail: 'The destination already exists.' })
    return { ...output, actual }
  })
  const token = hash(JSON.stringify([root.root, root.version, input, sources.map(item => [item.path, hash(item.text)])]))
  return {
    root, outputs, token,
    preview: {
      token, outputs: outputs.map(({ path, sources, text }) => ({ path, sources, sample: text.slice(0, 2400) })),
      issues: issues.slice(0, 200), linkChanges: organized.linkChanges, canSave: !issues.some(item => item.kind === 'collision'),
    },
  }
}

type SavedFolder = ReturnType<typeof pinRoot>
interface WrittenFile { path: string; actual: string; hash: string; ino: bigint; dev: bigint }

async function verifyUndo(root: SavedFolder, files: WrittenFile[]) {
  const checked = []
  for (const file of files) {
    const current = root.location(file.path, 'read')
    const status = readStatus(current)
    if (current !== file.actual || !status?.isFile() || status.ino !== file.ino || status.dev !== file.dev ||
        hash(await readSavedProjectFile(current, () => { root.location(file.path, 'read') })) !== file.hash)
      throw new Error('The generated file changed or was removed: ' + file.path)
    checked.push({ ...file, ctimeNs: status.ctimeNs })
  }
  return checked
}

export function createHomeMarkdownOrganizer(isRoot: (path: string) => boolean) {
  const sessions = new Map<string, { root: SavedFolder; files: WrittenFile[] }>()
  let writing = false
  return async (command: MarkdownOrganizerCommand, cancelled: () => boolean): Promise<MarkdownOrganizerResult> => {
    if (!command || !['preview', 'save', 'undo'].includes(command.stage)) throw new Error('Choose a Markdown organization action.')
    if (command.stage === 'preview') return { status: 'preview', preview: (await plan(command.input, isRoot, cancelled)).preview }
    if (writing) throw new Error('A Markdown organization operation is in progress.')
    writing = true
    try {
      if (command.stage === 'undo') {
        const receipt = sessions.get(command.token)
        if (!receipt) throw new Error('This Markdown operation can no longer be undone here.')
        const checked = await verifyUndo(receipt.root, receipt.files)
        if (cancelled()) throw new Error('The Markdown operation was cancelled.')
        for (const file of checked) {
          const status = readStatus(receipt.root.location(file.path, 'read'))
          if (!status?.isFile() || status.ino !== file.ino || status.dev !== file.dev || status.ctimeNs !== file.ctimeNs)
            throw new Error('The generated file changed: ' + file.path)
        }
        for (const file of checked) {
          unlinkSync(file.actual)
          receipt.files = receipt.files.slice(1)
        }
        sessions.delete(command.token)
        return { status: 'undone' }
      }
      const prepared = await plan(command.input, isRoot, cancelled)
      if (prepared.token !== command.token || !prepared.preview.canSave) return { status: 'preview', preview: prepared.preview }
      const files: WrittenFile[] = []
      try {
        for (const output of prepared.outputs) {
          const assertCurrent = () => {
            if (cancelled() || prepared.root.location(output.path, 'create') !== output.actual ||
                !readStatus(dirname(output.actual))?.isDirectory()) throw new Error('The destination changed: ' + output.path)
          }
          assertCurrent()
          const bytes = Buffer.from(output.text)
          await createNewFile(output.actual, bytes, assertCurrent)
          const stat = readStatus(output.actual)
          if (!stat?.isFile()) throw new Error('The generated file is unavailable: ' + output.path)
          files.push({ path: output.path, actual: output.actual, hash: hash(bytes), ino: stat.ino, dev: stat.dev })
        }
      } catch (error) {
        const left = []
        for (const file of files) {
          try {
            const checked = await verifyUndo(prepared.root, [file])
            if (readStatus(checked[0]!.actual)?.ctimeNs !== checked[0]!.ctimeNs) throw new Error('Output changed.', { cause: error })
            unlinkSync(file.actual)
          } catch { left.push(file.path) }
        }
        if (left.length) throw new Error('Some new files were kept after the operation stopped: ' + left.join(', '), { cause: error })
        throw error
      }
      if (sessions.size >= 20) sessions.delete(sessions.keys().next().value!)
      sessions.set(prepared.token, { root: prepared.root, files })
      return { status: 'saved', token: prepared.token, paths: files.map(file => file.path) }
    } finally { writing = false }
  }
}
