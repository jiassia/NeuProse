import {
  closeSync,
  existsSync,
  fstatSync,
  lstatSync,
  mkdirSync,
  openSync,
  readdirSync,
  realpathSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { dirname, isAbsolute, join, matchesGlob, parse, relative, resolve, sep } from 'node:path'
import { assertAllowed, extension, realizedPath, resolveInput, type PathContext } from './fs'
import type { ResearchInput } from './research-sources'
import { CliError, EXIT } from './result'

export const RESEARCH_MANIFEST = 'sources-manifest.md'
const CONTENT_FORMATS = new Set([
  'pdf',
  'doc',
  'docx',
  'xlsx',
  'csv',
  'tex',
  'md',
  'png',
  'jpg',
  'jpeg',
  'gif',
  'bmp',
  'webp',
])
const MANUSCRIPT_FORMATS = new Set(['pdf', 'doc', 'docx', 'tex', 'md'])
const GLOB = /[*?[\]{}]/u
// eslint-disable-next-line no-control-regex -- Reject control characters in user-supplied paths.
const INVALID_PATH = /[\u0000-\u001f\u007f]/u
const MAX_INPUTS = 128
const MAX_SCANNED_ENTRIES = 30_000
const MAX_SOURCE_BYTES = 160 * 1024 * 1024
const compare = (a: string, b: string) => (a < b ? -1 : a === b ? 0 : 1)

export function pathInside(root: string, path: string): boolean {
  const pathFromRoot = relative(root, path)
  return !isAbsolute(pathFromRoot) && pathFromRoot !== '..' && !pathFromRoot.startsWith(`..${sep}`)
}

function invalid(message: string): CliError {
  return new CliError(EXIT.usage, message, undefined, { reason: 'invalid_argument' })
}

export function validatedPath(value: string, cwd: string): string {
  if (!value.trim() || INVALID_PATH.test(value))
    throw invalid('Research paths must be nonblank and contain no control characters.')
  const path = resolve(cwd, value)
  // Alternate data streams can alias a file while escaping extension and role checks.
  if (path.slice(parse(path).root.length).includes(':'))
    throw invalid('Research paths must not contain a colon in a file or folder name.')
  return path
}

export function resolveResearchRoot(value: string, ctx: PathContext): string {
  const path = validatedPath(value, ctx.cwd)
  assertAllowed(path, ctx.env, 'read')
  if (!existsSync(path) || !statSync(path).isDirectory())
    throw new CliError(EXIT.file, `Research directory not found: ${path}`)
  return realpathSync(path)
}

function contained(root: string, path: string): string {
  if (!pathInside(root, path)) {
    throw new CliError(EXIT.file, `Research input is outside --dir: ${path}`, undefined, {
      reason: 'outside_allowed_roots',
      suggestion: 'use explicit --input files without --dir when combining different folders',
    })
  }
  return path
}

function sourcePath(value: string, base: string, ctx: PathContext, root?: string): string {
  const path = validatedPath(value, base)
  if (root) contained(root, path)
  assertAllowed(path, ctx.env, 'read')
  if (existsSync(path) && lstatSync(path).isSymbolicLink())
    throw new CliError(
      EXIT.file,
      `Select the actual research file instead of a symbolic link: ${path}`,
      undefined,
      { reason: 'invalid_argument' },
    )
  const actual = existsSync(path) ? realpathSync(path) : path
  if (root) contained(root, actual)
  const checked = resolveInput(actual, ctx)
  if (statSync(checked).size > MAX_SOURCE_BYTES)
    throw new CliError(
      EXIT.file,
      `Research input exceeds ${MAX_SOURCE_BYTES / (1024 * 1024)} MiB: ${path}`,
      undefined,
      { reason: 'resource_limit' },
    )
  return checked
}

function scanFiles(
  base: string,
  depth: number,
  keep: (local: string) => boolean,
  scan: { remaining: number },
): string[] {
  const files: string[] = []
  const pending = [{ dir: base, level: 0 }]
  while (pending.length) {
    const { dir, level } = pending.pop()!
    const entries = readdirSync(dir, { withFileTypes: true })
    scan.remaining -= entries.length
    if (scan.remaining < 0)
      throw invalid(
        `Research scan exceeded ${MAX_SCANNED_ENTRIES} entries. Select a narrower directory or explicit input files.`,
      )
    for (const entry of entries) {
      if (entry.name.startsWith('.') || entry.isSymbolicLink()) continue
      const absolute = join(dir, entry.name)
      if (entry.isDirectory() && level < depth) pending.push({ dir: absolute, level: level + 1 })
      if (
        entry.isFile() &&
        CONTENT_FORMATS.has(extension(entry.name)) &&
        entry.name.toLowerCase() !== RESEARCH_MANIFEST &&
        keep(relative(base, absolute))
      ) {
        files.push(absolute)
        if (files.length > MAX_INPUTS)
          throw invalid(`Research input exceeds ${MAX_INPUTS} files. Select a narrower set.`)
      }
    }
  }
  return files.sort(compare)
}

function expandGlob(
  pattern: string,
  ctx: PathContext,
  root: string | undefined,
  scan: { remaining: number },
): string[] {
  const absolute = validatedPath(pattern, root ?? ctx.cwd)
  const wildcard = GLOB.test(pattern)
  if (wildcard && pattern.split(/[\\/]/u).includes('..'))
    throw invalid(`Invalid research glob: ${pattern}`)
  if (root) contained(root, absolute)
  if (!wildcard || existsSync(absolute)) return [sourcePath(pattern, root ?? ctx.cwd, ctx, root)]
  const volume = parse(absolute).root
  const parts = absolute.slice(volume.length).split(sep)
  const start = parts.findIndex(
    (part, index) => GLOB.test(part) && !existsSync(join(volume, ...parts.slice(0, index + 1))),
  )
  if (start < 0) throw invalid(`Invalid research glob: ${pattern}`)
  const requestedBase = join(volume, ...parts.slice(0, start))
  if (root) contained(root, requestedBase)
  const base = resolveResearchRoot(requestedBase, ctx)
  if (root) contained(root, base)
  const suffix = parts.slice(start)
  const files = scanFiles(
    base,
    suffix.some((part) => part.includes('**')) ? Infinity : suffix.length - 1,
    (local) => matchesGlob(local.split(sep).join('/'), suffix.join('/')),
    scan,
  )
  if (!files.length)
    throw new CliError(EXIT.file, `Research input glob matched no supported files: ${pattern}`)
  return files.map((file) => sourcePath(file, base, ctx, root))
}

function commonRoot(paths: readonly string[]): string {
  let base = dirname(paths[0]!)
  for (const path of paths.slice(1)) {
    while (!pathInside(base, path)) {
      const parent = dirname(base)
      if (parent === base)
        throw invalid(
          'Research inputs must share a filesystem root. Copy files from separate drives into a project directory.',
        )
      base = parent
    }
  }
  return base
}

export function researchRelativePath(root: string, file: string): string {
  const local = relative(root, file).split(sep).join('/')
  if (
    !pathInside(root, file) ||
    !local ||
    local.length > 512 ||
    INVALID_PATH.test(local) ||
    /[\\:]/u.test(local) ||
    local.split('/').some((part) => part.startsWith('.'))
  ) {
    throw invalid(`Path cannot be recorded as a project-relative research source: ${file}`)
  }
  return local
}

export function collectResearchPaths(
  options: { directory?: string; inputs: string[]; main?: string; template?: string },
  ctx: PathContext,
): {
  root: string
  inputs: ResearchInput[]
  template?: { path: string; file: string }
} {
  const { directory, inputs, main, template } = options
  if (!directory && !inputs.length)
    throw invalid('Select a research folder with --dir or one or more files with --input.')
  const project = directory ? resolveResearchRoot(directory, ctx) : undefined
  const base = project ?? ctx.cwd
  const authorPath = main ? sourcePath(main, base, ctx, project) : undefined
  const templatePath = template ? sourcePath(template, base, ctx, project) : undefined
  if (authorPath && !MANUSCRIPT_FORMATS.has(extension(authorPath)))
    throw invalid('--main must be a .pdf, .doc, .docx, .md or .tex manuscript.')
  if (templatePath && extension(templatePath) !== 'pptx')
    throw invalid('--template must be a .pptx file.')

  const scan = { remaining: MAX_SCANNED_ENTRIES }
  const selected = new Set<string>()
  for (const file of inputs.length
    ? inputs.flatMap((value) => expandGlob(value, ctx, project, scan))
    : scanFiles(project!, Infinity, () => true, scan).map((file) =>
        sourcePath(file, base, ctx, project),
      )) {
    if (file === templatePath) continue
    if (
      !CONTENT_FORMATS.has(extension(file)) ||
      file.split(sep).at(-1)?.toLowerCase() === RESEARCH_MANIFEST
    ) {
      throw invalid(
        `Unsupported research input: ${file}. Use --template for a PowerPoint template.`,
      )
    }
    selected.add(file)
  }
  if (authorPath) selected.add(authorPath)
  if (!selected.size) throw new CliError(EXIT.file, 'No supported research materials were found.')
  if (selected.size > MAX_INPUTS)
    throw invalid(`Research input exceeds ${MAX_INPUTS} files. Select a narrower set.`)
  const files = Array.from(selected)
  const root = project ?? commonRoot(templatePath ? [...files, templatePath] : files)
  return {
    root,
    inputs: files.map((path) => ({
      path,
      file: researchRelativePath(root, path),
      role: path === authorPath ? 'author' : 'reference',
    })),
    ...(templatePath
      ? { template: { path: templatePath, file: researchRelativePath(root, templatePath) } }
      : {}),
  }
}

function pathExists(path: string): boolean {
  try {
    lstatSync(path)
    return true
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code === 'ENOENT') return false
    throw err
  }
}

export function researchOutput(
  value: string,
  ctx: PathContext,
): { output: string; manifest: string } {
  const requested = validatedPath(value, ctx.cwd)
  if (extension(requested) !== 'pptx') throw invalid('--output must name a .pptx file.')
  const output = realizedPath(requested)
  const manifest = join(dirname(output), RESEARCH_MANIFEST)
  for (const path of new Set([requested, output, manifest])) {
    assertAllowed(path, ctx.env, 'write')
    if (pathExists(path))
      throw new CliError(EXIT.file, `Output already exists: ${path}`, undefined, {
        reason: 'output_exists',
        suggestion: 'choose a new output folder for the deck and its sources-manifest.md',
      })
  }
  return { output, manifest }
}

export function writeResearchOutputs(
  paths: ReturnType<typeof researchOutput>,
  deck: Uint8Array,
  manifest: string,
  ctx: PathContext,
): void {
  const parent = dirname(paths.output)
  assertAllowed(parent, ctx.env, 'write')
  mkdirSync(parent, { recursive: true })
  assertAllowed(parent, ctx.env, 'write')
  if (relative(parent, realpathSync(parent)))
    throw new CliError(EXIT.file, `Output folder changed during generation: ${parent}`)

  const created: { path: string; fd: number }[] = []
  try {
    // Reserve both names exclusively before writing either artifact.
    for (const path of [paths.output, paths.manifest])
      created.push({ path, fd: openSync(path, 'wx') })
    writeFileSync(created[0]!.fd, deck)
    writeFileSync(created[1]!.fd, manifest, 'utf8')
  } catch (err) {
    for (const { path, fd } of created) {
      const owned = fstatSync(fd)
      closeSync(fd)
      if (pathExists(path)) {
        const current = lstatSync(path)
        if (owned.dev === current.dev && owned.ino === current.ino) unlinkSync(path)
      }
    }
    created.length = 0
    if ((err as NodeJS.ErrnoException).code === 'EEXIST') {
      throw new CliError(
        EXIT.file,
        'The research deck or evidence file appeared during generation.',
        undefined,
        { reason: 'output_exists' },
      )
    }
    throw err
  } finally {
    for (const { fd } of created) closeSync(fd)
  }
}
