import { spawn } from 'node:child_process'
import { createHash, randomUUID } from 'node:crypto'
import { constants } from 'node:fs'
import {
  copyFile,
  lstat,
  mkdir,
  open,
  readFile,
  readdir,
  realpath,
  rename,
  stat,
} from 'node:fs/promises'
import { createRequire } from 'node:module'
import { basename, extname, isAbsolute, join, relative, resolve, sep } from 'node:path'

type RuntimeOperation =
  | 'doctor'
  | 'prepare'
  | 'next'
  | 'worker-prompt'
  | 'dispatch'
  | 'record'
  | 'reset'
  | 'prepare-qa-pptx'
  | 'page-qa'
  | 'finalize'
  | 'final-qa'
  | 'page'
  | 'image'
interface RuntimeModule {
  buildCommand(operation: RuntimeOperation, args: string[]): { file: string; args: string[] }
  makeEnvironment(baseEnv: NodeJS.ProcessEnv): NodeJS.ProcessEnv
}

export const IMAGE2PPT_MAX_COLLABORATORS = 4

export type Image2PptProcessStatus =
  'succeeded' | 'failed' | 'cancelled' | 'timed_out' | 'output_limit' | 'termination_failed'
export interface Image2PptProcessResult {
  operation: RuntimeOperation
  status: Image2PptProcessStatus
  exitCode: number | null
  stdout: string
  stderr: string
}
export interface Image2PptRunnerOptions {

  managedRoot: string

  runtimeModulePath: string

  environment?: NodeJS.ProcessEnv | (() => NodeJS.ProcessEnv)
  timeoutMs?: number
  maxOutputBytes?: number

  verifyWorkerStarted?: (worker: {
    runId: string
    pageId: string
    workerId: string
  }) => boolean | Promise<boolean>
}
export interface Image2PptPrepareOptions {
  inputPaths: readonly string[]

  confirmed: true
  imageBackend: 'builtin-imagegen' | 'image2ppt-image-cli' | 'openai-compatible-api' | 'neuprose-image'
  maxConcurrentPages?: number
  dpi?: number
  noTextHints?: boolean

  pageNotes?: readonly string[]
  signal?: AbortSignal
}
export interface Image2PptPrepareResult {
  doctor: Image2PptProcessResult
  runId?: string
  runDir?: string
  result?: Image2PptProcessResult
}
export interface Image2PptPageInfo {
  pageId: string
  pageDir: string
  status: string
  job: Record<string, unknown>
}
export interface Image2PptRunInfo {
  runId: string
  runDir: string
  jobs: Record<string, unknown>
  pages: Image2PptPageInfo[]
}
export interface Image2PptVisualReview {
  status?: 'needs_review' | 'reviewed' | 'failed'
  signal?: AbortSignal
}
export interface Image2PptImageProducer {
  backend: 'builtin-imagegen' | 'codex-oauth' | 'openai-compatible-api' | 'neuprose-image'
  provider?: string
  model?: string
  fallbackReason?: 'tool-unavailable' | 'tool-error' | 'input-unreadable' | 'no-valid-local-output'
}

export class Image2PptRunnerError extends Error {
  constructor(
    public readonly code: string,
    message: string,
  ) {
    super(message)
    this.name = 'Image2PptRunnerError'
  }
}

const MAX_INPUT_BYTES = 256 * 1024 * 1024
const MAX_INPUT_TOTAL = 512 * 1024 * 1024
const MAX_JSON_BYTES = 8 * 1024 * 1024
const MAX_IMAGE_BYTES = 32 * 1024 * 1024
const ALLOWED_INPUTS = new Set([
  '.png',
  '.jpg',
  '.jpeg',
  '.webp',
  '.bmp',
  '.gif',
  '.tif',
  '.tiff',
  '.pdf',
  '.ppt',
  '.pptx',
])
const SYSTEM_ENV_KEYS = new Set([
  'PATH',
  'SYSTEMROOT',
  'WINDIR',
  'SYSTEMDRIVE',
  'PATHEXT',
  'COMSPEC',
  'USERPROFILE',
  'HOME',
  'APPDATA',
  'LOCALAPPDATA',
  'PROGRAMDATA',
  'PROGRAMFILES',
  'PROGRAMFILES(X86)',
  'COMMONPROGRAMFILES',
  'COMMONPROGRAMFILES(X86)',
  'PUBLIC',
  'LANG',
  'LC_ALL',
  'LC_CTYPE',
  'NUMBER_OF_PROCESSORS',
  'PROCESSOR_ARCHITECTURE',
  'OS',
])
const CONFIG_ENV_KEYS = new Set([
  'IMAGE2PPT_CONFIG_HOME',
  'IMAGE2PPT_IMAGE_MODEL',
  'IMAGE2PPT_IMAGE_BACKEND',
  'IMAGE2PPT_IMAGE_USER_AGENT',
  'OPENAI_API_KEY',
  'OPENAI_BASE_URL',
  'PADDLE_OCR_TOKEN',
  'CODEX_AUTH_FILE',
])
const runIdPattern = /^run-[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/
const pageIdPattern = /^page_\d{3,}$/

function fail(code: string, message: string): never {
  throw new Image2PptRunnerError(code, message)
}
function object(value: unknown, message: string): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) fail('INVALID_STATE', message)
  return value as Record<string, unknown>
}
function boundedInteger(
  value: number | undefined,
  fallback: number,
  min: number,
  max: number,
): number {
  return value === undefined
    ? fallback
    : Number.isSafeInteger(value) && value >= min && value <= max
      ? value
      : fail('INVALID_ARGUMENT', `Expected an integer between ${min} and ${max}`)
}
function pageId(value: string): string {
  if (!pageIdPattern.test(value))
    fail('INVALID_PAGE', 'Expected a canonical page ID such as page_001')
  return value
}
function workerId(value: string): string {
  if (
    typeof value !== 'string' ||
    !value.trim() ||
    value.length > 256 ||
    value.startsWith('-') ||
    // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
    /[\x00-\x1f\x7f]/.test(value)
  )
    fail('INVALID_WORKER', 'A valid real worker ID is required')
  return value
}
function inside(base: string, candidate: string): boolean {
  const path = relative(base, candidate)
  return path === '' || (path !== '..' && !path.startsWith(`..${sep}`) && !isAbsolute(path))
}
function redact(
  text: string,
  env: NodeJS.ProcessEnv,
  configSecrets: readonly string[] = [],
): string {
  let result = text
  const secrets = Object.entries(env)
    .filter(
      ([key, value]) =>
        /(?:TOKEN|SECRET|PASSWORD|PASSWD|API[_-]?KEY|AUTH|CREDENTIAL)/i.test(key) &&
        value &&
        value.length >= 4,
    )
    .map(([, value]) => value as string)
    .concat(configSecrets.filter((value) => value.length >= 4))
    .sort((a, b) => b.length - a.length)
  for (const secret of secrets) result = result.split(secret).join('[REDACTED]')
  return result
    .replace(/(\bBearer\s+)[A-Za-z0-9._~+/-]+/gi, '$1[REDACTED]')
    .replace(/([?&](?:token|api[_-]?key|secret|password)=)[^&#\s]*/gi, '$1[REDACTED]')
    .replace(
      /("(?:[^"]*[_-])?(?:token|api[_-]?key|secret|password|authorization)"\s*:\s*)"(?:\\.|[^"\\])*"/gi,
      '$1"[REDACTED]"',
    )
    .replace(
      /(\b(?:token|api[_-]?key|secret|password|authorization)\s*[:=]\s*)[^\s,;]+/gi,
      '$1[REDACTED]',
    )
    .replace(/(https?:\/\/)[^\s/@:]+:[^\s/@]+@/gi, '$1[REDACTED]@')
}

function notesXml(text: string): string {

  const escaped = text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\r/g, '&#13;')
    .replace(/\n/g, '&#10;')
    .replace(/\t/g, '&#9;')
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
    `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr txBox="1"/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="685800" y="914400"/><a:ext cx="5486400" cy="6858000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>` +
    `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1200"/><a:t xml:space="preserve">${escaped}</a:t></a:r><a:endParaRPr lang="zh-CN" sz="1200"/></a:p></p:txBody>` +
    `</p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`
  )
}

function validatePageNotes(notes: readonly string[], inputPaths: readonly string[]): void {
  if (
    !Array.isArray(notes) ||
    notes.length !== inputPaths.length ||
    inputPaths.some(
      (path) =>
        !ALLOWED_INPUTS.has(extname(path).toLowerCase()) ||
        ['.pdf', '.ppt', '.pptx'].includes(extname(path).toLowerCase()),
    )
  )
    fail('INVALID_NOTES', 'Page notes require one confirmed image and one text value per page')
  for (const text of notes) {
    if (
      typeof text !== 'string' ||
      Buffer.byteLength(text) > 1024 * 1024 ||
      // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
      /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/u.test(text) ||
      /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u.test(text)
    )
      fail(
        'INVALID_NOTES',
        'A page note contains unsupported XML characters or exceeds the text size limit',
      )
  }
}

export class Image2PptRunner {
  private readonly runtime: RuntimeModule
  private readonly root: string
  private readonly environmentProvider?: NodeJS.ProcessEnv | (() => NodeJS.ProcessEnv)
  private readonly timeoutMs: number
  private readonly maxOutputBytes: number
  private readonly verifyWorkerStarted?: Image2PptRunnerOptions['verifyWorkerStarted']
  private readonly locks = new Map<string, Promise<void>>()

  constructor(options: Image2PptRunnerOptions) {
    if (!isAbsolute(options.managedRoot) || !isAbsolute(options.runtimeModulePath))
      fail('INVALID_ARGUMENT', 'The managed root and runtime module paths must be absolute')
    this.root = resolve(options.managedRoot)
    this.environmentProvider = options.environment

    this.buildEnvironment()
    this.timeoutMs = boundedInteger(options.timeoutMs, 600_000, 1_000, 1_800_000)
    this.maxOutputBytes = boundedInteger(
      options.maxOutputBytes,
      2 * 1024 * 1024,
      1_024,
      16 * 1024 * 1024,
    )
    this.verifyWorkerStarted = options.verifyWorkerStarted
    const requireRuntime = createRequire(join(process.cwd(), '__image2ppt_loader__.cjs'))
    this.runtime = requireRuntime(options.runtimeModulePath) as RuntimeModule
    if (
      typeof this.runtime.buildCommand !== 'function' ||
      typeof this.runtime.makeEnvironment !== 'function'
    )
      fail('INVALID_RUNTIME', 'The Image2PPT runtime module has an invalid interface')
  }

  private buildEnvironment(): NodeJS.ProcessEnv {
    const resolved: NodeJS.ProcessEnv = {}
    for (const [key, value] of Object.entries(process.env)) {
      if (SYSTEM_ENV_KEYS.has(key.toUpperCase())) resolved[key] = value
    }
    const extra =
      typeof this.environmentProvider === 'function'
        ? this.environmentProvider()
        : (this.environmentProvider ?? {})
    for (const [key, value] of Object.entries(extra)) {
      if (value === undefined) continue
      if (!SYSTEM_ENV_KEYS.has(key.toUpperCase()) && !CONFIG_ENV_KEYS.has(key.toUpperCase()))
        fail(
          'INVALID_ENVIRONMENT',
          `Environment variable ${key} is not allowed for the Image2PPT runtime`,
        )
      const existingKey = Object.keys(resolved).find(
        (item) => item.toUpperCase() === key.toUpperCase(),
      )
      if (existingKey && existingKey !== key) delete resolved[existingKey]
      resolved[CONFIG_ENV_KEYS.has(key.toUpperCase()) ? key.toUpperCase() : key] = value
    }
    return resolved
  }

  private async rootDir(): Promise<string> {
    await mkdir(this.root, { recursive: true })
    return realpath(this.root)
  }

  private async runDir(runId: string): Promise<string> {
    if (!runIdPattern.test(runId)) fail('INVALID_RUN', 'Invalid managed Image2PPT run ID')
    const root = await this.rootDir()
    const directory = join(root, runId)
    const entry = await lstat(directory)
    if (!entry.isDirectory() || entry.isSymbolicLink() || (await realpath(directory)) !== directory)
      fail('INVALID_RUN', 'The run directory must be an ordinary managed directory')
    return directory
  }

  private async noLinks(directory: string): Promise<void> {
    let count = 0
    const pending = [directory]
    while (pending.length) {
      const current = pending.pop() as string
      try {
        for (const entry of await readdir(current, { withFileTypes: true })) {
          if (++count > 100_000) fail('RUN_LIMIT', 'The run contains too many files')
          if (entry.isSymbolicLink()) fail('PATH_ESCAPE', 'Symbolic links are not allowed in a managed run')
          if (entry.isDirectory()) pending.push(join(current, entry.name))
        }
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error

        const names = await readdir(current).catch((failure: NodeJS.ErrnoException) => {
          if (current !== directory && failure.code === 'ENOENT') return []
          throw failure
        })
        for (const name of names) {
          if (++count > 100_000) fail('RUN_LIMIT', 'The run contains too many files')
          const path = join(current, name)
          const entry = await lstat(path).catch((failure: NodeJS.ErrnoException) => {
            if (failure.code === 'ENOENT') return undefined
            throw failure
          })
          if (entry?.isSymbolicLink()) fail('PATH_ESCAPE', 'Symbolic links are not allowed in a managed run')
          if (entry?.isDirectory()) pending.push(path)
        }
      }
    }
  }

  private withLock<T>(runId: string, action: () => Promise<T>): Promise<T> {
    return this.withKeyLock(runId, action)
  }

  private withPageLock<T>(runId: string, id: string, action: () => Promise<T>): Promise<T> {
    return this.withKeyLock(`${runId}\0page:${id}`, action)
  }

  private async withKeyLock<T>(key: string, action: () => Promise<T>): Promise<T> {
    const previous = this.locks.get(key) ?? Promise.resolve()
    let release!: () => void
    const current = new Promise<void>((resolveLock) => {
      release = resolveLock
    })
    const tail = previous.then(() => current)
    this.locks.set(key, tail)
    await previous
    try {
      return await action()
    } finally {
      release()
      if (this.locks.get(key) === tail) this.locks.delete(key)
    }
  }

  private async boundedRead(path: string, maxBytes: number): Promise<Buffer> {
    const info = await lstat(path)
    if (!info.isFile() || info.isSymbolicLink() || info.size > maxBytes)
      fail('FILE_LIMIT', 'The requested run file is not a bounded regular file')
    const bytes = await readFile(path)
    if (bytes.length > maxBytes) fail('FILE_LIMIT', 'The requested run file exceeds its size limit')
    return bytes
  }

  private async jsonValue(path: string, parseRetries = 0): Promise<unknown> {
    for (let attempt = 0; ; attempt++) {
      try {
        return JSON.parse((await this.boundedRead(path, MAX_JSON_BYTES)).toString('utf8'))
      } catch (error) {
        if (error instanceof Image2PptRunnerError) throw error
        if (!(error instanceof SyntaxError) || attempt >= parseRetries)
          fail('INVALID_STATE', `Unable to read managed JSON file: ${basename(path)}`)

        await new Promise<void>((done) => setTimeout(done, 15 * (attempt + 1)))
      }
    }
  }

  private async json(path: string, parseRetries = 0): Promise<Record<string, unknown>> {
    return object(await this.jsonValue(path, parseRetries), 'Expected a JSON object')
  }

  private async readRunIndexes(runId: string, runDir: string, parseRetries = 0) {
    const jobs = await this.json(join(runDir, 'page_jobs.json'), parseRetries)
    if (jobs.run_id !== runId || !Array.isArray(jobs.pages) || jobs.pages.length < 1 || jobs.pages.length > 10_000)
      fail('INVALID_STATE', 'The upstream page job list is invalid')
    const deck = await this.json(join(runDir, 'deck_manifest.json'), parseRetries)
    if (
      deck.run_id !== runId ||
      deck.notes_manifest !== 'notes_manifest.json' ||
      deck.page_count !== jobs.pages.length ||
      typeof deck.output !== 'string' ||
      !/^final\/[A-Za-z0-9_.-]+\.pptx$/i.test(deck.output) ||
      !Array.isArray(deck.pages) ||
      deck.pages.length !== jobs.pages.length
    )
      fail('INVALID_STATE', 'The upstream deck manifest is outside the managed run contract')
    return { jobs, jobPages: jobs.pages, deckPages: deck.pages }
  }

  private async validatePageEntry(
    runId: string, runDir: string, index: number, rawJob: unknown, rawDeckEntry: unknown, scanPage: boolean,
  ): Promise<Image2PptPageInfo> {
    const id = `page_${String(index + 1).padStart(3, '0')}`
    const prefix = `pages/${id}`
    const job = object(rawJob, 'Invalid upstream page job')
    if (job.page_id !== id || job.page_dir !== prefix || typeof job.status !== 'string' || job.page_index !== index + 1)
      fail('INVALID_STATE', 'Upstream page identity or directory is invalid')
    for (const [key, name] of [
      ['source', 'source.png'],
      ['page_request', 'page_request.json'],
      ['manifest', 'manifest.json'],
      ['validation', 'validation.json'],
    ]) {
      if (job[key] !== `${prefix}/${name}`)
        fail('PATH_ESCAPE', `Invalid upstream page ${key} path`)
    }
    const entry = object(rawDeckEntry, 'Invalid upstream deck page')
    if (
      entry.page_id !== id || entry.page_index !== index + 1 || entry.page_dir !== prefix ||
      entry.source_image !== `${prefix}/source.png` || entry.manifest !== `${prefix}/manifest.json` ||
      entry.validation !== `${prefix}/validation.json`
    )
      fail('PATH_ESCAPE', 'The upstream deck page does not match its managed page directory')
    const directory = join(runDir, 'pages', id)
    if (!(await lstat(directory)).isDirectory() || (await realpath(directory)) !== directory)
      fail('PATH_ESCAPE', 'The page directory is outside its managed run')
    if (scanPage) await this.noLinks(directory)
    const request = await this.json(join(directory, 'page_request.json'))
    if (
      request.run_id !== runId || request.page_id !== id || request.page_dir !== directory ||
      request.allowed_write_scope !== directory || request.source_image !== join(directory, 'source.png')
    )
      fail('PATH_ESCAPE', 'The page request does not match its managed page directory')
    return { pageId: id, pageDir: directory, status: job.status, job }
  }

  private async inspect(runId: string): Promise<Image2PptRunInfo> {
    const runDir = await this.runDir(runId)
    await this.noLinks(runDir)
    const { jobs, jobPages, deckPages } = await this.readRunIndexes(runId, runDir)
    const pages: Image2PptPageInfo[] = []
    for (let index = 0; index < jobPages.length; index++)
      pages.push(await this.validatePageEntry(runId, runDir, index, jobPages[index], deckPages[index], false))
    return { runId, runDir, jobs, pages }
  }

  private async inspectPage(runId: string, id: string): Promise<{ runDir: string; page: Image2PptPageInfo }> {
    pageId(id)
    const runDir = await this.runDir(runId)
    const parent = join(runDir, 'pages')
    if (!(await lstat(parent)).isDirectory() || (await realpath(parent)) !== parent)
      fail('PATH_ESCAPE', 'The pages directory must be an ordinary managed directory')
    const { jobPages, deckPages } = await this.readRunIndexes(runId, runDir, 2)
    const index = Number(id.slice('page_'.length)) - 1
    if (!Number.isSafeInteger(index) || index < 0 || index >= jobPages.length ||
        id !== `page_${String(index + 1).padStart(3, '0')}`)
      fail('INVALID_PAGE', 'The page does not exist in the upstream job list')
    const page = await this.validatePageEntry(runId, runDir, index, jobPages[index], deckPages[index], true)
    return { runDir, page }
  }

  private getPage(runId: string, id: string): Promise<{ runDir: string; page: Image2PptPageInfo }> {
    return this.inspectPage(runId, id)
  }

  private async assertWriter(runId: string, id: string, actor: string): Promise<Image2PptPageInfo> {
    workerId(actor)
    const { page } = await this.getPage(runId, id)
    const dispatch = object(page.job.dispatch, 'The page has no active worker')
    if (page.status !== 'dispatched' || dispatch.agent_id !== actor)
      fail('WORKER_MISMATCH', 'The upstream page is not dispatched to this worker')
    return page
  }

  private async atomicJson(path: string, data: unknown): Promise<void> {
    object(data, 'Expected a JSON object')
    let body: string
    try {
      body = `${JSON.stringify(data, null, 2)}\n`
    } catch {
      return fail('INVALID_ARGUMENT', 'The JSON value cannot be serialized')
    }
    if (Buffer.byteLength(body) > MAX_JSON_BYTES)
      fail('FILE_LIMIT', 'The JSON document exceeds its size limit')
    await this.atomicBytes(path, Buffer.from(body))
  }

  private async atomicBytes(path: string, bytes: Uint8Array): Promise<void> {
    const temporary = `${path}.${randomUUID()}.tmp`
    const file = await open(temporary, 'wx', 0o600)
    try {
      await file.writeFile(bytes)
      await file.sync()
    } finally {
      await file.close()
    }
    await rename(temporary, path)
  }

  private async configSecrets(configHome: string): Promise<string[]> {
    const path = join(configHome, 'config.yaml')
    let source: string
    try {
      source = (await this.boundedRead(path, 1024 * 1024)).toString('utf8')
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ENOENT') return []
      throw error
    }
    const secrets: string[] = []
    for (const line of source.split(/\r?\n/)) {
      const match = /^\s*(?:OPENAI_API_KEY|PADDLE_OCR_TOKEN)\s*:\s*(.*?)\s*$/.exec(line)
      if (!match) continue
      const value = match[1]
      if (!value || value === 'null' || value === '~') continue
      if (value.startsWith('|') || value.startsWith('>'))
        fail(
          'INVALID_ENVIRONMENT',
          'Multiline credential values in the Image2PPT config cannot be safely redacted',
        )
      if (value.startsWith('"')) {
        try {
          const parsed: unknown = JSON.parse(value)
          if (typeof parsed !== 'string') throw new Error()
          secrets.push(parsed)
        } catch {
          fail('INVALID_ENVIRONMENT', 'A quoted Image2PPT credential could not be safely redacted')
        }
      } else if (value.startsWith("'")) {
        if (!value.endsWith("'"))
          fail('INVALID_ENVIRONMENT', 'A quoted Image2PPT credential could not be safely redacted')
        secrets.push(value.slice(1, -1).replace(/''/g, "'"))
      } else secrets.push(value.replace(/\s+#.*$/, ''))
    }
    return secrets
  }

  private async invoke(
    operation: RuntimeOperation,
    args: string[],
    cwd: string,
    signal?: AbortSignal,
  ): Promise<Image2PptProcessResult> {
    if (signal?.aborted)
      return { operation, status: 'cancelled', exitCode: null, stdout: '', stderr: '' }
    const tmp = join(cwd, 'tmp')
    await mkdir(tmp, { recursive: true })
    const tempStat = await lstat(tmp)
    if (!tempStat.isDirectory() || tempStat.isSymbolicLink() || (await realpath(tmp)) !== tmp)
      fail('PATH_ESCAPE', 'The runtime temporary directory must stay inside the managed directory')
    const baseEnv = this.buildEnvironment()
    const configHome =
      baseEnv.IMAGE2PPT_CONFIG_HOME || join(await this.rootDir(), 'config')
    if (!baseEnv.IMAGE2PPT_CONFIG_HOME) await mkdir(configHome, { recursive: true })
    const configSecrets = await this.configSecrets(configHome)
    const env = this.runtime.makeEnvironment({
      ...baseEnv,
      IMAGE2PPT_CONFIG_HOME: configHome,
      TEMP: tmp,
      TMP: tmp,
      TMPDIR: tmp,
    })
    const command = this.runtime.buildCommand(operation, args)
    if (
      !isAbsolute(command.file) ||
      !Array.isArray(command.args) ||
      command.args.some((arg) => typeof arg !== 'string')
    )
      fail('INVALID_RUNTIME', 'The Image2PPT runtime returned an invalid command')
    return new Promise<Image2PptProcessResult>((resolveResult) => {
      const chunks: { out: Buffer[]; err: Buffer[] } = { out: [], err: [] }
      let size = 0
      let reason: Image2PptProcessStatus | undefined
      let settled = false
      let fallback: ReturnType<typeof setTimeout> | undefined
      let taskkillFailed = false
      const child = spawn(command.file, command.args, {
        cwd,
        env,
        windowsHide: true,
        shell: false,
        detached: process.platform !== 'win32',
        stdio: ['ignore', 'pipe', 'pipe'],
      })
      const finish = (
        status: Image2PptProcessStatus,
        exitCode: number | null,
        extra = '',
      ): void => {
        if (settled) return
        settled = true
        clearTimeout(timer)
        if (fallback) clearTimeout(fallback)
        signal?.removeEventListener('abort', abort)
        resolveResult({
          operation,
          status,
          exitCode,
          stdout: redact(Buffer.concat(chunks.out).toString('utf8'), env, configSecrets),
          stderr: redact(Buffer.concat(chunks.err).toString('utf8') + extra, env, configSecrets),
        })
      }
      const stop = (why: Image2PptProcessStatus): void => {
        if (reason || settled) return
        reason = why
        if (child.pid && child.exitCode === null && child.signalCode === null) {
          if (process.platform === 'win32') {
            const taskkill = join(
              process.env.SystemRoot || 'C:\\Windows',
              'System32',
              'taskkill.exe',
            )
            const killer = spawn(taskkill, ['/PID', String(child.pid), '/T', '/F'], {
              windowsHide: true,
              stdio: 'ignore',
            })
            killer.on('error', () => {
              taskkillFailed = true
              child.kill()
            })
            killer.on('exit', (code) => {
              if (code !== 0 && child.exitCode === null) {
                taskkillFailed = true
                child.kill()
              }
            })
          } else {
            try {
              process.kill(-child.pid, 'SIGKILL')
            } catch {
              taskkillFailed = true
              child.kill('SIGKILL')
            }
          }
        }
        fallback = setTimeout(() => {
          child.kill('SIGKILL')
          finish('termination_failed', null, '\nProcess tree did not close after termination')
        }, 10_000)
      }
      const abort = (): void => stop('cancelled')
      const timer = setTimeout(() => stop('timed_out'), this.timeoutMs)
      const consume = (stream: 'out' | 'err', chunk: Buffer): void => {
        const remaining = Math.max(0, this.maxOutputBytes - size)
        if (remaining) chunks[stream].push(chunk.subarray(0, remaining))
        size += chunk.length
        if (size > this.maxOutputBytes) stop('output_limit')
      }
      child.stdout.on('data', (chunk: Buffer) => consume('out', chunk))
      child.stderr.on('data', (chunk: Buffer) => consume('err', chunk))
      child.on('error', (error) => finish(reason ?? 'failed', null, `\n${error.message}`))
      child.on('close', (code) =>
        finish(
          taskkillFailed && reason
            ? 'termination_failed'
            : (reason ?? (code === 0 ? 'succeeded' : 'failed')),
          code,
        ),
      )
      signal?.addEventListener('abort', abort, { once: true })
      if (signal?.aborted) abort()
    })
  }

  async doctor(signal?: AbortSignal): Promise<Image2PptProcessResult> {
    return this.invoke('doctor', [], await this.rootDir(), signal)
  }

  async prepare(options: Image2PptPrepareOptions): Promise<Image2PptPrepareResult> {
    if (
      options.confirmed !== true ||
      !Array.isArray(options.inputPaths) ||
      !options.inputPaths.length ||
      options.inputPaths.length > 200
    )
      fail('INVALID_ARGUMENT', 'Confirmed input files are required')
    if (
      !['builtin-imagegen', 'image2ppt-image-cli', 'openai-compatible-api', 'neuprose-image'].includes(
        options.imageBackend,
      )
    )
      fail('INVALID_ARGUMENT', 'An explicit supported image backend is required')
    if (options.pageNotes !== undefined) validatePageNotes(options.pageNotes, options.inputPaths)
    const concurrency = boundedInteger(options.maxConcurrentPages, 6, 1, 64)
    const dpi = boundedInteger(options.dpi, 180, 36, 600)
    const doctor = await this.doctor(options.signal)
    if (doctor.status !== 'succeeded') return { doctor }
    let doctorPayload: Record<string, unknown>
    try {
      doctorPayload = object(JSON.parse(doctor.stdout), 'Invalid doctor result')
    } catch {
      return {
        doctor: { ...doctor, status: 'failed', stderr: `${doctor.stderr}\nInvalid doctor JSON` },
      }
    }
    if (doctorPayload.ok !== true) return { doctor: { ...doctor, status: 'failed' } }
    const root = await this.rootDir()
    const runId = `run-${randomUUID()}`
    const runDir = join(root, runId)
    await mkdir(runDir)
    const inputs = join(runDir, 'confirmed-inputs')
    await mkdir(inputs)
    let total = 0
    const staged: string[] = []
    for (let index = 0; index < options.inputPaths.length; index++) {
      if (options.signal?.aborted)
        return {
          doctor,
          runId,
          runDir,
          result: {
            operation: 'prepare',
            status: 'cancelled',
            exitCode: null,
            stdout: '',
            stderr: '',
          },
        }
      const source = options.inputPaths[index]
      if (typeof source !== 'string' || !isAbsolute(source))
        fail('INVALID_ARGUMENT', 'Confirmed input paths must be absolute')
      const extension = extname(source).toLowerCase()
      if (!ALLOWED_INPUTS.has(extension))
        fail('INVALID_ARGUMENT', 'Unsupported input file extension')
      const info = await lstat(source)
      if (!info.isFile() || info.isSymbolicLink() || info.size < 1 || info.size > MAX_INPUT_BYTES)
        fail('FILE_LIMIT', 'Each confirmed input must be a bounded regular file')
      total += info.size
      if (total > MAX_INPUT_TOTAL)
        fail('FILE_LIMIT', 'Confirmed inputs exceed the total size limit')
      const destination = join(inputs, `${String(index + 1).padStart(4, '0')}${extension}`)
      await copyFile(source, destination, constants.COPYFILE_EXCL)
      staged.push(destination)
    }
    const args = [
      ...staged,
      '--job-dir',
      runDir,
      '--image-backend',
      options.imageBackend,
      '--max-concurrent-pages',
      String(concurrency),
      '--dpi',
      String(dpi),
      ...(options.noTextHints ? ['--no-text-hints'] : []),
    ]
    const result = await this.invoke('prepare', args, runDir, options.signal)
    if (result.status === 'succeeded') {
      const run = await this.inspect(runId)
      if (options.pageNotes !== undefined) await this.attachConfirmedNotes(run, options.pageNotes)
    }
    return { doctor, runId, runDir, result }
  }

  private async attachConfirmedNotes(
    run: Image2PptRunInfo,
    notes: readonly string[],
  ): Promise<void> {
    if (
      run.pages.length !== notes.length ||
      run.pages.some((page, index) => page.job.page_index !== index + 1)
    )
      fail('INVALID_NOTES', 'The prepared page order differs from the confirmed notes order')
    const path = join(run.runDir, 'notes_manifest.json')
    const manifest = await this.json(path)
    if (!Array.isArray(manifest.notes) || manifest.notes.length)
      fail('INVALID_NOTES', 'Prepared inputs already contain notes and cannot be overwritten')
    const entries: Record<string, unknown>[] = []
    for (let index = 0; index < notes.length; index++) {
      const text = notes[index]
      if (!text) continue
      const page = run.pages[index]
      const directory = join(run.runDir, 'input', 'notes', page.pageId)
      await mkdir(directory, { recursive: true })
      await this.atomicBytes(join(directory, 'notesSlide.xml'), Buffer.from(notesXml(text)))
      entries.push({
        page_index: index + 1,
        text,
        text_sha256: createHash('sha256').update(text, 'utf8').digest('hex'),
        notes_xml: `input/notes/${page.pageId}/notesSlide.xml`,
      })
    }
    await this.atomicJson(path, { ...manifest, notes: entries })
  }

  async inspectRun(runId: string): Promise<Image2PptRunInfo> {
    return this.withLock(runId, () => this.inspect(runId))
  }

  async readPageInfo(runId: string, id: string): Promise<Image2PptPageInfo> {
    return this.withPageLock(runId, id, async () => (await this.getPage(runId, id)).page)
  }

  async readPage(
    runId: string,
    id: string,
  ): Promise<{
    page: Image2PptPageInfo
    request: Record<string, unknown>
    source: { mime: 'image/png'; bytes: Buffer }
  }> {
    return this.withPageLock(runId, id, async () => {
      const { page } = await this.getPage(runId, id)
      return {
        page,
        request: await this.json(join(page.pageDir, 'page_request.json')),
        source: {
          mime: 'image/png',
          bytes: await this.boundedRead(join(page.pageDir, 'source.png'), MAX_IMAGE_BYTES),
        },
      }
    })
  }

  async readPageQa(runId: string, id: string): Promise<Record<string, unknown>> {
    return this.withPageLock(runId, id, async () => {
      const { page } = await this.getPage(runId, id)
      return this.optionalReports(page.pageDir, [
        'validation.json',
        'image2ppt_qa.json',
        'render_report.json',
        'visual-review-evidence.template.json',
        'visual-review-evidence.json',
      ], 'visual-review-evidence.template.json')
    })
  }

  async readFinalQa(runId: string): Promise<Record<string, unknown>> {
    return this.withLock(runId, async () => {
      const run = await this.inspect(runId)
      return this.optionalReports(join(run.runDir, 'final'), [
        'validation.json',
        'image2ppt_qa.json',
        'image2ppt_render_report.json',
        'visual-review-evidence.template.json',
        'visual-review-evidence.json',
      ])
    })
  }

  private async optionalReports(
    directory: string,
    names: string[],
    allowNonObject?: string,
  ): Promise<Record<string, unknown>> {
    const result: Record<string, unknown> = {}
    for (const name of names) {
      try {
        const path = join(directory, name)

        result[name] = name === allowNonObject
          ? await this.jsonValue(path)
          : await this.json(path)
      } catch (error) {
        if (
          (error as NodeJS.ErrnoException).code === 'ENOENT' ||
          (error instanceof Image2PptRunnerError &&
            error.code === 'INVALID_STATE' &&
            !(await stat(join(directory, name)).catch(() => null)))
        )
          continue
        throw error
      }
    }
    return result
  }

  async readPageRenderedImage(runId: string, id: string): Promise<Buffer> {
    return this.withPageLock(runId, id, async () => {
      const { page } = await this.getPage(runId, id)
      return this.boundedRead(join(page.pageDir, 'render', 'rendered.png'), MAX_IMAGE_BYTES)
    })
  }

  async readPageContactSheet(runId: string, id: string): Promise<Buffer> {
    return this.withPageLock(runId, id, async () => {
      const { page } = await this.getPage(runId, id)
      return this.boundedRead(join(page.pageDir, 'split_assets_contact.png'), MAX_IMAGE_BYTES)
    })
  }

  async readFinalRenderedImage(runId: string, id: string): Promise<Buffer> {
    return this.withLock(runId, async () => {
      const run = await this.inspect(runId)
      const page = run.pages.find((entry) => entry.pageId === pageId(id))
      if (!page) fail('INVALID_PAGE', 'The page does not exist in the upstream job list')
      const index = page.job.page_index
      if (!Number.isSafeInteger(index) || (index as number) < 1)
        fail('INVALID_STATE', 'Invalid upstream page index')
      const report = await this.json(join(run.runDir, 'final', 'image2ppt_render_report.json'))
      const rendered = Array.isArray(report.rendered_slides)
        ? report.rendered_slides[(index as number) - 1]
        : undefined
      if (typeof rendered !== 'string')
        fail('INVALID_STATE', 'The final render for this page is unavailable')
      const directory = join(run.runDir, 'final', 'image2ppt_render')
      const path = resolve(directory, rendered)
      if (!inside(directory, path) || (await realpath(path)) !== path)
        fail('PATH_ESCAPE', 'The final rendered image is outside the managed render directory')
      return this.boundedRead(path, MAX_IMAGE_BYTES)
    })
  }

  private async finalPptxPath(runDir: string): Promise<string> {
    const deck = await this.json(join(runDir, 'deck_manifest.json'))
    if (typeof deck.output !== 'string' || !/^final\/[A-Za-z0-9_.-]+\.pptx$/i.test(deck.output))
      fail('PATH_ESCAPE', 'The final output path is outside the expected run directory')
    const output = join(runDir, ...deck.output.split('/'))
    if ((await realpath(output)) !== output || !(await lstat(output)).isFile())
      fail('PATH_ESCAPE', 'The final output is not a managed regular file')
    return output
  }

  async finalOutput(runId: string): Promise<string> {
    return this.withLock(runId, async () => {
      const run = await this.inspect(runId)
      if (run.jobs.run_status !== 'complete')
        fail('INVALID_STATE', 'The upstream run is not complete')
      const reportPath = join(run.runDir, 'final', 'image2ppt_qa.json')
      const report = await this.json(reportPath)
      if (report.passed !== true) fail('QA_PENDING', 'Final visual QA has not passed')
      const output = await this.finalPptxPath(run.runDir)
      const reportTime = (await stat(reportPath)).mtimeMs
      const dependencies = [
        output,
        join(run.runDir, 'deck_manifest.json'),
        join(run.runDir, 'page_jobs.json'),
        join(run.runDir, 'notes_manifest.json'),
        join(run.runDir, 'pages'),
        join(run.runDir, 'input'),
      ]
      for (const dependency of dependencies) {
        if ((await this.latestModification(dependency)) >= reportTime)
          fail('QA_STALE', 'Run content changed after the final visual QA report')
      }
      return output
    })
  }

  private async latestModification(path: string): Promise<number> {
    const entry = await lstat(path)
    if (entry.isSymbolicLink())
      fail('PATH_ESCAPE', 'Symbolic links are not allowed in a managed run')
    let latest = entry.mtimeMs
    if (entry.isDirectory()) {
      for (const child of await readdir(path))
        latest = Math.max(latest, await this.latestModification(join(path, child)))
    }
    return latest
  }

  async writePageManifest(
    runId: string,
    id: string,
    actor: string,
    manifest: Record<string, unknown>,
  ): Promise<void> {
    return this.withPageLock(runId, id, async () => {
      const page = await this.assertWriter(runId, id, actor)
      await this.atomicJson(join(page.pageDir, 'manifest.json'), manifest)
    })
  }

  async writePageResult(
    runId: string,
    id: string,
    actor: string,
    result: Record<string, unknown>,
  ): Promise<void> {
    return this.withPageLock(runId, id, async () => {
      const page = await this.assertWriter(runId, id, actor)
      await this.atomicJson(join(page.pageDir, 'page_result.json'), result)
    })
  }

  async writePageReviewEvidence(
    runId: string,
    id: string,
    actor: string,
    evidence: Record<string, unknown>,
  ): Promise<void> {
    return this.withPageLock(runId, id, async () => {
      const page = await this.assertWriter(runId, id, actor)
      await this.atomicJson(join(page.pageDir, 'visual-review-evidence.json'), evidence)
    })
  }

  async writePageAsset(
    runId: string,
    id: string,
    actor: string,
    name: string,
    bytes: Uint8Array,
  ): Promise<string> {
    return this.withPageLock(runId, id, async () => {
      const page = await this.assertWriter(runId, id, actor)
      if (!/^[A-Za-z0-9][A-Za-z0-9_.-]{0,127}$/.test(name) || name === '.' || name === '..')
        fail('INVALID_ARGUMENT', 'Asset names must be simple page-local file names')
      if (!(bytes instanceof Uint8Array) || !bytes.byteLength || bytes.byteLength > MAX_IMAGE_BYTES)
        fail('FILE_LIMIT', 'Page asset bytes exceed the permitted size')
      const directory = join(page.pageDir, 'assets')
      await mkdir(directory, { recursive: true })
      await this.atomicBytes(join(directory, name), bytes)
      return `assets/${name}`
    })
  }

  async importGeneratedPageAsset(
    runId: string,
    id: string,
    actor: string,
    input: {
      bytes: Uint8Array
      extension: '.png' | '.jpg' | '.webp' | '.gif'
      role: 'asset' | 'asset_sheet' | 'clean_base'
      producer: Image2PptImageProducer
      signal?: AbortSignal
    },
  ): Promise<{ result: Image2PptProcessResult; path?: string; sha256: string; jobId: string }> {
    return this.withPageLock(runId, id, async () => {
      const page = await this.assertWriter(runId, id, actor)
      if (
        !(input.bytes instanceof Uint8Array) ||
        !input.bytes.byteLength ||
        input.bytes.byteLength > MAX_IMAGE_BYTES ||
        !['.png', '.jpg', '.webp', '.gif'].includes(input.extension) ||
        !['asset', 'asset_sheet', 'clean_base'].includes(input.role) ||
        !['builtin-imagegen', 'codex-oauth', 'openai-compatible-api', 'neuprose-image'].includes(
          input.producer?.backend,
        )
      )
        fail('INVALID_ARGUMENT', 'Invalid generated image or producer')
      const model = input.producer.model
      if (
        model !== undefined &&
        (typeof model !== 'string' ||
          !model.trim() ||
          model.length > 256 ||
          model.startsWith('-') ||
          // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
          /[\x00-\x1f\x7f]/.test(model))
      )
        fail('INVALID_ARGUMENT', 'Invalid producer model')
      const fallback = input.producer.fallbackReason
      if (
        fallback !== undefined &&
        !['tool-unavailable', 'tool-error', 'input-unreadable', 'no-valid-local-output'].includes(
          fallback,
        )
      )
        fail('INVALID_ARGUMENT', 'Invalid image backend fallback reason')
      const provider = input.producer.provider
      if (input.producer.backend === 'neuprose-image') {
        if (typeof provider !== 'string' || !provider.trim() || provider.length > 256 || provider.startsWith('-') ||
          // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
          /[\x00-\x1f\x7f]/.test(provider) || !model || fallback)
          fail('INVALID_ARGUMENT', 'Neuprose image imports require the actual provider and model without a fallback reason')
      } else if (provider !== undefined) fail('INVALID_ARGUMENT', 'Provider is only valid for Neuprose image imports')
      const sha256 = createHash('sha256').update(input.bytes).digest('hex')
      const name = `${sha256}${input.extension}`,
        relativePath = `assets/${name}`,
        jobId = `asset-${sha256}`
      const directory = join(page.pageDir, 'assets')
      await mkdir(directory, { recursive: true })
      const source = join(directory, name)
      await this.atomicBytes(source, input.bytes)
      const runDir = await this.runDir(runId)
      const args = [
        'import',
        page.pageDir,
        '--job-id',
        jobId,
        '--source-image',
        source,
        '--dest',
        relativePath,
        '--role',
        input.role,
        '--backend',
        input.producer.backend,
        ...(model ? ['--model', model] : []),
        ...(fallback ? ['--fallback-reason', fallback] : []),
        ...(provider ? ['--provider', provider, '--source-sha256', sha256] : []),
      ]
      const result = await this.invoke('image', args, runDir, input.signal)
      if (result.status !== 'succeeded') return { result, sha256, jobId }
      const jobs = await this.json(join(page.pageDir, 'imagegen-jobs.json'))
      const recorded = Array.isArray(jobs.jobs)
        ? (jobs.jobs.find(
            (job) =>
              job && typeof job === 'object' && (job as Record<string, unknown>).job_id === jobId,
          ) as Record<string, unknown> | undefined)
        : undefined
      if (
        !recorded ||
        recorded.status !== 'recorded' ||
        recorded.output !== relativePath ||
        recorded.output_sha256 !== sha256 ||
        recorded.backend !== input.producer.backend ||
        recorded.role !== input.role ||
        (provider !== undefined && (recorded.provider !== provider || recorded.model !== model || recorded.source_sha256 !== sha256))
      )
        fail(
          'INVALID_STATE',
          'The upstream generated image record does not match the imported asset',
        )
      return { result, path: relativePath, sha256, jobId }
    })
  }

  async processAssetSheet(
    runId: string,
    id: string,
    actor: string,
    input: {
      jobId: string
      skipChroma?: boolean
      despill?: boolean
      assetNames?: readonly string[]
      splitMinArea?: number
      signal?: AbortSignal
    },
  ): Promise<{
    result: Image2PptProcessResult
    jobId: string
    sourcePaths: string[]
    derivedAssets: Array<{ path: string; sha256: string }>
  }> {
    return this.withPageLock(runId, id, async () => {
      const page = await this.assertWriter(runId, id, actor)
      if (
        typeof input.jobId !== 'string' ||
        !/^[A-Za-z0-9_.-]{1,128}$/.test(input.jobId) ||
        input.jobId === '.' ||
        input.jobId === '..' ||
        input.jobId.includes('..')
      )
        fail('INVALID_ARGUMENT', 'Invalid asset sheet job ID')
      if (
        input.assetNames !== undefined &&
        (!Array.isArray(input.assetNames) ||
          !input.assetNames.length ||
          input.assetNames.length > 32 ||
          input.assetNames.some((n) => typeof n !== 'string' || !/^[A-Za-z0-9_-]{1,64}$/.test(n)))
      )
        fail('INVALID_ARGUMENT', 'Invalid asset names for sheet splitting: provide 1-32 names, each matching ASCII [A-Za-z0-9_-]{1,64}')
      if (
        input.splitMinArea !== undefined &&
        (!Number.isSafeInteger(input.splitMinArea) || input.splitMinArea < 16 || input.splitMinArea > 100000)
      )
        fail('INVALID_ARGUMENT', 'Invalid split minimum area')
      const runDir = await this.runDir(runId)
      const args = ['process-sheet', page.pageDir, '--job-id', input.jobId]
      const readRecordedJob = async () => {
        const jobs = await this.json(join(page.pageDir, 'imagegen-jobs.json'))
        return Array.isArray(jobs.jobs)
          ? (jobs.jobs.find(
              (job) =>
                job && typeof job === 'object' && (job as Record<string, unknown>).job_id === input.jobId,
            ) as Record<string, unknown> | undefined)
          : undefined
      }
      if (input.skipChroma) {
        const recorded = await readRecordedJob()
        if (typeof recorded?.output !== 'string' || !recorded.output.trim())
          fail('INVALID_STATE', `Cannot skip chroma: imagegen-jobs.json must record an output for asset sheet job "${input.jobId}". Import the transparent sheet first.`)
        args.push('--skip-chroma', '--alpha', recorded.output)
      } else args.push('--force-chroma')
      if (input.despill) args.push('--despill')
      if (input.assetNames?.length) args.push('--asset-names', input.assetNames.join(','))
      if (input.splitMinArea !== undefined) args.push('--split-min-area', String(input.splitMinArea))
      const result = await this.invoke('image', args, runDir, input.signal)
      if (result.status !== 'succeeded') {
        return { result, jobId: input.jobId, sourcePaths: [], derivedAssets: [] }
      }
      const recorded = await readRecordedJob()
      if (!recorded || recorded.status !== 'processed' || !Array.isArray(recorded.derived_assets))
        fail('INVALID_STATE', 'The processed asset sheet record is missing derived assets')
      const sourcePaths: string[] = []
      if (typeof recorded.output === 'string' && recorded.output.startsWith('assets/'))
        sourcePaths.push(recorded.output)
      if (typeof recorded.alpha === 'string' && recorded.alpha !== recorded.output && recorded.alpha.startsWith('assets/'))
        sourcePaths.push(recorded.alpha)
      const derivedAssets: Array<{ path: string; sha256: string }> = []
      for (const item of recorded.derived_assets) {
        if (
          !item ||
          typeof item !== 'object' ||
          typeof (item as Record<string, unknown>).path !== 'string' ||
          typeof (item as Record<string, unknown>).sha256 !== 'string'
        )
          fail('INVALID_STATE', 'Invalid derived asset record')
        const rel = (item as Record<string, unknown>).path as string
        if (!rel.startsWith('assets/') || rel.includes('..'))
          fail('PATH_ESCAPE', 'Derived asset path escaped page assets directory')
        derivedAssets.push({ path: rel, sha256: (item as Record<string, unknown>).sha256 as string })
      }
      if (!derivedAssets.length || !sourcePaths.length)
        fail('INVALID_STATE', 'Asset sheet processing produced no valid split assets')
      return { result, jobId: input.jobId, sourcePaths, derivedAssets }
    })
  }

  async writeFinalReviewEvidence(runId: string, evidence: Record<string, unknown>): Promise<void> {
    return this.withLock(runId, async () => {
      const run = await this.inspect(runId)
      const final = join(run.runDir, 'final')
      if (!(await lstat(final)).isDirectory())
        fail('INVALID_STATE', 'Final assembly has not produced its output directory')
      await this.atomicJson(join(final, 'visual-review-evidence.json'), evidence)
    })
  }

  async next(runId: string, signal?: AbortSignal): Promise<Image2PptProcessResult> {
    return this.withLock(runId, async () => {
      const run = await this.inspect(runId)
      return this.invoke('next', [run.runDir, '--json'], run.runDir, signal)
    })
  }

  async workerPrompt(
    runId: string,
    id: string,
    signal?: AbortSignal,
  ): Promise<{ result: Image2PptProcessResult; promptFile: string; prompt?: string }> {
    return this.withPageLock(runId, id, async () => {
      const { runDir, page } = await this.getPage(runId, id)
      const promptFile = join(page.pageDir, 'worker-prompt.md')
      const result = await this.invoke(
        'worker-prompt',
        [runDir, '--page', id, '--out', promptFile],
        runDir,
        signal,
      )
      return {
        result,
        promptFile,
        ...(result.status === 'succeeded'
          ? { prompt: (await this.boundedRead(promptFile, MAX_JSON_BYTES)).toString('utf8') }
          : {}),
      }
    })
  }

  async workerEnvironment(runId: string, id: string): Promise<NodeJS.ProcessEnv> {
    return this.withPageLock(runId, id, async () => {
      const { page } = await this.getPage(runId, id)
      const temporary = join(page.pageDir, 'tmp')
      await mkdir(temporary, { recursive: true })
      const info = await lstat(temporary)
      if (!info.isDirectory() || info.isSymbolicLink() || (await realpath(temporary)) !== temporary)
        fail('PATH_ESCAPE', 'The worker temporary directory must stay inside its page')
      const baseEnv = this.buildEnvironment()
      const configHome =
        baseEnv.IMAGE2PPT_CONFIG_HOME || join(await this.rootDir(), 'config')
      if (!baseEnv.IMAGE2PPT_CONFIG_HOME) await mkdir(configHome, { recursive: true })
      return this.runtime.makeEnvironment({
        ...baseEnv,
        IMAGE2PPT_CONFIG_HOME: configHome,
        TEMP: temporary,
        TMP: temporary,
        TMPDIR: temporary,
      })
    })
  }

  async dispatch(
    runId: string,
    id: string,
    actor: string,
    signal?: AbortSignal,
  ): Promise<Image2PptProcessResult> {
    return this.withLock(runId, async () => {
      const { runDir, page } = await this.getPage(runId, id)
      workerId(actor)
      if (
        !this.verifyWorkerStarted ||
        !(await this.verifyWorkerStarted({ runId, pageId: id, workerId: actor }))
      )
        fail(
          'WORKER_NOT_STARTED',
          'The host did not verify that this page worker was actually started',
        )
      return this.invoke(
        'dispatch',
        [
          runDir,
          '--page',
          id,
          '--agent-id',
          actor,
          '--prompt-file',
          join(page.pageDir, 'worker-prompt.md'),
        ],
        runDir,
        signal,
      )
    })
  }

  async pageBuild(
    runId: string,
    id: string,
    actor: string,
    signal?: AbortSignal,
  ): Promise<Image2PptProcessResult> {
    return this.withPageLock(runId, id, async () => {
      const page = await this.assertWriter(runId, id, actor)
      const runDir = await this.runDir(runId)
      return this.invoke('page', ['build', page.pageDir], runDir, signal)
    })
  }

  async pageContactSheet(
    runId: string,
    id: string,
    actor: string,
    signal?: AbortSignal,
  ): Promise<Image2PptProcessResult> {
    return this.withPageLock(runId, id, async () => {
      const page = await this.assertWriter(runId, id, actor)
      const runDir = await this.runDir(runId)
      return this.invoke('page', ['contact-sheet', page.pageDir], runDir, signal)
    })
  }

  async prepareQaPptx(
    runId: string,
    options: { page?: { id: string; actor: string }; signal?: AbortSignal },
  ): Promise<string> {
    const action = async () => {
      const runDir = await this.runDir(runId)
      let pptx: string
      let args: string[]
      if (options.page) {
        const page = await this.assertWriter(runId, options.page.id, options.page.actor)
        pptx = join(page.pageDir, 'page.pptx')
        args = [pptx, '--manifest', join(page.pageDir, 'manifest.json')]
      } else {
        pptx = await this.finalPptxPath(runDir)
        args = [pptx, '--run', runDir, '--report', join(runDir, 'final', 'image2ppt_arrow_postprocess.json')]
      }
      if ((await realpath(pptx)) !== pptx || !(await lstat(pptx)).isFile())
        fail('PATH_ESCAPE', 'The QA PPTX must be a managed regular file')
      const result = await this.invoke('prepare-qa-pptx', args, runDir, options.signal)
      if (result.status !== 'succeeded' || result.exitCode !== 0)
        fail('RENDER_FAILED', 'Could not prepare native arrow geometry for the Image2PPT host render')
      return pptx
    }
    return options.page ? this.withPageLock(runId, options.page.id, action) : this.withLock(runId, action)
  }

  async pageQa(
    runId: string,
    id: string,
    actor: string,
    options: Image2PptVisualReview & { existingRendered?: string } = {},
  ): Promise<Image2PptProcessResult> {
    return this.withPageLock(runId, id, async () => {
      const page = await this.assertWriter(runId, id, actor)
      const runDir = await this.runDir(runId)
      const status = options.status ?? 'needs_review'
      if (!['needs_review', 'reviewed', 'failed'].includes(status))
        fail('INVALID_ARGUMENT', 'Invalid visual review status')
      const args = [page.pageDir, '--visual-review-status', status]
      if (status === 'reviewed')
        args.push('--visual-review-evidence', join(page.pageDir, 'visual-review-evidence.json'))
      if (options.existingRendered !== undefined) args.push('--existing-rendered', options.existingRendered)
      return this.invoke('page-qa', args, runDir, options.signal)
    })
  }

  async record(
    runId: string,
    id: string,
    actor: string,
    signal?: AbortSignal,
  ): Promise<Image2PptProcessResult> {
    return this.withLock(runId, async () => {
      const page = await this.assertWriter(runId, id, actor)
      const runDir = await this.runDir(runId)
      return this.invoke(
        'record',
        [runDir, '--page', page.pageId, '--agent-id', actor],
        runDir,
        signal,
      )
    })
  }

  async reset(
    runId: string,
    id: string,
    options: { workerId?: string; confirmLost?: boolean; signal?: AbortSignal } = {},
  ): Promise<Image2PptProcessResult> {
    return this.withLock(runId, async () => {
      const { runDir } = await this.getPage(runId, id)
      const args = [runDir, '--page', id]
      if (options.workerId) args.push('--agent-id', workerId(options.workerId))
      if (options.confirmLost) args.push('--confirm-lost')
      return this.invoke('reset', args, runDir, options.signal)
    })
  }

  async finalize(runId: string, signal?: AbortSignal): Promise<Image2PptProcessResult> {
    return this.withLock(runId, async () => {
      const run = await this.inspect(runId)
      return this.invoke('finalize', [run.runDir], run.runDir, signal)
    })
  }

  async finalQa(
    runId: string,
    options: Image2PptVisualReview & { existingRenderedDir?: string } = {},
  ): Promise<Image2PptProcessResult> {
    return this.withLock(runId, async () => {
      const run = await this.inspect(runId)
      const status = options.status ?? 'needs_review'
      if (!['needs_review', 'reviewed', 'failed'].includes(status))
        fail('INVALID_ARGUMENT', 'Invalid visual review status')
      const args = [run.runDir, '--visual-review-status', status]
      if (status === 'reviewed')
        args.push(
          '--visual-review-evidence',
          join(run.runDir, 'final', 'visual-review-evidence.json'),
        )
      if (options.existingRenderedDir !== undefined) args.push('--existing-rendered-dir', options.existingRenderedDir)
      return this.invoke('final-qa', args, run.runDir, options.signal)
    })
  }
}
