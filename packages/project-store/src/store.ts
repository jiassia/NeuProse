import { createHash, randomBytes } from 'node:crypto'
import {
  appendFileSync,
  closeSync,
  existsSync,
  mkdirSync,
  openSync,
  readFileSync,
  readSync,
  realpathSync,
  renameSync,
  statSync,
  unlinkSync,
  writeFileSync,
  readdirSync,
} from 'node:fs'
import { basename, dirname, join } from 'node:path'
import type {
  ChatMeta,
  ChatMessage,
  ProjectData,
  ProjectIndex,
  ProjectInfo,
  ProjectSummary,
  TimelineEntry,
} from './types.js'

const TOOL_FIELD_MAX_CHARS = 16_000
const MAX_TOOLS_PER_MESSAGE = 64
const MAX_ATTACHMENTS_PER_MESSAGE = 32
const TOOL_NAME_MAX_CHARS = 200
const TOOL_SUMMARY_MAX_CHARS = 2_000
const ATTACHMENT_FIELD_MAX_CHARS = 1_000

function clampChatField(value: unknown, max: number): string {
  return typeof value === 'string' ? value.slice(0, max) : ''
}

function toolFieldText(value: unknown): string {
  if (typeof value === 'string') return value.slice(0, TOOL_FIELD_MAX_CHARS)
  let text: string
  try {
    text = JSON.stringify(value) ?? String(value)
  } catch {
    text = String(value)
  }
  return text.slice(0, TOOL_FIELD_MAX_CHARS)
}

const TEXT_MAX_CHARS = 32_000

const SCOPE_TEXT_MAX_CHARS = 400
const SCOPE_LABEL_MAX_CHARS = 200
const TEXT_TRUNCATED_MARK = '\n\n[truncated]'

export const MAX_PENDING_OPENING_MESSAGES = 200

function nowIso(): string {
  return new Date().toISOString()
}

function ensureDir(dir: string): void {
  if (!existsSync(dir)) mkdirSync(dir, { recursive: true })
}

const DEFAULT_CHAT_LIMIT = 200

const MAX_CHAT_LIMIT = 10_000
const MAX_CHAT_FILE_READ_BYTES = 8 * 1024 * 1024
const MAX_CHAT_FILE_HARD_CAP_BYTES = 64 * 1024 * 1024

export const MAX_PROJECT_NAME_CHARS = 128

const DEFAULT_TIMELINE_LIMIT = 20
const MAX_TIMELINE_LIMIT = 1_000

function normalizeTimelineLimit(limit: number): number {
  if (!Number.isFinite(limit)) return DEFAULT_TIMELINE_LIMIT
  const floored = Math.floor(limit)
  if (floored < 1) return 1
  if (floored > MAX_TIMELINE_LIMIT) return MAX_TIMELINE_LIMIT
  return floored
}

const SAFE_ID_PATTERN = /^[A-Za-z0-9_-]+$/

function assertSafeId(value: string, kind: 'projectId' | 'chatId'): void {
  if (typeof value !== 'string' || !SAFE_ID_PATTERN.test(value)) {
    throw new Error(
      `Invalid ${kind} "${value}": must be non-empty and match ${String(SAFE_ID_PATTERN)} (rejects "..", "/" and backslash)`,
    )
  }
}

function normalizeChatLimit(limit: number): number {
  if (!Number.isFinite(limit)) return DEFAULT_CHAT_LIMIT
  const floored = Math.floor(limit)
  if (floored < 1) return 1
  if (floored > MAX_CHAT_LIMIT) return MAX_CHAT_LIMIT
  return floored
}

export function canonicalPathKey(filePath: string): string {
  try {
    return realpathSync.native(filePath).normalize('NFC')
  } catch {

  }
  try {
    return join(realpathSync.native(dirname(filePath)), basename(filePath)).normalize('NFC')
  } catch {
    return unresolvedPathKey(filePath)
  }
}

function unresolvedPathKey(filePath: string): string {
  return filePath.normalize('NFC')
}

function hashPathKey(key: string): string {
  return createHash('sha256').update(key).digest('hex').slice(0, 16)
}

function readChatTail(filePath: string): string {
  const size = statSync(filePath).size
  if (size === 0) return ''
  const fd = openSync(filePath, 'r')
  try {
    let length = Math.min(size, MAX_CHAT_FILE_READ_BYTES - 1)
    for (;;) {
      const start = size - length
      const buffer = Buffer.allocUnsafe(length)
      const bytesRead = readSync(fd, buffer, 0, length, start)
      const window = buffer.subarray(0, bytesRead)
      if (start === 0) return window.toString('utf8')
      const boundary = Buffer.allocUnsafe(1)
      readSync(fd, boundary, 0, 1, start - 1)
      if (boundary[0] === 0x0a) return window.toString('utf8')
      const newline = window.indexOf(0x0a)

      if (newline >= 0 && newline < bytesRead - 1)
        return window.subarray(newline + 1).toString('utf8')
      if (length >= MAX_CHAT_FILE_HARD_CAP_BYTES) {
        console.warn(
          `[project-store] no record boundary within the last ${length} bytes of ${filePath}; loading an empty chat`,
        )
        return ''
      }
      console.warn(
        `[project-store] one chat record exceeds ${length} bytes in ${filePath}; reading further back`,
      )
      length = Math.min(size, length * 2, MAX_CHAT_FILE_HARD_CAP_BYTES)
    }
  } finally {
    closeSync(fd)
  }
}

function firstQuestionInFile(filePath: string): string | undefined {
  const size = statSync(filePath).size
  if (size === 0) return undefined
  const fd = openSync(filePath, 'r')
  try {
    const buffer = Buffer.allocUnsafe(Math.min(size, 8192))
    const bytesRead = readSync(fd, buffer, 0, buffer.length, 0)
    for (const line of buffer.subarray(0, bytesRead).toString('utf8').split('\n')) {
      try {
        const record = JSON.parse(line) as { role?: string; text?: string }
        if (record.role === 'user' && typeof record.text === 'string' && record.text.trim()) {
          return record.text
        }
      } catch {

      }
    }
    return undefined
  } catch {
    return undefined
  } finally {
    closeSync(fd)
  }
}

function parseChatRecords(raw: string): ChatMessage[] {
  const messages: ChatMessage[] = []
  for (const line of raw.split('\n')) {
    if (!line.trim()) continue
    try {
      const msg = JSON.parse(line) as ChatMessage

      if (
        Number.isFinite(msg.seq) &&
        typeof msg.role === 'string' &&
        typeof msg.text === 'string'
      ) {
        messages.push(msg)
      }
    } catch {
      continue
    }
  }
  return messages
}

function readAllChatRecords(filePath: string): ChatMessage[] {
  return parseChatRecords(readFileSync(filePath, 'utf8'))
}

function appendJsonLines(filePath: string, lines: string): void {
  if (!lines) return
  let prefix = ''
  try {
    const size = statSync(filePath).size
    if (size > 0) {
      const fd = openSync(filePath, 'r')
      try {
        const lastByte = Buffer.allocUnsafe(1)
        readSync(fd, lastByte, 0, 1, size - 1)
        if (lastByte[0] !== 0x0a) prefix = '\n'
      } finally {
        closeSync(fd)
      }
    }
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
  }
  appendFileSync(filePath, prefix + lines, 'utf8')
}

function mergeChatFiles(oldPath: string, newPath: string): number {
  const existing = readAllChatRecords(newPath)
  const moved = readAllChatRecords(oldPath)
  let seq = existing.reduce((m, msg) => Math.max(m, msg.seq), -1) + 1
  const movedLines = moved
    .map((message) => JSON.stringify({ ...message, seq: seq++ }) + '\n')
    .join('')
  if (movedLines) {
    const target = readFileSync(newPath)
    const boundary =
      target.length > 0 && target[target.length - 1] !== 0x0a ? Buffer.from('\n') : Buffer.alloc(0)
    const tmpPath = `${newPath}.${randomBytes(6).toString('hex')}.tmp`
    try {
      writeFileSync(tmpPath, Buffer.concat([target, boundary, Buffer.from(movedLines, 'utf8')]))
      renameSync(tmpPath, newPath)
    } catch (error) {
      try {
        unlinkSync(tmpPath)
      } catch {}
      throw error
    }
  }
  unlinkSync(oldPath)
  return seq - 1
}

function readJson<T>(filePath: string): T | null {
  try {
    if (!existsSync(filePath)) return null
    return JSON.parse(readFileSync(filePath, 'utf8')) as T
  } catch {
    return null
  }
}

function writeJson(filePath: string, data: unknown): void {
  ensureDir(dirname(filePath))
  const tmpPath = `${filePath}.${randomBytes(6).toString('hex')}.tmp`
  try {
    writeFileSync(tmpPath, JSON.stringify(data, null, 2), 'utf8')
    renameSync(tmpPath, filePath)
  } catch (error) {
    try {
      unlinkSync(tmpPath)
    } catch {}
    throw error
  }
}

export class ProjectStore {
  private baseDir: string

  constructor(userDataPath: string) {
    this.baseDir = join(userDataPath, 'projects')
  }

  private indexPath(): string {
    return join(this.baseDir, 'index.json')
  }

  private projectDir(projectId: string): string {
    assertSafeId(projectId, 'projectId')
    return join(this.baseDir, projectId)
  }

  private projectJsonPath(projectId: string): string {
    return join(this.projectDir(projectId), 'project.json')
  }

  private chatsDir(projectId: string): string {
    return join(this.projectDir(projectId), 'chats')
  }

  private chatPath(projectId: string, chatId: string): string {
    assertSafeId(chatId, 'chatId')
    return join(this.chatsDir(projectId), `${chatId}.jsonl`)
  }

  private findMapKey(
    map: Record<string, string> | undefined,
    filePath: string,
  ): string | undefined {
    if (!map) return undefined
    const key = canonicalPathKey(filePath)
    if (map[key] !== undefined) return key
    for (const alt of [filePath, unresolvedPathKey(filePath)]) {
      if (alt !== key && map[alt] !== undefined) return alt
    }
    return undefined
  }

  private static rekeyEntry(map: Record<string, string>, fromKey: string, toKey: string): void {
    if (fromKey === toKey) return
    map[toKey] = map[fromKey]!
    delete map[fromKey]
  }

  private static ownsFile(files: readonly string[], filePath: string): boolean {
    const key = canonicalPathKey(filePath)
    return files.some((f) => canonicalPathKey(f) === key)
  }

  private readonly seqCounters = new Map<string, number>()

  private seqKey(projectId: string, chatId: string): string {
    return `${projectId}:${chatId}`
  }

  private nextSeq(projectId: string, chatId: string): number {
    const key = this.seqKey(projectId, chatId)
    const cur = this.seqCounters.get(key)
    if (cur !== undefined) {
      const next = cur + 1
      this.seqCounters.set(key, next)
      return next
    }

    const existing = this.loadChat(projectId, chatId, 10_000)
    const maxSeq = existing.reduce((m, msg) => Math.max(m, msg.seq), -1)
    const next = maxSeq + 1
    this.seqCounters.set(key, next)
    return next
  }

  private readIndex(): ProjectIndex {
    return readJson<ProjectIndex>(this.indexPath()) ?? { projects: [], fileMap: {} }
  }

  private writeIndex(index: ProjectIndex): void {
    ensureDir(this.baseDir)
    writeJson(this.indexPath(), index)
  }

  private readProject(projectId: string): ProjectData | null {
    return readJson<ProjectData>(this.projectJsonPath(projectId))
  }

  private writeProject(data: ProjectData): void {
    writeJson(this.projectJsonPath(data.id), data)
  }

  ensureDefaultProject(): ProjectData {
    const existing = this.readProject('default')
    if (existing) return existing

    const now = nowIso()
    const data: ProjectData = {
      id: 'default',
      name: 'Default Project',
      createdAt: now,
      updatedAt: now,
      files: [],
    }

    const projectJson = this.projectJsonPath('default')
    if (existsSync(projectJson)) {
      const aside = `${projectJson}.corrupt-${Date.now()}`
      console.warn(`[project-store] default project.json is unreadable, moved to ${aside}`)
      renameSync(projectJson, aside)
    }
    ensureDir(this.projectDir('default'))
    this.writeProject(data)

    const index = this.readIndex()
    if (!index.projects.find((p) => p.id === 'default')) {
      index.projects.unshift({ id: data.id, name: data.name, createdAt: now, updatedAt: now })
      this.writeIndex(index)
    }
    return data
  }

  resolveProjectForFile(filePath: string): string {
    this.ensureDefaultProject()
    const index = this.readIndex()
    const key = canonicalPathKey(filePath)
    const existingKey = this.findMapKey(index.fileMap, filePath)
    if (existingKey !== undefined) {
      const projectId = index.fileMap[existingKey]!
      if (existingKey !== key) {
        ProjectStore.rekeyEntry(index.fileMap, existingKey, key)
        this.writeIndex(index)
      }
      return projectId
    }

    index.fileMap[key] = 'default'
    this.writeIndex(index)

    const proj = this.readProject('default')
    if (proj && !ProjectStore.ownsFile(proj.files, filePath)) {
      proj.files.push(filePath)
      proj.updatedAt = nowIso()
      this.writeProject(proj)
    }
    return 'default'
  }

  static chatIdForFile(filePath: string): string {
    return hashPathKey(canonicalPathKey(filePath))
  }

  private static legacyChatIdsForFile(filePath: string): string[] {
    return [...new Set([hashPathKey(filePath), hashPathKey(unresolvedPathKey(filePath))])]
  }

  private fallbackChatId(projectId: string | undefined, filePath: string): string {
    const chatId = ProjectStore.chatIdForFile(filePath)
    if (!projectId) return chatId
    if (existsSync(this.chatPath(projectId, chatId))) return chatId
    for (const legacy of ProjectStore.legacyChatIdsForFile(filePath)) {
      if (legacy !== chatId && existsSync(this.chatPath(projectId, legacy))) return legacy
    }
    return chatId
  }

  chatIdForPath(filePath: string, projectId?: string): string {
    const index = this.readIndex()
    const key = this.findMapKey(index.chatIdByPath, filePath)
    if (key !== undefined) return index.chatIdByPath![key]!
    return this.fallbackChatId(projectId, filePath)
  }

  resolveChatForFile(filePath: string): { projectId: string; chatId: string } {
    const projectId = this.resolveProjectForFile(filePath)
    const index = this.readIndex()
    const key = canonicalPathKey(filePath)
    const mappedKey = this.findMapKey(index.chatIdByPath, filePath)
    if (mappedKey !== undefined) {
      const chatId = index.chatIdByPath![mappedKey]!
      if (mappedKey !== key) {
        ProjectStore.rekeyEntry(index.chatIdByPath!, mappedKey, key)
        this.writeIndex(index)
      }
      return { projectId, chatId }
    }
    const chatId = this.fallbackChatId(projectId, filePath)
    index.chatIdByPath = { ...(index.chatIdByPath ?? {}), [key]: chatId }
    this.writeIndex(index)
    return { projectId, chatId }
  }

  knownFilePaths(): string[] {
    const index = this.readIndex()
    return [...new Set([...Object.keys(index.fileMap), ...Object.keys(index.chatIdByPath ?? {})])]
  }

  fileRenamed(oldPath: string, newPath: string): void {
    if (oldPath === newPath) return
    const index = this.readIndex()
    const oldKey = canonicalPathKey(oldPath)
    const newKey = canonicalPathKey(newPath)
    const pidKey = this.findMapKey(index.fileMap, oldPath)

    const pid = pidKey !== undefined ? index.fileMap[pidKey] : undefined
    const chatKey = this.findMapKey(index.chatIdByPath, oldPath)

    const displacedPidKey = this.findMapKey(index.fileMap, newPath)
    const displacedPid =
      displacedPidKey !== undefined && displacedPidKey !== pidKey
        ? index.fileMap[displacedPidKey]
        : undefined
    const displacedChatKey = this.findMapKey(index.chatIdByPath, newPath)
    const displacedChatId =
      displacedChatKey !== undefined && displacedChatKey !== chatKey
        ? index.chatIdByPath![displacedChatKey]
        : undefined
    if (pidKey !== undefined && pid !== undefined) {
      delete index.fileMap[pidKey]
      if (displacedPid !== undefined) delete index.fileMap[displacedPidKey!]
      index.fileMap[newKey] = pid
      if (displacedPid !== undefined && displacedPid !== pid) {
        const other = this.readProject(displacedPid)
        if (other) {
          other.files = other.files.filter((f) => canonicalPathKey(f) !== newKey)
          other.updatedAt = nowIso()
          this.writeProject(other)
        }
      }
      const proj = this.readProject(pid)
      if (proj) {
        const seen = new Set<string>()
        proj.files = proj.files
          .map((f) => (canonicalPathKey(f) === oldKey ? newPath : f))
          .filter((f) => {
            const k = canonicalPathKey(f)
            if (seen.has(k)) return false
            seen.add(k)
            return true
          })
        proj.updatedAt = nowIso()
        this.writeProject(proj)
      }
    }

    const chatId =
      chatKey !== undefined ? index.chatIdByPath![chatKey]! : this.fallbackChatId(pid, oldPath)
    if (chatKey !== undefined) delete index.chatIdByPath![chatKey]
    if (displacedChatId !== undefined) delete index.chatIdByPath![displacedChatKey!]
    index.chatIdByPath = { ...(index.chatIdByPath ?? {}), [newKey]: chatId }
    if (displacedChatId !== undefined && displacedChatId !== chatId) {
      this.trashChat(displacedPid ?? pid ?? 'default', displacedChatId)
    }
    this.writeIndex(index)
  }

  private trashChat(projectId: string, chatId: string): void {
    const src = this.chatPath(projectId, chatId)
    if (!existsSync(src)) return
    const trashDir = join(this.baseDir, '.trash')
    try {
      ensureDir(trashDir)
      renameSync(src, join(trashDir, `${projectId}-${chatId}-${Date.now()}.jsonl`))
    } catch (err) {
      console.warn('[project-store] fileRenamed move of displaced chat to trash failed:', err)
    }
    this.seqCounters.delete(this.seqKey(projectId, chatId))
  }

  private readonly pendingFirstWrite = new Map<string, ChatMessage[]>()

  private flushPending(projectId: string, chatId: string): void {

    assertSafeId(projectId, 'projectId')
    assertSafeId(chatId, 'chatId')
    const key = this.seqKey(projectId, chatId)
    const buf = this.pendingFirstWrite.get(key)
    this.pendingFirstWrite.delete(key)
    if (!buf || buf.length === 0) return
    try {
      ensureDir(this.chatsDir(projectId))
      const lines = buf.map((r) => JSON.stringify(r) + '\n').join('')
      appendJsonLines(this.chatPath(projectId, chatId), lines)
    } catch (err) {
      console.warn('[project-store] flushPending failed:', err)
    }
  }

  appendChatMessage(
    projectId: string,
    chatId: string,
    msg: Omit<ChatMessage, 'seq' | 'ts'> & { ts?: string },
  ): void {

    assertSafeId(projectId, 'projectId')
    assertSafeId(chatId, 'chatId')
    try {
      const seq = this.nextSeq(projectId, chatId)
      const ts = msg.ts ?? nowIso()
      const text =
        msg.text.length > TEXT_MAX_CHARS
          ? msg.text.slice(0, TEXT_MAX_CHARS) + TEXT_TRUNCATED_MARK
          : msg.text
      const record: ChatMessage = { seq, ts, role: msg.role, text }
      if (msg.fileRef !== undefined) record.fileRef = msg.fileRef
      if (msg.tools && msg.tools.length > 0) {

        record.tools = msg.tools.slice(0, MAX_TOOLS_PER_MESSAGE).map((t) => ({
          ...t,
          name: clampChatField(t.name, TOOL_NAME_MAX_CHARS),
          summary: clampChatField(t.summary, TOOL_SUMMARY_MAX_CHARS),
          ...(t.input !== undefined ? { input: toolFieldText(t.input) } : {}),
          ...(t.output !== undefined ? { output: toolFieldText(t.output) } : {}),
        }))
      }
      if (msg.attachments !== undefined) {
        record.attachments = msg.attachments.slice(0, MAX_ATTACHMENTS_PER_MESSAGE).map((a) => ({
          ...a,
          name: clampChatField(a.name, ATTACHMENT_FIELD_MAX_CHARS),
          ...(a.path !== undefined
            ? { path: clampChatField(a.path, ATTACHMENT_FIELD_MAX_CHARS) }
            : {}),
          ...(a.ext !== undefined
            ? { ext: clampChatField(a.ext, ATTACHMENT_FIELD_MAX_CHARS) }
            : {}),
        }))
      }
      if (msg.scope !== undefined) {
        record.scope = {
          label: clampChatField(msg.scope.label, SCOPE_LABEL_MAX_CHARS),
          ...(msg.scope.text !== undefined
            ? { text: msg.scope.text.slice(0, SCOPE_TEXT_MAX_CHARS) }
            : {}),
        }
      }

      const key = this.seqKey(projectId, chatId)
      if (msg.role !== 'assistant' && !existsSync(this.chatPath(projectId, chatId))) {
        const buf = this.pendingFirstWrite.get(key) ?? []
        buf.push(record)

        if (buf.length >= MAX_PENDING_OPENING_MESSAGES) {
          ensureDir(this.chatsDir(projectId))
          const lines = buf.map((r) => JSON.stringify(r) + '\n').join('')
          appendJsonLines(this.chatPath(projectId, chatId), lines)
          this.pendingFirstWrite.delete(key)
          return
        }
        this.pendingFirstWrite.set(key, buf)
        return
      }
      ensureDir(this.chatsDir(projectId))
      const buf = this.pendingFirstWrite.get(key) ?? []
      const lines = [...buf, record].map((r) => JSON.stringify(r) + '\n').join('')
      appendJsonLines(this.chatPath(projectId, chatId), lines)
      this.pendingFirstWrite.delete(key)
    } catch (err) {
      console.warn(
        `[project-store] appendChatMessage failed for ${this.chatPath(projectId, chatId)}:`,
        err,
      )
      throw err
    }
  }

  loadChat(projectId: string, chatId: string, limit = DEFAULT_CHAT_LIMIT): ChatMessage[] {

    assertSafeId(projectId, 'projectId')
    assertSafeId(chatId, 'chatId')

    const safeLimit = normalizeChatLimit(limit)
    const pending = this.pendingFirstWrite.get(this.seqKey(projectId, chatId)) ?? []
    const filePath = this.chatPath(projectId, chatId)
    const messages: ChatMessage[] = [...pending]
    try {
      if (existsSync(filePath)) messages.push(...parseChatRecords(readChatTail(filePath)))

      messages.sort((a, b) => a.seq - b.seq)
      return messages.slice(-safeLimit)
    } catch {
      return messages
    }
  }

  listChats(projectId: string): ChatMeta[] {
    const dir = this.chatsDir(projectId)
    if (!existsSync(dir)) return []
    try {
      const files = readdirSync(dir).filter((f) => f.endsWith('.jsonl'))
      return files.map((f) => {
        const chatId = f.replace(/\.jsonl$/, '')
        const fullPath = join(dir, f)
        let updatedAt = nowIso()
        let approxCount = 0
        try {
          const st = statSync(fullPath)
          updatedAt = st.mtime.toISOString()

          approxCount = Math.round(st.size / 120)
        } catch {

        }
        const firstQuestion = firstQuestionInFile(fullPath)
        return {
          chatId,
          updatedAt,
          approxCount,
          ...(firstQuestion === undefined ? {} : { firstQuestion }),
        }
      })
    } catch {
      return []
    }
  }

  deleteChat(projectId: string, chatId: string): void {
    assertSafeId(projectId, 'projectId')
    assertSafeId(chatId, 'chatId')
    const path = this.chatPath(projectId, chatId)

    this.pendingFirstWrite.delete(this.seqKey(projectId, chatId))

    const index = this.readIndex()
    const bound = Object.entries(index.chatIdByPath ?? {}).filter(([, id]) => id === chatId)
    if (bound.length > 0) {
      for (const [key] of bound) delete index.chatIdByPath![key]
      this.writeIndex(index)
    }
    if (!existsSync(path)) return
    try {
      unlinkSync(path)
    } catch (err) {
      throw new Error(`Could not delete the conversation: ${String(err)}`, { cause: err })
    }
  }

  private renameOrMergeChat(
    fromProjectId: string,
    fromId: string,
    toProjectId: string,
    toId: string,
  ): void {
    if (fromProjectId === toProjectId && fromId === toId) return

    this.flushPending(fromProjectId, fromId)

    this.flushPending(toProjectId, toId)
    const oldPath = this.chatPath(fromProjectId, fromId)
    const newPath = this.chatPath(toProjectId, toId)
    let mergedMaxSeq: number | undefined
    try {
      if (existsSync(oldPath)) {
        ensureDir(dirname(newPath))
        if (!existsSync(newPath)) {
          renameSync(oldPath, newPath)
        } else {
          mergedMaxSeq = mergeChatFiles(oldPath, newPath)
        }
      }
    } catch (err) {
      console.warn('[project-store] rebindChat rename failed:', err)
    }

    const oldKey = this.seqKey(fromProjectId, fromId)
    const curSeq = this.seqCounters.get(oldKey)
    this.seqCounters.delete(oldKey)
    this.seqCounters.delete(this.seqKey(toProjectId, toId))
    const next = mergedMaxSeq ?? curSeq
    if (next !== undefined) {
      this.seqCounters.set(this.seqKey(toProjectId, toId), next)
    }
  }

  rebindChat(projectId: string, tempId: string, newChatId: string): void {
    this.renameOrMergeChat(projectId, tempId, projectId, newChatId)
  }

  rebindChatToFile(
    tempProjectId: string,
    tempChatId: string,
    filePath: string,
  ): { projectId: string; chatId: string } {
    const { projectId, chatId } = this.resolveChatForFile(filePath)
    this.renameOrMergeChat(tempProjectId, tempChatId, projectId, chatId)
    return { projectId, chatId }
  }

  getProject(projectId: string): ProjectData | null {
    return this.readProject(projectId)
  }

  listProjects(): ProjectInfo[] {
    return this.readIndex().projects
  }

  listProjectsSummary(): ProjectSummary[] {
    this.ensureDefaultProject()
    const index = this.readIndex()
    return index.projects.map((info) => {
      const fileCount = this.listProjectFiles(info.id).length

      let lastActiveAt = info.updatedAt
      const chats = this.listChats(info.id)
      for (const c of chats) {
        if (c.updatedAt > lastActiveAt) lastActiveAt = c.updatedAt
      }
      return {
        ...info,
        fileCount,
        lastActiveAt,
        isDefault: info.id === 'default',
      }
    })
  }

  listProjectFiles(projectId: string): string[] {
    const proj = this.readProject(projectId)
    if (!proj) return []
    return [...new Set(proj.files)].filter((filePath) => existsSync(filePath))
  }

  createProject(name: string): ProjectData {
    const trimmed = name.trim()
    if (!trimmed) throw new Error('Project name cannot be empty')
    if (trimmed.length > MAX_PROJECT_NAME_CHARS) {
      throw new Error(
        `Project name too long: ${trimmed.length} chars (max ${MAX_PROJECT_NAME_CHARS})`,
      )
    }
    const now = nowIso()

    let id: string
    let attempt = 0
    do {
      const hash = createHash('sha256')
        .update(attempt === 0 ? trimmed + now : `${trimmed}:${now}:${attempt}`)
        .digest('hex')
        .slice(0, 12)
      id = `proj-${hash}`
      attempt++
    } while (this.readIndex().projects.some((p) => p.id === id))
    const data: ProjectData = {
      id,
      name: trimmed,
      createdAt: now,
      updatedAt: now,
      files: [],
    }
    ensureDir(this.projectDir(id))
    this.writeProject(data)
    const index = this.readIndex()

    index.projects.push({ id, name: trimmed, createdAt: now, updatedAt: now })
    this.writeIndex(index)
    return data
  }

  renameProject(id: string, name: string): void {
    if (id === 'default') throw new Error('The default project cannot be renamed')
    const trimmed = name.trim()
    if (!trimmed) throw new Error('Project name cannot be empty')
    if (trimmed.length > MAX_PROJECT_NAME_CHARS) {
      throw new Error(
        `Project name too long: ${trimmed.length} chars (max ${MAX_PROJECT_NAME_CHARS})`,
      )
    }
    const now = nowIso()
    const proj = this.readProject(id)
    if (!proj) throw new Error(`Project does not exist: ${id}`)
    proj.name = trimmed
    proj.updatedAt = now
    this.writeProject(proj)
    const index = this.readIndex()
    const entry = index.projects.find((p) => p.id === id)
    if (entry) {
      entry.name = trimmed
      entry.updatedAt = now
    }
    this.writeIndex(index)
  }

  deleteProject(id: string): void {
    if (id === 'default') throw new Error('The default project cannot be deleted')
    const proj = this.readProject(id)
    if (!proj) throw new Error(`Project does not exist: ${id}`)

    this.ensureDefaultProject()
    const index = this.readIndex()
    const ownedFiles = Object.entries(index.fileMap)
      .filter(([, pid]) => pid === id)
      .map(([filePath]) => filePath)

    for (const filePath of ownedFiles) {
      const chatId = this.chatIdForPath(filePath, id)
      this.renameOrMergeChat(id, chatId, 'default', chatId)
    }

    const src = this.projectDir(id)
    const ts = Date.now()
    const trashDir = join(this.baseDir, '.trash')
    ensureDir(trashDir)
    const dst = join(trashDir, `${id}-${ts}`)
    try {
      if (existsSync(src)) renameSync(src, dst)
    } catch (err) {
      console.warn('[project-store] deleteProject rename to trash failed:', err)
    }

    const movedFiles: string[] = []
    for (const [filePath, pid] of Object.entries(index.fileMap)) {
      if (pid === id) {
        index.fileMap[filePath] = 'default'
        movedFiles.push(filePath)
      }
    }

    if (movedFiles.length > 0) {
      const defaultProj = this.readProject('default')
      if (defaultProj) {
        for (const key of movedFiles) {
          const f = proj.files.find((listed) => canonicalPathKey(listed) === key) ?? key
          if (!ProjectStore.ownsFile(defaultProj.files, f)) defaultProj.files.push(f)
        }
        defaultProj.updatedAt = nowIso()
        this.writeProject(defaultProj)
      }
    }

    index.projects = index.projects.filter((p) => p.id !== id)
    this.writeIndex(index)
  }

  moveFileToProject(filePath: string, targetProjectId: string): void {
    this.ensureDefaultProject()
    const index = this.readIndex()
    const existingKey = this.findMapKey(index.fileMap, filePath)
    const fromProjectId = existingKey !== undefined ? index.fileMap[existingKey]! : 'default'
    const newKey = canonicalPathKey(filePath)

    if (fromProjectId === targetProjectId) return

    const targetProj = this.readProject(targetProjectId)
    if (!targetProj) throw new Error(`Target project does not exist: ${targetProjectId}`)

    if (existingKey !== undefined && existingKey !== newKey) delete index.fileMap[existingKey]
    index.fileMap[newKey] = targetProjectId
    this.writeIndex(index)

    const fromProj = this.readProject(fromProjectId)
    if (fromProj) {
      fromProj.files = fromProj.files.filter(
        (f) => canonicalPathKey(f) !== canonicalPathKey(filePath),
      )
      fromProj.updatedAt = nowIso()
      this.writeProject(fromProj)
    }

    if (!ProjectStore.ownsFile(targetProj.files, filePath)) targetProj.files.push(filePath)
    targetProj.updatedAt = nowIso()
    this.writeProject(targetProj)

    const chatId = this.chatIdForPath(filePath, fromProjectId)
    this.renameOrMergeChat(fromProjectId, chatId, targetProjectId, chatId)
  }

  getProjectTimeline(projectId: string, limit = 20): TimelineEntry[] {
    const boundedLimit = normalizeTimelineLimit(limit)
    const index = this.readIndex()

    const chatToFile = new Map<string, string>()
    for (const [filePath, pid] of Object.entries(index.fileMap)) {
      if (pid === projectId) {
        const chatId = this.fallbackChatId(projectId, filePath)
        const chatKey = this.findMapKey(index.chatIdByPath, filePath)
        chatToFile.set(chatKey !== undefined ? index.chatIdByPath![chatKey]! : chatId, filePath)
      }
    }

    const entries: TimelineEntry[] = []
    const chats = this.listChats(projectId)
    for (const { chatId } of chats) {
      const filePath = chatToFile.get(chatId) ?? ''
      const msgs = this.loadChat(projectId, chatId, boundedLimit)
      for (const msg of msgs) {
        entries.push({
          filePath,
          fileName: filePath ? basename(filePath) : chatId,
          chatId,
          ts: msg.ts,
          role: msg.role,
          preview: msg.text.slice(0, 120),
          seq: msg.seq,
        })
      }
    }

    entries.sort((a, b) => {
      if (b.ts > a.ts) return 1
      if (b.ts < a.ts) return -1
      return b.seq - a.seq
    })
    return entries.slice(0, boundedLimit)
  }
}
