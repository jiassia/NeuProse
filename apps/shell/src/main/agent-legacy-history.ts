import { createHash, createHmac, randomBytes, randomUUID, timingSafeEqual } from 'node:crypto'
import {
  closeSync,
  existsSync,
  fsyncSync,
  lstatSync,
  mkdirSync,
  openSync,
  readFileSync,
  realpathSync,
  renameSync,
  statSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs'
import { dirname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { TextDecoder } from 'node:util'
import {
  canonicalPathKey,
  type ConversationIndex,
  type ConversationScope,
  type DocumentIdentity,
} from '@neuprose/project-store'

export interface LegacyHistoryDescriptor extends ConversationScope {
  resourceId: string
  sourceHash: string
  byteLength: number
  readOnly: true
  title: string
  linkedAt: string
  source: {
    storage: 'project-store-jsonl'
    projectId: string
    chatId: string
    mapping: 'stable-path-map' | 'legacy-path-hash' | 'explicit-home'
  }
}
export interface LegacyHistoryPage {
  resourceId: string
  sourceHash: string
  readOnly: true
  records: Readonly<Record<string, unknown>>[]
  diagnostics: { lineNumber: number; code: 'LEGACY_INVALID_JSON_RECORD' }[]
  complete: boolean
  nextCursor?: string
  missingFieldsNotice: string
}
interface ControlStore {
  getControl<T>(collection: string, key: string): T | undefined
  putControl<T>(collection: string, key: string, value: T): void
}
interface StoredResource extends LegacyHistoryDescriptor {
  snapshotFile: string
}
interface Manifest {
  version: 1
  cursorSecret: string
  resources: Record<string, StoredResource>
}
interface LegacyIndex {
  projects?: { id?: unknown }[]
  fileMap?: Record<string, unknown>
  chatIdByPath?: Record<string, unknown>
}
interface Candidate {
  projectId: string
  chatId: string
  mapping: LegacyHistoryDescriptor['source']['mapping']
}
interface PageCursor {
  version: 1
  resourceId: string
  scopeHash: string
  sourceHash: string
  offset: number
  lineNumber: number
}
const MAX_SOURCE_BYTES = 64 * 1024 * 1024
const MAX_INDEX_BYTES = 8 * 1024 * 1024
const MAX_MANIFEST_BYTES = 4 * 1024 * 1024
const MAX_RECORD_BYTES = 4 * 1024 * 1024
const MAX_PAGE_BYTES = 4 * 1024 * 1024
const safeId = /^[A-Za-z0-9_-]{1,128}$/
const resourcePattern = /^legacy-history:[a-f0-9]{40}$/
const sha = (value: string | Uint8Array) => createHash('sha256').update(value).digest('hex')
const scopeHash = (scope: ConversationScope) =>
  sha(JSON.stringify([scope.accountScope, scope.documentId, scope.conversationId]))
const clone = <T>(value: T): T => structuredClone(value)
const missingFieldsNotice =
  '旧记录保持原始字段。缺失的工具调用标识、参数、结果和时间戳未补造；这些记录仅供查看，不用于重放工具或恢复旧运行。'
function fail(code: string, message: string): never {
  throw new Error(`${code}: ${message}`)
}
function plain(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
}
function descriptor(value: StoredResource): LegacyHistoryDescriptor {
  const { snapshotFile: _snapshot, ...view } = value
  return clone(view)
}

export function createAgentLegacyHistory(options: {
  userData: string
  index: ConversationIndex
  ledger?: ControlStore
}) {
  const userData = resolve(options.userData)
  const projectsRoot = join(userData, 'projects')
  const privateRoot = join(userData, 'agent-legacy-history')
  const manifestPath = join(privateRoot, 'index.v1.json')

  const safeDescendant = (root: string, file: string): string => {
    const base = resolve(root),
      target = resolve(file),
      rel = relative(base, target)
    if (!rel || isAbsolute(rel) || rel === '..' || rel.startsWith(`..${sep}`))
      fail('LEGACY_PATH_DENIED', 'History resource escapes its owned directory')
    let current = base
    if (
      !existsSync(current) ||
      lstatSync(current).isSymbolicLink() ||
      !lstatSync(current).isDirectory()
    )
      fail('LEGACY_PATH_DENIED', 'History storage root is not a regular directory')
    for (const part of rel.split(sep)) {
      current = join(current, part)
      if (!existsSync(current) || lstatSync(current).isSymbolicLink())
        fail('LEGACY_PATH_DENIED', 'History resources cannot traverse symbolic links or junctions')
    }
    const finalRelative = relative(realpathSync(base), realpathSync(target))
    if (isAbsolute(finalRelative) || finalRelative === '..' || finalRelative.startsWith(`..${sep}`))
      fail('LEGACY_PATH_DENIED', 'Resolved history resource escapes its storage root')
    if (!lstatSync(target).isFile())
      fail('LEGACY_PATH_DENIED', 'History resource must be a regular file')
    return target
  }
  const ensurePrivateRoot = () => {
    if (!existsSync(privateRoot)) mkdirSync(privateRoot, { recursive: true })
    if (lstatSync(privateRoot).isSymbolicLink() || !lstatSync(privateRoot).isDirectory())
      fail('LEGACY_PATH_DENIED', 'Private history storage is not a regular directory')
  }
  const readBounded = (root: string, file: string, maxBytes: number): Buffer => {
    const path = safeDescendant(root, file)
    if (statSync(path).size > maxBytes)
      fail('LEGACY_SOURCE_LIMIT', 'History resource exceeds the configured byte budget')
    const bytes = readFileSync(path)
    if (bytes.length > maxBytes)
      fail('LEGACY_SOURCE_LIMIT', 'History resource grew beyond the configured byte budget')
    return bytes
  }
  const manifest = (): Manifest => {
    const state =
      options.ledger?.getControl<Manifest>('legacy-history', 'manifest-v1') ??
      (existsSync(manifestPath)
        ? (JSON.parse(
            readBounded(privateRoot, manifestPath, MAX_MANIFEST_BYTES).toString('utf8'),
          ) as Manifest)
        : undefined)
    if (!state) return { version: 1, cursorSecret: randomBytes(32).toString('hex'), resources: {} }
    if (
      state.version !== 1 ||
      !/^[a-f0-9]{64}$/.test(state.cursorSecret) ||
      !plain(state.resources)
    )
      fail('LEGACY_INDEX_INVALID', 'Private legacy history index is invalid')
    return clone(state)
  }
  const persist = (state: Manifest) => {
    const json = JSON.stringify(state)
    if (Buffer.byteLength(json) > MAX_MANIFEST_BYTES)
      fail('LEGACY_SOURCE_LIMIT', 'Legacy resource index exceeds the configured byte budget')
    if (options.ledger) {
      options.ledger.putControl('legacy-history', 'manifest-v1', state)
      return
    }
    ensurePrivateRoot()
    const temporary = `${manifestPath}.${randomUUID()}.tmp`,
      fd = openSync(temporary, 'wx', 0o600)
    try {
      writeFileSync(fd, json)
      fsyncSync(fd)
    } finally {
      closeSync(fd)
    }
    renameSync(temporary, manifestPath)
  }
  const readLegacyIndex = (): LegacyIndex => {
    const file = join(projectsRoot, 'index.json')
    if (!existsSync(file)) return { projects: [], fileMap: {} }
    let value: unknown
    try {
      value = JSON.parse(readBounded(projectsRoot, file, MAX_INDEX_BYTES).toString('utf8'))
    } catch (error) {
      if (error instanceof Error && /^LEGACY_/.test(error.message)) throw error
      fail('LEGACY_INDEX_INVALID', 'Existing project history index is unreadable')
    }
    if (
      !plain(value) ||
      (value.fileMap !== undefined && !plain(value.fileMap)) ||
      (value.chatIdByPath !== undefined && !plain(value.chatIdByPath)) ||
      (value.projects !== undefined && !Array.isArray(value.projects))
    )
      fail('LEGACY_INDEX_INVALID', 'Existing project history index has an invalid shape')
    return value as LegacyIndex
  }
  const matchPathKey = (
    map: Record<string, unknown> | undefined,
    path: string,
  ): string | undefined => {
    if (!map) return undefined
    for (const key of [...new Set([canonicalPathKey(path), path, path.normalize('NFC')])])
      if (Object.prototype.hasOwnProperty.call(map, key)) return key
    return undefined
  }
  const candidateForPath = (path: string): Candidate | undefined => {
    if (!isAbsolute(path) || path.includes('\0') || path.length > 32768)
      fail('LEGACY_PATH_DENIED', 'A saved document requires an absolute host path')
    if (!existsSync(projectsRoot)) return undefined
    const index = readLegacyIndex()
    const fileKey = matchPathKey(index.fileMap, path)
    let projectId = fileKey === undefined ? undefined : index.fileMap?.[fileKey]
    if (projectId !== undefined && (typeof projectId !== 'string' || !safeId.test(projectId)))
      fail('LEGACY_INDEX_INVALID', 'Existing document project identity is invalid')
    if (projectId === undefined) {
      const knownProjects = [
        ...new Set([
          'default',
          ...(index.projects ?? [])
            .map((project) => project.id)
            .filter((id): id is string => typeof id === 'string' && safeId.test(id)),
        ]),
      ]
      if (knownProjects.length > 1000)
        fail('LEGACY_SOURCE_LIMIT', 'Project metadata discovery exceeds its configured budget')
      const owners: string[] = []
      for (const id of knownProjects) {
        const file = join(projectsRoot, id, 'project.json')
        if (!existsSync(file)) continue
        let project: unknown
        try {
          project = JSON.parse(readBounded(projectsRoot, file, MAX_INDEX_BYTES).toString('utf8'))
        } catch {
          continue
        }
        if (!plain(project) || project.id !== id || !Array.isArray(project.files)) continue
        if (
          project.files.some(
            (value) =>
              typeof value === 'string' &&
              [path, path.normalize('NFC'), canonicalPathKey(path)].includes(value),
          )
        )
          owners.push(id)
      }
      if (owners.length > 1)
        fail('LEGACY_MAPPING_AMBIGUOUS', 'More than one existing project claims the document path')
      projectId = owners[0]
    }
    if (typeof projectId !== 'string') return undefined
    const mappedKey = matchPathKey(index.chatIdByPath, path)
    if (mappedKey !== undefined) {
      const chatId = index.chatIdByPath?.[mappedKey]
      if (typeof chatId !== 'string' || !safeId.test(chatId))
        fail('LEGACY_INDEX_INVALID', 'Existing document chat identity is invalid')
      return existsSync(join(projectsRoot, projectId, 'chats', `${chatId}.jsonl`))
        ? { projectId, chatId, mapping: 'stable-path-map' }
        : undefined
    }

    for (const chatId of [
      ...new Set(
        [canonicalPathKey(path), path, path.normalize('NFC')].map((value) =>
          sha(value).slice(0, 16),
        ),
      ),
    ]) {
      if (existsSync(join(projectsRoot, projectId, 'chats', `${chatId}.jsonl`)))
        return { projectId, chatId, mapping: 'legacy-path-hash' }
    }
    return undefined
  }
  const conversationFor = (document: DocumentIdentity, requested?: string): ConversationScope => {
    const current = options.index.getDocument(document.accountScope, document.documentId)
    if (current.workspaceId !== document.workspaceId || current.kind !== document.kind)
      fail('LEGACY_SCOPE_DENIED', 'Document identity no longer matches the host binding')
    if (requested) {
      const scope = {
        accountScope: document.accountScope,
        documentId: document.documentId,
        conversationId: requested,
      }
      options.index.getConversation(scope)
      return scope
    }
    const listed = options.index.listConversations({
      accountScope: document.accountScope,
      documentId: document.documentId,
      limit: 200,
    })
    const selected =
      listed.items.find(
        (c) => c.conversationId === listed.selectedConversationId && c.status === 'active',
      ) ?? listed.items.find((c) => c.status === 'active')
    if (selected)
      return {
        accountScope: document.accountScope,
        documentId: document.documentId,
        conversationId: selected.conversationId,
      }
    return options.index.createConversation({
      accountScope: document.accountScope,
      documentId: document.documentId,
      title: '旧会话续作',
      creationKey: 'legacy-history-continuation-v1',
    })
  }
  const attach = (
    document: DocumentIdentity,
    candidate: Candidate,
    requested?: string,
  ): LegacyHistoryDescriptor[] => {
    const state = manifest()
    const resourceId = `legacy-history:${sha(JSON.stringify([document.accountScope, document.documentId, candidate.projectId, candidate.chatId])).slice(0, 40)}`
    const old = state.resources[resourceId]
    if (old) {
      try {
        options.index.getConversation(old)
      } catch (error) {
        if (error instanceof Error && error.message === 'CONVERSATION_NOT_FOUND') return []
        throw error
      }
      if (old.accountScope !== document.accountScope || old.documentId !== document.documentId)
        fail('LEGACY_SCOPE_DENIED', 'Historical source belongs to another document')
      if (requested && requested !== old.conversationId) return []
      if (
        !options.index
          .listLegacyHistory(old)
          .some((link) => link.resourceId === resourceId && link.sourceHash === old.sourceHash)
      )
        options.index.linkLegacyHistory(old, { resourceId, sourceHash: old.sourceHash })
      return [descriptor(old)]
    }
    const originalPath = join(
      projectsRoot,
      candidate.projectId,
      'chats',
      `${candidate.chatId}.jsonl`,
    )
    if (!existsSync(originalPath)) return []
    const source = readBounded(projectsRoot, originalPath, MAX_SOURCE_BYTES)
    if (!source.length) return []
    const scope = conversationFor(document, requested)
    ensurePrivateRoot()
    const snapshotFile = `${resourceId.slice('legacy-history:'.length)}.jsonl`
    const snapshotPath = join(privateRoot, snapshotFile)

    if (!existsSync(snapshotPath)) {
      const fd = openSync(snapshotPath, 'wx', 0o600)
      let complete = false
      try {
        writeFileSync(fd, source)
        fsyncSync(fd)
        complete = true
      } finally {
        closeSync(fd)
        if (!complete) unlinkSync(snapshotPath)
      }
    }
    const frozen = readBounded(privateRoot, snapshotPath, MAX_SOURCE_BYTES)
    if (frozen.length !== source.length || sha(frozen) !== sha(source))
      fail(
        'LEGACY_SNAPSHOT_UNKNOWN',
        'An unindexed historical snapshot differs from its original; explicit reconciliation is required',
      )
    const linkedAt = new Date().toISOString()
    const entry: StoredResource = {
      ...scope,
      resourceId,
      sourceHash: sha(frozen),
      byteLength: frozen.length,
      readOnly: true,
      title: '旧会话历史',
      linkedAt,
      source: { storage: 'project-store-jsonl', ...candidate },
      snapshotFile,
    }
    state.resources[resourceId] = entry
    persist(state)
    options.index.linkLegacyHistory(scope, { resourceId, sourceHash: entry.sourceHash })
    return [descriptor(entry)]
  }
  const owned = (scope: ConversationScope, resourceId: string, state: Manifest): StoredResource => {
    options.index.getConversation(scope)
    if (!resourcePattern.test(resourceId))
      fail('LEGACY_RESOURCE_UNKNOWN', 'Invalid history resource identity')
    const entry = state.resources[resourceId]
    if (
      !entry ||
      scopeHash(entry) !== scopeHash(scope) ||
      !options.index
        .listLegacyHistory(scope)
        .some((link) => link.resourceId === resourceId && link.sourceHash === entry.sourceHash)
    )
      fail('LEGACY_SCOPE_DENIED', 'History resource is not linked to this conversation')
    if (!/^[a-f0-9]{40}\.jsonl$/.test(entry.snapshotFile))
      fail('LEGACY_INDEX_INVALID', 'Invalid snapshot identity')
    return entry
  }
  const encodeCursor = (cursor: PageCursor, secret: string): string => {
    const payload = Buffer.from(JSON.stringify(cursor)).toString('base64url')
    return `${payload}.${createHmac('sha256', secret).update(payload).digest('base64url')}`
  }
  const decodeCursor = (value: string, secret: string): PageCursor => {
    if (typeof value !== 'string' || value.length > 4096)
      fail('LEGACY_CURSOR_INVALID', 'Invalid history page cursor')
    const parts = value.split('.')
    if (parts.length !== 2 || !parts[0] || !parts[1])
      fail('LEGACY_CURSOR_INVALID', 'Invalid history page cursor')
    const signature = Buffer.from(parts[1], 'base64url'),
      expected = createHmac('sha256', secret).update(parts[0]).digest()
    if (signature.length !== expected.length || !timingSafeEqual(signature, expected))
      fail('LEGACY_CURSOR_INVALID', 'History page cursor signature is invalid')
    let cursor: unknown
    try {
      cursor = JSON.parse(Buffer.from(parts[0], 'base64url').toString('utf8'))
    } catch {
      fail('LEGACY_CURSOR_INVALID', 'History page cursor payload is invalid')
    }
    if (
      !plain(cursor) ||
      cursor.version !== 1 ||
      typeof cursor.resourceId !== 'string' ||
      typeof cursor.scopeHash !== 'string' ||
      typeof cursor.sourceHash !== 'string' ||
      !Number.isSafeInteger(cursor.offset) ||
      (cursor.offset as number) < 0 ||
      !Number.isSafeInteger(cursor.lineNumber) ||
      (cursor.lineNumber as number) < 1
    )
      fail('LEGACY_CURSOR_INVALID', 'History page cursor fields are invalid')
    return cursor as unknown as PageCursor
  }

  return {
    attachDocument(
      document: DocumentIdentity,
      path?: string,
      conversationId?: string,
    ): LegacyHistoryDescriptor[] {
      const current = options.index.getDocument(document.accountScope, document.documentId)
      if (current.lifecycle === 'pending-history-link' || !path) return []
      const candidate = candidateForPath(path)
      return candidate ? attach(current, candidate, conversationId) : []
    },

    attachHome(document: DocumentIdentity, conversationId?: string): LegacyHistoryDescriptor[] {
      const current = options.index.getDocument(document.accountScope, document.documentId)
      if (current.kind !== 'markdown' || current.lifecycle !== 'untitled')
        fail('LEGACY_SCOPE_DENIED', 'Home history requires the host virtual workspace identity')
      return attach(
        current,
        { projectId: 'default', chatId: 'kb-ask', mapping: 'explicit-home' },
        conversationId,
      )
    },
    list(scope: ConversationScope): LegacyHistoryDescriptor[] {
      options.index.getConversation(scope)
      const state = manifest()
      return options.index
        .listLegacyHistory(scope)
        .map((link) => state.resources[link.resourceId])
        .filter(
          (entry): entry is StoredResource => !!entry && scopeHash(entry) === scopeHash(scope),
        )
        .map(descriptor)
    },
    read(
      scope: ConversationScope,
      resourceId: string,
      cursor?: string,
      limit = 50,
    ): LegacyHistoryPage {
      if (!Number.isSafeInteger(limit) || limit < 1 || limit > 200)
        fail('LEGACY_CURSOR_INVALID', 'History page limit must be 1..200')
      const state = manifest(),
        entry = owned(scope, resourceId, state)
      const bytes = readBounded(
        privateRoot,
        join(privateRoot, entry.snapshotFile),
        MAX_SOURCE_BYTES,
      )
      if (sha(bytes) !== entry.sourceHash || bytes.length !== entry.byteLength)
        fail(
          'LEGACY_SOURCE_CHANGED',
          'Immutable history snapshot changed; the previous source cannot be certified',
        )
      const page = cursor
        ? decodeCursor(cursor, state.cursorSecret)
        : {
            version: 1 as const,
            resourceId,
            scopeHash: scopeHash(scope),
            sourceHash: entry.sourceHash,
            offset: 0,
            lineNumber: 1,
          }
      if (
        page.resourceId !== resourceId ||
        page.scopeHash !== scopeHash(scope) ||
        page.sourceHash !== entry.sourceHash
      )
        fail(
          'LEGACY_CURSOR_SCOPE_MISMATCH',
          'History page cursor belongs to a different source or conversation',
        )
      if (page.offset > bytes.length || (page.offset > 0 && bytes[page.offset - 1] !== 0x0a))
        fail('LEGACY_CURSOR_INVALID', 'History cursor is not at a record boundary')
      const records: Readonly<Record<string, unknown>>[] = [],
        diagnostics: LegacyHistoryPage['diagnostics'] = []
      let offset = page.offset,
        lineNumber = page.lineNumber,
        scanned = 0,
        outputBytes = 0
      const decode = new TextDecoder('utf-8', { fatal: true })
      while (
        offset < bytes.length &&
        records.length < limit &&
        scanned < Math.max(100, limit * 4)
      ) {
        const newline = bytes.indexOf(0x0a, offset),
          end = newline < 0 ? bytes.length : newline
        const line = bytes.subarray(offset, end)
        if (line.length > MAX_RECORD_BYTES)
          fail(
            'LEGACY_RECORD_LIMIT',
            'An original history record exceeds the page budget; no record was truncated',
          )
        if (records.length && outputBytes + line.length > MAX_PAGE_BYTES) break
        offset = newline < 0 ? bytes.length : newline + 1
        scanned++
        try {
          const raw = decode.decode(line),
            parsed: unknown = JSON.parse(lineNumber === 1 ? raw.replace(/^\uFEFF/, '') : raw)
          if (!plain(parsed)) throw new Error('record must be an object')
          records.push(parsed)
          outputBytes += line.length
        } catch {
          if (line.toString('utf8').trim())
            diagnostics.push({ lineNumber, code: 'LEGACY_INVALID_JSON_RECORD' })
        }
        lineNumber++
      }
      const complete = offset === bytes.length
      return {
        resourceId,
        sourceHash: entry.sourceHash,
        readOnly: true,
        records,
        diagnostics,
        complete,
        ...(!complete
          ? {
              nextCursor: encodeCursor(
                {
                  version: 1,
                  resourceId,
                  scopeHash: scopeHash(scope),
                  sourceHash: entry.sourceHash,
                  offset,
                  lineNumber,
                },
                state.cursorSecret,
              ),
            }
          : {}),
        missingFieldsNotice,
      }
    },
  }
}
