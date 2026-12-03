import { createHash } from 'node:crypto'
import { statSync } from 'node:fs'
import type { AgentWorkspaceRequest, AgentWorkspaceResult, AgentWorkspaceTool } from '../../../../packages/electron-utils/src/agent-workspace-wire'
import { AgentWorkspaceGate } from '../../../../packages/electron-utils/src/agent-workspace-wire'
import { kbCiteHref } from '../../../../packages/agent-core/src/knowledge-base-skill'
import type { KbFile, KbSearchHit } from './knowledge-base'

interface HomeKnowledgeAuthority {
  list(): KbFile[]
  search(query: string, limit: number): Promise<KbSearchHit[]> | KbSearchHit[]
  read(path: string): Promise<string>
}
const hash = (value: string) => createHash('sha256').update(value).digest('hex')
const resource = (path: string) => `knowledge:${hash(path)}`
const definitions: AgentWorkspaceTool[] = [
  { name: 'knowledge_list', effect: 'read', description: 'List the explicitly starred knowledge corpus. Resources are read-only. Use the supplied cite links and resource IDs; names alone do not answer content questions.', inputSchema: { type: 'object', additionalProperties: false, properties: { offset: { type: 'integer', minimum: 0 }, limit: { type: 'integer', minimum: 1, maximum: 200 } } } },
  { name: 'knowledge_search', effect: 'read', description: 'Search only the currently starred knowledge corpus. Results include immutable resource identities and citation links. Never invent a source.', inputSchema: { type: 'object', additionalProperties: false, required: ['query'], properties: { query: { type: 'string', minLength: 1, maxLength: 200 }, limit: { type: 'integer', minimum: 1, maximum: 20 } } } },
  { name: 'knowledge_read', effect: 'read', description: 'Read a complete paged source from the starred corpus, using its actual resource ID. The source is the saved file version; all reads recheck corpus membership.', inputSchema: { type: 'object', additionalProperties: false, required: ['resourceId'], properties: { resourceId: { type: 'string', maxLength: 128 }, offset: { type: 'integer', minimum: 0 }, limit: { type: 'integer', minimum: 1, maximum: 32000 } } } },
  { name: 'office_source_read', effect: 'read', description: 'Capture the entire explicitly starred source corpus as a versioned read-only reference for an authorized workflow. Unreadable or oversized sources fail explicitly.', inputSchema: { type: 'object', additionalProperties: false, properties: { cursor: { type: 'string', maxLength: 2048 }, limit: { type: 'integer', minimum: 1, maximum: 32000 } } } },
]

export const HOME_KNOWLEDGE_WORKSPACE_KEY = 'home-knowledge-workspace-v1'

export function createHomeAgentWorkspace(deps: HomeKnowledgeAuthority) {
  const revision = () => hash(JSON.stringify(deps.list().map(file => {
    const stat = statSync(file.path)
    return [file.path, stat.size, stat.mtimeMs]
  })))
  const gate = new AgentWorkspaceGate(revision)
  const project = (file: KbFile) => ({ resourceId: resource(file.path), name: file.name, folder: file.folder, ext: file.ext, sizeBytes: file.sizeBytes, cite: kbCiteHref(file.path) })
  return async (request: AgentWorkspaceRequest): Promise<AgentWorkspaceResult> => {
    if (request.method === 'snapshot') return { revision: revision(), value: { tools: definitions, readOnly: true, sourceVersion: 'saved-starred-files', fileCount: deps.list().length, nativeObjectKinds: [] } }
    if (request.method === 'fence') return gate.fence(request)
    if (request.method === 'receipt') return gate.receipt(request.params.operationId ?? '')
    if (request.method !== 'read') throw new Error('CAPABILITY_UNSUPPORTED: the knowledge workspace is read-only; use an authorized workflow target to create a document')
    const input = request.params.input as Record<string, unknown>
    if (!input || typeof input !== 'object' || Array.isArray(input)) throw new Error('INVALID_ARGUMENT: expected knowledge tool arguments')
    const integer = (key: string, fallback: number, maximum: number) => {
      const value = input[key] ?? fallback
      if (!Number.isSafeInteger(value) || (value as number) < (key === 'offset' ? 0 : 1) || (value as number) > maximum) throw new Error('INVALID_ARGUMENT: knowledge paging limit is invalid')
      return value as number
    }
    const exact = (fields: string[]) => { if (Object.keys(input).some(key => !fields.includes(key))) throw new Error('INVALID_ARGUMENT: unexpected knowledge tool field') }
    const files = deps.list()
    if (request.params.tool === 'knowledge_list') {
      exact(['offset', 'limit'])
      const offset = integer('offset', 0, 1_000_000), limit = integer('limit', 100, 200)
      return { revision: revision(), value: { items: files.slice(offset, offset + limit).map(project), ...(offset + limit < files.length ? { nextOffset: offset + limit } : {}) } }
    }
    if (request.params.tool === 'knowledge_search') {
      exact(['query', 'limit'])
      if (typeof input.query !== 'string' || !input.query.trim() || input.query.length > 200) throw new Error('INVALID_ARGUMENT: knowledge query is invalid')
      const hits = await deps.search(input.query, integer('limit', 8, 20))
      return { revision: revision(), value: { items: hits.filter(hit => deps.list().some(file => file.path === hit.path)).map(hit => ({ resourceId: resource(hit.path), name: hit.name, folder: hit.folder, snippet: hit.snippet, cite: kbCiteHref(hit.path) })) } }
    }
    if (request.params.tool === 'knowledge_read') {
      exact(['resourceId', 'offset', 'limit'])
      const file = files.find(item => resource(item.path) === input.resourceId)
      if (!file) throw new Error('CAPABILITY_DENIED: knowledge source is no longer authorized')
      const text = await deps.read(file.path)
      if (!deps.list().some(item => item.path === file.path)) throw new Error('REFERENCE_REVOKED: knowledge source was removed during reading')
      const offset = integer('offset', 0, 8_000_000), limit = integer('limit', 16000, 32000)
      const end = Math.min(text.length, offset + limit)
      return { revision: hash(text), value: { ...project(file), text: text.slice(offset, end), offset, totalLength: text.length, complete: end === text.length, ...(end < text.length ? { nextOffset: end } : {}) } }
    }
    if (request.params.tool === 'office_source_read') {
      exact(['cursor', 'limit'])
      const startRevision = revision(), chunks: string[] = []
      let chars = 0
      for (const file of files) {
        const text = await deps.read(file.path)
        chars += text.length
        if (chars > 8_000_000) throw new Error('PAYLOAD_LIMIT: selected knowledge sources exceed the snapshot budget')
        chunks.push(`Source: ${file.name}\nCitation: ${kbCiteHref(file.path)}\n${text}`)
      }
      if (revision() !== startRevision) throw new Error('REVISION_CONFLICT: knowledge sources changed during capture')
      const text = chunks.join('\n\n'), sourceRevision = hash(text)
      let offset = 0
      if (input.cursor !== undefined) {
        if (typeof input.cursor !== 'string' || input.cursor.length > 2048) throw new Error('INVALID_ARGUMENT: source cursor is invalid')
        const cursor = JSON.parse(Buffer.from(input.cursor, 'base64url').toString('utf8')) as { revision: string; offset: number }
        if (cursor.revision !== sourceRevision) throw new Error('REVISION_CONFLICT: source cursor has expired')
        if (!Number.isSafeInteger(cursor.offset) || cursor.offset < 0 || cursor.offset > text.length) throw new Error('INVALID_ARGUMENT: source cursor is invalid')
        offset = cursor.offset
      }
      const end = Math.min(text.length, offset + integer('limit', 16000, 32000))
      return { revision: sourceRevision, value: { text: text.slice(offset, end), offset, totalLength: text.length, unit: 'utf16', sourceKind: 'saved-knowledge-corpus', complete: end === text.length, coverage: { complete: end === text.length, omitted: false }, ...(end < text.length ? { nextCursor: Buffer.from(JSON.stringify({ revision: sourceRevision, offset: end })).toString('base64url') } : {}) } }
    }
    throw new Error('CAPABILITY_UNSUPPORTED: unknown knowledge tool')
  }
}
