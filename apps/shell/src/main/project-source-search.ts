import { createHash } from 'node:crypto'
import { lstat, opendir } from 'node:fs/promises'
import { extname } from 'node:path'
import { RuntimeError, type ConversationScope, type RuntimeToolDefinition } from '../../../../packages/agent-runtime/src/types'
import { excerpt } from './file-index/snippet'

type Located = { path: string; actual: string }
interface SearchEntry { path: string; kind: 'file' | 'directory' | 'ignored' | 'issue'; reason?: string }
const ENTRY_CAP = 8192
const BODY_CAP = 200_000

/** A continuation replays names only. Changed enumeration prefixes invalidate the cursor. */
export function projectSourceSearch(deps: {
  locate(scope: ConversationScope, path: unknown, right: 'read'): Located
  sourceText(scope: ConversationScope, location: Located): Promise<{ text: string; version: string; source: string }>
  hiddenEntry(name: string): boolean
}): RuntimeToolDefinition {
  return {
    name: 'folder_search', effect: 'read',
    description: 'Search project files recursively for a literal phrase (case-insensitive). Defaults to filenames only, without reading files. Choose content or both only for requested text searches. Content hits include the real version, offset and excerpt. Each page scans a bounded batch of entries. Continue with nextOffset and listingVersion even if the current page has no hits. Inspect issues and any scan limit before concluding a source is absent. Narrow large searches with a relative subdirectory.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['query'], properties: {
      query: { type: 'string', minLength: 1, maxLength: 240 }, path: { type: 'string', maxLength: 4096 },
      mode: { type: 'string', enum: ['name', 'content', 'both'] }, limit: { type: 'integer', minimum: 1, maximum: 40 },
      offset: { type: 'integer', minimum: 0, maximum: ENTRY_CAP }, listingVersion: { type: 'string' },
    } },
    async execute(input, context) {
      const { scope, signal } = context
      const query = typeof input.query === 'string' ? input.query.trim() : ''
      const mode = input.mode ?? 'name', limit = input.limit ?? 24, offset = input.offset ?? 0
      if (!query || query.length > 240 || typeof mode !== 'string' || !['name', 'content', 'both'].includes(mode) ||
          typeof limit !== 'number' || !Number.isInteger(limit) || limit < 1 || limit > 40 ||
          typeof offset !== 'number' || !Number.isInteger(offset) || offset < 0 || offset > ENTRY_CAP ||
          (offset > 0 && typeof input.listingVersion !== 'string'))
        throw new RuntimeError('INVALID_ARGUMENT', 'Invalid query, search mode, batch size or continuation.')
      const root = deps.locate(scope, input.path ?? '.', 'read')
      if (!(await lstat(root.actual)).isDirectory()) throw new RuntimeError('INVALID_ARGUMENT', 'Choose a directory to search.')
      function checkActive() {
        if (signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Project search cancelled.')
      }
      async function* walk(dir: Located, depth: number): AsyncGenerator<SearchEntry> {
        try {
          for await (const item of await opendir(deps.locate(scope, dir.path || '.', 'read').actual)) {
            checkActive()
            const path = dir.path ? dir.path + '/' + item.name : item.name
            if (deps.hiddenEntry(item.name) || (!item.isDirectory() && !item.isFile())) { yield { path, kind: 'ignored' }; continue }
            if (item.isFile()) { yield { path, kind: 'file' }; continue }
            if (depth >= 20) { yield { path, kind: 'issue', reason: 'depth-limit' }; continue }
            yield { path, kind: 'directory' }
            // Resolve again at descent so a moved directory or junction is checked at use.
            try { yield* walk(deps.locate(scope, path, 'read'), depth + 1) }
            catch (error) {
              checkActive()
              yield { path, kind: 'issue', reason: error instanceof Error ? error.message.slice(0, 240) : 'directory-unavailable' }
            }
          }
        } catch (error) {
          checkActive()
          if (!depth) throw error
          yield { path: dir.path, kind: 'issue', reason: 'directory-unavailable' }
        }
      }
      const prefix = createHash('sha256').update(JSON.stringify([scope.projectWorkspaceId, scope.projectLocationVersion,
        root.actual, query, mode]))
      const stale = () => new RuntimeError('CONFLICT', 'Directory listing or search changed. Restart from the first batch.')
      const pattern = new RegExp(query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'iu')
      const names: { path: string }[] = [], sources: { path: string; absolutePath: string; version: string; source: string; offset: number; excerpt: string }[] = []
      const issues: { path: string; reason: string }[] = []
      let total = 0, scanned = 0, more = false
      for await (const entry of walk(root, 0)) {
        checkActive()
        if (total >= offset && (scanned === limit || total === ENTRY_CAP)) { more = true; break }
        prefix.update(JSON.stringify([entry.path, entry.kind]) + '\n')
        total++
        if (total <= offset) {
          if (total === offset && prefix.copy().digest('hex') !== input.listingVersion) throw stale()
          continue
        }
        scanned++
        if (entry.kind === 'issue') { issues.push({ path: entry.path, reason: entry.reason! }); continue }
        if (entry.kind !== 'file') continue
        if (mode !== 'content' && pattern.test(entry.path)) {
          names.push({ path: entry.path })
          continue
        }
        if (mode === 'name') continue
        try {
          const file = deps.locate(scope, entry.path, 'read')
          if ((await lstat(file.actual)).size > 4 * 1024 * 1024) { issues.push({ path: entry.path, reason: 'size-limit' }); continue }
          const data = await deps.sourceText(scope, file)
          checkActive()
          if (!data.text.trim()) {
            issues.push({ path: entry.path, reason: extname(entry.path).toLowerCase() === '.pdf' ? 'no-text-or-ocr-required' : 'no-text' })
            continue
          }
          const text = data.text.slice(0, BODY_CAP), hit = pattern.exec(text)
          if (data.text.length > BODY_CAP) issues.push({ path: entry.path, reason: 'only-first-200000-characters-searched' })
          if (hit) sources.push({ path: entry.path, absolutePath: file.actual, version: data.version, source: data.source,
            offset: hit.index, excerpt: excerpt(text.slice(Math.max(0, hit.index - 60), hit.index + query.length + 160), [query], 320) })
        } catch (error) {
          checkActive()
          issues.push({ path: entry.path, reason: error instanceof Error ? error.message.slice(0, 240) : 'unreadable' })
        }
      }
      if (deps.locate(scope, root.path || '.', 'read').actual !== root.actual || total < offset) throw stale()
      const capped = more && total === ENTRY_CAP
      return { names, sources, issues, scannedEntries: scanned, ...(capped ? { searchLimit: 'entry-cap: search a smaller directory' } :
        more ? { nextOffset: total, listingVersion: prefix.digest('hex') } : {}), enumeratedAll: !more }
    },
  }
}
