import { createHash, randomUUID } from 'node:crypto'
import { parseDocx } from '@neuprose/docx-engine'
import { wordReviewSourceField } from './project-merge-word-reviews'
import { readWordReview } from './project-word-review'
import { closeSync, existsSync, fsyncSync, fstatSync, openSync, readFileSync, unlinkSync, writeFileSync } from 'node:fs'
import { dirname, extname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import type { ConversationIndex, ProjectReviewItem } from '../../../../packages/project-store/src/conversation-index'
import { RuntimeError, scopeKey, type ConversationScope, type RuntimeToolDefinition } from '../../../../packages/agent-runtime/src/types'
import { createAccessPolicy } from './agent-access-policy'
import { replaceFileWithSnapshot } from './agent-file-broker'

type ReviewCommand = { id: string; revision: string; action: 'accept' | 'reject' | 'open' | 'restore'; replacement?: string }
const versionOf = (bytes: Buffer) => 'disk:' + createHash('sha256').update(bytes).digest('hex')

export function projectReviews(index: ConversationIndex, snapshotRoot: string,
  isOpen: (path: string) => boolean, openDocument?: (path: string) => boolean | Promise<boolean>) {
  function target(scope: ConversationScope, name: string, right: 'read' | 'replace', word = false) {
    const root = index.taskDirectory(scope.accountScope, scope.projectWorkspaceId!, scope.projectLocationVersion)
    if (isAbsolute(name) || name.length > 4096 || name.split(/[\\/]/).some(part => !part || part.startsWith('.') || part === 'node_modules' || part.startsWith('~$')))
      throw new RuntimeError('INVALID_ARGUMENT', 'Select a manuscript relative to this folder.')
    const path = createAccessPolicy({ authorizedRoots: () => [root] }).check(resolve(root, name), right).path
    if (!(word ? ['.docx'] : ['.docx', '.md', '.markdown', '.txt', '.tex', '.bib', '.csv', '.tsv']).includes(extname(path).toLowerCase()))
      throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'Select a plain-text manuscript for this review.')
    return { path, name: relative(root, path).split(sep).join('/') }
  }
  async function read(path: string) {
    const fd = openSync(path, 'r')
    try {
      const stat = fstatSync(fd)
      if (!stat.isFile() || stat.nlink !== 1 || stat.size > 8 * 1024 * 1024)
        throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'Select a plain text file up to 8 MB with a single filesystem link.')
      const bytes = readFileSync(fd)
      if (extname(path).toLowerCase() === '.docx') {
        const word = await readWordReview(bytes)
        return { bytes, text: word.text, mode: stat.mode, word }
      }
      const text = bytes.toString('utf8')
      if (!Buffer.from(text).equals(bytes) || text.includes('\0')) throw new RuntimeError('CAPABILITY_UNSUPPORTED', 'The file is not UTF-8 text.')
      return { bytes, text, mode: stat.mode }
    } finally { closeSync(fd) }
  }
  const checkedText = (value: unknown, allowEmpty: boolean, limit = 8000): string => {
    if (typeof value !== 'string' || (!allowEmpty && !value.length) || value.length > limit || value.includes('\0'))
      throw new RuntimeError('INVALID_ARGUMENT', 'Invalid review text.')
    return value
  }
  const originSchema = { ...wordReviewSourceField, required: ['path', 'version', 'commentId'], properties: {
    ...wordReviewSourceField.properties, commentId: { type: 'string', minLength: 1, maxLength: 64 },
  } }
  async function readOrigin(scope: ConversationScope, input: unknown): Promise<NonNullable<ProjectReviewItem['origin']>> {
    const ref = input as { path?: unknown; version?: unknown; commentId?: unknown } | undefined
    if (!ref || typeof ref.path !== 'string' || typeof ref.commentId !== 'string' || !ref.commentId || ref.commentId.length > 64)
      throw new RuntimeError('INVALID_ARGUMENT', 'Select a native Word comment by file, disk version and comment ID.')
    const location = target(scope, ref.path, 'read', true)
    if (isOpen(location.path)) throw new RuntimeError('CONFLICT', 'Save and close the review copy before using its saved comments.')
    const fd = openSync(location.path, 'r')
    let bytes: Buffer
    try {
      const stat = fstatSync(fd)
      if (!stat.isFile() || stat.nlink !== 1 || stat.size > 50 * 1024 * 1024) throw new RuntimeError('PAYLOAD_LIMIT', 'Select one saved Word file up to 50 MB.')
      bytes = readFileSync(fd)
    } finally { closeSync(fd) }
    const version = versionOf(bytes)
    if (version !== ref.version) throw new RuntimeError('CONFLICT', 'The review copy version changed.')
    const c = (await parseDocx(bytes)).comments.find(note => note.id === ref.commentId)
    if (!c) throw new RuntimeError('RESOURCE_NOT_FOUND', 'No such native Word comment in this file version.')
    return { path: location.name, version, commentId: c.id, author: c.author, text: c.text.slice(0, 2000), ...(c.date ? { date: c.date } : {}) }
  }
  const tool: RuntimeToolDefinition = {
    name: 'folder_propose_text_edit', effect: 'write',
    description: 'Queue one exact replacement for human review in one plain body paragraph of a closed native .docx, or a saved UTF-8 project manuscript (.md, .txt, .tex, .bib, .csv, .tsv). Use folder_read first, pass its disk version, a unique exact before excerpt, the replacement and a short reason. Call once per proposal, including for multiple files. This records a pending proposal without changing the file. Only the user can apply it. When following up a specific native Word comment, include its source in origin (review copy path, disk version, native commentId). One comment may lead to several individually reviewed edits.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['path', 'version', 'before', 'after', 'reason'],
      properties: { path: { type: 'string', maxLength: 4096 }, version: { type: 'string', pattern: '^disk:[0-9a-f]{64}$' },
        conflictingPassage: { type: 'string', minLength: 1, maxLength: 1000, description: 'For argument review only, supply the other exact passage in this manuscript. In reason give the reader question and an alternative evidence-gathering route. The after field is the wording route. If the returned decision is rejected, the author chose to retain this pair; do not raise it again.' },
        origin: originSchema, before: { type: 'string', minLength: 1, maxLength: 8000 }, after: { type: 'string', maxLength: 8000 }, reason: { type: 'string', minLength: 1, maxLength: 600 } } },
    async execute(input, context) {
      const { scope } = context
      const location = target(scope, checkedText(input.path, false, 4096), 'read')
      if (isOpen(location.path)) throw new RuntimeError('CONFLICT', 'Use the open editor to review changes, or save and close it before proposing a disk edit.')
      const before = checkedText(input.before, false), proposal = checkedText(input.after, true), reason = checkedText(input.reason, false, 600)
      const origin = input.origin === undefined ? undefined : await readOrigin(scope, input.origin)
      if (context.signal?.aborted) throw new RuntimeError('TASK_STOPPING', 'Review proposal cancelled.')
      if (isOpen(location.path) || target(scope, location.name, 'read').path !== location.path) throw new RuntimeError('CONFLICT', 'The manuscript changed while the comment was loading.')
      const base = await read(location.path)
      const version = versionOf(base.bytes)
      if (version !== input.version) throw new RuntimeError('CONFLICT', 'The manuscript changed. Read its current version to propose an edit.')
      if (before === proposal || base.text.indexOf(before) < 0 || base.text.indexOf(before) !== base.text.lastIndexOf(before))
        throw new RuntimeError('INVALID_ARGUMENT', 'Select an exact unique excerpt and a changed replacement.')
      const conflict = input.conflictingPassage === undefined ? undefined : checkedText(input.conflictingPassage, false, 1000)
      if (conflict && (origin || before.includes(conflict) || conflict.includes(before) || base.text.indexOf(conflict) < 0 || base.text.indexOf(conflict) !== base.text.lastIndexOf(conflict)))
        throw new RuntimeError('INVALID_ARGUMENT', 'Select a distinct, unique second passage for argument review.')
      const key = conflict ? ['argument', scope.conversationId, location.name, version, before, conflict]
        : [context.runId, location.name, version, before, proposal, ...(origin ? [origin.path, origin.version, origin.commentId] : [])]
      const id = createHash('sha256').update(JSON.stringify(key)).digest('hex')
      const existing = index.getWorkspace(scope.accountScope, scope.projectWorkspaceId!).reviewItems?.find(item => item.id === id)
      const item = existing ?? index.putWorkspaceReview(scope.accountScope, scope.projectWorkspaceId!, {
        id, revision: '', conversationId: scope.conversationId, runId: context.runId, path: location.name,
        version, locationVersion: scope.projectLocationVersion!, before, proposal, reason, status: 'pending', ...(origin ? { origin } : {}),
      })
      return { id, path: item.path, status: item.status, version: item.version }
    },
  }
  // A prior, accepted change can advance the base of another suggestion from the same
  // conversation only when both byte versions are known and its unique excerpt stayed intact.
  function advancePeers(scope: ConversationScope, item: ProjectReviewItem, before: string, after: string) {
    const start = before.indexOf(item.before), end = start + item.before.length
    const peers = index.getWorkspace(scope.accountScope, scope.projectWorkspaceId!).reviewItems ?? []
    const eligible = new Set<string>()
    for (const other of peers) {
      if (other.id === item.id || other.status !== 'pending' || other.version !== item.version ||
          other.path !== item.path || other.conversationId !== item.conversationId) continue
      const pos = before.indexOf(other.before)
      if (pos < 0 || (pos < end && pos + other.before.length > start)) continue
      const expected = pos < start ? pos : pos + after.length - before.length
      if (after.indexOf(other.before) === expected && after.lastIndexOf(other.before) === expected) eligible.add(other.id)
    }
    return eligible
  }
  async function decide(scope: ConversationScope, command: ReviewCommand) {
    const workspaceId = scope.projectWorkspaceId!
    const item = index.getWorkspace(scope.accountScope, workspaceId).reviewItems?.find(row => row.id === command.id && row.conversationId === scope.conversationId)
    if (!item || item.revision !== command.revision) throw new RuntimeError('CONFLICT', '审阅项已更新，请重新查看。')
    const save = (next: ProjectReviewItem, previous = item.revision) => index.putWorkspaceReview(scope.accountScope, workspaceId, next, previous)
    if (command.action === 'reject' && item.status === 'pending') { save({ ...item, status: 'rejected' }); return }
    const location = target({ ...scope, projectLocationVersion: item.locationVersion }, item.path, command.action === 'open' ? 'read' : 'replace')
    if (command.action === 'open') {
      if (!await openDocument?.(location.path)) throw new RuntimeError('HOST_UNAVAILABLE', '无法打开稿件。')
      return
    }
    const restoring = command.action === 'restore'
    const eligible = restoring ? ['accepted', 'restoring'] : ['pending', 'applying']
    if ((!restoring && command.action !== 'accept') || !eligible.includes(item.status)) throw new RuntimeError('CONFLICT', '此项已有处理记录。')
    if (isOpen(location.path)) throw new RuntimeError('CONFLICT', '请先保存并关闭该稿件，再处理磁盘修改。')
    const base = await read(location.path), version = versionOf(base.bytes)
    const completed = restoring ? 'restored' : 'accepted'
    const intendedVersion = restoring ? item.restoreVersion ?? item.version : item.resultVersion
    function snapshotBefore(row: ProjectReviewItem) {
      if (!row.snapshotId) throw new RuntimeError('RESOURCE_NOT_FOUND', '原稿快照不可用。')
      const snapshotFolder = createHash('sha256').update(scopeKey(scope)).digest('hex')
      const bytes = readFileSync(join(snapshotRoot, snapshotFolder, row.snapshotId, 'previous'))
      if (versionOf(bytes) !== row.version) throw new RuntimeError('CONFLICT', '原稿快照内容不一致。')
      return bytes
    }
    if ((item.status === 'applying' || item.status === 'restoring') && version === intendedVersion) {
      index.putWorkspaceReview(scope.accountScope, workspaceId, { ...item, status: completed }, item.revision,
        restoring ? undefined : advancePeers(scope, item, base.word ? (await readWordReview(snapshotBefore(item))).text : snapshotBefore(item).toString('utf8'), base.text))
      return
    }
    if (!restoring && version !== item.version)
      throw new RuntimeError('REVISION_CONFLICT', '稿件版本已变化。当前文件和审阅候选均已保留，请重新核对。')
    let result: Buffer, replacement = item.replacement
    if (restoring) {
      result = snapshotBefore(item)
      if (version !== item.resultVersion) {
        if (base.word) throw new RuntimeError('CONFLICT', '稿件版本已变化。请在 Word 中复核修改位置。')
        const original = result.toString('utf8'), at = original.indexOf(item.before)
        const inserted = item.replacement ?? item.proposal
        const published = original.slice(0, at) + inserted + original.slice(at + item.before.length)
        const start = published.lastIndexOf('\n', Math.max(0, at - 1)) + 1
        const afterLine = published.indexOf('\n', at + inserted.length)
        const line = published.slice(start, afterLine === -1 ? undefined : afterLine)
        const position = ('\n' + base.text + '\n').indexOf('\n' + line + '\n')
        if (!line.trim() || at < 0 || versionOf(Buffer.from(published)) !== item.resultVersion || position < 0 ||
            ('\n' + base.text + '\n').lastIndexOf('\n' + line + '\n') !== position ||
            ('\n' + published + '\n').indexOf('\n' + line + '\n') !== ('\n' + published + '\n').lastIndexOf('\n' + line + '\n'))
          throw new RuntimeError('CONFLICT', '稿件版本已变化，无法唯一确认原修改所在段。当前稿和快照已保留。')
        const offset = position + at - start
        result = Buffer.from(base.text.slice(0, offset) + item.before + base.text.slice(offset + inserted.length))
      }
    } else {
      replacement = checkedText(item.status === 'applying' ? item.replacement : command.replacement ?? item.proposal, true)
      const offset = base.text.indexOf(item.before)
      if (offset < 0 || offset !== base.text.lastIndexOf(item.before)) throw new RuntimeError('CONFLICT', '原文定位已变化。')
      result = base.word ? await base.word.replace(item.before, replacement) : Buffer.from(base.text.slice(0, offset) + replacement + base.text.slice(offset + item.before.length))
    }
    const resultVersion = versionOf(result), temp = join(dirname(location.path), '.neuprose-review-' + randomUUID() + '.tmp')
    const fd = openSync(temp, 'wx', base.mode)
    try {
      try { writeFileSync(fd, result); fsyncSync(fd) } finally { closeSync(fd) }
      let applying: ProjectReviewItem = item
      replaceFileWithSnapshot(snapshotRoot, scope, location.path, temp, version.slice(5), resultVersion.slice(5), id => {
        if (target({ ...scope, projectLocationVersion: item.locationVersion }, item.path, 'replace').path !== location.path || isOpen(location.path))
          throw new RuntimeError('CONFLICT', '稿件位置或编辑状态已变化。')
        applying = save(restoring ? { ...item, status: 'restoring', restoredFromSnapshotId: id, restoreVersion: resultVersion }
          : { ...item, status: 'applying', replacement: replacement!, resultVersion, snapshotId: id })
      })
      index.putWorkspaceReview(scope.accountScope, workspaceId, { ...applying, status: completed }, applying.revision,
        restoring ? undefined : advancePeers(scope, applying, base.text, base.word ? base.text.replace(item.before, () => replacement!) : result.toString('utf8')))
    } finally { if (existsSync(temp)) unlinkSync(temp) }
  }
  const progress: RuntimeToolDefinition = {
    name: 'folder_review_comment_status', effect: 'read',
    description: 'Read the actual dispositions of text-edit proposals linked to one specific native Word comment in this conversation. Each edit names the manuscript, original and proposed excerpts, the recorded decision and whether the published revision still matches disk. Pending or rejected proposals have no applied change. A changed or unavailable file needs verification before citing a location.',
    inputSchema: originSchema,
    async execute(input, context) {
      const origin = await readOrigin(context.scope, input)
      const items = index.getWorkspace(context.scope.accountScope, context.scope.projectWorkspaceId!).reviewItems ?? []
      const edits = await Promise.all(items.filter(item => item.conversationId === context.scope.conversationId && item.origin?.path === origin.path &&
        item.origin.version === origin.version && item.origin.commentId === origin.commentId).map(async item => {
          const entry = { id: item.id, path: item.path, status: item.status, before: item.before, proposed: item.proposal }
          if (item.status !== 'accepted') return entry
          const applied = item.replacement ?? item.proposal
          try {
            const manuscript = target({ ...context.scope, projectLocationVersion: item.locationVersion }, item.path, 'read')
            if (isOpen(manuscript.path)) return { ...entry, applied, verification: 'needs-review' }
            const base = await read(manuscript.path)
            return { ...entry, applied, verification: versionOf(base.bytes) === item.resultVersion ? 'current-version' : 'needs-review' }
          } catch { return { ...entry, applied, verification: 'needs-review' } }
        }))
      return { origin, edits }
    },
  }
  return { tool, progress, decide }
}
