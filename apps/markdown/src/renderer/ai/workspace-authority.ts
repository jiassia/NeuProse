import { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { TextSelection } from '@tiptap/pm/state'
import { prepareAgentSelectionQuote } from '@neuprose/agent-runtime/ui-contracts'
import {
  createLiveAuthorityHandler,
  type LiveAuthorityDependencies,
} from '@neuprose/electron-utils/agent-workspace-live'
import {
  AgentWorkspaceAuthorityError,
  type AgentWorkspaceRequest,
} from '@neuprose/electron-utils/agent-workspace-wire'
import { AI_REVIEW_KEY, type AiReviewRange } from '@neuprose/ui/ai-review'
import { buildExtensions } from '../editor/extensions'
import { isHtmlCommentJson } from '../editor/htmlComment'
import { buildOpsGuide, runOps, validateOps, type BlockTarget, type MdOp } from '../editor/ops'
import { modelTextOf } from '../editor/redact'
import {
  armMarkdownCommitReview,
  locateSourcePatchRangesInDoc,
  resolveOpsReviewHint,
  type MarkdownReviewHint,
} from './review-bridge'
import { projectedSourceSelection, projectedVisualSelection } from './selection-quote'
import {
  buildFrontmatterRaw,
  frontmatterInner,
  parseDocText,
  serializeDocText,
  stripLegacyFencedDivs,
  type DocEnvelope,
} from '../markdown/docText'
import { extractTags, extractWikiTargets } from '../../shared/wiki-extract'
import {
  extractFrontmatterTags,
  parseFrontmatterStructured,
  searchMarkdownSource,
  type BlockLineRange,
} from './frontmatter'
import {
  createMarkdownVisualHandler,
  decodePdfBase64,
  type MarkdownVisualPdfRenderer,
} from './visual'
import type { LiveAuthoritySource } from '@neuprose/electron-utils/agent-workspace-live'

export interface MarkdownLiveDependencies {
  getEditor(): Editor | null
  mode(): string
  identity?(): string
  ready(): boolean
  source(): string
  hasPendingSource?(): boolean
  sourceSelection?(source?: string): { from: number; to: number } | undefined
  envelope(): DocEnvelope

  commit(source: string, doc?: PmNode, runId?: string): void
  serialize(editor: Editor, envelope: DocEnvelope): string
  assets?(
    binding: Parameters<NonNullable<LiveAuthorityDependencies['source']>>[0],
    revision: string,
  ): Promise<Partial<LiveAuthoritySource>>
  checkpoint?: {
    adapterVersion: string
    components: readonly string[]
    capture(): { state: unknown; fingerprint: unknown; complete: true }
    restore(state: unknown): void
    validate?(state: unknown): void
  }
  save?(
    currentRevision: () => string,
  ): import('../../../../../packages/electron-utils/src/agent-workspace-save-wire').AgentNativeSaveAdapter
  // 可选：当前文件路径与标题（供 Wiki 知识库与视觉打印标题使用）
  filePath?(): string | null
  title?(): string
  // 可选：Wiki 双链解析与反链查询接口
  wiki?: {
    resolveLinks(request: {
      fromPath: string
      targets: string[]
    }): Promise<Record<string, { path: string; fragment: string; found: boolean }>>
    backlinks(path: string): Promise<Array<{ source: string; target: string }>>
  }
  // 可选：视觉审阅无头打印与 PDF 光栅化依赖（单测可注入 mock）
  visual?: {
    renderPdfBytes?: (html: string) => Promise<Uint8Array>
    pdfRenderer?: MarkdownVisualPdfRenderer
  }
}
function fail(code: string, message: string): never {
  throw new AgentWorkspaceAuthorityError(code, message)
}
function withheld(node: unknown): { label: string } | undefined {
  if (!node || typeof node !== 'object') return undefined
  const value = node as {
    attrs?: { redact?: unknown }
    marks?: { type?: string; attrs?: { label?: unknown } }[]
  }
  const mark = value.marks?.find((item) => item.type === 'redaction')
  return mark || value.attrs?.redact
    ? { label: typeof mark?.attrs?.label === 'string' ? mark.attrs.label : 'private' }
    : undefined
}

function projectMarkdownJson(node: unknown): unknown {
  if (Array.isArray(node)) {
    return node.filter((item) => !isHtmlCommentJson(item)).map(projectMarkdownJson)
  }
  if (!node || typeof node !== 'object') return node
  const hidden = withheld(node)
  if (hidden) return { type: 'text', text: `{{${hidden.label}}}` }
  const value = node as Record<string, unknown>
  return Object.fromEntries(
    Object.entries(value).map(([key, item]) => [
      key,
      key === 'content' ? projectMarkdownJson(item) : item,
    ]),
  )
}
function protectedContent(node: unknown): string {
  const items: unknown[] = []
  const visit = (value: unknown) => {
    if (Array.isArray(value)) {
      value.forEach(visit)
      return
    }
    if (!value || typeof value !== 'object') return
    if (withheld(value)) {
      items.push(value)
      return
    }
    visit((value as { content?: unknown }).content)
  }
  visit(node)
  return JSON.stringify(items)
}
function shadowEditor() {
  return new Editor({
    extensions: buildExtensions({
      slashController: { onOpen() {}, onUpdate() {}, onKeyDown: () => false, onClose() {} },
      slashItems: () => [],
    }),
    content: '',
  })
}

export function commitMarkdownDocument(
  editor: Editor,
  next: PmNode,
  runId?: string,
  reviewHint?: { readonly replace: boolean; readonly replaceRange?: AiReviewRange | undefined },
): void {
  const previous = editor.state.doc
  let prefix = 0
  while (
    prefix < previous.childCount &&
    prefix < next.childCount &&
    previous.child(prefix).eq(next.child(prefix))
  ) {
    prefix++
  }
  if (prefix === previous.childCount && prefix === next.childCount) return
  let suffix = 0
  while (
    suffix < previous.childCount - prefix &&
    suffix < next.childCount - prefix &&
    previous
      .child(previous.childCount - 1 - suffix)
      .eq(next.child(next.childCount - 1 - suffix))
  ) {
    suffix++
  }
  let from = 0
  for (let i = 0; i < prefix; i++) from += previous.child(i).nodeSize
  let to = previous.content.size
  for (let i = 0; i < suffix; i++) to -= previous.child(previous.childCount - 1 - i).nodeSize
  const replacement: ReturnType<typeof next.child>[] = []
  for (let i = prefix; i < next.childCount - suffix; i++) replacement.push(next.child(i))
  if (reviewHint) {
    armMarkdownCommitReview(editor, runId, reviewHint.replace, reviewHint.replaceRange)
  } else if (AI_REVIEW_KEY.getState(editor.state)?.phase !== 'armed') {
    armMarkdownCommitReview(
      editor,
      runId,
      to > from,
      to > from ? { from, to } : undefined,
    )
  }
  const tr = editor.state.tr.replaceWith(from, to, replacement)
  tr.setSelection(editor.state.selection.map(tr.doc, tr.mapping))
  tr.setMeta('agentWorkspace', true)
  if (runId) tr.setMeta('agentWorkspaceRunId', runId)
  editor.view.dispatch(tr)
}

function headingAnchorSlug(text: string, seen: Map<string, number>): string {
  const base =
    text
      .toLowerCase()
      .trim()
      .replace(/[^\p{L}\p{N}\s-]/gu, '')
      .replace(/\s+/g, '-')
      .replace(/-+/g, '-')
      .replace(/^-|-$/g, '') || 'section'
  const count = seen.get(base) ?? 0
  seen.set(base, count + 1)
  return count === 0 ? base : `${base}-${count}`
}

type TableAlign = 'left' | 'center' | 'right'

function splitGfmRowCells(line: string): string[] {
  const trimmed = line.trim().replace(/^\|/, '').replace(/\|$/, '')
  const cells: string[] = []
  let current = ''
  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i]!
    if (ch === '\\' && i + 1 < trimmed.length && trimmed[i + 1] === '|') {
      current += '\\|'
      i++
    } else if (ch === '|') {
      cells.push(current.trim())
      current = ''
    } else {
      current += ch
    }
  }
  cells.push(current.trim())
  return cells
}

function parseSeparatorAlign(cell: string): TableAlign | undefined {
  const t = cell.trim()
  if (/^:-+:$/.test(t)) return 'center'
  if (/^:-+$/.test(t)) return 'left'
  if (/^-+:$/.test(t)) return 'right'
  return undefined
}

function formatSeparatorCell(width: number, align: TableAlign | undefined): string {
  const inner = Math.max(3, width)
  if (align === 'center') return `:${'-'.repeat(Math.max(1, inner - 2))}:`
  if (align === 'left') return `:${'-'.repeat(Math.max(2, inner - 1))}`
  if (align === 'right') return `${'-'.repeat(Math.max(2, inner - 1))}:`
  return '-'.repeat(inner)
}

function formatGfmTablesInMarkdown(
  source: string,
  targetOrdinals: ReadonlySet<number>,
  alignSpec?: TableAlign | readonly TableAlign[],
): { formatted: string; tablesFormatted: number } {
  const parsed = parseDocText(source)
  const lines = parsed.body.split(/\r?\n/)
  const out: string[] = []
  const sepRe = /^\s*\|?(?:\s*:?-{3,}:?\s*\|)+\s*(?:\s*:?-{3,}:?\s*\|?)?\s*$/
  let inFence: string | null = null
  let tableOrdinal = 0
  let tablesFormatted = 0
  let i = 0
  while (i < lines.length) {
    const line = lines[i]!
    const fenceMatch = /^\s*(`{3,}|~{3,})/.exec(line)
    if (fenceMatch) {
      const marker = fenceMatch[1]![0]!
      if (!inFence) inFence = marker
      else if (inFence === marker) inFence = null
      out.push(line)
      i++
      continue
    }
    if (
      !inFence &&
      i + 1 < lines.length &&
      line.includes('|') &&
      sepRe.test(lines[i + 1]!)
    ) {
      const start = i
      let end = i + 2
      while (end < lines.length && lines[end]!.trim() !== '' && lines[end]!.includes('|')) {
        end++
      }
      const currentOrdinal = tableOrdinal++
      if (!targetOrdinals.has(currentOrdinal)) {
        for (let k = start; k < end; k++) out.push(lines[k]!)
        i = end
        continue
      }
      const header = splitGfmRowCells(lines[start]!)
      const sep = splitGfmRowCells(lines[start + 1]!)
      const bodyRows = lines.slice(start + 2, end).map(splitGfmRowCells)
      const colCount = Math.max(header.length, sep.length, ...bodyRows.map((r) => r.length))
      const widths = Array.from({ length: colCount }, () => 3)
      for (const row of [header, ...bodyRows]) {
        for (let c = 0; c < colCount; c++) {
          widths[c] = Math.max(widths[c]!, (row[c] ?? '').length)
        }
      }
      const aligns = Array.from({ length: colCount }, (_, c) => {
        if (typeof alignSpec === 'string') return alignSpec
        if (Array.isArray(alignSpec)) return alignSpec[c] ?? parseSeparatorAlign(sep[c] ?? '')
        return parseSeparatorAlign(sep[c] ?? '')
      })
      const formatRow = (row: string[]) =>
        `| ${Array.from({ length: colCount }, (_, c) => (row[c] ?? '').padEnd(widths[c]!)).join(' | ')} |`
      out.push(formatRow(header))
      out.push(
        `| ${Array.from({ length: colCount }, (_, c) => formatSeparatorCell(widths[c]!, aligns[c])).join(' | ')} |`,
      )
      for (const row of bodyRows) out.push(formatRow(row))
      tablesFormatted++
      i = end
      continue
    }
    out.push(line)
    i++
  }
  return {
    formatted: serializeDocText(parsed, out.join('\n')),
    tablesFormatted,
  }
}

interface SourcePatchEditInput {
  from?: number
  to?: number
  startLine?: number
  endLine?: number
  oldText: string
  text: string
}

interface ResolvedSourcePatchEdit {
  from: number
  to: number
  oldText: string
  text: string
}

// 计算源码中每行的 UTF-16 起始偏移（1-based 行号对应数组下标 line - 1）
function computeLineStarts(text: string): number[] {
  const starts = [0]
  for (let i = 0; i < text.length; i++) {
    if (text.charCodeAt(i) === 10) starts.push(i + 1)
  }
  return starts
}

// 根据 UTF-16 偏移二分查找对应的 1-based 行号
function lineNumberAt(lineStarts: readonly number[], offset: number): number {
  let lo = 0
  let hi = lineStarts.length - 1
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    if (lineStarts[mid]! <= offset) lo = mid + 1
    else hi = mid - 1
  }
  return Math.max(1, hi + 1)
}

// 将可选的 1-based 行号区间映射到源码 UTF-16 字符范围 [start, end]
function resolveLineRange(
  lineStarts: readonly number[],
  totalLength: number,
  startLine?: number,
  endLine?: number,
): { start: number; end: number } {
  const startIdx = (startLine ?? 1) - 1
  if (startIdx >= lineStarts.length) return { start: totalLength, end: totalLength }
  const start = lineStarts[Math.max(0, startIdx)]!
  if (endLine === undefined || endLine >= lineStarts.length) return { start, end: totalLength }
  return { start, end: lineStarts[endLine]! }
}

// 截断错误提示中的文本片段，同时避免从 UTF-16 代理对中间切断
function truncateSourceSnippet(text: string, maxLength = 48): string {
  if (text.length <= maxLength) return text
  let end = maxLength
  if (
    end > 0 &&
    end < text.length &&
    /[\uD800-\uDBFF]/.test(text[end - 1]!) &&
    /[\uDC00-\uDFFF]/.test(text[end]!)
  ) {
    end--
  }
  return `${text.slice(0, end)}...`
}

// 在窗口 [scopeStart, scopeEnd] 内收集 needle 的全部精确命中偏移
function findAllOccurrences(
  source: string,
  needle: string,
  scopeStart: number,
  scopeEnd: number,
): number[] {
  if (!needle || scopeEnd - scopeStart < needle.length) return []
  const hits: number[] = []
  let at = source.indexOf(needle, scopeStart)
  while (at !== -1 && at + needle.length <= scopeEnd) {
    hits.push(at)
    at = source.indexOf(needle, at + 1)
  }
  return hits
}

// 结合源文本换行风格生成待匹配的 oldText 候选串（优先匹配源码实际格式）
function buildOldTextCandidates(source: string, rawOldText: string): string[] {
  const normalized = rawOldText.replace(/\r\n/g, '\n')
  const candidates: string[] = []
  const pushUnique = (value: string) => {
    if (value.length > 0 && !candidates.includes(value)) candidates.push(value)
  }
  const sourceHasCrlf = source.includes('\r\n')
  const sourceHasBareLf = /(^|[^\r])\n/.test(source)
  if (sourceHasCrlf && !sourceHasBareLf) {
    pushUnique(normalized.replace(/\n/g, '\r\n'))
    pushUnique(rawOldText)
    pushUnique(normalized)
  } else if (!sourceHasCrlf) {
    pushUnique(normalized)
  } else {
    pushUnique(rawOldText)
    pushUnique(normalized)
    pushUnique(normalized.replace(/\n/g, '\r\n'))
  }
  return candidates
}

// 按候选列表在 [start, end] 内搜索，返回首个命中的候选串及全部位置
function searchCandidatesInRange(
  source: string,
  candidates: readonly string[],
  start: number,
  end: number,
): { matchedOldText: string; hits: number[] } | undefined {
  for (const candidate of candidates) {
    const hits = findAllOccurrences(source, candidate, start, end)
    if (hits.length > 0) return { matchedOldText: candidate, hits }
  }
  return undefined
}

// 自动归一化替换文本换行符，并在目标片段或纯 CRLF 文档下保持换行一致
function resolveReplacementText(
  source: string,
  matchedOldText: string,
  rawText: string,
): string {
  const normalized = rawText.replace(/\r\n/g, '\n')
  if (!normalized.includes('\n')) return normalized
  const sourceHasCrlf = source.includes('\r\n')
  const sourceHasBareLf = /(^|[^\r])\n/.test(source)
  if (matchedOldText.includes('\r\n') || (sourceHasCrlf && !sourceHasBareLf)) {
    return normalized.replace(/\n/g, '\r\n')
  }
  return normalized
}

// 将单条 source_patch 编辑请求解析为精确 UTF-16 偏移区间
function resolveSourcePatchEdit(
  before: string,
  edit: SourcePatchEditInput,
  lineStarts: readonly number[],
  focus: { from: number; to: number } | undefined,
  hasFocusScope: boolean,
  allowEmptyDocInsert = false,
): ResolvedSourcePatchEdit {
  const hasFrom = edit.from !== undefined
  const hasTo = edit.to !== undefined
  if (hasFrom !== hasTo) {
    fail('INVALID_ARGUMENT', 'source_patch edit must provide both "from" and "to", or omit both')
  }
  if (edit.startLine !== undefined && edit.endLine !== undefined && edit.endLine < edit.startLine) {
    fail('INVALID_ARGUMENT', 'source_patch edit endLine must be >= startLine')
  }

  let rawFrom: number | undefined
  let rawTo: number | undefined
  if (hasFrom && hasTo) {
    rawFrom = edit.from!
    rawTo = edit.to!
    if (!Number.isSafeInteger(rawFrom) || !Number.isSafeInteger(rawTo) || rawFrom < 0 || rawTo < 0) {
      fail('INVALID_ARGUMENT', 'source_patch offsets must be non-negative integers')
    }
    if (rawTo < rawFrom) {
      fail('REVISION_CONFLICT', 'Source patch does not match live text')
    }
    if (hasFocusScope && (rawFrom < focus!.from || rawTo > focus!.to)) {
      fail('RANGE_DENIED', 'Source patch changes text outside the Send selection')
    }
    if (rawTo > before.length) {
      fail('REVISION_CONFLICT', 'Source patch does not match live text')
    }
    const directSlice = before.slice(rawFrom, rawTo)
    if (directSlice === edit.oldText) {
      return {
        from: rawFrom,
        to: rawTo,
        oldText: directSlice,
        text: resolveReplacementText(before, directSlice, edit.text),
      }
    }
    if (edit.oldText.length > 0) {
      const candidates = buildOldTextCandidates(before, edit.oldText)
      if (candidates.includes(directSlice)) {
        return {
          from: rawFrom,
          to: rawTo,
          oldText: directSlice,
          text: resolveReplacementText(before, directSlice, edit.text),
        }
      }
    }
  }

  // 空 oldText 表示纯插入：常规须传精确匹配的 from === to；仅空文档、非限定范围且单条无坐标编辑时唯一解析为 0..0
  if (edit.oldText.length === 0) {
    if (hasFrom && hasTo) {
      fail('REVISION_CONFLICT', 'Source patch does not match live text')
    }
    if (
      allowEmptyDocInsert &&
      before.length === 0 &&
      !hasFocusScope &&
      edit.startLine === undefined &&
      edit.endLine === undefined
    ) {
      return {
        from: 0,
        to: 0,
        oldText: '',
        text: resolveReplacementText(before, '', edit.text),
      }
    }
    fail(
      'INVALID_ARGUMENT',
      'source_patch edit with empty oldText requires explicit "from" and "to" offsets',
    )
  }

  // 搜索范围为 1-based 行号窗口与授权 Send 选区的交集
  const lineRange = resolveLineRange(lineStarts, before.length, edit.startLine, edit.endLine)
  const scopeStart = hasFocusScope ? Math.max(focus!.from, lineRange.start) : lineRange.start
  const scopeEnd = hasFocusScope ? Math.min(focus!.to, lineRange.end) : lineRange.end
  const candidates = buildOldTextCandidates(before, edit.oldText)
  const found =
    scopeEnd > scopeStart
      ? searchCandidatesInRange(before, candidates, scopeStart, scopeEnd)
      : undefined

  if (!found) {
    // 授权选区内未命中时，检查选区外是否存在匹配，保持 RANGE_DENIED 安全边界
    if (hasFocusScope) {
      const lineHits = searchCandidatesInRange(before, candidates, lineRange.start, lineRange.end)
      const outsideCheck =
        lineHits ??
        (edit.startLine !== undefined || edit.endLine !== undefined
          ? searchCandidatesInRange(before, candidates, 0, before.length)
          : undefined)
      if (
        outsideCheck &&
        outsideCheck.hits.some(
          (hit) => hit < focus!.from || hit + outsideCheck.matchedOldText.length > focus!.to,
        )
      ) {
        fail('RANGE_DENIED', 'Source patch changes text outside the Send selection')
      }
    }

    if (rawFrom !== undefined && rawTo !== undefined) {
      const previewEndLimit = hasFocusScope ? focus!.to : before.length
      const previewTo =
        rawTo > rawFrom
          ? rawTo
          : Math.min(previewEndLimit, rawFrom + Math.max(24, Math.min(60, edit.oldText.length)))
      const snippet = truncateSourceSnippet(before.slice(rawFrom, previewTo))
      fail(
        'REVISION_CONFLICT',
        `Source patch does not match live text at ${rawFrom}..${rawTo} (found ${JSON.stringify(snippet)})`,
      )
    }

    if (edit.startLine !== undefined || edit.endLine !== undefined) {
      const fallbackStart = hasFocusScope ? focus!.from : 0
      const fallbackEnd = hasFocusScope ? focus!.to : before.length
      const elsewhere = searchCandidatesInRange(before, candidates, fallbackStart, fallbackEnd)
      if (elsewhere) {
        const lines = elsewhere.hits.slice(0, 12).map((pos) => lineNumberAt(lineStarts, pos))
        const lineSummary = `${lines.join(', ')}${elsewhere.hits.length > 12 ? ', ...' : ''}`
        fail(
          'REVISION_CONFLICT',
          `Source patch did not find oldText within lines ${edit.startLine ?? 1}..${edit.endLine ?? lineStarts.length} (matched at line(s) ${lineSummary})`,
        )
      }
    }

    fail('REVISION_CONFLICT', 'Source patch could not locate oldText in live source')
  }

  const { matchedOldText, hits } = found
  if (hits.length === 1) {
    const hit = hits[0]!
    return {
      from: hit,
      to: hit + matchedOldText.length,
      oldText: matchedOldText,
      text: resolveReplacementText(before, matchedOldText, edit.text),
    }
  }

  // 多处命中时：仅当提供参考 from（或只传 startLine 作为行锚点）且 ±300 字符内存在唯一最近匹配才自动锁定
  const anchorOffset =
    rawFrom !== undefined
      ? rawFrom
      : edit.startLine !== undefined && edit.endLine === undefined
        ? lineStarts[Math.min(edit.startLine - 1, lineStarts.length - 1)]!
        : undefined

  if (anchorOffset !== undefined) {
    const ranked = hits
      .map((pos) => ({
        pos,
        distance: Math.abs(pos - anchorOffset),
        line: lineNumberAt(lineStarts, pos),
      }))
      .sort((a, b) => a.distance - b.distance)
    const best = ranked[0]!
    const second = ranked[1]!
    const sameLineTieWhenUsingStartLineOnly = rawFrom === undefined && best.line === second.line
    if (
      best.distance <= 300 &&
      best.distance < second.distance &&
      !sameLineTieWhenUsingStartLineOnly
    ) {
      return {
        from: best.pos,
        to: best.pos + matchedOldText.length,
        oldText: matchedOldText,
        text: resolveReplacementText(before, matchedOldText, edit.text),
      }
    }
  }

  const matchLines = hits.slice(0, 20).map((pos) => lineNumberAt(lineStarts, pos))
  const lineList = `${matchLines.join(', ')}${hits.length > 20 ? ', ...' : ''}`
  if (matchLines.every((line) => line === matchLines[0])) {
    fail(
      'REVISION_CONFLICT',
      `Source patch oldText matched ${hits.length} times (all on line ${matchLines[0]}); include more surrounding context in oldText or provide exact from/to offsets`,
    )
  }
  fail(
    'REVISION_CONFLICT',
    `Source patch oldText matched ${hits.length} times at lines ${lineList}; pass startLine/endLine or include more context in oldText to disambiguate`,
  )
}

export function createMarkdownWorkspaceAuthority(deps: MarkdownLiveDependencies) {
  type Focus = {
    editor: Editor | null
    doc?: PmNode
    from: number
    to: number
    invalid?: boolean
    runId?: string
    coordinate: 'source' | 'prosemirror'
    mode: string
    identity?: string
    source?: string
    expires: number
  }
  const focuses = new Map<string, Focus>()
  const referenceTokens = new Map<string, {
    editor: Editor | null
    doc: PmNode | undefined
    from: number
    to: number
    coordinate: 'source' | 'prosemirror'
    mode: string
    identity: string | undefined
    source: string
    revision: string
    expires: number
  }>()
  const runs = new Map<string, Focus | undefined>()
  const runLimits = new Map<string, boolean>()
  let observedEditor: Editor | null = null
  let lastKey = ''
  let lastDoc: PmNode | undefined
  let revision = 0
  const onTransaction = ({
    transaction: tr,
  }: {
    transaction: import('@tiptap/pm/state').Transaction
  }) => {
    const seen = new Set<Focus>()
    for (const item of [...focuses.values(), ...runs.values()])
      if (
        item &&
        item.coordinate === 'prosemirror' &&
        !seen.has(item) &&
        item.editor === observedEditor &&
        item.doc === tr.before
      ) {
        seen.add(item)
        const wasRange = item.to > item.from
        const ownCommit =
          tr.getMeta('agentWorkspace') === true &&
          item.runId !== undefined &&
          item.runId === tr.getMeta('agentWorkspaceRunId')
        const mappedFrom = tr.mapping.mapResult(item.from, ownCommit ? -1 : 1)
        const mappedTo = tr.mapping.mapResult(item.to, ownCommit ? 1 : -1)
        if (
          !ownCommit &&
          wasRange &&
          ((mappedFrom.deleted && mappedTo.deleted) ||
            mappedFrom.deletedAcross ||
            mappedTo.deletedAcross)
        )
          item.invalid = true
        item.from = mappedFrom.pos
        item.to = mappedTo.pos
        if (wasRange && item.to <= item.from && tr.docChanged) item.invalid = true
        if (item.to < item.from) item.to = item.from
        item.doc = tr.doc
      }
  }
  const observe = () => {
    const editor = deps.getEditor()
    if (editor === observedEditor) return
    observedEditor?.off('transaction', onTransaction)
    observedEditor = editor
    editor?.on('transaction', onTransaction)
  }
  const currentRevision = (capturedSource?: string) => {
    if (!deps.ready()) fail('HOST_UNAVAILABLE', 'Markdown editor is not ready')
    observe()
    const source = capturedSource ?? deps.source()
    const seen = new Set<Focus>()
    for (const item of [...focuses.values(), ...runs.values()])
      if (
        item?.coordinate === 'source' &&
        !seen.has(item) &&
        item.source !== undefined &&
        item.source !== source &&
        item.identity === deps.identity?.()
      ) {
        seen.add(item)
        const before = item.source
        let start = 0,
          endA = before.length,
          endB = source.length
        while (start < endA && start < endB && before[start] === source[start]) start++
        while (endA > start && endB > start && before[endA - 1] === source[endB - 1]) {
          endA--
          endB--
        }
        if (item.to > item.from && start <= item.from && endA >= item.to && endA > start)
          item.invalid = true
        const map = (offset: number, end: boolean) =>
          offset < start
            ? offset
            : offset > endA
              ? offset + endB - endA
              : endA === start
                ? end
                  ? start
                  : endB
                : offset === start
                  ? start
                  : offset === endA
                    ? endB
                    : end
                      ? endB
                      : start
        item.from = map(item.from, false)
        item.to = Math.max(item.from, map(item.to, true))
        item.source = source
      }
    const key = JSON.stringify([deps.identity?.(), deps.mode(), source])
    const doc = deps.getEditor()?.state.doc
    if (key !== lastKey || doc !== lastDoc) {
      revision++
      lastKey = key
      lastDoc = doc
    }
    return `markdown-live:${revision}`
  }
  const captureFocus = () => {
    observe()
    for (const [key, value] of focuses) if (value.expires < Date.now()) focuses.delete(key)
    for (const [key, value] of referenceTokens) if (value.expires < Date.now()) referenceTokens.delete(key)
    if (focuses.size >= 128) focuses.delete(focuses.keys().next().value!)
    if (referenceTokens.size >= 128) referenceTokens.delete(referenceTokens.keys().next().value!)
    const source = deps.source()
    const capturedRevision = currentRevision(source)
    const editor = deps.mode() === 'markdown' ? deps.getEditor() : null
    const sourceSelection = deps.sourceSelection?.(source)
    const token = crypto.randomUUID()
    const focus: Focus = {
      editor,
      doc: editor?.state.doc,
      from: sourceSelection?.from ?? editor?.state.selection.from ?? 0,
      to: sourceSelection?.to ?? editor?.state.selection.to ?? 0,
      coordinate: sourceSelection ? 'source' : 'prosemirror',
      mode: deps.mode(),
      identity: deps.identity?.(),
      source,
      expires: Date.now() + 300_000,
    }
    focuses.set(token, focus)
    referenceTokens.set(token, {
      editor,
      doc: focus.doc,
      from: focus.from,
      to: focus.to,
      coordinate: focus.coordinate,
      mode: focus.mode,
      identity: focus.identity,
      source: focus.source!,
      revision: capturedRevision,
      expires: focus.expires,
    })
    return token
  }
  // 预览与运行时从同一份已冻结的坐标、源码和脱敏规则生成引用。
  const captureReference = (expected?: 'source' | 'prosemirror') => {
    if (!deps.ready() || deps.hasPendingSource?.()) return undefined
    const focusToken = captureFocus()
    const focus = referenceTokens.get(focusToken)!
    const text = (!expected || expected === focus.coordinate) && focus.from < focus.to
      ? focus.coordinate === 'source'
        ? projectedSourceSelection(focus.source, focus.from, focus.to, focus.editor, false)
        : focus.editor ? projectedVisualSelection(focus.editor, focus.from, focus.to) : ''
      : ''
    if (!text.trim()) {
      focuses.delete(focusToken)
      referenceTokens.delete(focusToken)
      return undefined
    }
    return { text, focusToken, from: focus.from, to: focus.to, expires: focus.expires }
  }
  const focusFor = (request: AgentWorkspaceRequest) =>
    request.guard ? runs.get(request.guard.runId) : undefined
  const limitsFocus = (request: AgentWorkspaceRequest) =>
    request.guard ? runLimits.get(request.guard.runId) === true : false
  const textDiff = (before: string, after: string) => {
    if (before === after) return undefined
    let start = 0,
      endA = before.length,
      endB = after.length
    while (start < endA && start < endB && before[start] === after[start]) start++
    while (endA > start && endB > start && before[endA - 1] === after[endB - 1]) {
      endA--
      endB--
    }
    return { start, endA, endB }
  }
  const assertOperationScope = (
    request: AgentWorkspaceRequest,
    before: PmNode,
    after: PmNode,
    source: string,
    envelope: DocEnvelope,
  ) => {
    const focus = focusFor(request)
    if (!limitsFocus(request)) return
    if (focus?.invalid) fail('HANDLE_STALE', 'The original Send selection no longer exists')
    if (!focus || focus.from === focus.to) return
    if (focus.coordinate === 'source') {
      const diff = textDiff(deps.source(), source)
      if (diff && (diff.start < focus.from || diff.endA > focus.to))
        fail('RANGE_DENIED', 'Native operation changes source outside the Send selection')
    } else {
      const start = before.content.findDiffStart(after.content),
        end = before.content.findDiffEnd(after.content)
      if (
        (start !== null && (start < focus.from || (end && end.a > focus.to))) ||
        envelope.frontmatter !== deps.envelope().frontmatter
      )
        fail(
          'RANGE_DENIED',
          'Native operation changes content or formatting outside the Send selection',
        )
    }
  }
  const adoptOwnSourceSelection = (
    request: AgentWorkspaceRequest,
    before: string,
    after: string,
  ) => {
    const focus = focusFor(request),
      diff = textDiff(before, after)
    if (!focus || focus.coordinate !== 'source' || !diff) return
    const map = (offset: number, end: boolean) =>
      offset < diff.start
        ? offset
        : offset > diff.endA
          ? offset + diff.endB - diff.endA
          : end
            ? diff.endB
            : diff.start
    focus.from = map(focus.from, false)
    focus.to = Math.max(focus.from, map(focus.to, true))
    focus.source = after
  }
  const safeSource = () => {
    if (deps.hasPendingSource?.())
      fail(
        'REVISION_CONFLICT',
        'Pending source edits must finish native parsing before source projection',
      )
    const editor = deps.getEditor()
    if (deps.mode() !== 'markdown' || !editor || protectedContent(editor.getJSON()) === '[]')
      return deps.source()
    return serializeDocText(
      deps.envelope(),
      editor.markdown!.serialize(projectMarkdownJson(editor.getJSON()) as never),
    )
  }
  const summary = (request: AgentWorkspaceRequest) => {
    const editor = deps.getEditor()
    const focus = focusFor(request)
    const source = safeSource()
    const blocks: { index: number; type: string; text: string }[] = []
    if (deps.mode() === 'markdown' && !deps.hasPendingSource?.())
      editor?.state.doc.forEach((node, _offset, index) =>
        blocks.push({
          index,
          type: node.type.name,
          text: modelTextOf(node.toJSON() as never).slice(0, 400),
        }),
      )
    const rawFm = deps.envelope().frontmatter || parseDocText(source).frontmatter
    return {
      mode: deps.mode(),
      revision: currentRevision(),
      frontmatter: parseFrontmatterStructured(rawFm),
      isBlank: !source.trim() && (deps.mode() !== 'markdown' || !editor ||
        (editor.state.doc.childCount === 1 && editor.state.doc.firstChild?.type.name === 'paragraph' && editor.state.doc.firstChild.content.size === 0)),
      characterCount: source.length,
      blocks,
      nativeProjectionPending: deps.hasPendingSource?.() ?? false,
      scope: focus?.invalid
        ? { kind: 'invalid-selection' }
        : focus && focus.from !== focus.to
          ? { kind: 'selection', coordinate: focus.coordinate, from: focus.from, to: focus.to }
          : { kind: 'document' },
      limitToFocus: limitsFocus(request),
      writeScope:
        limitsFocus(request) && focus
          ? {
              kind: focus.invalid ? 'invalid-selection' : 'selection',
              coordinate: focus.coordinate,
              from: focus.from,
              to: focus.to,
            }
          : { kind: 'document' },
    }
  }
  const prepareMdOps = (ops: MdOp[], request: AgentWorkspaceRequest) => {
    if (deps.mode() !== 'markdown')
      fail('CAPABILITY_UNSUPPORTED', 'Use source_patch for plain text or JSON')
    if (deps.hasPendingSource?.())
      fail(
        'REVISION_CONFLICT',
        'Pending source edits must finish native parsing before native operations',
      )
    const editor = deps.getEditor() ?? fail('HOST_UNAVAILABLE', 'Markdown editor unavailable')
    const focus = focusFor(request)
    if (
      focus?.invalid &&
      (limitsFocus(request) || JSON.stringify(ops).includes('"selection"'))
    )
      fail('HANDLE_STALE', 'The original Send selection no longer exists')
    if (
      JSON.stringify(ops).includes('"selection"') &&
      (!focus || focus.invalid || focus.coordinate !== 'prosemirror')
    )
      fail(
        'CAPABILITY_DENIED',
        'Selection operations require the trusted Send selection in the visual editor; source selections use source_patch',
      )
    const shadow = shadowEditor()
    try {
      shadow.commands.setContent(editor.getJSON())
      if (focus)
        shadow.view.dispatch(
          shadow.state.tr.setSelection(
            TextSelection.create(
              shadow.state.doc,
              Math.min(focus.from, shadow.state.doc.content.size),
              Math.min(focus.to, shadow.state.doc.content.size),
            ),
          ),
        )
      let envelope = { ...deps.envelope() }
      const result = runOps(shadow, ops, {
        source: 'ai',
        frontmatter: {
          read: () => frontmatterInner(envelope.frontmatter),
          write: (inner) => {
            envelope = { ...envelope, frontmatter: buildFrontmatterRaw(inner) }
          },
        },
      })
      const failure = result.results.find((item) => !item.ok)
      if (failure && !failure.ok) fail('DATA_INVALID', failure.error)
      if (protectedContent(editor.getJSON()) !== protectedContent(shadow.getJSON()))
        fail('CAPABILITY_DENIED', 'Native operation changes withheld content')
      const source = deps.serialize(shadow, envelope)
      assertOperationScope(
        request,
        editor.state.doc,
        editor.schema.nodeFromJSON(shadow.getJSON()),
        source,
        envelope,
      )
      const selectionOverride =
        focus && focus.coordinate === 'prosemirror'
          ? {
              from: Math.min(focus.from, editor.state.doc.content.size),
              to: Math.min(focus.to, editor.state.doc.content.size),
            }
          : undefined
      const reviewHint = resolveOpsReviewHint(editor, ops, selectionOverride)
      return { source, json: shadow.getJSON(), result, reviewHint }
    } finally {
      shadow.destroy()
    }
  }
  const commitMdOps = (
    prepared: unknown,
    request: AgentWorkspaceRequest,
    summaryLabel: string,
  ) => {
    const value = prepared as {
      source: string
      json: object
      result: unknown
      reviewHint: MarkdownReviewHint
    }
    const editor = deps.getEditor()
    if (!editor) fail('HOST_UNAVAILABLE', 'Markdown editor unavailable')
    const before = deps.source()
    armMarkdownCommitReview(
      editor,
      request.guard?.runId,
      value.reviewHint.replace,
      value.reviewHint.replaceRange,
      {
        runId: request.guard?.runId,
        operationId: request.guard?.operationId,
        summary: summaryLabel,
      },
    )
    deps.commit(value.source, editor.schema.nodeFromJSON(value.json), request.guard?.runId)
    adoptOwnSourceSelection(request, before, value.source)
    return value.result
  }
  const handler = createLiveAuthorityHandler({
    kind: 'markdown',
    currentRevision,
    snapshot: (_binding, request) => {

      safeSource()
      const token =
        request.params.input && typeof request.params.input === 'object'
          ? (request.params.input as Record<string, unknown>).focusToken
          : undefined
      const suppliedLimit =
        request.params.input && typeof request.params.input === 'object'
          ? (request.params.input as Record<string, unknown>).limitToFocus
          : undefined
      if (suppliedLimit !== undefined && typeof suppliedLimit !== 'boolean')
        fail('INVALID_ARGUMENT', 'Trusted Send scope constraint must be boolean')
      if (request.guard?.runId && !runs.has(request.guard.runId)) {
        const focus = typeof token === 'string' ? focuses.get(token) : undefined
        if (
          token &&
          (!focus ||
            focus.expires < Date.now() ||
            focus.mode !== deps.mode() ||
            focus.identity !== deps.identity?.() ||
            (focus.editor && focus.editor !== deps.getEditor()))
        )
          fail('HOST_EPOCH_STALE', 'Send selection belongs to a previous document')
        if (focus?.invalid && suppliedLimit === true)
          fail('REVISION_CONFLICT', 'The Send selection no longer exists')
        if (suppliedLimit === true && (!focus || focus.from === focus.to))
          fail('FOCUS_REQUIRED', 'A selection-only request requires the trusted Send selection')
        if (focus?.runId && focus.runId !== request.guard.runId)
          fail('HANDLE_STALE', 'The Send selection already belongs to another task')
        if (focus) focus.runId = request.guard.runId
        runs.set(request.guard.runId, focus)
        runLimits.set(request.guard.runId, suppliedLimit === true)
      } else if (
        request.guard?.runId &&
        suppliedLimit !== undefined &&
        suppliedLimit !== runLimits.get(request.guard.runId)
      ) {
        fail('CAPABILITY_DENIED', 'The task write constraint cannot change after Send')
      }
      return summary(request)
    },
    source: async (binding) => ({
      text: safeSource(),
      ...(deps.assets && deps.mode() === 'markdown'
        ? await deps.assets(binding, currentRevision())
        : {}),
    }),
    readTools: [
      {
        definition: {
          name: 'get_document_context',
          description: 'Read the live native document and the selection fixed at Send.',
          effect: 'read',
          capturesLiveState: true,
          inputSchema: { type: 'object', additionalProperties: false },
        },
        read: (_input, request) => summary(request),
      },
      {
        definition: {
          name: 'read_source',
          description:
            'Read exact live source with bounded UTF-16 offsets; hidden spans use placeholders. Continue with the returned revision to prevent mixing source versions.',
          effect: 'read',
          capturesLiveState: true,
          inputSchema: {
            type: 'object',
            additionalProperties: false,
            properties: {
              offset: { type: 'integer', minimum: 0 },
              limit: { type: 'integer', minimum: 1, maximum: 128000 },
              revision: { type: 'string', maxLength: 512 },
            },
          },
        },
        read: (input) => {
          const {
            offset = 0,
            limit = 32000,
            revision: expectedRevision,
          } = input as { offset?: number; limit?: number; revision?: string }
          const nativeRevision = currentRevision()
          if (offset > 0 && !expectedRevision)
            fail('INVALID_ARGUMENT', 'A continued source read requires the first page revision')
          if (expectedRevision && expectedRevision !== nativeRevision)
            fail('REVISION_CONFLICT', 'Source changed between continuation pages')
          const source = safeSource()
          if (offset > source.length) {
            fail(
              'INVALID_ARGUMENT',
              `Source offset ${offset} exceeds totalLength ${source.length} (revision ${nativeRevision})`,
            )
          }
          if (
            offset > 0 &&
            /[\uD800-\uDBFF]/.test(source[offset - 1] ?? '') &&
            /[\uDC00-\uDFFF]/.test(source[offset] ?? '')
          )
            fail(
              'INVALID_ARGUMENT',
              `Source offset ${offset} is outside a valid UTF-16 boundary (totalLength ${source.length}, revision ${nativeRevision})`,
            )
          let end = Math.min(source.length, offset + limit)
          if (
            end < source.length &&
            /[\uD800-\uDBFF]/.test(source[end - 1] ?? '') &&
            /[\uDC00-\uDFFF]/.test(source[end] ?? '')
          )
            end--
          if (end === offset && end < source.length) end = Math.min(source.length, end + 2)
          const complete = end >= source.length
          return {
            text: source.slice(offset, end),
            offset,
            nextOffset: end,
            endOffset: end,
            revision: nativeRevision,
            total: source.length,
            totalLength: source.length,
            complete,
            hasMore: !complete,
          }
        },
      },
      {
        definition: {
          name: 'read_blocks',
          description:
            'Read full Markdown source and block types for a 0-based top-level block range [startIndex..endIndex]. Supports bounded paging via offset and limit.',
          effect: 'read',
          capturesLiveState: true,
          inputSchema: {
            type: 'object',
            additionalProperties: false,
            required: ['startIndex', 'endIndex'],
            properties: {
              startIndex: { type: 'integer', minimum: 0 },
              endIndex: { type: 'integer', minimum: 0 },
              offset: { type: 'integer', minimum: 0 },
              limit: { type: 'integer', minimum: 1, maximum: 128000 },
            },
          },
        },
        read: (input) => {
          if (deps.mode() !== 'markdown') {
            fail('CAPABILITY_UNSUPPORTED', 'read_blocks requires Markdown mode; use read_source instead')
          }
          if (deps.hasPendingSource?.()) {
            fail(
              'REVISION_CONFLICT',
              'Pending source edits must finish native parsing before reading native blocks',
            )
          }
          const editor = deps.getEditor()
          if (!editor) fail('HOST_UNAVAILABLE', 'Markdown editor unavailable')
          const args = input as {
            startIndex: number
            endIndex: number
            offset?: number
            limit?: number
          }
          const rev = currentRevision()
          const doc = editor.state.doc
          const totalBlocks = doc.childCount
          if (
            args.startIndex < 0 ||
            args.endIndex < args.startIndex ||
            args.endIndex >= totalBlocks
          ) {
            fail(
              'INVALID_ARGUMENT',
              `Block range [${args.startIndex}..${args.endIndex}] is out of range (totalBlocks: ${totalBlocks}, valid: 0..${Math.max(0, totalBlocks - 1)}, revision: ${rev})`,
            )
          }
          const blocks: Array<{ index: number; type: string; markdown: string }> = []
          const selectedJson: unknown[] = []
          doc.forEach((node, _offset, index) => {
            if (index < args.startIndex || index > args.endIndex) return
            const json = node.toJSON()
            selectedJson.push(json)
            const serialized =
              editor.markdown?.serialize(
                projectMarkdownJson({ type: 'doc', content: [json] }) as never,
              ) ?? modelTextOf(json as never)
            blocks.push({ index, type: node.type.name, markdown: serialized })
          })
          const full =
            editor.markdown?.serialize(
              projectMarkdownJson({ type: 'doc', content: selectedJson }) as never,
            ) ?? blocks.map((b) => b.markdown).join('\n\n')
          const offset = args.offset ?? 0
          const limit = args.limit ?? 32000
          if (offset > full.length) {
            fail(
              'INVALID_ARGUMENT',
              `Block output offset ${offset} exceeds totalLength ${full.length} (revision ${rev})`,
            )
          }
          let end = Math.min(full.length, offset + limit)
          if (
            end < full.length &&
            /[\uD800-\uDBFF]/.test(full[end - 1] ?? '') &&
            /[\uDC00-\uDFFF]/.test(full[end] ?? '')
          ) {
            end--
          }
          const complete = end >= full.length
          return {
            text: full.slice(offset, end),
            offset,
            nextOffset: end,
            total: full.length,
            totalLength: full.length,
            complete,
            hasMore: !complete,
            revision: rev,
            blocks,
          }
        },
      },
      {
        definition: {
          name: 'markdown_search',
          description:
            'Search the live document text by plain substring or regular expression, returning block index, 1-based line number, column, and context lines.',
          effect: 'read',
          capturesLiveState: true,
          inputSchema: {
            type: 'object',
            additionalProperties: false,
            required: ['query'],
            properties: {
              query: { type: 'string', minLength: 1 },
              regex: { type: 'boolean' },
              matchCase: { type: 'boolean' },
              maxResults: { type: 'integer', minimum: 1, maximum: 200 },
              contextLines: { type: 'integer', minimum: 0, maximum: 5 },
            },
          },
        },
        read: (input) => {
          const args = input as {
            query: string
            regex?: boolean
            matchCase?: boolean
            maxResults?: number
            contextLines?: number
          }
          const rev = currentRevision()
          const source = safeSource()
          if (args.regex) {
            try {
              new RegExp(args.query, args.matchCase ? 'g' : 'gi')
            } catch (err) {
              fail(
                'INVALID_ARGUMENT',
                `Invalid regular expression "${args.query}": ${err instanceof Error ? err.message : String(err)} (revision ${rev})`,
              )
            }
          }
          // 在 Markdown 模式下计算块级行号映射，使搜索命中能回溯所属 blockIndex
          const blockLineRanges: BlockLineRange[] = []
          const editor = deps.getEditor()
          if (deps.mode() === 'markdown' && editor && !deps.hasPendingSource?.()) {
            const parsed = parseDocText(source)
            const fmLines = parsed.frontmatter
              ? parsed.frontmatter.split(/\r?\n/).length - 1
              : 0
            let lineCursor = fmLines + 1
            const bodyLines = parsed.body.split(/\r?\n/)
            editor.state.doc.forEach((node, _offset, index) => {
              const md =
                editor.markdown?.serialize(
                  projectMarkdownJson({ type: 'doc', content: [node.toJSON()] }) as never,
                ) ?? ''
              const lineCount = Math.max(1, md.trimEnd().split(/\r?\n/).length)
              // 跳过块间空行以精确对齐实际源码起始行
              const firstLine = md.trimEnd().split(/\r?\n/)[0] ?? ''
              while (lineCursor - fmLines - 1 < bodyLines.length) {
                const candidate = bodyLines[lineCursor - fmLines - 1] ?? ''
                if (candidate.trim() !== '' || firstLine.trim() === '') break
                lineCursor++
              }
              const startLine = lineCursor
              const endLine = startLine + lineCount - 1
              blockLineRanges.push({ blockIndex: index, startLine, endLine })
              lineCursor = endLine + 1
            })
          }
          const result = searchMarkdownSource(source, args.query, {
            regex: args.regex,
            matchCase: args.matchCase,
            maxResults: args.maxResults,
            contextLines: args.contextLines,
            blockLineRanges,
          })
          return {
            ...result,
            revision: rev,
          }
        },
      },
      {
        definition: {
          name: 'markdown_wiki_info',
          description:
            'Inspect live Wiki knowledge-base links and tags for the current Markdown document: resolved outlinks ([[wikilinks]]/![[embeds]]), vault backlinks, and #tags.',
          effect: 'read',
          capturesLiveState: true,
          inputSchema: { type: 'object', additionalProperties: false, properties: {} },
        },
        read: async () => {
          const rev = currentRevision()
          const source = safeSource()
          const parsed = parseDocText(source)
          const fm = parseFrontmatterStructured(
            deps.envelope().frontmatter || parsed.frontmatter,
          )
          const outlinkTargets = extractWikiTargets(parsed.body)
          const bodyTags = extractTags(parsed.body)
          const fmTags = extractFrontmatterTags(fm.data)
          const tags = [...new Set([...fmTags, ...bodyTags])]
          const filePath = deps.filePath?.() ?? null
          let resolvedMap: Record<string, { path: string; fragment: string; found: boolean }> = {}
          let backlinks: Array<{ source: string; target: string }> = []
          if (filePath && deps.wiki) {
            const [resolved, backs] = await Promise.all([
              outlinkTargets.length > 0
                ? deps.wiki.resolveLinks({ fromPath: filePath, targets: outlinkTargets }).catch(() => ({}))
                : Promise.resolve({}),
              deps.wiki.backlinks(filePath).catch(() => []),
            ])
            resolvedMap = resolved
            backlinks = backs
          }
          return {
            filePath,
            savedInVault: Boolean(filePath),
            revision: rev,
            tags,
            outlinks: outlinkTargets.map((target) => {
              const info = resolvedMap[target]
              return {
                target,
                resolvedPath: info?.path ?? '',
                fragment: info?.fragment ?? '',
                found: info?.found ?? false,
              }
            }),
            backlinks,
          }
        },
      },
    ],
    writeTools: [
      {
        definition: {
          name: 'apply_ops',
          description: `Atomically apply native Markdown operations. Selection targets use the Send selection. ${buildOpsGuide()}`,
          effect: 'write',
          inputSchema: {
            type: 'object',
            additionalProperties: false,
            required: ['ops'],
            properties: {
              ops: { type: 'array', minItems: 1, maxItems: 128, items: { type: 'object' } },
            },
          },
        },
        prepare: (input, request) => {
          const parsed = validateOps((input as { ops: unknown }).ops)
          const ops = 'ops' in parsed ? parsed.ops : fail('INVALID_ARGUMENT', parsed.error)
          return prepareMdOps(ops, request)
        },
        commit: (prepared, request) => commitMdOps(prepared, request, 'apply_ops'),
      },
      {
        definition: {
          name: 'markdown_insert_toc',
          description:
            'Extract current headings (h1..h6 up to maxDepth) and insert a Markdown table of contents with anchor links.',
          effect: 'write',
          inputSchema: {
            type: 'object',
            additionalProperties: false,
            properties: {
              afterBlockIndex: { type: 'integer', minimum: -1 },
              maxDepth: { type: 'integer', minimum: 1, maximum: 6 },
            },
          },
        },
        prepare: (input, request) => {
          if (deps.mode() !== 'markdown')
            fail('CAPABILITY_UNSUPPORTED', 'Use source_patch for plain text or JSON')
          if (deps.hasPendingSource?.())
            fail(
              'REVISION_CONFLICT',
              'Pending source edits must finish native parsing before native operations',
            )
          const args = (input && typeof input === 'object' ? input : {}) as Record<string, unknown>
          const afterBlockIndex = args.afterBlockIndex ?? -1
          const maxDepth = args.maxDepth ?? 3
          if (
            typeof afterBlockIndex !== 'number' ||
            !Number.isInteger(afterBlockIndex) ||
            afterBlockIndex < -1
          ) {
            fail('INVALID_ARGUMENT', 'afterBlockIndex must be an integer >= -1')
          }
          if (
            typeof maxDepth !== 'number' ||
            !Number.isInteger(maxDepth) ||
            maxDepth < 1 ||
            maxDepth > 6
          ) {
            fail('INVALID_ARGUMENT', 'maxDepth must be an integer between 1 and 6')
          }
          const editor = deps.getEditor() ?? fail('HOST_UNAVAILABLE', 'Markdown editor unavailable')
          if (afterBlockIndex >= editor.state.doc.childCount) {
            fail(
              'INVALID_ARGUMENT',
              `afterBlockIndex ${afterBlockIndex} is out of range (0..${editor.state.doc.childCount - 1})`,
            )
          }
          const headings: Array<{ level: number; text: string }> = []
          editor.state.doc.forEach((node) => {
            if (node.type.name !== 'heading') return
            const level = Number(node.attrs.level) || 1
            if (level > maxDepth) return
            const text = modelTextOf(node.toJSON() as never).trim()
            if (text) headings.push({ level, text })
          })
          if (headings.length === 0) {
            fail('DATA_INVALID', 'No headings found to generate a table of contents')
          }
          const minLevel = Math.min(...headings.map((h) => h.level))
          const seenSlugs = new Map<string, number>()
          const tocMarkdown = headings
            .map((h) => {
              const indent = '  '.repeat(h.level - minLevel)
              const slug = headingAnchorSlug(h.text, seenSlugs)
              return `${indent}- [${h.text}](#${slug})`
            })
            .join('\n')
          return prepareMdOps(
            [{ op: 'insertContent', after: afterBlockIndex, markdown: tocMarkdown }],
            request,
          )
        },
        commit: (prepared, request) => commitMdOps(prepared, request, 'markdown_insert_toc'),
      },
      {
        definition: {
          name: 'markdown_format_table',
          description:
            'Normalize and align columns in one or all Markdown pipe tables, optionally applying column alignments.',
          effect: 'write',
          inputSchema: {
            type: 'object',
            additionalProperties: false,
            properties: {
              blockIndex: { type: 'integer', minimum: 0 },
              align: {
                oneOf: [
                  { type: 'string', enum: ['left', 'center', 'right'] },
                  {
                    type: 'array',
                    minItems: 1,
                    maxItems: 64,
                    items: { type: 'string', enum: ['left', 'center', 'right'] },
                  },
                ],
              },
            },
          },
        },
        prepare: (input, request) => {
          if (deps.mode() !== 'markdown')
            fail('CAPABILITY_UNSUPPORTED', 'Use source_patch for plain text or JSON')
          if (deps.hasPendingSource?.())
            fail(
              'REVISION_CONFLICT',
              'Pending source edits must finish native parsing before native operations',
            )
          const editor = deps.getEditor() ?? fail('HOST_UNAVAILABLE', 'Markdown editor unavailable')
          const args = (input && typeof input === 'object' ? input : {}) as Record<string, unknown>
          const focus = focusFor(request)
          if (focus?.invalid && limitsFocus(request)) {
            fail('HANDLE_STALE', 'The original Send selection no longer exists')
          }
          const align = args.align as TableAlign | TableAlign[] | undefined
          if (align !== undefined) {
            const validAlign = (v: unknown) => v === 'left' || v === 'center' || v === 'right'
            if (typeof align === 'string') {
              if (!validAlign(align)) fail('INVALID_ARGUMENT', 'Invalid align value')
            } else if (!Array.isArray(align) || align.length === 0 || !align.every(validAlign)) {
              fail('INVALID_ARGUMENT', 'align must be left|center|right or an array of alignments')
            }
          }
          const tableBlocks: Array<{ blockIndex: number; ordinal: number; from: number; to: number }> = []
          let ordinal = 0
          editor.state.doc.forEach((node, offset, index) => {
            if (node.type.name === 'table') {
              tableBlocks.push({
                blockIndex: index,
                ordinal: ordinal++,
                from: offset,
                to: offset + node.nodeSize,
              })
            }
          })
          if (tableBlocks.length === 0) {
            fail('DATA_INVALID', 'No Markdown tables found in the document')
          }
          let targets = tableBlocks
          if (args.blockIndex !== undefined) {
            if (typeof args.blockIndex !== 'number' || !Number.isInteger(args.blockIndex) || args.blockIndex < 0) {
              fail('INVALID_ARGUMENT', 'blockIndex must be a non-negative integer')
            }
            const match = tableBlocks.find((tb) => tb.blockIndex === args.blockIndex)
            if (!match) {
              const available =
                tableBlocks.length > 0
                  ? tableBlocks.map((tb) => tb.blockIndex).join(', ')
                  : '(none)'
              fail(
                'INVALID_ARGUMENT',
                `Block ${args.blockIndex} is not a Markdown table (table block indexes: ${available}; revision: ${currentRevision()})`,
              )
            }
            targets = [match]
          } else if (limitsFocus(request) && focus && focus.to > focus.from) {
            targets = tableBlocks.filter((tb) => tb.to > focus.from && tb.from < focus.to)
            if (targets.length === 0) {
              fail('RANGE_DENIED', 'No Markdown tables exist inside the Send selection')
            }
          }
          if (limitsFocus(request) && focus && focus.to > focus.from) {
            if (targets.some((tb) => tb.from < focus.from || tb.to > focus.to)) {
              fail('RANGE_DENIED', 'Target table extends outside the Send selection')
            }
          }
          const targetOrdinals = new Set(targets.map((tb) => tb.ordinal))
          const { formatted, tablesFormatted } = formatGfmTablesInMarkdown(
            deps.source(),
            targetOrdinals,
            align,
          )
          if (tablesFormatted === 0) {
            fail('DATA_INVALID', 'Could not locate target GFM pipe table in source')
          }
          const shadow = shadowEditor()
          try {
            shadow.commands.setContent(stripLegacyFencedDivs(parseDocText(formatted).body), {
              contentType: 'markdown',
            })
            if (protectedContent(editor.getJSON()) !== protectedContent(shadow.getJSON())) {
              fail('CAPABILITY_DENIED', 'Native operation changes withheld content')
            }
            assertOperationScope(
              request,
              editor.state.doc,
              editor.schema.nodeFromJSON(shadow.getJSON()),
              formatted,
              deps.envelope(),
            )
            const firstTarget = targets[0]!
            const lastTarget = targets[targets.length - 1]!
            const replaceRanges = targets.map((tb) => ({ from: tb.from, to: tb.to }))
            return {
              source: formatted,
              json: shadow.getJSON(),
              result: { formattedTables: tablesFormatted, blockIndexes: targets.map((t) => t.blockIndex) },
              reviewHint: {
                replace: true,
                replaceRanges,
                replaceRange: { from: firstTarget.from, to: lastTarget.to },
              } satisfies MarkdownReviewHint,
            }
          } finally {
            shadow.destroy()
          }
        },
        commit: (prepared, request) => commitMdOps(prepared, request, 'markdown_format_table'),
      },
      {
        definition: {
          name: 'markdown_batch_replace',
          description:
            'Atomically perform multiple exact plain-text replacements across the Markdown document or a target block range via native replaceText ops.',
          effect: 'write',
          inputSchema: {
            type: 'object',
            additionalProperties: false,
            required: ['replacements'],
            properties: {
              replacements: {
                type: 'array',
                minItems: 1,
                maxItems: 50,
                items: {
                  type: 'object',
                  additionalProperties: false,
                  required: ['find', 'replace'],
                  properties: {
                    find: { type: 'string', minLength: 1 },
                    replace: { type: 'string' },
                  },
                },
              },
              target: {
                description: 'Optional block target ("selection" or { start, end? }).',
                oneOf: [
                  { type: 'string', enum: ['selection'] },
                  {
                    type: 'object',
                    additionalProperties: false,
                    required: ['start'],
                    properties: {
                      start: { type: 'integer', minimum: 0 },
                      end: { type: 'integer', minimum: 0 },
                    },
                  },
                ],
              },
            },
          },
        },
        prepare: (input, request) => {
          if (deps.mode() !== 'markdown')
            fail('CAPABILITY_UNSUPPORTED', 'Use source_patch for plain text or JSON')
          const editor = deps.getEditor() ?? fail('HOST_UNAVAILABLE', 'Markdown editor unavailable')
          const args = (input && typeof input === 'object' ? input : {}) as Record<string, unknown>
          const rawReplacements = args.replacements
          if (
            !Array.isArray(rawReplacements) ||
            rawReplacements.length < 1 ||
            rawReplacements.length > 50
          ) {
            fail('INVALID_ARGUMENT', 'replacements must be an array of 1 to 50 items')
          }
          const defaultTarget: BlockTarget =
            args.target !== undefined
              ? (args.target as BlockTarget)
              : limitsFocus(request)
                ? 'selection'
                : { start: 0, end: Math.max(0, editor.state.doc.childCount - 1) }
          const ops: MdOp[] = rawReplacements.map((item, idx) => {
            if (!item || typeof item !== 'object' || Array.isArray(item)) {
              fail('INVALID_ARGUMENT', `replacements[${idx}] must be an object`)
            }
            const entry = item as Record<string, unknown>
            if (typeof entry.find !== 'string' || entry.find.length === 0) {
              fail('INVALID_ARGUMENT', `replacements[${idx}].find must be a non-empty string`)
            }
            if (typeof entry.replace !== 'string') {
              fail('INVALID_ARGUMENT', `replacements[${idx}].replace must be a string`)
            }
            return {
              op: 'replaceText',
              target: defaultTarget,
              find: entry.find,
              replace: entry.replace,
            }
          })
          const parsed = validateOps(ops)
          if (!('ops' in parsed)) fail('INVALID_ARGUMENT', parsed.error)
          return prepareMdOps(parsed.ops, request)
        },
        commit: (prepared, request) => commitMdOps(prepared, request, 'markdown_batch_replace'),
      },
      {
        definition: {
          name: 'source_patch',
          description:
            'Apply exact UTF-16 source replacements atomically. Locate edits by unique oldText (optionally narrowed with 1-based startLine/endLine) without manually computing UTF-16 offsets, or pass from/to offsets (which also serve as a disambiguation anchor); edits must not overlap.',
          effect: 'write',
          inputSchema: {
            type: 'object',
            additionalProperties: false,
            required: ['edits'],
            properties: {
              revision: {
                type: 'string',
                maxLength: 512,
                description: 'Optional expected document revision to guard against stale source edits.',
              },
              edits: {
                type: 'array',
                minItems: 1,
                maxItems: 128,
                items: {
                  type: 'object',
                  additionalProperties: false,
                  required: ['oldText', 'text'],
                  properties: {
                    from: { type: 'integer', minimum: 0 },
                    to: { type: 'integer', minimum: 0 },
                    startLine: { type: 'integer', minimum: 1 },
                    endLine: { type: 'integer', minimum: 1 },
                    oldText: { type: 'string' },
                    text: { type: 'string' },
                  },
                },
              },
            },
          },
        },
        prepare: (input, request) => {
          const rev = currentRevision()
          const expectedRevision = (input as { revision?: string }).revision
          if (expectedRevision !== undefined && expectedRevision !== rev) {
            fail(
              'REVISION_CONFLICT',
              `Source revision mismatch: expected ${expectedRevision}, actual ${rev}`,
            )
          }
          const editor = deps.getEditor()
          if (deps.mode() === 'markdown' && !editor) {
            fail('HOST_UNAVAILABLE', `Markdown editor unavailable (revision ${rev})`)
          }
          const focus = focusFor(request)
          if (focus?.invalid && limitsFocus(request))
            fail('HANDLE_STALE', 'The original Send selection no longer exists')
          if (
            limitsFocus(request) &&
            focus &&
            focus.to > focus.from &&
            focus.coordinate !== 'source'
          )
            fail(
              'RANGE_DENIED',
              'A visual Send selection requires native apply_ops; raw source offsets cannot expand its scope',
            )
          if (deps.mode() === 'markdown' && editor && protectedContent(editor.getJSON()) !== '[]')
            fail(
              'CAPABILITY_DENIED',
              'Source offsets are unavailable while native content is withheld; use apply_ops',
            )
          const before = deps.source()
          const lineStarts = computeLineStarts(before)
          const isLimitedFocus = limitsFocus(request)
          const hasFocusScope = Boolean(isLimitedFocus && focus && focus.to > focus.from)
          const focusRange =
            hasFocusScope && focus ? { from: focus.from, to: focus.to } : undefined
          const rawEdits = (input as { edits: SourcePatchEditInput[] }).edits
          // 仅空文档、非限定选区且单条编辑时才允许省略 from/to 的空 oldText 唯一插入
          const allowEmptyDocInsert =
            before.length === 0 && !isLimitedFocus && rawEdits.length === 1
          const edits = rawEdits
            .map((edit) =>
              resolveSourcePatchEdit(
                before,
                edit,
                lineStarts,
                focusRange,
                hasFocusScope,
                allowEmptyDocInsert,
              ),
            )
            .sort((a, b) => a.from - b.from || a.to - b.to)
          let previousEnd = -1
          for (const edit of edits) {
            if (hasFocusScope && focus && (edit.from < focus.from || edit.to > focus.to))
              fail('RANGE_DENIED', 'Source patch changes text outside the Send selection')
            if (
              edit.from < previousEnd ||
              edit.from > edit.to ||
              edit.to > before.length ||
              before.slice(edit.from, edit.to) !== edit.oldText
            )
              fail('REVISION_CONFLICT', 'Source patch does not match live text')
            for (const offset of [edit.from, edit.to])
              if (
                offset > 0 &&
                offset < before.length &&
                /[\uD800-\uDBFF]/.test(before[offset - 1]!) &&
                /[\uDC00-\uDFFF]/.test(before[offset]!)
              )
                fail('INVALID_ARGUMENT', 'Patch boundary splits a Unicode character')
            previousEnd = edit.to
          }
          const isReplacePatch = edits.some((edit) => edit.from < edit.to || edit.oldText.length > 0)
          const patchRanges =
            isReplacePatch && deps.mode() === 'markdown' && editor
              ? locateSourcePatchRangesInDoc(editor, edits)
              : []
          const patchBound =
            patchRanges.length > 0
              ? {
                  from: Math.min(...patchRanges.map((r) => r.from)),
                  to: Math.max(...patchRanges.map((r) => r.to)),
                }
              : undefined
          let source = before
          for (const edit of [...edits].reverse())
            source = source.slice(0, edit.from) + edit.text + source.slice(edit.to)
          if (deps.mode() !== 'markdown') return { source, replace: isReplacePatch }
          const shadow = shadowEditor()
          try {
            shadow.commands.setContent(stripLegacyFencedDivs(parseDocText(source).body), {
              contentType: 'markdown',
            })
            return {
              source,
              json: shadow.getJSON(),
              replace: isReplacePatch,
              replaceRange: patchBound,
            }
          } finally {
            shadow.destroy()
          }
        },
        commit: (prepared, request) => {
          const value = prepared as {
            source: string
            json?: object
            replace?: boolean
            replaceRange?: AiReviewRange
          }
          const before = deps.source()
          const editor = deps.getEditor()
          let nextDoc: PmNode | undefined
          if (value.json) {
            if (!editor) fail('HOST_UNAVAILABLE', 'Markdown editor unavailable')
            nextDoc = editor.schema.nodeFromJSON(value.json)
          }
          if (editor && value.json) {
            armMarkdownCommitReview(
              editor,
              request.guard?.runId,
              Boolean(value.replace),
              value.replaceRange,
              {
                runId: request.guard?.runId,
                operationId: request.guard?.operationId,
                summary: 'source_patch',
              },
            )
          }
          deps.commit(
            value.source,
            nextDoc,
            request.guard?.runId,
          )
          adoptOwnSourceSelection(request, before, value.source)
          return { changed: true }
        },
      },
    ],
    visual: createMarkdownVisualHandler({
      getEditor: () => deps.getEditor(),
      mode: () => deps.mode(),
      revision: currentRevision,
      source: safeSource,
      hasPendingSource: deps.hasPendingSource,
      title: () => {
        const filePath = deps.filePath?.()
        if (filePath) {
          const base = filePath.replace(/^.*[/\\]/, '').replace(/\.(md|markdown|txt|json)$/i, '')
          if (base) return base
        }
        return deps.title?.() || 'Untitled'
      },
      renderPdfBytes:
        deps.visual?.renderPdfBytes ??
        (async (html) => {
          const res = await window.markdownApi?.renderPdfBuffer?.(html)
          if (!res?.ok || !res.base64) {
            throw new AgentWorkspaceAuthorityError(
              'HOST_UNAVAILABLE',
              res?.error ?? 'Headless Markdown visual PDF rendering is unavailable',
              'none',
            )
          }
          return decodePdfBase64(res.base64)
        }),
      pdfRenderer: deps.visual?.pdfRenderer,
    }),
    ...(deps.checkpoint ? { checkpoint: deps.checkpoint } : {}),
    ...(deps.save ? { save: deps.save(currentRevision) } : {}),
  } as LiveAuthorityDependencies)
  return {
    handler: async (request: AgentWorkspaceRequest) => {
      const input = request.params.input
      if (request.method === 'snapshot' && input && typeof input === 'object' && !Array.isArray(input) && (input as { referenceOnly?: unknown }).referenceOnly === true) {
        if (request.guard || Object.keys(input).some((key) => key !== 'referenceOnly' && key !== 'focusToken'))
          fail('INVALID_ARGUMENT', 'A selection reference is a read-only request')
        if (request.binding.kind !== 'markdown' || !request.binding.documentId || !request.binding.workspaceId || !Number.isSafeInteger(request.binding.hostEpoch) || request.binding.hostEpoch < 1)
          fail('CAPABILITY_DENIED', 'Invalid Markdown document binding')
        if (!deps.ready()) fail('HOST_UNAVAILABLE', 'Markdown editor is not ready')
        const token = (input as { focusToken?: unknown }).focusToken
        const focus = typeof token === 'string' ? referenceTokens.get(token) : undefined
        if (!focus || focus.expires < Date.now() || focus.mode !== deps.mode() || focus.identity !== deps.identity?.() || (focus.editor && focus.editor !== deps.getEditor()))
          fail('HANDLE_STALE', 'The Markdown selection reference has expired')
        if (deps.hasPendingSource?.() || focus.source !== deps.source() || (focus.editor && focus.doc !== focus.editor.state.doc))
          fail('REVISION_CONFLICT', 'The Markdown document changed after selection')
        const excerpt = focus.from < focus.to
          ? focus.coordinate === 'source'
            ? projectedSourceSelection(focus.source, focus.from, focus.to, focus.editor, false)
            : focus.editor ? projectedVisualSelection(focus.editor, focus.from, focus.to) : ''
          : undefined
        const quote = excerpt !== undefined ? prepareAgentSelectionQuote({ label: '已选文本', excerpt }) : undefined
        return { revision: focus.revision, value: quote ? { selectionQuote: quote } : {} }
      }
      const result = await handler(request)
      if (request.method === 'fence' && request.guard?.runId) {
        const focus = runs.get(request.guard.runId)
        runs.delete(request.guard.runId)
        runLimits.delete(request.guard.runId)
        for (const [token, value] of focuses) if (value === focus) focuses.delete(token)
      }
      return result
    },
    captureFocus,
    captureReference,
    dispose() {
      handler.dispose()
      observedEditor?.off('transaction', onTransaction)
      focuses.clear()
      referenceTokens.clear()
      runs.clear()
      runLimits.clear()
    },
  }
}
