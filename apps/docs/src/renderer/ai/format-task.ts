import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import { closeHistory } from '@tiptap/pm/history'
import {
  CONTINUOUS_LINE_NUMBERING_XML,
  lineNumberingOf,
  mergePPrFormat,
  resolveParagraphPropsXml,
  type ParaFormat,
  type ResolveCtx,
} from '@neuprose/docx-engine'
import { AgentWorkspaceAuthorityError } from '../../../../../packages/electron-utils/src/agent-workspace-wire'
import { FORMAT_TEMPLATES, formatModules, formatTaskPrompt, type FormatRules, type FormatTaskIntent } from '../../shared/format-task'
import { docsAuthoredJson } from './selection-fence'
import { adjacentCaptionCandidate, formatBlockRole, inlineFigureParagraph, paginationHeading } from './format-block-role'
import type { WordTemplate } from '../../shared/word-templates'

type Value = number | boolean | string | null
type Attrs = Record<string, Value>
type Change = { index: number; pos: number; kind: string; before: Attrs; after: Attrs }
export interface FormatSectionAccess {
  read(): (string | null)[]
  write(tags: readonly (string | null)[]): void
}
type SectionChange = { access: FormatSectionAccess; before: (string | null)[]; after: (string | null)[] }
type Session = {
  intent: FormatTaskIntent
  template?: WordTemplate
  doc: PmNode
  preparedDoc?: PmNode
  range: [number, number]
  runId?: string
  active?: boolean
  revision?: string
  inspected: Set<number>
  confirmedCaptions: Map<number, { anchor: string; role: 'figureCaption' | 'tableCaption' }>
  changes: Change[]
  sectionChange?: SectionChange
  conflict: boolean
  previous?: Session
  deferAutoSave?: boolean
}

const tasks = new WeakMap<Editor, Session>()
const needsManualSave = new WeakSet<Editor>()
const hasChanges = (task?: Session) => Boolean(task && (task.changes.length || task.sectionChange))
const continuousFromOne = (tag: string | null) => {
  const numbering = tag ? lineNumberingOf(tag) : undefined
  return numbering?.restart === 'continuous' && numbering.start === 1 && numbering.countBy === 1
}
export const DOCS_FORMAT_MOTION = 'docsFormatMotion'
export const DOCS_FORMAT_SAVE_REBASE = 'docsFormatSaveRebase'
const fail = (message: string, code = 'INVALID_ARGUMENT'): never => {
  throw new AgentWorkspaceAuthorityError(code, message, 'none')
}

export function beginFormatTask(editor: Editor, intent: FormatTaskIntent, selection: boolean, replaceUndo = false, template?: WordTemplate) {
  if (editor.isDestroyed || !editor.isEditable) throw new Error('当前文档不可编辑。')
  const old = tasks.get(editor)
  if (old?.active) throw new Error('当前文档正在排版。')
  if (hasChanges(old) && !replaceUndo) throw new Error('请先撤销上一项任务，或确认保留其结果后再开始新任务。')
  const { doc, selection: selected } = editor.state
  let range: [number, number] = [0, doc.childCount - 1]
  if (selection) {
    if (intent.modules.includes('lineNumbering')) throw new Error('连续行号需要应用到全文。')
    if (selected.empty || selected.$from.depth !== 1 || selected.$to.depth !== 1)
      throw new Error('请选择正文中的完整段落。')
    const first = selected.$from.index(0),
      last = selected.$to.index(0)
    if (selected.from !== selected.$from.start(1) || selected.to !== selected.$to.end(1))
      throw new Error('选区起止须对齐完整段落。')
    range = [first, last]
  }
  tasks.set(editor, {
    intent, template, doc, range, inspected: new Set(), confirmedCaptions: new Map(), changes: [], conflict: false,
    previous: replaceUndo && hasChanges(old) ? old : undefined,
    deferAutoSave: replaceUndo,
  })
}

export function formatTaskNeedsManualSave(editor: Editor | null | undefined) {
  if (!editor) return false
  const task = tasks.get(editor)
  return needsManualSave.has(editor) || (task?.deferAutoSave === true && task.active !== false)
}

export function acknowledgeFormatTaskSave(editor: Editor) {
  needsManualSave.delete(editor)
}

export function formatTaskHasChanges(editor: Editor) {
  return hasChanges(tasks.get(editor))
}

export function chatFormatNeedsWordPreview(editor: Editor) {
  const task = tasks.get(editor)
  return Boolean(task?.active && task.intent.chatPrompt)
}

export function forgetFormatTask(editor: Editor) {
  if (tasks.get(editor)?.active) throw new Error('请先停止正在运行的排版任务。')
  tasks.delete(editor)
}

export function endFormatTask(editor: Editor, runId?: string, requestId?: string) {
  const task = tasks.get(editor)
  if (!task) return
  if (requestId && task.intent.id !== requestId) return
  if (runId && task.runId !== runId && (task.runId || task.intent.id !== requestId)) return
  task.active = false
  if (!hasChanges(task) && task.previous) tasks.set(editor, task.previous)
}

export function clearFormatTask(editor: Editor) {
  tasks.delete(editor)
  needsManualSave.delete(editor)
}

export function trackFormatUndo(editor: Editor, tr: Transaction) {
  const current = tasks.get(editor)
  if (!tr.docChanged || !current || (current.runId && tr.getMeta('docsAgentRunId') === current.runId)) return
  const task = current.previous ?? current
  if (!hasChanges(task)) return
  if (tr.getMeta(DOCS_FORMAT_SAVE_REBASE) === true && tr.before.childCount === tr.doc.childCount) {
    const offsets: number[] = []
    tr.doc.forEach((_node, pos) => offsets.push(pos))
    for (const change of task.changes) {
      // Saving updates native paragraph metadata with setNodeMarkup, which
      // replaces the node boundary even when the paragraph itself survived.
      const index = tr.before.resolve(change.pos).index()
      const before = tr.before.maybeChild(index)
      const after = tr.doc.maybeChild(index)
      if (!before || !after || after.type !== before.type || after.textContent !== before.textContent) {
        task.conflict = true
        continue
      }
      change.pos = offsets[index]!
    }
    return
  }
  if (tr.before.childCount !== tr.doc.childCount) task.conflict = true
  for (const change of task.changes) {
    const mapped = tr.mapping.mapResult(change.pos, 1)
    if (mapped.deleted || mapped.deletedAcross) task.conflict = true
    change.pos = mapped.pos
  }
}

export function undoFormatTask(editor: Editor, runId?: string) {
  const task = tasks.get(editor)
  if (!task || (runId && task.runId !== runId) || !hasChanges(task))
    throw new Error('这项任务没有可撤销的排版修改。')
  if (task.active || !editor.isEditable || task.conflict)
    throw new Error('文档结构或编辑权限已变化，无法安全撤销。')
  const tr = editor.state.tr
  for (const { pos, kind, before, after } of task.changes) {
    const node = tr.doc.nodeAt(pos)
    if (
      !node ||
      node.type.name !== kind ||
      Object.keys(after).some((key) => node.attrs[key] !== after[key])
    )
      throw new Error('目标段落或同一格式属性已被修改，任务撤销存在冲突。')
    for (const [key, value] of Object.entries(before)) tr.setNodeAttribute(pos, key, value)
  }
  if (task.sectionChange) {
    const { access, before, after } = task.sectionChange
    const current = access.read()
    if (current.length !== after.length || current.some((tag, i) => tag !== after[i]))
      throw new Error('分节行号设置已变化，任务撤销存在冲突。')
    access.write(before)
  }
  if (task.deferAutoSave) needsManualSave.add(editor)
  dispatchFormatTransaction(editor, tr, task.runId ?? task.intent.id)
  tasks.delete(editor)
}

// 排版任务同时拥有段落属性和 Word 分节设置。
// 若只记录 ProseMirror 步骤，常规撤销/重做只会还原一半操作。
function dispatchFormatTransaction(editor: Editor, tr: Transaction, runId?: string) {
  editor.view.dispatch(closeHistory(tr).setMeta('addToHistory', false)
    .setMeta('docsAgentRunId', runId).setMeta(DOCS_FORMAT_MOTION, true))
}

const paragraph = (node: PmNode) => ['docParagraph', 'docHeading'].includes(node.type.name)
const eligibleParagraph = (node: PmNode) =>
  paragraph(node) &&
  !node.attrs.pPrChange &&
  !node.attrs.blockRevision &&
  !node.attrs.sdtShell &&
  !node.attrs.strayList &&
  !node.attrs.frame &&
  !node.attrs.frameBox &&
  !node.attrs.dropCap &&
  !node.attrs.outlineOnly
const eligible = (node: PmNode) => eligibleParagraph(node) && !!node.textContent.trim()
const supportedPictureParagraph = (node: PmNode | null) =>
  Boolean(node && ((eligibleParagraph(node) && inlineFigureParagraph(node)) ||
    (node.type.name === 'docProtected' && node.attrs.formatInlinePicture &&
      !node.attrs.imageWrap && !node.attrs.blockRevision)))

export function effectiveFormatParagraph(node: PmNode, ctx: ResolveCtx) {
  const attrs = node.attrs
  const format: ParaFormat = {
    align: attrs.align ?? undefined,
    spaceBefore: attrs.spaceBefore ?? undefined,
    spaceAfter: attrs.spaceAfter ?? undefined,
    spaceBeforeAuto: attrs.spaceBeforeAuto ?? undefined,
    spaceAfterAuto: attrs.spaceAfterAuto ?? undefined,
    lineRule: attrs.lineRule ?? undefined,
    lineRawTwips: attrs.lineRawTwips ?? undefined,
    lineSpacing: attrs.lineSpacing ?? undefined,
    indentFirstLine: attrs.indentFirstLine ?? undefined,
    charIndents: attrs.indentFirstLineChars ? { firstLine: attrs.indentFirstLineChars } : undefined,
    indentLeft: attrs.indentLeft ?? undefined,
    indentRight: attrs.indentRight ?? undefined,
    keepNext: attrs.keepNext ?? undefined,
    keepLines: attrs.keepLines ?? undefined,
    pageBreakBefore: attrs.pageBreakBefore ?? undefined,
    contextualSpacing: attrs.contextualSpacing ?? undefined,
  }
  const direct = mergePPrFormat('', format)
  const style =
    typeof attrs.styleId === 'string'
      ? '<w:pStyle w:val="' +
        attrs.styleId.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;') +
        '"/>'
      : ''
  return resolveParagraphPropsXml(
    '<w:pPr>' + style + direct.replace(/^<w:pPr>|<\/w:pPr>$/g, '') + '</w:pPr>',
    ctx,
  )
}

function taskRole(doc: PmNode, index: number, task: Session, ctx: ResolveCtx) {
  const role = formatBlockRole(doc, index, ctx)
  const confirmed = task.confirmedCaptions.get(index)
  return role === 'uncertain' && confirmed && doc.child(index).textContent.trim() === confirmed.anchor &&
    adjacentCaptionCandidate(doc, index) === confirmed.role ? confirmed.role : role
}

function captionPlacementNeedsReview(doc: PmNode, index: number, task: Session, ctx: ResolveCtx) {
  if (!task.intent.rules?.captionKeepWithObject) return false
  const role = taskRole(doc, index, task, ctx)
  if (role === 'caption') return true
  if (['tableCaption', 'figureCaption'].includes(role) && !eligible(doc.child(index))) return true
  if (role === 'tableCaption')
    return index >= task.range[1] || doc.maybeChild(index + 1)?.type.name !== 'docTable' ||
      Boolean(doc.child(index + 1).attrs.pageBreakBefore)
  if (role === 'figureCaption')
    return index <= task.range[0] || !supportedPictureParagraph(doc.maybeChild(index - 1)) ||
      effectiveFormatParagraph(doc.child(index), ctx).pageBreakBefore
  return false
}

function basePatch(doc: PmNode, index: number, task: Session, ctx: ResolveCtx): Attrs {
  const node = doc.child(index)
  const rules: FormatRules =
    task.intent.template === 'custom' ? task.intent.rules ?? {} : FORMAT_TEMPLATES[task.intent.template]
  const captionRules = task.intent.modules.includes('captions')
  const next = index < task.range[1] ? doc.child(index + 1) : undefined
  const keepFigure = Boolean(captionRules && rules.captionKeepWithObject && next && !next.attrs.pageBreakLead &&
    supportedPictureParagraph(node) && eligible(next) &&
    taskRole(doc, index + 1, task, ctx) === 'figureCaption' &&
    !effectiveFormatParagraph(next, ctx).pageBreakBefore)
  if (!keepFigure && !eligibleParagraph(node)) return {}
  if (!eligible(node) && !keepFigure) return {}
  const style = effectiveFormatParagraph(node, ctx)
  if (style.hidden || style.list) return {}
  if (keepFigure) return style.keepNext ? {} : { keepNext: true }
  const { bodyLine, bodyLineRule, bodyAfter, bodyAlign, headingBefore, headingAfter } = rules
  const { spacing } = style
  const role = taskRole(doc, index, task, ctx)
  if (role === 'heading' && task.intent.modules.includes('headings')) {
    return {
      ...(headingBefore !== undefined && (spacing.before !== headingBefore || spacing.beforeAuto)
        ? { spaceBefore: headingBefore, spaceBeforeAuto: false }
        : {}),
      ...(headingAfter !== undefined && (spacing.after !== headingAfter || spacing.afterAuto)
        ? { spaceAfter: headingAfter, spaceAfterAuto: false }
        : {}),
    }
  }
  if (captionRules && ['caption', 'tableCaption', 'figureCaption'].includes(role)) {
    const { captionAlign, captionBefore, captionAfter, captionKeepWithObject } = rules
    return {
      ...(captionAlign && style.align !== captionAlign ? { align: captionAlign } : {}),
      ...(captionBefore !== undefined && (spacing.before !== captionBefore || spacing.beforeAuto)
        ? { spaceBefore: captionBefore, spaceBeforeAuto: false }
        : {}),
      ...(captionAfter !== undefined && (spacing.after !== captionAfter || spacing.afterAuto)
        ? { spaceAfter: captionAfter, spaceAfterAuto: false }
        : {}),
      ...(captionKeepWithObject && role === 'tableCaption' && next?.type.name === 'docTable' &&
        !style.keepNext && !next.attrs.pageBreakBefore
        ? { keepNext: true }
        : {}),
    }
  }
  if (role !== 'body' || !task.intent.modules.includes('body')) return {}
  const fixed = bodyLineRule === 'exact'
  return {
    ...(bodyAlign && style.align !== bodyAlign ? { align: bodyAlign } : {}),
    ...(bodyLine !== undefined && (spacing.line?.rule !== bodyLineRule || spacing.line?.raw !== bodyLine)
      ? {
          lineRule: fixed ? 'exact' : 'auto',
          lineRawTwips: bodyLine,
          lineSpacing: fixed ? null : bodyLine / 240,
        }
      : {}),
    ...(bodyAfter !== undefined && (spacing.after !== bodyAfter || spacing.afterAuto)
      ? { spaceAfter: bodyAfter, spaceAfterAuto: false }
      : {}),
  }
}

const taskId = { type: 'string', minLength: 36, maxLength: 36 }
const schema = (properties: Record<string, unknown>, required: string[]) => ({
  type: 'object',
  additionalProperties: false,
  properties: { taskId, ...properties },
  required: ['taskId', ...required],
})
export const formatInspectDefinition = {
  name: 'docs_format_inspect',
  effect: 'read' as const,
  capturesLiveState: true,
  description:
    'Read current Word block structure and effective paragraph format. Continue at next for full coverage. auditOnly reports template violations after edits.',
  inputSchema: schema(
    {
      start: { type: 'integer', minimum: 0 },
      detailIndex: { type: 'integer', minimum: 0 },
      textOffset: { type: 'integer', minimum: 0 },
      auditOnly: { type: 'boolean' },
      anchor: { type: 'string', minLength: 1, maxLength: 500 },
      captions: { type: 'array', maxItems: 12, items: { type: 'object', additionalProperties: false,
        required: ['role', 'anchor'], properties: { role: { type: 'string', enum: ['figureCaption', 'tableCaption'] },
          anchor: { type: 'string', minLength: 1, maxLength: 500 } } } },
    },
    [],
  ),
}
export const formatApplyDefinition = {
  name: 'docs_format_apply',
  effect: 'write' as const,
  description:
    'Apply template rules to inspected blocks, or repair a confirmed page split with keepNext or keepLines. Supply the current revision. No content edits.',
  inputSchema: schema(
    {
      revision: { type: 'string' },
      mode: { type: 'string', enum: ['template', 'keepNext', 'keepLines'] },
      indexes: {
        type: 'array',
        maxItems: 500,
        uniqueItems: true,
        items: { type: 'integer', minimum: 0 },
      },
      anchor: { type: 'string', minLength: 1, maxLength: 500 },
      issueId: { type: 'string', maxLength: 80 },
    },
    ['revision', 'mode', 'indexes'],
  ),
}

export function applyLocalFormatTemplate(editor: Editor, taskId: string, ctx: ResolveCtx, tracked: boolean, sections?: FormatSectionAccess) {
  return createFormatNativeTools({
    editor,
    revision: () => taskId,
    canWrite: () => editor.isEditable && !editor.isDestroyed,
    tracked: () => tracked,
    sectionCount: () => 0,
    lineNumbers: sections?.read,
    resolveContext: () => ctx,
    commitSync: (action) => action(),
  }).applyTemplateLocally(taskId, sections)
}

/** 模板库点击拥有绑定当前文档的独立回执，不经过对话输入框。 */
export function applyGalleryTemplate(editor: Editor, template: WordTemplate, chatPrompt: string, ctx: ResolveCtx,
  sections: FormatSectionAccess, canWrite: () => boolean) {
  if (!canWrite()) throw new Error('当前文档未就绪，或不允许排版。')
  const intent: FormatTaskIntent = { id: crypto.randomUUID(), template: 'custom', modules: formatModules(template.rules),
    rules: template.rules, requirement: '', chatPrompt }
  if (!intent.modules.length) throw new Error('这份模板没有可执行的 Word 规则。')
  beginFormatTask(editor, intent, false, true, template)
  const task = tasks.get(editor)!
  let result: ReturnType<typeof applyLocalFormatTemplate>
  try {
    result = applyLocalFormatTemplate(editor, intent.id, ctx, false, sections)
  } finally {
    endFormatTask(editor, undefined, intent.id)
  }
  // 无变更时恢复上一条撤销记录；若主动请求视觉复核，可复用该准备好的任务，
  // 使其修复项与本机改动合并为同一次撤销操作。
  const idle = tasks.get(editor)
  const canUndo = () => {
    const current = tasks.get(editor)
    return canWrite() && (current === task || current === idle) && !current?.active && hasChanges(current)
  }
  return { ...result, canUndo,
    undoName: () => tasks.get(editor)?.template?.name,
    undo() {
      if (!canUndo()) throw new Error('这项排版已不可撤销。')
      undoFormatTask(editor)
    },
    prepareReview() {
      if (!canWrite() || tasks.get(editor) !== idle || task.active || task.preparedDoc !== editor.state.doc)
        throw new Error('文档或任务已变化，请重新套用模板后再复核。')
      task.active = true
      tasks.set(editor, task)
      return { prompt: formatTaskPrompt(intent), requestId: intent.id }
    },
    endReview: () => endFormatTask(editor, undefined, intent.id),
  }
}
export type GalleryFormatReceipt = ReturnType<typeof applyGalleryTemplate>

export function createFormatNativeTools(deps: {
  editor: Editor
  revision(): string
  canWrite(): boolean
  tracked(): boolean
  sectionCount(): number
  sectionAt?(block: number): number
  lineNumbers?(): (string | null)[]
  sections?: FormatSectionAccess
  resolveContext(): ResolveCtx
  commitSync<T>(fn: () => T): T
}) {
  const { editor } = deps
  function sameSection(index: number) {
    return deps.sectionAt ? deps.sectionAt(index) === deps.sectionAt(index + 1) : deps.sectionCount() === 1
  }
  type Inspect = {
    taskId: string
    start?: number
    detailIndex?: number
    textOffset?: number
    auditOnly?: boolean
    anchor?: string
    captions?: {anchor: string; role: 'figureCaption' | 'tableCaption'}[]
  }
  type Apply = {
    taskId: string
    revision: string
    mode: 'template' | 'keepNext' | 'keepLines'
    indexes: number[]
    anchor?: string
  }
  function getTask(id: string, runId: string | undefined): Session {
    const task = tasks.get(editor)
    if (!task || task.intent.id !== id || !runId || (task.runId && task.runId !== runId))
      return fail('Start this formatting task from the Word panel.', 'CAPABILITY_DENIED')
    if ((task.preparedDoc ?? task.doc) !== editor.state.doc && !task.revision)
      fail('The document changed before the formatting task started.', 'REVISION_CONFLICT')
    task.runId = runId
    task.active = true
    return task
  }
  function inspect(input: Inspect, runId: string | undefined) {
    const task = getTask(input.taskId, runId)
    const revision = deps.revision()
    if (task.revision && task.revision !== revision)
      fail(
        'The document changed outside the task. Start again from the current document.',
        'REVISION_CONFLICT',
      )
    task.revision = revision
    const ctx = deps.resolveContext()
    const doc = editor.state.doc
    const [first, last] = task.range
    const findAnchor = (anchor: string) => {
      const matches: number[] = []
      for (let i = first; i <= last; i++) if (doc.child(i).textContent.trim() === anchor) matches.push(i)
      if (!anchor || matches.length !== 1) return fail('The anchor must match exactly one block in the authorized range.')
      return matches[0]!
    }
    if (input.captions) {
      const matches = input.captions.map(({anchor, role}) => {
        const index = findAnchor(anchor)
        if (adjacentCaptionCandidate(doc, index) !== role || formatBlockRole(doc, index, ctx) !== 'uncertain')
          return fail('The native paragraph and adjacent object do not support this caption identification.')
        return { index, anchor, role }
      })
      for (const match of matches) task.confirmedCaptions.set(match.index, match)
      return { revision, captions: matches }
    }
    if (input.anchor !== undefined) {
      const anchor = input.anchor.trim()
      const index = findAnchor(anchor)
      task.inspected.add(index)
      return { revision, index, anchor, role: taskRole(doc, index, task, ctx),
        nextBlock: index < last ? { kind: doc.child(index + 1).type.name, text: doc.child(index + 1).textContent.slice(0, 160) } : null }
    }
    const start = Math.max(input.start ?? first, first)
    const compact = Boolean(task.intent.chatPrompt && last - first >= 20)
    const end = Math.min(start + (compact ? 40 : 20), last + 1)
    if (input.detailIndex !== undefined) {
      if (
        input.detailIndex < first ||
        input.detailIndex > last ||
        !task.inspected.has(input.detailIndex)
      )
        return fail('Read this block in the authorized range first.')
      const text = doc.child(input.detailIndex).textContent
      const offset = input.textOffset ?? 0
      const nextOffset = offset + 4000
      return {
        revision,
        index: input.detailIndex,
        text: text.slice(offset, nextOffset),
        nextOffset: nextOffset < text.length ? nextOffset : null,
      }
    }
    if (input.auditOnly) {
      const unresolved: number[] = []
      const uncertain: number[] = []
      let placementReviewCount = 0
      for (let index = first; index <= last; index++) {
        if (Object.keys(basePatch(doc, index, task, ctx)).length) unresolved.push(index)
        if (eligible(doc.child(index)) && taskRole(doc, index, task, ctx) === 'uncertain')
          uncertain.push(index)
        if (captionPlacementNeedsReview(doc, index, task, ctx)) placementReviewCount++
      }
      const repairPropertiesPass = task.changes.every(
        (change) =>
          (!change.after.keepNext || effectiveFormatParagraph(doc.child(change.index), ctx).keepNext) &&
          (!change.after.keepLines || effectiveFormatParagraph(doc.child(change.index), ctx).keepLines),
      )
      const restored = editor.state.tr
      for (const { pos, before } of task.changes) {
        for (const [key, value] of Object.entries(before))
          restored.setNodeAttribute(pos, key, value)
      }
      const contentPass =
        !task.conflict &&
        editor.schema
          .nodeFromJSON(docsAuthoredJson(restored.doc.toJSON()))
          .eq(editor.schema.nodeFromJSON(docsAuthoredJson(task.doc.toJSON())))
      const lineNumbers = task.intent.rules?.lineNumbering ? deps.lineNumbers?.() : undefined
      const lineNumberingPass = !task.intent.rules?.lineNumbering ||
        Boolean(lineNumbers?.length && lineNumbers.every(continuousFromOne))
      return {
        revision,
        rulesPass: !unresolved.length && !uncertain.length && !placementReviewCount && repairPropertiesPass && contentPass && lineNumberingPass,
        lineNumberingPass,
        uncertainCount: uncertain.length,
        placementReviewCount,
        uncertain: uncertain.slice(0, 50),
        captionCandidates: uncertain.slice(0, 50).map(i => ({
          anchor: doc.child(i).textContent.trim().slice(0, 500), candidate: adjacentCaptionCandidate(doc, i),
        })),
        unresolvedCount: unresolved.length,
        unresolved: unresolved.slice(0, 50),
        repairPropertiesPass,
        contentPass,
        changes: task.changes.length,
        sectionCount: deps.sectionCount(),
      }
    }
    const blocks = []
    // Most paragraphs in a manuscript share a format. Send each distinct pair
    // of effective and proposed properties once in large interactive inspections.
    const formats = new Map<string, number>()
    for (let index = start; index < end; index++) {
      const node = doc.child(index)
      const format = paragraph(node) ? effectiveFormatParagraph(node, ctx) : undefined
      task.inspected.add(index)
      const textLimit = compact ? 180 : 500
      const block = {
        index,
        kind: node.type.name,
        text: node.textContent.slice(0, textLimit),
        textTruncated: node.textContent.length > textLimit,
        eligible: eligible(node),
        role: taskRole(doc, index, task, ctx),
        ...(taskRole(doc, index, task, ctx) === 'uncertain' ? { candidate: adjacentCaptionCandidate(doc, index) } : {}),
        effective: format && {
          styleId: format.styleId,
          align: format.align,
          spacing: format.spacing,
          indent: format.indent,
          keepNext: format.keepNext,
          keepLines: format.keepLines,
          pageBreakBefore: format.pageBreakBefore,
          sources: format.source,
        },
        templatePatch: basePatch(doc, index, task, ctx),
      }
      if (compact) {
        const { effective, templatePatch, ...summary } = block
        const key = JSON.stringify({ effective, templatePatch })
        if (!formats.has(key)) formats.set(key, formats.size)
        blocks.push({ ...summary, formatIndex: formats.get(key)! })
      } else blocks.push(block)
    }
    return {
      revision,
      ...(task.preparedDoc === doc ? { locallyApplied: true } : {}),
      range: task.range,
      blockCount: doc.childCount,
      ...(task.template && !input.start && input.detailIndex === undefined ? {
        requirements: {
          name: task.template.name, journal: task.template.journal, variant: task.template.variant,
          rules: task.template.rules, coverage: task.template.coverage, sources: task.template.sources,
          gaps: task.template.gaps, notes: task.template.notes,
        },
      } : {}),
      blocks,
      ...(compact ? { formats: [...formats.keys()].map(key => JSON.parse(key)) } : {}),
      batchIndexes: [...task.inspected]
        .filter(index => Object.keys(basePatch(doc, index, task, ctx)).length > 0)
        .slice(0, 500),
      sectionPending: Boolean(task.intent.rules?.lineNumbering &&
        deps.lineNumbers?.().some(tag => !continuousFromOne(tag))),
      next: end <= last ? end : null,
    }
  }
  function plan(input: Apply, runId: string | undefined) {
    const task = getTask(input.taskId, runId)
    if (!deps.canWrite() || deps.tracked())
      fail(
        'Formatting writes require an editable document with revision tracking off.',
        'CAPABILITY_DENIED',
      )
    if (!task.revision || task.revision !== input.revision || task.revision !== deps.revision())
      fail('Read the current formatting revision before applying changes.', 'REVISION_CONFLICT')
    const doc = editor.state.doc
    const ctx = deps.resolveContext()
    const targets = new Set(input.indexes)
    const [first, last] = task.range
    if (
      targets.size !== input.indexes.length ||
      input.indexes.some((index) => index < first || index > last || !task.inspected.has(index))
    )
      fail('Every target must be an inspected block in the authorized range.')
    if (input.mode !== 'template') {
      if (targets.size !== 1) return fail('Choose one inspected anchor for the pagination repair.')
      const index = input.indexes[0]!
      const node = doc.child(index)
      const anchor = input.anchor?.trim()
      const role = taskRole(doc, index, task, ctx)
      const following = doc.maybeChild(index + 1)
      const keepLines = input.mode === 'keepLines'
      const effective = effectiveFormatParagraph(node, ctx)
      let matches = 0
      doc.forEach((candidate) => {
        if (candidate.textContent.trim() === anchor) matches++
      })
      if (
        !(task.intent.chatPrompt || task.intent.modules.includes('pagination')) ||
        !anchor ||
        matches !== 1 ||
        node.textContent.trim() !== anchor ||
        !eligible(node) ||
        (keepLines
          ? !(paginationHeading(role, anchor) || ['tableCaption', 'figureCaption'].includes(role)) || effective.keepLines
          : index >= last || !following ||
            !(paginationHeading(role, anchor) || (role === 'tableCaption' && following.type.name === 'docTable')) ||
            !sameSection(index) || effective.keepNext || effective.hidden || effective.list ||
            following.attrs.pageBreakLead || effectiveFormatParagraph(following, ctx).pageBreakBefore)
      )
        fail(
          'The visual anchor must uniquely identify an eligible heading or caption in the authorized range. Keep-with-next cannot cross an explicit page break or section boundary.',
        )
    }
    const changes: Change[] = []
    doc.forEach((node, pos, index) => {
      if (!targets.has(index)) return
      const patch = input.mode === 'template' ? basePatch(doc, index, task, ctx) : { [input.mode]: true }
      const after = Object.fromEntries(
        Object.entries(patch).filter(([key, value]) => node.attrs[key] !== value),
      )
      if (!Object.keys(after).length) return
      if (Object.keys(after).some((key) => !Object.hasOwn(node.attrs, key)))
        fail('This Word node does not support the requested attribute.')
      changes.push({
        index,
        pos,
        kind: node.type.name,
        after,
        before: Object.fromEntries(Object.keys(after).map((key) => [key, node.attrs[key]])),
      })
    })
    return { task, doc, changes }
  }
  function apply(input: Apply, runId: string | undefined, sections = deps.sections) {
    const { task, doc, changes } = plan(input, runId)
    let sectionChange: SectionChange | undefined
    if (input.mode === 'template' && task.intent.rules?.lineNumbering) {
      const before = sections?.read()
      if (!sections || !before?.length) return fail('当前文档的分节设置不可用。', 'HOST_UNAVAILABLE')
      const after = before.map(tag => {
        if (continuousFromOne(tag)) return tag
        const distance = tag ? lineNumberingOf(tag)?.distance : undefined
        return distance === undefined ? CONTINUOUS_LINE_NUMBERING_XML :
          CONTINUOUS_LINE_NUMBERING_XML.replace('/>', ` w:distance="${distance}"/>`)
      })
      if (before.some((tag, index) => tag !== after[index])) {
        sectionChange = { access: sections, before, after }
      }
    }
    return deps.commitSync(() => {
      const tr = editor.state.tr
      for (const change of changes) {
        for (const [key, value] of Object.entries(change.after))
          tr.setNodeAttribute(change.pos, key, value)
        const before = doc.child(change.index),
          after = tr.doc.child(change.index)
        if (
          !before.content.eq(after.content) ||
          !before.sameMarkup(after.type.create(before.attrs, after.content, after.marks))
        )
          fail('Paragraph content protection failed.', 'DATA_INVALID')
      }
      if (sectionChange) {
        sectionChange.access.write(sectionChange.after)
        task.sectionChange = sectionChange
      }
      if (tr.docChanged || sectionChange) {
        if (task.deferAutoSave) needsManualSave.add(editor)
        task.previous = undefined
        task.inspected.clear()
        dispatchFormatTransaction(editor, tr, runId)
      }
      if (changes.length) {
        const existing = task.changes.length ? new Map(task.changes.map(change => [change.index, change])) : undefined
        for (const change of changes) {
          const prior = existing?.get(change.index)
          if (prior) {
            for (const [key, value] of Object.entries(change.before)) {
              if (!Object.hasOwn(prior.before, key)) prior.before[key] = value
            }
            Object.assign(prior.after, change.after)
          } else task.changes.push(change)
        }
      }
      task.revision = deps.revision()
      return {
        revision: task.revision,
        mutated: tr.docChanged || Boolean(sectionChange),
        numberedSections: sectionChange?.after.filter((tag, index) => tag !== sectionChange?.before[index]).length ?? 0,
        changes: changes.map(({ index, before, after }) => ({ index, before, after })),
      }
    })
  }
  return {
    paginationHeadings() {
      const task = tasks.get(editor)
      if (!task?.intent.chatPrompt) return []
      const doc = editor.state.doc
      const ctx = deps.resolveContext()
      const pairs: { anchor: string; following: string }[] = []
      for (let i = task.range[0]; i < task.range[1]; i++) {
        const node = doc.child(i), next = doc.child(i + 1)
        const anchor = node.textContent.trim()
        if (!eligible(node) || !eligible(next) || !paginationHeading(taskRole(doc, i, task, ctx), anchor) ||
            anchor.length > 500 || next.attrs.pageBreakLead || !sameSection(i)) continue
        const style = effectiveFormatParagraph(node, ctx), following = effectiveFormatParagraph(next, ctx)
        if (style.hidden || style.list || following.hidden || following.pageBreakBefore) continue
        pairs.push({ anchor, following: next.textContent.trim().slice(0, 80) })
      }
      return pairs
    },
    applyTemplateLocally(taskId: string, sections?: FormatSectionAccess) {
      const task = getTask(taskId, taskId)
      const started = performance.now()
      try {
        const doc = editor.state.doc
        const ctx = deps.resolveContext()
        const [first, last] = task.range
        const indexes: number[] = []
        let uncertain = 0
        let placementReview = 0
        for (let index = first; index <= last; index++) {
          indexes.push(index) // 共享计划会统一计算并校验实际补丁一次。
          if (eligible(doc.child(index)) && taskRole(doc, index, task, ctx) === 'uncertain') uncertain++
          if (captionPlacementNeedsReview(doc, index, task, ctx)) placementReview++
        }
        task.revision = deps.revision()
        task.inspected = new Set(indexes)
        const result = apply({ taskId, revision: task.revision, mode: 'template', indexes }, taskId, sections)
        task.preparedDoc = editor.state.doc
        return { changed: result.changes.length, numberedSections: result.numberedSections,
          uncertain, placementReview, elapsedMs: Math.round(performance.now() - started) }
      } finally {
        task.runId = undefined
        task.revision = undefined
        task.inspected.clear()
      }
    },
    inspect: (input: unknown, runId?: string) => inspect(input as Inspect, runId),
    prepare: (input: unknown, runId?: string) => {
      plan(input as Apply, runId)
      return input
    },
    apply: (input: unknown, runId?: string) => apply(input as Apply, runId),
  }
}
