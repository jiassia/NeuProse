import {
  assertScope,
  RuntimeError,
  scopeKey,
  type ConversationScope,
} from '../../../../packages/agent-runtime/src/types'

export interface PresentationSavePolicyContext {
  readonly scope: ConversationScope
  readonly runId: string
  readonly accountScope?: string
  readonly documentId?: string
  readonly workspaceId?: string
  readonly conversationId?: string
}
export interface PresentationSavePolicyLedger {
  getInput(scope: ConversationScope, runId: string): { prompt: string; source?: string }
  getControl<T>(collection: string, key: string): T | undefined
  putControl<T>(collection: string, key: string, value: T): void
}
export interface PresentationSavePolicyOptions {
  readonly ledger: PresentationSavePolicyLedger

  pipelineRecords(runId: string): boolean

  publishedPipelineRequiresVerification?(context: PresentationSavePolicyContext): boolean
}
export interface PresentationSaveDecision {
  readonly mode: 'current-native' | 'pipeline-required' | 'unknown'
  readonly reason:
    | 'explicit-current-save'
    | 'explicit-native-edit-and-save'
    | 'explicit-deck-generation'
    | 'workflow-target-run'
    | 'pipeline-attempt'
    | 'pipeline-records'
    | 'published-generation-unsettled'
    | 'intent-not-explicit'
  readonly runId: string
  readonly scope: ConversationScope
}
interface PolicyRecord {
  readonly version: 1
  readonly runId: string
  readonly scope: ConversationScope
  readonly mode: 'pipeline-required'
  readonly reason: PresentationSaveDecision['reason']
  readonly firstTool?: string
}
interface WorkflowTargetIndex {
  sourceRunId: string
  targetId: string
}
interface WorkflowRecord {
  sourceRunId: string
  targets: readonly {
    targetId: string
    targetRunId?: string
    targetKind: string
    targetScope: ConversationScope
  }[]
}
const bucket = 'presentation-save-policy'
const pipelineTools = new Set([
  'draft_put_json',
  'ppt_register_plan',
  'ppt_create_draft',
  'ppt_validate_scene',
  'ppt_measure_layout',
  'ppt_compile_scene',
  'ppt_patch_scene',
  'ppt_render',
  'ppt_check',
  'ppt_publish_draft',
  'ppt_finalize',
])
function sameScope(a: ConversationScope, b: ConversationScope): boolean {
  return scopeKey(a) === scopeKey(b) && a.workspaceId === b.workspaceId
}
function recordKey(context: PresentationSavePolicyContext): string {
  return JSON.stringify([scopeKey(context.scope), context.scope.workspaceId, context.runId])
}
function invalid(message: string): never {
  throw new RuntimeError('INVALID_ARGUMENT', message)
}

function instructionClauses(prompt: string): string[] {
  return prompt
    .replace(/```[\s\S]*?```|~~~[\s\S]*?~~~/g, ' ')
    .replace(/`[^`]*`/g, ' ')
    .replace(/^\s*>.*$/gm, ' ')
    .replace(
      /<(?:source|reference|document|attachment)\b[^>]*>[\s\S]*?<\/(?:source|reference|document|attachment)>/gi,
      ' ',
    )
    .replace(/“[^”]*”|「[^」]*」|『[^』]*』|"[^"\n]*"/g, ' ')
    .replace(/(^|[\s:：，,(])'[^'\n]*'/g, '$1 ')
    .split(/[，,。.!！；;\n]+|\b(?:but|however|instead)\b|但是|而是/gi)
    .map((value) => value.trim())
    .filter((value) => !/^(?:please\s+)?(?:do\s+not|don't|never|must\s+not)\b/i.test(value))
    .filter(Boolean)
}
const generation =
  /(?:生成|制作|创建|新建|重做|重建|重新生成)\s*(?:(?:一[份个套]|新(?:的)?|全新(?:的)?|当前(?:的)?|现有(?:的)?|这份|这个|本|可编辑(?:的)?|完整(?:的)?|中文(?:的)?|[0-9一二两三四五六七八九十百]+\s*(?:页|张)(?:的)?|演示用(?:的)?)\s*)*(?:pptx?|powerpoint|幻灯片|演示文稿)|\b(?:generate|create|build|make|regenerate|rebuild)\s+(?:(?:a|an|the|new|current|existing|this|editable|complete|entire|[0-9]+(?:-slide)?)\s+)*(?:pptx?|powerpoint(?:\s+presentation)?|presentation|slide\s+deck|deck|slides?)\b/i
const negatedGeneration =
  /(?:不要|无需|不需要|不必|不用|不能|禁止|别|不)\s*(?:再|重新)?\s*(?:生成|制作|创建|新建|重做|重建)|\b(?:do\s+not|don't|never|no\s+need\s+to|must\s+not)\s+(?:generate|create|build|make|regenerate|rebuild)\b/gi
const currentSave =
  /(?:保存\s*(?:一下\s*)?(?:(?:当前|现有|这份|这个|本)(?:的)?\s*)?(?:未命名(?:的)?\s*)?(?:pptx?|powerpoint|演示文稿|幻灯片))|(?:保存\s*(?:一下\s*)?(?:当前|现有|这份|这个|本)(?:的)?\s*(?:未命名(?:的)?\s*)?文件)|(?:(?:(?:当前|现有|这份|这个|本|该|整份)(?:的)?\s*(?:未命名(?:的)?\s*)?(?:pptx?|powerpoint|演示文稿|幻灯片|文件)|(?:^|[\s，,；;。！!把将])(?:pptx?|powerpoint|演示文稿|幻灯片))\s*(?:的)?(?:修改|更改|改动)?\s*(?:直接|立即|正常|先)?\s*保存)|\bsave\s+(?:the\s+)?(?:exact\s+)?(?:changes\s+(?:to|in)\s+(?:the\s+)?)?(?:(?:current|existing|open|this)\s+)?(?:(?:native|untitled)\s+)*(?:pptx?|powerpoint(?:\s+presentation)?|presentation|slide\s+deck|deck|slides?)(?:\s+snapshot)?\b|\bsave\s+(?:the\s+)?(?:exact\s+)?(?:changes\s+(?:to|in)\s+(?:the\s+)?)?(?:current|existing|open|this)\s+(?:(?:native|untitled)\s+)*(?:file|document)(?:\s+snapshot)?\b/i
const negatedSave =
  /(?:不要|无需|不需要|不必|不用|不能|禁止|别|不)\s*(?:只|仅仅?|再)?\s*保存|\b(?:do\s+not|don't|never|must\s+not)\s+(?:(?:just|only)\s+)?save\b/i
const nativeEditVerbs =
  '修改|更改|改为|改成|替换|更换|删除|移动|调整|更正|更新|重命名|新增|增加|添加|插入|追加|补充|设置|设为|移除|去掉|复制|排版|美化'
const nativeEditObjects =
  '标题|副标题|文字|文本|文本框|图表|表格|图片|备注|字号|字体|颜色|配色|版式|幻灯片|一页|页面|页码|[0-9一二两三四五六七八九十百]+\\s*页|第\\s*[0-9一二两三四五六七八九十百零]+\\s*页|形状|背景|动画|切换|批注|页脚|页眉|元素|对象|正文|要点'
const negatedNativeEdit = new RegExp(
  `(?:不要|无需|不需要|不必|不用|不能|禁止|别|不)\\s*(?:再|去)?\\s*(?:${nativeEditVerbs})`,
  'g',
)
const nativeEdit = new RegExp(
  `(?:${nativeEditVerbs}).{0,48}(?:${nativeEditObjects})|(?:${nativeEditObjects}).{0,48}(?:${nativeEditVerbs})|\\b(?:edit|change|replace|delete|move|adjust|correct|update|rename|add|insert|append|remove|set|format|style|resize|align|duplicate|reorder|beautify)\\b.{0,64}\\b(?:title|subtitle|text|textbox|text\\s+box|chart|table|picture|image|notes?|font|color|layout|slide|slides|page|shape|background|animation|transition|comment|footer|header|element|object|bullet|body|content)\\b`,
  'i',
)
const saveVerb = /保存|\bsave\b/i

function promptDecision(prompt: string): Pick<PresentationSaveDecision, 'mode' | 'reason'> {
  const clauses = instructionClauses(prompt)

  if (clauses.some((clause) => generation.test(clause.replace(negatedGeneration, ' '))))
    return { mode: 'pipeline-required', reason: 'explicit-deck-generation' }
  if (
    clauses.some((clause) =>
      /生成|制作|创建|新建|重做|重建|\b(?:generate|create|build|make|regenerate|rebuild)\b/i.test(
        clause.replace(negatedGeneration, ' '),
      ),
    )
  )
    return { mode: 'unknown', reason: 'intent-not-explicit' }
  if (clauses.some((clause) => !negatedSave.test(clause) && currentSave.test(clause)))
    return { mode: 'current-native', reason: 'explicit-current-save' }
  if (
    clauses.some((clause) => nativeEdit.test(clause.replace(negatedNativeEdit, ' '))) &&
    clauses.some((clause) => !negatedSave.test(clause) && saveVerb.test(clause))
  )
    return { mode: 'current-native', reason: 'explicit-native-edit-and-save' }
  return { mode: 'unknown', reason: 'intent-not-explicit' }
}

export function createPresentationSavePolicy(options: PresentationSavePolicyOptions) {
  function originalInput(context: PresentationSavePolicyContext): { prompt: string } {
    if (!context || !context.scope)
      invalid('A trusted task scope is required for presentation save')
    assertScope(context.scope)
    if (typeof context.runId !== 'string' || !context.runId.trim() || context.runId.length > 512)
      invalid('A trusted run identity is required for presentation save')
    for (const key of ['accountScope', 'documentId', 'workspaceId', 'conversationId'] as const)
      if (context[key] !== undefined && context[key] !== context.scope[key])
        invalid('Presentation save context does not match its trusted task scope')

    const input = options.ledger.getInput(context.scope, context.runId)
    if (
      !input ||
      typeof input.prompt !== 'string' ||
      !input.prompt.trim() ||
      (input.source !== undefined && input.source !== 'host-request-outbox')
    )
      throw new RuntimeError('SAVE_POLICY_UNKNOWN', 'The original host task input is unavailable')
    return input
  }
  function lock(
    context: PresentationSavePolicyContext,
    reason: PresentationSaveDecision['reason'],
    firstTool?: string,
  ): void {
    const key = recordKey(context)
    const existing = options.ledger.getControl<PolicyRecord>(bucket, key)
    if (existing) {
      if (
        existing.version !== 1 ||
        existing.runId !== context.runId ||
        !sameScope(existing.scope, context.scope) ||
        existing.mode !== 'pipeline-required'
      )
        throw new RuntimeError(
          'SAVE_POLICY_UNKNOWN',
          'The persisted presentation save policy is inconsistent',
        )
      return
    }
    options.ledger.putControl<PolicyRecord>(bucket, key, {
      version: 1,
      runId: context.runId,
      scope: { ...context.scope },
      mode: 'pipeline-required',
      reason,
      ...(firstTool ? { firstTool } : {}),
    })
  }
  function decision(context: PresentationSavePolicyContext): PresentationSaveDecision {
    const input = originalInput(context)
    const saved = options.ledger.getControl<PolicyRecord>(bucket, recordKey(context))
    if (saved) {
      if (
        saved.version !== 1 ||
        saved.runId !== context.runId ||
        !sameScope(saved.scope, context.scope) ||
        saved.mode !== 'pipeline-required'
      )
        throw new RuntimeError(
          'SAVE_POLICY_UNKNOWN',
          'The persisted presentation save policy is inconsistent',
        )
      return {
        mode: 'pipeline-required',
        reason: saved.reason,
        runId: context.runId,
        scope: { ...context.scope },
      }
    }
    const link = options.ledger.getControl<WorkflowTargetIndex>(
      'workflow-target-index',
      scopeKey(context.scope),
    )
    const workflow = link
      ? options.ledger.getControl<WorkflowRecord>('document-workflows', link.sourceRunId)
      : undefined
    if (
      link &&
      workflow?.sourceRunId === link.sourceRunId &&
      workflow.targets.some(
        (target) =>
          target.targetId === link.targetId &&
          target.targetRunId === context.runId &&
          target.targetKind === 'slides' &&
          sameScope(target.targetScope, context.scope),
      )
    ) {
      lock(context, 'workflow-target-run')
      return {
        mode: 'pipeline-required',
        reason: 'workflow-target-run',
        runId: context.runId,
        scope: { ...context.scope },
      }
    }
    const hasPipelineRecords = options.pipelineRecords(context.runId)
    if (typeof hasPipelineRecords !== 'boolean')
      throw new RuntimeError(
        'SAVE_POLICY_UNKNOWN',
        'The host pipeline state could not be determined',
      )
    if (hasPipelineRecords) {
      lock(context, 'pipeline-records')
      return {
        mode: 'pipeline-required',
        reason: 'pipeline-records',
        runId: context.runId,
        scope: { ...context.scope },
      }
    }
    const result = promptDecision(input.prompt)
    if (result.mode === 'pipeline-required') {
      lock(context, result.reason)
      return { ...result, runId: context.runId, scope: { ...context.scope } }
    }
    const publicationUnsettled = options.publishedPipelineRequiresVerification
      ? options.publishedPipelineRequiresVerification(context)
      : false
    if (typeof publicationUnsettled !== 'boolean')
      throw new RuntimeError(
        'SAVE_POLICY_UNKNOWN',
        'The host could not determine verification status for the published presentation',
      )
    if (publicationUnsettled && result.mode === 'current-native')
      return {
        mode: 'pipeline-required',
        reason: 'published-generation-unsettled',
        runId: context.runId,
        scope: { ...context.scope },
      }
    return { ...result, runId: context.runId, scope: { ...context.scope } }
  }
  return {
    classify: decision,
    read: decision,
    assertCurrentNative(context: PresentationSavePolicyContext): void {
      const result = decision(context)
      if (result.mode === 'pipeline-required')
        throw new RuntimeError(
          'PIPELINE_REQUIRED',
          'This task requires the presentation pipeline before its checked revision can be saved',
        )
      if (result.mode !== 'current-native')
        throw new RuntimeError(
          'SAVE_POLICY_UNKNOWN',
          'The original task does not explicitly authorize saving the current presentation',
        )
    },
    markPipelineAttempt(
      context: PresentationSavePolicyContext,
      toolName: string,
      _input: unknown,
    ): void {
      originalInput(context)
      if (pipelineTools.has(toolName)) lock(context, 'pipeline-attempt', toolName)
    },
  }
}
