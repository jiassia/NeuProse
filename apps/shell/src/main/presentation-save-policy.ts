import {
  assertScope,
  RuntimeError,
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
}
export interface PresentationSavePolicyOptions {
  readonly ledger: PresentationSavePolicyLedger

  /** Live draft, preview, artifact or mutation state. Reads and plans do not count. */
  pipelineRecords(runId: string): boolean
  currentUntitled?(scope: ConversationScope): boolean
  publishedPipelineRequiresVerification?(context: PresentationSavePolicyContext): boolean
}
export interface PresentationSaveDecision {
  readonly mode: 'current-native' | 'pipeline-required' | 'unknown'
  readonly reason:
    | 'explicit-current-save'
    | 'explicit-native-edit-and-save'
    | 'explicit-generation-and-save'
    | 'pipeline-records'
    | 'published-generation-unsettled'
    | 'intent-not-explicit'
  readonly runId: string
  readonly scope: ConversationScope
}
function invalid(message: string): never {
  throw new RuntimeError('INVALID_ARGUMENT', message)
}

function instructionClauses(prompt: string): string[] {
  return prompt
    .replace(/```[\s\S]*?```|~~~[\s\S]*?~~~/g, ' ')
    .replace(/`[^`]*`/g, ' … ')
    .replace(/^\s*>.*$/gm, ' ')
    .replace(
      /<(?:source|reference|document|attachment)\b[^>]*>[\s\S]*?<\/(?:source|reference|document|attachment)>/gi,
      ' ',
    )
    // Keep a placeholder so a quoted filename cannot turn into a bare "save".
    .replace(/“[^”]*”|‘[^’]*’|「[^」]*」|『[^』]*』|"[^"\n]*"/g, ' … ')
    .replace(/(^|[^a-zA-Z0-9])'[^'\n]*'/g, '$1 … ')
    .replace(/’/g, "'")
    .split(/[，,。!！；;\n]+|\.(?=\s|$)|\b(?:but|however)\b|但是|而是/gi)
    .map((value) => value.trim())
    .filter(Boolean)
}
const generation =
  /(?:生成|制作|创建|新建|重做|重建|重新生成)\s*(?:(?:一[份个套]|新(?:的)?|全新(?:的)?|当前(?:的)?|现有(?:的)?|这份|这个|本|可编辑(?:的)?|完整(?:的)?|中文(?:的)?|[0-9一二两三四五六七八九十百]+\s*(?:页|张)(?:的)?|演示用(?:的)?)\s*)*(?:pptx?|powerpoint|幻灯片|演示文稿)|\b(?:generate|create|build|make|regenerate|rebuild)\s+(?:(?:a|an|the|new|current|existing|this|editable|complete|entire|[0-9]+(?:-slide)?)\s+)*(?:pptx?|powerpoint(?:\s+presentation)?|presentation|slide\s+deck|deck|slides?)\b/i
const negatedGeneration =
  /(?:不要|无需|不需要|不必|不用|不能|禁止|别|不)\s*(?:再|重新)?\s*(?:生成|制作|创建|新建|重做|重建)|\b(?:do\s+not|don't|never|no\s+need\s+to|must\s+not)\s+(?:generate|create|build|make|regenerate|rebuild)\b/gi
// Match the entire save target. "to" in "changes to the current deck" belongs
// to the object, while a second destination must never authorize a native save.
const presentationEn = 'pptx?|powerpoint(?:\\s+presentation)?|presentation|slide\\s+deck|deck|slides?'
const currentEn = '(?:current|existing|open|this)\\s+'
const qualifiersEn = '(?:(?:native|untitled)\\s+)*'
const currentSaveEnglish = new RegExp(
  '\\bsave\\s+(?:the\\s+)?(?:exact\\s+)?(?:changes\\s+(?:to|in)\\s+(?:the\\s+)?)?' +
    `(?:(?:${currentEn})?${qualifiersEn}(?:${presentationEn})|${currentEn}${qualifiersEn}(?:file|document))` +
    '(?:\\s+snapshot)?(?:\\s+to\\s+its\\s+existing\\s+bound\\s+file)?' +
    '(?:\\s+using\\s+office_save(?:\\s+with\\s+no\\s+arguments)?)?(?:\\s+now)?$',
  'i',
)
const presentationZh = '(?:pptx?|powerpoint|演示文稿|幻灯片)'
const currentZh = '(?:当前|现有|这份|这个|本|该|整份)(?:的)?\\s*(?:未命名(?:的)?\\s*)?'
const targetZh = `${currentZh}(?:${presentationZh}|文件)`
const changesZh = '\\s*(?:的?\\s*(?:修改|更改|改动))?'
const currentSaveChinese = new RegExp(
  `保存\\s*(?:一下\\s*)?(?:${targetZh}|(?:未命名(?:的)?\\s*)?${presentationZh})${changesZh}$|` +
    `(?:${targetZh}|(?:^|[\\s把将])${presentationZh})${changesZh}\\s*(?:直接|立即|正常|先)?\\s*保存(?:一下)?$`,
  'i',
)
const negatedSave =
  /(?:不要|无需|不需要|不必|不用|不能|禁止|别|不|勿|無需|暫緩|暂缓)\s*(?:(?:把|将).*?|(?:只|仅仅?|再|直接|立即|自动|手动|执行|进行|去)*)\s*(?:保存|存盘|覆盖)|\b(?:not|don't|never|no|without|avoid|skip|mustn't|cannot|can't)\s+(?:.*?\bor\s+)?(?:(?:just|only|ever|yet|actually|automatically|directly|immediately|also)\s+)*(?:sav(?:e|ing)|overwrit(?:e|ing))\b/i
const previewOnly =
  /(?:只|仅|僅).*(?:预览|預覽)|(?:预览|預覽)(?:即可|就好)|先.*看稿|\b(?:preview[-\s]+only|(?:only|just)\s+(?:show\s+me\s+)?(?:a\s+)?preview)\b/i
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
const bareSave =
  /(?:^|并且|并|再|后|同时|然后)\s*(?:直接|立即)?保存(?:一下)?$|(?:^|\b(?:and|then)\s+)(?:please\s+)?save(?:\s+(?:it|(?:the\s+)?changes))?$/i
const ambiguousSave =
  /另存|^(?:到|至|为)(?:另一|新|桌面)|(?:如何|怎么|是否|能否|解释|说明).*保存|保存.*(?:副本|为|到|至|[?？])|^(?:to|under|as)\s+|\b(?:explain|describe|how|whether|should)\b.*\bsave\b|\bsave\b.*(?:\b(?:as|under|copy|elsewhere)\b|[?？])/i
const conditionalSave =
  /如果|假如|确认后|批准后|等我确认|经我同意|\b(?:if|unless|once approved|after (?:my )?(?:approval|confirmation))\b/i

function excludesSave(clauses: string[]): boolean {
  return clauses.some((clause) => negatedSave.test(clause) || previewOnly.test(clause))
}

export function presentationSaveExcluded(prompt: string): boolean {
  return excludesSave(instructionClauses(prompt))
}

export function presentationGenerationSaveRequested(prompt: string): boolean {
  const clauses = instructionClauses(prompt)
  // Completion needs the intent even when the current file cannot be overwritten.
  return !excludesSave(clauses) &&
    promptDecision(clauses, true).reason === 'explicit-generation-and-save'
}

function promptDecision(
  clauses: string[],
  untitled: boolean,
): Pick<PresentationSaveDecision, 'mode' | 'reason'> {
  const unknown = { mode: 'unknown', reason: 'intent-not-explicit' } as const
  if (clauses.some((clause) => ambiguousSave.test(clause) || conditionalSave.test(clause)))
    return unknown

  const instructions = clauses.filter(
    (clause) => !/\b(?:do\s+not|don't|never|must\s+not|no\s+need\s+to)\b/i.test(clause),
  )
  // A second, unresolved save target must not borrow another clause's authority.
  if (instructions.some((clause) =>
    /保存|\bsave\b/i.test(clause) && !bareSave.test(clause) &&
    !currentSaveEnglish.test(clause) && !currentSaveChinese.test(clause)
  )) return unknown
  const savesCurrent = instructions.some(
    (clause) => currentSaveEnglish.test(clause) || currentSaveChinese.test(clause),
  )
  const generating = instructions
    .map((clause) => generation.exec(clause.replace(negatedGeneration, ' '))?.[0])
    .filter((target): target is string => !!target)
  if (generating.length) {
    // A request to save a newly generated deck cannot authorize overwriting
    // an existing file. It also does not prescribe which tools to use.
    if (untitled && instructions.some((clause) => bareSave.test(clause)))
      return { mode: 'current-native', reason: 'explicit-generation-and-save' }
    if (!generating.every((target) => /当前|这份|现有|\b(?:this|current|existing)\b/i.test(target)))
      return unknown
  }
  if (savesCurrent) return { mode: 'current-native', reason: 'explicit-current-save' }
  if (
    !generating.length &&
    instructions.some((clause) => nativeEdit.test(clause.replace(negatedNativeEdit, ' '))) &&
    instructions.some((clause) => bareSave.test(clause))
  )
    return { mode: 'current-native', reason: 'explicit-native-edit-and-save' }
  return unknown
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
  function decision(context: PresentationSavePolicyContext): PresentationSaveDecision {
    const input = originalInput(context)
    // Only actual draft/preview state constrains a save. Reading a contract or
    // registering a plan does not transfer authority over the current document.
    const clauses = instructionClauses(input.prompt)
    if (excludesSave(clauses))
      return {
        mode: 'unknown',
        reason: 'intent-not-explicit',
        runId: context.runId,
        scope: { ...context.scope },
      }
    const hasPipelineRecords = options.pipelineRecords(context.runId)
    if (typeof hasPipelineRecords !== 'boolean')
      throw new RuntimeError(
        'SAVE_POLICY_UNKNOWN',
        'The host pipeline state could not be determined',
      )
    if (hasPipelineRecords) {
      return {
        mode: 'pipeline-required',
        reason: 'pipeline-records',
        runId: context.runId,
        scope: { ...context.scope },
      }
    }
    const result = promptDecision(clauses, options.currentUntitled?.(context.scope) === true)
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
          'An active draft, preview or unsettled publication requires checked revision evidence',
        )
      if (result.mode !== 'current-native')
        throw new RuntimeError(
          'SAVE_POLICY_UNKNOWN',
          'The original task does not explicitly authorize saving the current presentation',
        )
    },
    assertTask(context: PresentationSavePolicyContext): void {
      originalInput(context)
    },
  }
}
