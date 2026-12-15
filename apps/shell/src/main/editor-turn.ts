import type { Lang } from '@neuprose/i18n'
import type { DocumentKind } from '../../../../packages/agent-runtime/src/types'

// Keep general questions independent of the document. Only a task concerning
// this editor can disclose even the small allowlist below.
export function needsEditorFacts(kind: DocumentKind, text: string): boolean {
  if (kind === 'workspace' || /聊天|只回复|仅回复|不要读取|不读取|chat only|don't read/iu.test(text)) return false
  return /(?:当前|當前|这份|這份|这个|這個|本)\s*(?:的\s*)?(?:word|pdf|ppt|latex|markdown|excel|文档|文檔|表格|演示|簡報|稿件|文件|工作表|工作簿|项目|專案|幻灯片|頁|页)|本文|工作表|工作簿|根文件|共几页|多少页|\b(?:current|this|active)\s+(?:document|sheet|file|deck|presentation|workbook|pdf|project)\b/iu.test(text)
}

// Never include the document body, selected text, absolute paths or tool catalogs.
// Clients must still check revisions, edit scope and permissions at execution.
export function editorFacts(kind: DocumentKind, revision: string, snapshot: unknown, request = ''): string | undefined {
  if (!snapshot || typeof snapshot !== 'object' || typeof revision !== 'string' ||
      !revision.trim() || revision === 'unknown' || /[\r\n]/u.test(revision)) return
  const value = snapshot as Record<string, unknown>
  if ((value.revision !== undefined && value.revision !== revision) || value.nativeProjectionPending ||
      value.stale || value.isError || value.error) return
  const facts: Record<string, unknown> = { kind, revision }
  const keys = {
    docs: ['isBlank', 'blockCount'],
    sheets: ['sheetId', 'structureRevision'],
    slides: ['pageCount'],
    pdf: ['pageCount', 'currentPage', 'readOnly', 'geometryRevision'],
    markdown: ['isBlank', 'characterCount'],
    latex: /根文件|主文件|\broot (?:file|document)/iu.test(request) ? ['isBlank', 'lineCount', 'rootFile'] : ['isBlank', 'lineCount'],
    workspace: [],
  }[kind]
  for (const key of keys) {
    const field = value[key]
    if (key === 'isBlank' || key === 'readOnly') {
      if (typeof field === 'boolean') facts[key] = field
    } else if (key.endsWith('Count') || key === 'currentPage') {
      if (typeof field !== 'number' || !Number.isSafeInteger(field) || field < 0) continue
      if (key === 'currentPage' && (field < 1 || typeof value.pageCount !== 'number' || field > value.pageCount)) continue
      facts[key] = field
    } else if (typeof field === 'string' && field.trim() && field.length <= 180 && !/[\r\n]/u.test(field)) {
      if (key !== 'rootFile' || !/[\\/:<>]/u.test(field)) facts[key] = field
    } else if (key !== 'rootFile' && typeof field === 'number' && Number.isSafeInteger(field)) facts[key] = field
  }
  if (kind === 'markdown' && value.mode === 'markdown' && Array.isArray(value.blocks) && value.blocks.length)
    facts.blockCount = value.blocks.length
  if (Object.keys(facts).length <= 2) return
  return JSON.stringify(facts)
}

// Compact tool discovery is broader than low-effort inference. Only match
// complete, bounded requests, never use prompt length alone as a cost signal.
export function simpleEditorTask(kind: DocumentKind, request: string): boolean {
  const text = request.trim().replace(/[。？！.!?]$/u, '').trim()
  if (text.length > 80 || !compactCatalog(text)) return false
  if (kind === 'workspace') return /^(?:(?:仅|只)?(?:在)?(?:聊天|对话)(?:里|中)?(?:回答|回复)[,，：:]?\s*)?[零一二三四五六七八九十百\d]+[加减乘除+*/-][零一二三四五六七八九十百\d]+(?:等于多少)?$/u.test(text)
  const task = text.replace(/^(?:请|請|帮我|幫我|please\s+)\s*/iu, '')
  if (/^(?:查看|读取|告诉我)?当前\s*(?:演示文稿|幻灯片|文档|PDF|(?:LaTeX\s*)?项目)\s*(?:，|并)?(?:告诉我)?(?:的)?(?:总共|共|总)?(?:有几页|几页|页数(?:是多少)?|根文件(?:名|叫什么))$/iu.test(task)) return true
  if (/然后|然後|同时|同時|以及|并|並|保存|儲存|分析|总结|總結|批量|根據|根据|\b(?:and|then|also|save|analyze)\b/iu.test(task)) return false
  if (/^(?:查看|读取|讀取|查询|告诉我)?(?:当前|當前|这份|這份|本)?\s*(?:文档|文檔|文件|工作簿|工作表|演示文稿|簡報|幻灯片|PDF|Markdown|LaTeX|项目|專案)?\s*(?:的)?(?:是否为空|是空的吗|有多少页|共几页|多少页|頁數|页数|字数|字符数|行数|根文件|主文件|概况|状态)$/iu.test(task) ||
      /^(?:how many (?:pages|slides|characters|lines) (?:are in|does) (?:the |this |the current )?(?:document|pdf|presentation|deck|project)(?: have)?|is (?:this|the current) document (?:empty|blank))$/iu.test(task)) return true
  if (kind === 'sheets') return /^(?:在(?:当前)?(?:工作表|表格)?\s*(?:的)?\s*)?[A-Z]{1,3}\d{1,7}\s*(?:写入|填入|输入|设置为)\s*(?:(?:数字)?\s*[-+]?\d+(?:\.\d+)?|公式\s*=[A-Z]{1,3}\d{1,7}[+*-][A-Z]{1,3}\d{1,7})$|^set [A-Z]{1,3}\d{1,7} to [-+]?\d+(?:\.\d+)?$/iu.test(task)
  if (kind !== 'docs' && kind !== 'markdown') return false
  return /^(?:在(?:当前|本)?文档(?:中|里|末尾)?)?(?:写|寫|插入|添加|追加)(?:一封(?:情书|感谢信|邀请函)|一首(?:短诗|小诗)|一(?:句|行|段)(?:[\p{Script=Han}]{0,8}的)?(?:话|文字|问候|祝福|短句|诗)|(?:[一二三四五六][级級])?标题\s+[\p{L}\d ]{1,20})$|^(?:write|insert|append) (?:a |one )(?:short )?(?:greeting|love letter|poem|sentence|line of text)$/iu.test(task)
}

// Larger and cross-document jobs keep the whole catalog from the first turn.
export function compactCatalog(text: string): boolean {
  return text.length <= 160 &&
    !/[\r\n/／]|文件夹|資料夾|多份|跨文档|参考|附件|搜索|联网|检索|文献|知识库|脚本|代码|宏|并行|子代理|工作流|批量|工具|模板|导出|另存|生成图片|配图|图表|插图|复杂|全套|团队|创建演示|做.*(?:ppt|幻灯片)|生成.*(?:ppt|演示)|\b(?:script|tools?|files?|folder|search|export|macro|agents?|workflow|research|image|chart|mcp|skills?)\b/iu.test(text)
}

// Restrict local acknowledgements to standalone, direct edits. Compound or
// ambiguous instructions always return to the model for completion checks.
export function singleEditRequest(request: string): boolean {
  const text = request.trim().replace(/[。.!！]$/u, '')
  return text.length <= 70 &&
    /^(?:请|請|帮我|幫我)?(?:在(?:当前|这个|本)?(?:文档|文件|工作表|表格|单元格|表|頁|页)(?:的|中|里|末尾)?\s*(?:[A-Z]+\d+)?\s*)?(?:插入|写|添加|追加|填入|输入|设置为|替换为)|^(?:please )?(?:insert|write|append|replace|set|fill)\b/iu.test(text) &&
    !/[\r\n,，;；:：、。！？?!&]|然后|之后|并|再|同时|以及|顺便|分别|保存|另存|导出|解释|说明|检查|汇报|告诉|确认|回复|不要|如果|先|\b(and|then|also|save|export|explain|verify|report|check|if|before|after)\b/iu.test(text)
}

const confirmedEdit = {
  zh: '已更新当前文档。',
  'zh-TW': '已更新目前文件。',
  en: 'Updated the current document.',
} satisfies Record<Lang, string>

// Native checkpoint identity and positive mutation evidence are both required.
// A dry run, pending calculation or partial result always goes back to the model.
export function editNotice(result: unknown, runId: string, language: Lang): string | undefined {
  if (!result || typeof result !== 'object') return
  const r = result as Record<string, unknown>
  const checkpoint = r.checkpointReceipt as Record<string, unknown> | undefined
  if (!checkpoint?.checkpointId || checkpoint.runId !== runId || !r.revision || checkpoint.revision !== r.revision ||
      r.isError || r.error || r.partial || r.dryRun || r.calculation === 'pending' || r.skipped) return
  const applied = r.blocksChanged === true && Array.isArray(r.results) && r.results.length > 0 &&
    r.results.length === r.applied && r.results.every(row => row?.ok === true)
  if (applied || r.mutated === true || r.changed === true || (r.committed === true && Number(r.cellCount) > 0))
    return confirmedEdit[language]
}
