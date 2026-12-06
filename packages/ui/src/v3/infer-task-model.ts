export type AgentTaskModel = 'writing' | 'planning'

export interface InferTaskModelContext {
  /** The user has a document selection quoted into this turn: a local edit, not a new long document. */
  readonly selectionQuoted?: boolean
}

/** Prompts at least this long (after trimming) are treated as long-form briefs. */
export const LONG_PROMPT_CHARS = 1500

// Explicit document-structure requests. These win even when the turn is scoped to a selection.
const STRUCTURE = [
  /提纲|纲要|目录结构|篇章结构|写作框架|整体框架|内容框架|章节(?:结构|安排|规划|框架)/,
  /大纲(?!视图|级别|模式|面板|窗格)/,
  /\b(?:write|draft|create|make|give|build|plan|propose|generate|produce|prepare)\b[^.\n]{0,40}\b(?:an?|detailed|full|rough|brief|chapter|book|report|article|essay|paper|thesis|story|novel|document|content)\s+outlines?\b/i,
  /\boutline (?:the|a|an|my|our|this|for)\b(?! ?(?:shape|border|box|image|picture|text ?box|colou?r|width|style))/i,
  /\btable of contents\b|\bchapter[- ]by[- ]chapter\b|\b(?:multi|multiple|several|\d+)[- ]chapters?\b/i,
]

// Long-form genres and planning work. Ignored when the turn is about a selection or a single paragraph.
const LONG_FORM = [
  /长文|长篇|万字|(?:[3-9]\d{3}|\d{5,})\s*字|\d+(?:\.\d+)?\s*万\s*字/,
  /规划|策划|计划书|方案书|(?:制定|设计|拟定|起草|撰写|写|出)(?:一份|一个|一套|个|份)?[^，。；\n]{0,10}方案/,
  /论文|开题报告|综述|白皮书|研究报告|调研报告|可行性(?:研究|分析)?报告|行业报告|书稿|整本书|一本书|写书|多章|分章|各章|每一?章|逐章/,
  /(?:综合|汇总|整合|合并|梳理|归纳)[^。\n]{0,16}(?:多份|多个|几份|几个|这些|所有|全部|各个?)[^。\n]{0,6}(?:文档|文件|资料|材料|稿件)[^。\n]{0,16}(?:写成|形成|生成|撰写|整理成|输出|成为|成)[^。\n]{0,8}(?:报告|文档|长文|文章|白皮书|综述)/,
  /\blong[- ]?form\b|\b(?:[3-9],?\d{3}|\d{2},?\d{3})[- ]words?\b/i,
  /\b(?:thesis|dissertation|white ?paper|literature review|research report|business plan|project plan|proposal)\b/i,
  /\bplan (?:out )?(?:the |a |an |my |our )?(?:structure|chapters|book|report|series|campaign)\b/i,
  /\b(?:synthesi[sz]e|combine|merge|consolidate)\b[^.\n]{0,40}\b(?:documents|files|sources|reports|notes)\b[^.\n]{0,20}\binto (?:a |an |one )?(?:new |single )?(?:report|document|article|paper|review)\b/i,
]

// Ordinary editing: always the writing model, whatever the topic is.
const EDIT = [
  /润色|校对|校正|错别字|标点|翻译|改写|精简|简洁|通顺|语病|措辞|替换/,
  /\b(?:proofread|typos?|polish|rephrase|reword|translate|grammar|spelling|shorten|concise)\b/i,
]

// The request targets a small local span of the document.
const LOCAL = [
  /这一?段|这句|该段|本段|这几句|这一?行|这个?单元格|这一?页幻灯片|选中的?/,
  /\bthis (?:paragraph|sentence|line|word|cell|slide)\b|\bselected (?:text|paragraph|cells?)\b/i,
]

const any = (patterns: readonly RegExp[], text: string): boolean => patterns.some((pattern) => pattern.test(text))

/**
 * Picks the task model for a new Agent run from the user's own words.
 * Conservative: anything that is not clearly long-form planning stays on the writing model.
 */
export function inferTaskModel(prompt: string, context: InferTaskModelContext = {}): AgentTaskModel {
  const text = prompt.trim()
  if (!text || any(EDIT, text)) return 'writing'
  if (any(STRUCTURE, text)) return 'planning'
  if (context.selectionQuoted || any(LOCAL, text)) return 'writing'
  if (any(LONG_FORM, text) || text.length >= LONG_PROMPT_CHARS) return 'planning'
  return 'writing'
}
