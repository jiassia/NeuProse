export const FORMAT_TEMPLATES = {
  research: {
    bodyLine: 360,
    bodyLineRule: 'auto',
    bodyAfter: 120,
    headingBefore: 240,
    headingAfter: 120,
  },
  official: {
    bodyLine: 560,
    bodyLineRule: 'exact',
    bodyAfter: 0,
    headingBefore: 120,
    headingAfter: 0,
  },
} as const

export type FormatTemplate = keyof typeof FORMAT_TEMPLATES
export type FormatModule = 'body' | 'headings' | 'captions' | 'pagination' | 'lineNumbering'

export const paragraphAlignments = ['left', 'center', 'right', 'justify'] as const
type ParagraphAlignment = (typeof paragraphAlignments)[number]

export interface FormatRules {
  bodyLine?: number
  bodyLineRule?: 'auto' | 'exact'
  bodyAfter?: number
  headingBefore?: number
  headingAfter?: number
  bodyAlign?: ParagraphAlignment
  captionAlign?: ParagraphAlignment
  captionBefore?: number
  captionAfter?: number
  captionKeepWithObject?: true
  pagination?: true
  lineNumbering?: 'continuous'
}

export const formatRuleKeys = [
  'bodyLine',
  'bodyAfter',
  'headingBefore',
  'headingAfter',
  'bodyAlign',
  'captionAlign',
  'captionBefore',
  'captionAfter',
  'captionKeepWithObject',
  'pagination',
  'lineNumbering',
] as const
export type FormatRuleKey = (typeof formatRuleKeys)[number]

export function validateFormatRules(input: unknown): input is FormatRules {
  if (!input || typeof input !== 'object' || Array.isArray(input)) return false
  const rules = input as FormatRules
  return (
    Object.keys(rules).every((key) => [...formatRuleKeys, 'bodyLineRule'].includes(key)) &&
    (rules.bodyLine === undefined
      ? rules.bodyLineRule === undefined
      : (rules.bodyLineRule === 'auto' || rules.bodyLineRule === 'exact') &&
        Number.isInteger(rules.bodyLine) &&
        rules.bodyLine >= (rules.bodyLineRule === 'auto' ? 120 : 20) &&
        rules.bodyLine <= (rules.bodyLineRule === 'auto' ? 960 : 2880)) &&
    [rules.bodyAfter, rules.headingBefore, rules.headingAfter, rules.captionBefore, rules.captionAfter].every(
      (value) => value === undefined || (Number.isInteger(value) && value >= 0 && value <= 2880),
    ) &&
    [rules.bodyAlign, rules.captionAlign].every(
      (value) => value === undefined || paragraphAlignments.includes(value),
    ) &&
    (rules.captionKeepWithObject === undefined || rules.captionKeepWithObject === true) &&
    (rules.pagination === undefined || rules.pagination === true) &&
    (rules.lineNumbering === undefined || rules.lineNumbering === 'continuous')
  )
}

export function formatModules(rules: FormatRules): FormatModule[] {
  const modules: FormatModule[] = []
  if (rules.bodyLine !== undefined || rules.bodyAfter !== undefined || rules.bodyAlign !== undefined)
    modules.push('body')
  if (rules.headingBefore !== undefined || rules.headingAfter !== undefined)
    modules.push('headings')
  if (rules.captionAlign !== undefined || rules.captionBefore !== undefined ||
      rules.captionAfter !== undefined || rules.captionKeepWithObject)
    modules.push('captions')
  if (rules.pagination) modules.push('pagination')
  if (rules.lineNumbering) modules.push('lineNumbering')
  return modules
}

export interface FormatTaskIntent {
  id: string
  template: FormatTemplate | 'custom'
  modules: FormatModule[]
  requirement: string
  rules?: FormatRules
  chatPrompt?: string
}

const prefix = 'Word AI 自动排版 / '
export const formatTaskPrompt = (intent: FormatTaskIntent) => prefix + JSON.stringify(intent)
export const formatTaskDisplayPrompt = (text: string) => parseFormatTaskPrompt(text)?.chatPrompt ?? text

export function parseFormatTaskPrompt(prompt: string): FormatTaskIntent | undefined {
  if (!prompt.startsWith(prefix)) return
  try {
    const end = prompt.indexOf('\n', prefix.length)
    const encoded = prompt.slice(prefix.length, end === -1 ? undefined : end)
    if (encoded.length > 3000) return
    const value = JSON.parse(encoded) as FormatTaskIntent
    if (
      typeof value?.id !== 'string' ||
      !/^[a-f0-9-]{36}$/.test(value.id) ||
      !(Object.hasOwn(FORMAT_TEMPLATES, value.template) || value.template === 'custom') ||
      !Array.isArray(value.modules) ||
      !value.modules.length ||
      new Set(value.modules).size !== value.modules.length ||
      value.modules.some((module) => !['body', 'headings', 'captions', 'pagination', 'lineNumbering'].includes(module)) ||
      typeof value.requirement !== 'string' ||
      value.requirement.length > 500 ||
      (value.chatPrompt !== undefined &&
        (typeof value.chatPrompt !== 'string' || !value.chatPrompt.trim() || value.chatPrompt.length > 1200))
    )
      return
    if (value.template === 'custom') {
      if (
        !validateFormatRules(value.rules) ||
        formatModules(value.rules).join() !== value.modules.join()
      )
        return
    } else if (value.rules !== undefined) return
    return value
  } catch {
    return
  }
}
