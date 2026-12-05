import {
  formatRuleKeys,
  validateFormatRules,
  type FormatRuleKey,
  type FormatRules,
} from './format-task'

export const templateCategories = ['official', 'research', 'report', 'other'] as const
export type TemplateCategory = (typeof templateCategories)[number]
export type TemplateOrigin = 'manual' | 'material' | 'public' | 'builtin' | 'manuweave'
export type TemplateCoverage = 'word' | 'partial' | 'unsupported' | 'otherFormat' | 'catalog'

export interface RuleSource {
  rule: FormatRuleKey
  title: string
  quote: string
  url?: string
  location?: string
  date?: string
  page?: number
}

export interface TemplateGap {
  kind: 'recommended' | 'unsupported' | 'unverified'
  text: string
  quote?: string
  location?: string
  page?: number
}

export interface WordTemplate {
  schemaVersion: 1
  revision: number
  id: string
  name: string
  category: TemplateCategory
  origin: TemplateOrigin
  rules: FormatRules
  sources: RuleSource[]
  notes: string[]
  journal?: string
  variant?: string
  coverage?: TemplateCoverage
  gaps?: TemplateGap[]
}

const plain = (value: unknown): value is Record<string, unknown> =>
  !!value && typeof value === 'object' && !Array.isArray(value)
const bounded = (value: unknown, max: number): value is string =>
  typeof value === 'string' && value.trim().length > 0 && value.length <= max

export function publicTemplateUrl(value: unknown): value is string {
  if (!bounded(value, 1000)) return false
  try {
    const url = new URL(value)
    return url.protocol === 'https:' && !url.username && !url.password && !url.port
  } catch {
    return false
  }
}

export function validateWordTemplate(value: unknown): value is WordTemplate {
  if (!plain(value)) return false
  return (
    value.schemaVersion === 1 &&
    Number.isSafeInteger(value.revision) &&
    Number(value.revision) > 0 &&
    bounded(value.id, 70) &&
    /^[\w-]+$/.test(value.id) &&
    bounded(value.name, 56) &&
    templateCategories.some((category) => category === value.category) &&
    ['manual', 'material', 'public', 'builtin', 'manuweave'].includes(String(value.origin)) &&
    (value.journal === undefined || bounded(value.journal, 180)) &&
    (value.variant === undefined || bounded(value.variant, 56)) &&
    (value.coverage === undefined || ['word', 'partial', 'unsupported', 'otherFormat', 'catalog'].includes(String(value.coverage))) &&
    (value.gaps === undefined || (Array.isArray(value.gaps) && value.gaps.length <= 16 &&
      value.gaps.every(gap => plain(gap) && ['recommended', 'unsupported', 'unverified'].includes(String(gap.kind)) &&
        bounded(gap.text, 200) && (gap.location === undefined || bounded(gap.location, 100)) &&
        (gap.quote === undefined || bounded(gap.quote, 260)) &&
        (gap.page === undefined || (Number.isSafeInteger(gap.page) && Number(gap.page) > 0))))) &&
    validateFormatRules(value.rules) &&
    Array.isArray(value.notes) &&
    value.notes.length <= 12 &&
    value.notes.every((note) => bounded(note, 200)) &&
    Array.isArray(value.sources) &&
    value.sources.length <= formatRuleKeys.length &&
    value.sources.every(
      (source) =>
        plain(source) &&
        formatRuleKeys.some((key) => key === source.rule) &&
        bounded(source.title, 180) &&
        bounded(source.quote, 260) &&
        (source.url === undefined || publicTemplateUrl(source.url)) &&
        (source.location === undefined || bounded(source.location, 100)) &&
        (source.date === undefined || bounded(source.date, 40)) &&
        (source.page === undefined || (Number.isSafeInteger(source.page) && Number(source.page) > 0)),
    )
  )
}

export type TemplateDraftInput = {
  mode: 'material' | 'public'
  text: string
  title: string
}

const draftPrefix = 'Word 排版模板草稿 / '
const resultPrefix = 'Word 排版模板结果 / '
export const wordTemplateDraftContextMarker = 'WORD TEMPLATE DRAFT. '
export const templateDraftPrompt = (value: TemplateDraftInput) =>
  draftPrefix + JSON.stringify(value)
export const templateDraftResult = (value: WordTemplate) => resultPrefix + JSON.stringify(value)
export function parseTemplateDraftPrompt(prompt: string): TemplateDraftInput | undefined {
  if (!prompt.startsWith(draftPrefix) || prompt.length > 75_000) return
  try {
    const data: unknown = JSON.parse(prompt.slice(draftPrefix.length))
    if (
      plain(data) &&
      (data.mode === 'material' || data.mode === 'public') &&
      bounded(data.title, 180) &&
      bounded(data.text, data.mode === 'public' ? 500 : 24_000)
    ) {
      return { mode: data.mode, title: data.title, text: data.text }
    }
  } catch {
    return
  }
}
export function parseTemplateDraftResult(detail: string | undefined): WordTemplate | undefined {
  if (!detail?.startsWith(resultPrefix)) return
  try {
    const value: unknown = JSON.parse(detail.slice(resultPrefix.length))
    if (validateWordTemplate(value) && (value.origin === 'material' || value.origin === 'public')) return value
  } catch {
    return
  }
}

export function isChatWordTemplateRequest(prompt: string) {
  return /(?:新建|创建|建立|做(?:一|个|个一)?|生成|制作).{0,10}(?:排版|期刊|Word)?模板|(?:create|make|build|generate)\s+(?:me\s+)?(?:a\s+)?(?:new\s+)?(?:Word\s+)?(?:(?:formatting|journal)\s+)?template\b/iu.test(prompt)
}
