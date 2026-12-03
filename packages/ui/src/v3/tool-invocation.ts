import type { AgentToolCategory, AgentToolPaletteEntry } from '../../../../packages/agent-runtime/src/ui-contracts'
import type { DocumentKind } from './types'

export const CATEGORY_LABELS: Record<AgentToolCategory, string> = {
  content: '文档内容',
  format: '格式与版式',
  insert: '插入',
  review: '审阅与批注',
  slides: '幻灯片',
  sheets: '表格',
  pdf: 'PDF',
  files: '文件',
  search: '搜索与资料',
  media: '图片与媒体',
  run: '运行命令',
  agents: '子代理',
  tools: '工具与技能',
  system: '系统',
}

const MODULE_FIRST: Record<DocumentKind | 'workspace', readonly AgentToolCategory[]> = {
  docs: ['content', 'format', 'insert', 'review'],
  markdown: ['content', 'format', 'insert'],
  slides: ['slides'],
  sheets: ['sheets'],
  pdf: ['pdf'],
  latex: ['content', 'format', 'insert'],
  workspace: [],
}

const SHARED_ORDER: readonly AgentToolCategory[] = [
  'content',
  'format',
  'insert',
  'review',
  'slides',
  'sheets',
  'pdf',
  'files',
  'search',
  'media',
  'run',
  'tools',
  'agents',
  'system',
]

export interface ToolSection {
  readonly category: AgentToolCategory
  readonly label: string
  readonly tools: readonly AgentToolPaletteEntry[]
}

export function matchesToolQuery(tool: AgentToolPaletteEntry, query: string): boolean {
  const q = query.trim().toLocaleLowerCase()
  if (!q) return true
  return `${tool.name}\n${tool.summary}\n${tool.toolId}\n${CATEGORY_LABELS[tool.category]}`
    .toLocaleLowerCase()
    .includes(q)
}

export function groupTools(
  tools: readonly AgentToolPaletteEntry[],
  documentKind: DocumentKind | 'workspace',
  query = '',
): ToolSection[] {
  const order = [...MODULE_FIRST[documentKind], ...SHARED_ORDER.filter((c) => !MODULE_FIRST[documentKind].includes(c))]
  const byCategory = new Map<AgentToolCategory, AgentToolPaletteEntry[]>()
  const seen = new Set<string>()
  for (const tool of tools) {
    if (seen.has(tool.toolId) || !matchesToolQuery(tool, query)) continue
    seen.add(tool.toolId)
    const list = byCategory.get(tool.category) ?? []
    list.push(tool)
    byCategory.set(tool.category, list)
  }
  return order
    .filter((category) => byCategory.has(category))
    .map((category) => ({ category, label: CATEGORY_LABELS[category], tools: byCategory.get(category)! }))
}

const FIELD_LABELS: Record<string, string> = {
  target: '作用范围',
  align: '对齐方式',
  lineSpacing: '行距（倍）',
  spaceBeforePt: '段前（磅）',
  spaceAfterPt: '段后（磅）',
  firstLineIndentChars: '首行缩进（字符）',
  fontSizePt: '正文字号（磅）',
  pageBreakBefore: '段前分页',
  fontFamily: '字体',
  fontSize: '字号（磅）',
  bold: '加粗',
  italic: '倾斜',
  underline: '下划线',
  strike: '删除线',
  color: '颜色（#RRGGBB）',
  highlight: '突出显示颜色',
  level: '级别',
  kind: '类型',
  rows: '表格内容（JSON 二维数组）',
  headerRow: '首行作为表头',
  afterBlockIndex: '插入位置（段落序号，-1 为开头）',
  slide: '幻灯片（序号，从 0 开始）',
  afterSlide: '插在第几页之后',
  to: '移动到（序号）',
  layout: '版式',
  clearText: '清空文字',
  text: '文字',
  box: '位置与大小（JSON，单位为页面百分比）',
  path: '文件路径',
  description: '替代文字',
  find: '查找',
  replace: '替换为',
  replacements: '替换列表（JSON）',
  matchCase: '区分大小写',
  slideIndex: '只在这一页（序号）',
  allSlides: '应用到全部幻灯片',
  name: '名称',
  colors: '配色（JSON）',
  headingFont: '标题字体',
  bodyFont: '正文字体',
  query: '搜索词',
  url: '网址',
  command: '命令',
  workdir: '工作目录',
  pattern: '模式',
  steps: '步数',
  targetName: '文件名',
  fileName: '文件名',
  targetPath: '保存路径',
  overwrite: '覆盖已有文件',
  open: '创建后打开',
  title: '标题',
  sheet: '工作表',
  range: '区域',
}

export const ENUM_LABELS: Record<string, string> = {
  left: '左对齐',
  center: '居中',
  right: '右对齐',
  justify: '两端对齐',
  bullet: '项目符号',
  number: '编号',
  none: '无',
  solid: '纯色',
  gradient: '渐变',
  reset: '恢复默认',
  graphics: '图片或图形',
  fade: '淡出',
  push: '推入',
  wipe: '擦除',
  split: '分割',
  circle: '圆形',
  cover: '覆盖',
  pull: '拉出',
  dissolve: '溶解',
  zoom: '缩放',
  random: '随机',
  morph: '平滑',
  docs: 'Word',
  sheets: 'Excel',
  slides: 'PPT',
  markdown: 'Markdown',
  pdf: 'PDF',
}

const CJK = /[\u3400-\u9fff]/

export interface ToolField {
  readonly key: string
  readonly label: string
  readonly description?: string
  readonly required: boolean
  readonly kind: 'text' | 'textarea' | 'number' | 'integer' | 'boolean' | 'enum' | 'json' | 'scope'
  readonly options?: readonly string[]
}

export function toolFields(schema: Record<string, unknown> | undefined): ToolField[] {
  const properties = schema?.properties
  if (!properties || typeof properties !== 'object') return []
  const required = new Set(Array.isArray(schema?.required) ? (schema!.required as unknown[]).map(String) : [])
  return Object.entries(properties as Record<string, Record<string, unknown>>).map(([key, prop]) => {
    const types = Array.isArray(prop?.type) ? (prop.type as unknown[]).map(String) : [String(prop?.type ?? '')]
    const enumValues = Array.isArray(prop?.enum) ? (prop.enum as unknown[]).filter((v) => typeof v === 'string').map(String) : []
    const kind: ToolField['kind'] =
      key === 'target' && types.includes('object')
        ? 'scope'
        : enumValues.length
      ? 'enum'
      : types.includes('boolean')
        ? 'boolean'
        : types.includes('integer')
          ? 'integer'
          : types.includes('number')
            ? 'number'
            : types.includes('string')
              ? prop?.format === 'textarea' || (typeof prop?.maxLength === 'number' && prop.maxLength > 400)
                ? 'textarea'
                : 'text'
              : 'json'
    return {
      key,
      label: typeof prop?.title === 'string' ? prop.title : (FIELD_LABELS[key] ?? key),

      ...(typeof prop?.description === 'string' && CJK.test(prop.description) ? { description: prop.description } : {}),
      required: required.has(key),
      kind,
      ...(enumValues.length ? { options: enumValues } : {}),
    }
  })
}

export function parseToolArgs(
  fields: readonly ToolField[],
  values: Readonly<Record<string, string | boolean>>,
): { args: Record<string, unknown>; errors: Record<string, string> } {
  const args: Record<string, unknown> = {}
  const errors: Record<string, string> = {}
  for (const field of fields) {
    const raw = values[field.key]
    if (field.kind === 'boolean') {
      if (typeof raw === 'boolean') args[field.key] = raw
      continue
    }
    const text = typeof raw === 'string' ? raw.trim() : ''
    if (!text) {
      if (field.required) errors[field.key] = '必填'
      continue
    }
    if (field.kind === 'scope') {
      if (text === 'selection' || text === 'document') args[field.key] = { scope: text }
      else errors[field.key] = '请选择范围'
    } else if (field.kind === 'number' || field.kind === 'integer') {
      const n = Number(text)
      if (!Number.isFinite(n) || (field.kind === 'integer' && !Number.isInteger(n))) errors[field.key] = field.kind === 'integer' ? '请输入整数' : '请输入数字'
      else args[field.key] = n
    } else if (field.kind === 'json') {
      try {
        args[field.key] = JSON.parse(text)
      } catch {
        errors[field.key] = '请输入有效的 JSON'
      }
    } else {
      args[field.key] = typeof raw === 'string' && field.kind === 'textarea' ? raw : text
    }
  }
  return { args, errors }
}

export function composeToolInvocation(
  tool: Pick<AgentToolPaletteEntry, 'toolId' | 'name'>,
  args: Readonly<Record<string, unknown>>,
  note = '',
): string {
  const lines = [`使用工具「${tool.name}」（${tool.toolId}）`]
  lines.push(`参数：${Object.keys(args).length ? JSON.stringify(args) : '无'}`)
  if (note.trim()) lines.push(`补充说明：${note.trim()}`)
  return lines.join('\n')
}
