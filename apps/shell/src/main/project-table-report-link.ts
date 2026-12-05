import { createHash } from 'node:crypto'
import { posix } from 'node:path'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'
import { tableSummarySchema, type summarizeProjectTable } from './project-table-summary'

export type TableResult = Awaited<ReturnType<typeof summarizeProjectTable>>
export type CalculatedTable = Extract<TableResult, { status: 'calculated' }>
type ReportInput = { source: string; version: string; criteria: Record<string, unknown>; total: number; paragraph: string }
type ReportLanguage = 'zh' | 'en'
type Section = 'summary' | 'comparison' | 'groups' | 'chart' | 'criteria'
type ReportSections = Partial<Record<Section, string>>
export type ReportBaseline = { path: string; version: string; criteria: Record<string, unknown>; total: number; kind: 'previous' | 'year-over-year' }
export interface TableReportLink extends ReportInput {
  language?: ReportLanguage
  sections?: ReportSections
  baseline?: ReportBaseline
  period?: string
}
const digest = (text: string) => createHash('sha256').update(text).digest('hex')
const isVersion = (version: unknown): version is string => typeof version === 'string' && /^disk:[a-f0-9]{64}$/.test(version)
const sectionNames = ['summary', 'comparison', 'groups', 'chart', 'criteria'] as const

export function portableTableLink(output: string, source: string, sheet: unknown, range: string) {
  const relative = posix.relative(posix.dirname(output.replaceAll('\\', '/')), source).split('/').map(encodeURIComponent).join('/')
  return relative + (typeof sheet === 'string' ? '#' + encodeURIComponent("'" + sheet.replaceAll("'", "''") + "'!" + range) : '')
}

function tableReportFooter(input: TableReportLink) {
  const raw = JSON.stringify({ ...input, sections: Object.fromEntries(Object.entries(input.sections ?? {}).map(([id, text]) => [id, digest(text)])) })
  return '<!-- neuprose-table-v2 ' + digest(raw) + ' ' + Buffer.from(raw).toString('base64url') + ' -->'
}

export function readTableReportLink(text: string) {
  const matches = [...text.matchAll(/^<!-- neuprose-table-v[12] ([a-f0-9]{64}) ([a-zA-Z0-9_-]{1,100000}) -->\r?$/gm)]
  if (matches.length !== 1) return
  const raw = Buffer.from(matches[0][2], 'base64url').toString('utf8')
  if (digest(raw) !== matches[0][1]) return
  try {
    const data = JSON.parse(raw) as TableReportLink
    if (!data || typeof data.source !== 'string' || !isVersion(data.version) || !Number.isFinite(data.total) ||
        typeof data.paragraph !== 'string' || data.paragraph.length > 2000 || !data.criteria || typeof data.criteria !== 'object') return
    if (data.baseline && (typeof data.baseline.path !== 'string' || !isVersion(data.baseline.version) || !Number.isFinite(data.baseline.total) ||
        !data.baseline.criteria || typeof data.baseline.criteria !== 'object' || !['previous', 'year-over-year'].includes(data.baseline.kind))) return
    return { ...data, paragraphNumber: uniqueLine(text, data.paragraph) }
  } catch { return }
}

function uniqueLine(text: string, line: string) {
  const lines = text.split(/\r\n|\n|\r/)
  const at = lines.indexOf(line)
  return at >= 0 && lines.lastIndexOf(line) === at ? at + 1 : null
}

export function tableCriteria(criteria: Record<string, unknown>) {
  return Object.fromEntries(Object.entries(criteria).filter(([key, value]) => Object.hasOwn(tableSummarySchema.properties, key) && value !== null))
}

const escape = (value: unknown) => String(value).replace(/[\r\n]+/g, ' ').replace(/[\\|`*_\[\]<>&]/g, '\\$&')
const displayChange = (change: number) => Number(change.toFixed(6)) + '%'
const sourceLink = (output: string, path: string, criteria: Record<string, unknown>) =>
  '[' + [path, criteria.sheet, criteria.range].filter(Boolean).map(escape).join(' · ') + '](<' +
  portableTableLink(output, path, criteria.sheet, String(criteria.range)) + '>)'

export function tableReportSections(data: CalculatedTable, output: string, path: string, version: string, language: ReportLanguage, chart: boolean, baseline?: ReportBaseline) {
  const zh = language === 'zh'
  const { criteria } = data
  const sections: ReportSections = {
    summary: zh ? `共纳入 ${data.includedRows} 条记录、${data.groupCount} 个分组，合计 ${data.total}。按状态排除 ${data.excludedRows} 条。`
      : `The ${data.includedRows} included rows span ${data.groupCount} groups and total ${data.total}. The status filter excluded ${data.excludedRows} rows.`,
  }
  if (criteria.previousTotal !== null) {
    const prior = baseline?.kind === 'year-over-year' ? (zh ? '同比基期合计' : 'Prior-year total') : (zh ? '上期合计' : 'Previous total')
    const change = zh ? (baseline?.kind === 'year-over-year' ? '同比' : '环比') : 'Period change '
    sections.comparison = zh ? `${prior} ${criteria.previousTotal}，${change}${data.changePercent === null ? '无法计算' : displayChange(data.changePercent)}。`
      : `${prior} ${criteria.previousTotal}. ${change}${data.changePercent === null ? 'undefined' : displayChange(data.changePercent)}.`
  }
  sections.groups = ['| ' + escape(criteria.groupColumn) + ' | ' + escape(criteria.amountColumn) + ' |', '|---|---:|',
    ...data.groups.map(group => '| ' + escape(group.group) + ' | ' + group.total + ' |')].join('\n')
  if (chart && data.groups.length > 0 && data.groups.length <= 30) {
    // Numbered labels keep arbitrary worksheet text out of Mermaid syntax.
    const labels = data.groups.map((_, i) => 'G' + (i + 1))
    sections.chart = ['```mermaid', 'xychart-beta', `  x-axis [${labels.join(', ')}]`,
      `  bar [${data.groups.map(g => g.total).join(', ')}]`, '```', '',
      labels.map((label, i) => label + ' · ' + escape(data.groups[i]!.group)).join('  \n')].join('\n')
  }
  sections.criteria = [zh ? '## 计算口径' : '## Calculation criteria', '', sourceLink(output, path, criteria), '',
    escape(criteria.statusColumn) + ' ∈ ' + criteria.includeStatuses.map(escape).join(', '), '',
    (zh ? (criteria.idMode === 'repeatable' ? '可重复ID' : '记录唯一键') : (criteria.idMode === 'repeatable' ? 'Repeatable ID' : 'Record ID')) + ' · ' + escape(criteria.idColumn),
    ...(criteria.dateColumn ? ['', escape(criteria.dateColumn) + ' · YYYY-MM-DD'] : []),
    ...(criteria.unitColumn ? ['', escape(criteria.unitColumn) + ' · ' + escape(criteria.expectedUnit)] : []),
    '', 'SHA-256 · ' + version.slice(5),
    ...(baseline ? ['', (zh ? '比较基期' : 'Comparison baseline') + ' · ' + sourceLink(output, baseline.path, baseline.criteria), '', 'SHA-256 · ' + baseline.version.slice(5)] : []),
  ].join('\n')
  return sections
}

export function renderTableReport(input: Omit<TableReportLink, 'paragraph'> & { language: ReportLanguage; sections: ReportSections }, appendix: string[] = []) {
  const title = (input.language === 'zh' ? '# 数据汇总' : '# Data summary') + (input.period ? ' · ' + escape(input.period) : '')
  const paragraph = input.sections.summary!
  return [title, ...Object.values(input.sections), ...appendix, tableReportFooter({ ...input, paragraph }), ''].join('\n\n')
}

export function recheckTableSections(text: string, link: TableReportLink, candidate?: ReportSections) {
  const paragraphs: { line: number; text: string }[] = []
  let active: { line: number; text: string } | undefined
  for (const [index, line] of text.split(/\r\n|\r|\n/).entries()) {
    if (!line) { active = undefined; continue }
    if (active) active.text += '\n' + line
    else {
      active = { line: index + 1, text: line }
      paragraphs.push(active)
    }
  }
  const lineEnding = text.includes('\r\n') ? '\r\n' : '\n'
  return sectionNames.flatMap(id => {
    const recorded = link.sections?.[id]
    if (!recorded) return []
    // Only the original content is considered managed. User edits or ambiguous duplicates stay intact.
    const count = id === 'chart' ? 2 : id === 'criteria' ? 12 : 1
    const found: { text: string; line: number }[] = []
    for (let start = 0; start < paragraphs.length; start++) {
      const first = paragraphs[start]!
      if (id === 'criteria' && !/^## (?:计算口径|Calculation criteria)$/.test(first.text)) continue
      for (let size = 1; size <= count && start + size <= paragraphs.length; size++) {
        const block = paragraphs.slice(start, start + size).map(item => item.text).join('\n\n')
        if (digest(block) === recorded) { found.push({ text: block, line: first.line }); break }
      }
    }
    const old = found.length === 1 ? found[0] : undefined
    const next = candidate?.[id]
    return [{ id, line: old?.line ?? null,
      status: !old ? 'manually-edited' : !candidate ? 'source-unavailable' : old.text === next ? 'unchanged' : 'needs-review',
      ...(old ? { previous: old.text.replaceAll('\n', lineEnding) } : {}), ...(candidate ? { proposed: next?.replaceAll('\n', lineEnding) ?? null } : {}) }]
  })
}

export function periodicFixedSections(text: string, selected: unknown) {
  if (selected === undefined) return []
  if (!Array.isArray(selected) || selected.length > 20 || selected.some(title => typeof title !== 'string' || !title || title.length > 120) ||
      new Set(selected).size !== selected.length)
    throw new RuntimeError('INVALID_ARGUMENT', 'Select up to 20 distinct fixed section headings.')
  const lines = text.split(/\r\n|\n|\r/)
  const headings: { title: string; line: number; level: number }[] = []
  let fence: string | undefined
  const appendix = lines.findIndex(line => /^<!-- neuprose-table-v[12] /.test(line))
  const end = appendix < 0 ? lines.length : appendix
  for (let index = 0; index < end; index++) {
    const line = lines[index]!
    const marker = /^ {0,3}(`{3,}|~{3,})(.*)$/.exec(line)
    if (fence) {
      if (marker && marker[1]![0] === fence[0] && marker[1]!.length >= fence.length && !marker[2]!.trim()) fence = undefined
      continue
    }
    if (marker) { fence = marker[1]; continue }
    const heading = /^ {0,3}(#{1,6})[ \t]+(.+?)[ \t]*#*[ \t]*$/.exec(line)
    if (heading) headings.push({ title: heading[2]!, level: heading[1]!.length, line: index })
  }
  const protectedHeadings = new Set(['计算口径', 'Calculation criteria', '本期变化', 'Period changes'])
  const spans = selected.map(title => {
    const matches = headings.filter(heading => heading.title === title)
    const heading = matches[0]
    if (!heading || matches.length !== 1 || heading.level === 1 || protectedHeadings.has(title))
      throw new RuntimeError('INVALID_ARGUMENT', 'Choose a unique fixed heading outside the calculated report sections: ' + title)
    const last = headings.find(item => item.line > heading.line && item.level <= heading.level)?.line ?? end
    if (headings.some(item => item.line > heading.line && item.line < last && protectedHeadings.has(item.title)))
      throw new RuntimeError('INVALID_ARGUMENT', 'A fixed section overlaps the calculated report: ' + title)
    return { start: heading.line, end: last }
  }).sort((a, b) => a.start - b.start)
  if (spans.some((span, index) => index > 0 && spans[index - 1]!.end > span.start))
    throw new RuntimeError('INVALID_ARGUMENT', 'Fixed sections must not overlap.')
  return spans.map(span => lines.slice(span.start, span.end).join('\n').trimEnd())
}

export function periodicChangeNotes(language: ReportLanguage, old: TableReportLink, newSummary?: string, total?: number) {
  const zh = language === 'zh'
  const prior = old.period ? ' · ' + escape(old.period) : ''
  return [zh ? '## 本期变化' : '## Period changes', '',
    ...(newSummary === undefined || total === undefined ? [zh ? '本期数据待补，暂不计算比较值。' : 'Current-period data and comparison are pending.'] : [
      (zh ? '比较基期正文' : 'Baseline wording') + prior + ' · ' + escape(old.paragraph), '',
      (zh ? '本期正文' : 'Current wording') + ' · ' + newSummary, '',
      (zh ? '合计差额' : 'Total difference') + ' · ' + ((Math.round(total * 100) - Math.round(old.total * 100)) / 100),
    ]),
  ].join('\n')
}
