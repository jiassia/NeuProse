import { extname } from 'node:path'
import { projectCitationHref } from '../../../../packages/agent-runtime/src/ui-contracts'
import { writtenQuantities } from '../../../../packages/agent-runtime/src/focus-policy'
import { RuntimeError, type ConversationScope, type RuntimeToolContext, type RuntimeToolDefinition } from '../../../../packages/agent-runtime/src/types'
import { manuscriptParagraphs } from './project-fact-check'

const textField = (maxLength: number) => ({ type: 'string', minLength: 1, maxLength })
const point = { type: 'integer', minimum: 1, maximum: 1000000 }
const locator = { path: textField(4096), version: textField(512), paragraph: point, quote: textField(1000), page: point }
type Location = { path: string; actual: string }
type Read = { text: string; version: string; source: string }
type Dependencies = {
  locate(scope: ConversationScope, path: unknown, right: 'read'): Location
  sourceText(scope: ConversationScope, location: Location, page?: number, version?: unknown): Promise<Read>
}

/** Verify each quoted passage against the version a writer actually used. */
function claimEvidenceTool(deps: Dependencies): RuntimeToolDefinition {
  return {
    name: 'folder_check_claim', effect: 'read',
    description: 'Check one exact claim in a versioned manuscript paragraph against zero or more explicitly quoted supports, counterexamples or scope qualifications. Use separate calls for different claims sharing a source. Quotes and versions are checked individually. Report the returned source text, differences in population/period/basis, missing evidence and uncovered quantities. A located quote is not proof that an interpretation is correct. Save a requested evidence list using folder_save_evidence_list.',
    inputSchema: { type: 'object', required: ['path', 'version', 'paragraph', 'quote', 'evidence'], additionalProperties: false,
      properties: { ...locator, recheck: { type: 'boolean', description: 'Inspect changed versions without editing the manuscript.' }, evidence: { type: 'array', maxItems: 12, items: { type: 'object', additionalProperties: false,
        required: ['path', 'version', 'paragraph', 'quote', 'relation'], properties: { ...locator,
          relation: { type: 'string', enum: ['support', 'counterexample', 'qualification'] } } } } } },
    async execute(input, { scope, signal }) {
      const entries = input.evidence
      if (!Array.isArray(entries) || entries.length > 12) throw new RuntimeError('INVALID_ARGUMENT', 'Choose up to twelve quoted passages.')
      const cache = new Map<string, { version: string; lines: string[] }>()
      async function passage(item: Record<string, unknown>) {
        const { version, paragraph, quote, page } = item
        if (typeof version !== 'string' || !version || version.length > 512 || typeof paragraph !== 'number' ||
          !Number.isSafeInteger(paragraph) || paragraph < 1 || paragraph > 1000000 ||
          typeof quote !== 'string' || !quote.trim() || quote.length > 1000 ||
          (page !== undefined && (typeof page !== 'number' || !Number.isSafeInteger(page) || page < 1 || page > 1000000)))
          throw new RuntimeError('INVALID_ARGUMENT', 'Choose a relative path, version, paragraph and exact quotation.')
        if (signal.aborted) throw new RuntimeError('TASK_STOPPING', 'Evidence check cancelled.')
        const location = deps.locate(scope, item.path, 'read')
        const key = JSON.stringify([location.actual, version, page])
        let material = cache.get(key)
        if (!material) {
          const read = await deps.sourceText(scope, location, page as number | undefined, input.recheck === true ? undefined : version)
          const native = extname(location.path).toLowerCase() === '.docx' && read.source === 'editor'
          material = { version: read.version, lines: manuscriptParagraphs(read.text, native) }
          cache.set(key, material)
        }
        let position = paragraph - 1
        let ambiguous = false
        if (material.version !== version && !material.lines[position]?.includes(quote)) {
          const first = material.lines.findIndex(line => line.includes(quote))
          if (first >= 0) {
            ambiguous = material.lines.some((line, index) => index > first && line.includes(quote))
            if (!ambiguous) position = first
          }
        }
        const line = material.lines[position] ?? ''
        const offset = line.indexOf(quote)
        const status = ambiguous ? 'ambiguous' : offset < 0 ? 'quote-not-found' : 'located'
        const quotedDocument = status === 'located' && /\.(docx|md|markdown|txt)$/i.test(location.path)
        return { path: location.path, absolutePath: location.actual, version: material.version, recordedVersion: version,
          paragraph: position + 1, recordedParagraph: paragraph,
          ...(quotedDocument ? { quoteAnchor: 'quote: ' + quote, citationHref: projectCitationHref(location.path, material.version, 'quote: ' + quote) } : {}),
          ...(typeof page === 'number' ? { page, ...(status === 'located' ? { citationHref: projectCitationHref(location.path, material.version, 'p. ' + page) } : {}) } : {}),
          quote, status, excerpt: line.slice(Math.max(0, offset - 160), Math.max(0, offset) + quote.length + 160) }
      }
      const claim = await passage(input)
      if (claim.status !== 'located' && input.recheck !== true) throw new RuntimeError('CONFLICT', 'The claim does not match the chosen manuscript paragraph.')
      const projections = (p: typeof claim) => ({ path: p.path, absolutePath: p.absolutePath, version: p.version,
        ...(p.page ? { page: p.page } : {}), ...(p.quoteAnchor ? { quoteAnchor: p.quoteAnchor } : {}) })
      const sources = [projections(claim)], evidence = [], supports: string[] = []
      for (const item of entries) {
        if (!item || typeof item !== 'object' || !['support', 'counterexample', 'qualification'].includes(item.relation))
          throw new RuntimeError('INVALID_ARGUMENT', 'Choose the role of each quoted passage.')
        try {
          const checked = await passage(item)
          sources.push(projections(checked))
          evidence.push({ ...checked, relation: item.relation })
          if (item.relation === 'support' && checked.status === 'located') supports.push(checked.quote)
        } catch (error) {
          if (signal.aborted || (error instanceof RuntimeError && !['CONFLICT', 'RESOURCE_UNAVAILABLE', 'CAPABILITY_UNSUPPORTED'].includes(error.code)) ||
              (!(error instanceof RuntimeError) && (error as NodeJS.ErrnoException)?.code !== 'ENOENT')) throw error
          evidence.push({ path: item.path, version: item.version, paragraph: item.paragraph, quote: item.quote,
            relation: item.relation, status: 'needs-review', detail: error instanceof Error ? error.message : String(error) })
        }
      }
      const citedNumbers = new Set(supports.flatMap(writtenQuantities))
      return { claim, evidence, sources, missingSupport: supports.length === 0,
        uncoveredQuantities: [...new Set(writtenQuantities(claim.quote).filter(value => !citedNumbers.has(value)))] }
    },
  }
}

type Ref = { path: string; version: string; paragraph: number; quote: string; page?: number; relation?: string; citationHref?: string }
type CheckResult = { claim: Ref & { status: string }; evidence: (Ref & { status: string; recordedVersion?: string })[];
  sources: unknown[]; missingSupport: boolean; uncoveredQuantities: string[] }
function portable(ref: Ref): Ref {
  return { path: ref.path, version: ref.version, paragraph: ref.paragraph, quote: ref.quote,
    ...(ref.page ? { page: ref.page } : {}), ...(ref.relation ? { relation: ref.relation } : {}) }
}
function evidenceTable(reports: CheckResult[], record: string, english: boolean): string {
  const cell = (value: string) => value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/[\\|`*_\[\]]/g, char => '\\' + char).replace(/[\r\n]+/g, ' ')
  const where = (ref: Ref) => {
    const label = cell(ref.path) + (ref.page ? ' · p. ' + ref.page : ' · ¶ ' + ref.paragraph)
    return (ref.citationHref ? '[' + label + '](' + ref.citationHref + ')' : label) + ' · ' + cell(ref.version)
  }
  const roles: Record<string, string> = english ? { support: 'Support', counterexample: 'Counterexample', qualification: 'Qualification' }
    : { support: '支持', counterexample: '反例', qualification: '口径限定' }
  const lines = [english ? '# Claim evidence' : '# 论点与证据', '', english
    ? '| Claim | Manuscript | Role | Quotation | Source | Needs review |'
    : '| 主张 | 稿件位置 | 关系 | 材料原话 | 来源位置 | 待核对 |', '|---|---|---|---|---|---|']
  for (const row of reports) {
    const warnings = [row.missingSupport ? (english ? 'Missing support' : '缺少支持材料') : '',
      row.uncoveredQuantities.length ? (english ? 'Unverified quantities ' : '缺少数字依据 ') + row.uncoveredQuantities.join(', ') : ''].filter(Boolean)
    for (const source of row.evidence.length ? row.evidence : [undefined]) {
      const problems = [...warnings, ...(source && source.status !== 'located' ? [source.status] : [])]
      lines.push('| ' + [cell(row.claim.quote), where(row.claim), source ? roles[source.relation!] : '—',
        source ? cell(source.quote) : '—', source ? where(source) : '—', cell(problems.join(' · '))].join(' | ') + ' |')
    }
  }
  return lines.join('\n') + '\n\n<!-- neuprose-evidence-v1 ' + Buffer.from(record).toString('base64') + ' -->\n'
}
export function projectEvidenceTools(deps: Dependencies & {
  readDisk(scope: ConversationScope, location: Location): Promise<Buffer>
  saveFile(path: string, contents: string, context: RuntimeToolContext): Promise<unknown>
}): RuntimeToolDefinition[] {
  const check = claimEvidenceTool(deps)
  const listPath = (input: unknown) => {
    if (typeof input !== 'string' || !/\.(evidence\.json|md)$/i.test(input))
      throw new RuntimeError('INVALID_ARGUMENT', 'Choose a relative .evidence.json or .md filename.')
    return input
  }
  const batch = async (claims: unknown, context: RuntimeToolContext, recheck: boolean) => {
    if (!Array.isArray(claims) || !claims.length || claims.length > 12)
      throw new RuntimeError('INVALID_ARGUMENT', 'Choose one to twelve claims.')
    const reports: CheckResult[] = []
    for (const claim of claims) {
      try { reports.push(await check.execute({ ...claim, recheck }, context) as CheckResult) }
      catch (err) {
        if (!recheck || context.signal.aborted || !claim || typeof claim !== 'object' ||
          (!(err instanceof RuntimeError && ['RESOURCE_UNAVAILABLE', 'CAPABILITY_UNSUPPORTED'].includes(err.code)) &&
           (err as NodeJS.ErrnoException)?.code !== 'ENOENT')) throw err
        reports.push({ claim: { ...portable(claim), status: 'manuscript-unavailable' }, evidence: [], sources: [], missingSupport: true, uncoveredQuantities: [] })
      }
    }
    return reports
  }
  return [check, {
    name: 'folder_save_evidence_list', effect: 'write',
    description: 'Save a human-readable Markdown evidence table (.md) with clickable sources and an embedded version record, or an editable .evidence.json record for later impact checks. Each manuscript claim is quoted at a 1-based paragraph and pinned to its version. Supply all associated supports, counterexamples and scope qualifications. Missing support is allowed. Inspect unsuccessful source matches before treating them as evidence.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['output', 'claims'], properties: {
      output: textField(4096), language: { type: 'string', enum: ['zh', 'en'] }, claims: { type: 'array', minItems: 1, maxItems: 12, items: check.inputSchema } } },
    async execute(input, context) {
      const path = listPath(input.output), reports = await batch(input.claims, context, false)
      const claims = reports.map(row => ({ ...portable(row.claim), evidence: row.evidence.map(portable) }))
      const record = JSON.stringify({ format: 'neuprose-claim-evidence/1', claims }, null, 2)
      const output = /\.md$/i.test(path) ? evidenceTable(reports, record, input.language === 'en') : record + '\n'
      if (Buffer.byteLength(output) > 2_000_000) throw new RuntimeError('PAYLOAD_LIMIT', 'Split evidence lists larger than two MB into separate files.')
      const receipt = await deps.saveFile(path, output, context)
      return { ...(receipt as Record<string, unknown>), claims: reports.map(row => ({
        path: row.claim.path, paragraph: row.claim.paragraph, missingSupport: row.missingSupport, uncoveredQuantities: row.uncoveredQuantities,
        unlocated: row.evidence.filter(ref => ref.status !== 'located').length })), sources: reports.flatMap(row => row.sources) }
    },
  }, {
    name: 'folder_recheck_evidence_list', effect: 'read',
    description: 'Reopen the saved records in a Markdown table or .evidence.json list after a source or manuscript changes. Compare old quotations, versions and paragraphs to current passages, return unique moved quotations and changed or ambiguous passages. List affected claims separately. Nothing is written.',
    inputSchema: { type: 'object', additionalProperties: false, required: ['path'], properties: { path: textField(4096) } },
    async execute(input, context) {
      const file = deps.locate(context.scope, listPath(input.path), 'read')
      const bytes = await deps.readDisk(context.scope, file)
      if (bytes.length > 2_000_000) throw new RuntimeError('PAYLOAD_LIMIT', 'The evidence list exceeds two MB.')
      let record = bytes.toString('utf8')
      if (/\.md$/i.test(file.path)) {
        const encoded = /^<!-- neuprose-evidence-v1 ([A-Za-z0-9+/=]+) -->[ \t]*\r?$/m.exec(record)?.[1]
        if (!encoded) throw new RuntimeError('INVALID_ARGUMENT', 'The Markdown evidence record is missing.')
        record = Buffer.from(encoded, 'base64').toString('utf8')
      }
      const data = JSON.parse(record)
      if (data?.format !== 'neuprose-claim-evidence/1') throw new RuntimeError('INVALID_ARGUMENT', 'Unrecognized evidence list.')
      const reports = await batch(data.claims, context, true)
      return { reports, affected: reports.filter(row => row.claim.status !== 'located' || row.evidence.some(ref => ref.status !== 'located'))
        .map(row => ({ path: row.claim.path, paragraph: row.claim.paragraph, quote: row.claim.quote })),
        sources: reports.flatMap(row => row.sources) }
    },
  }]
}
