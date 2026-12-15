import {
  RuntimeError,
  sameRunScope,
  type ConversationScope,
  type RuntimeRunOptions,
  type RuntimeToolContext,
} from '../../../../packages/agent-runtime/src/types'
import { posix } from 'node:path'
import type { Lang } from '@neuprose/i18n'
import { researchRoleApprovalPrompt } from '../shared/i18n/strings-research-source-roles'

export type ResearchSourceRole =
  | 'author-manuscript'
  | 'reference'
  | 'unclassified-document'
  | 'data'
  | 'figure'
  | 'template-candidate'

export interface ResearchSourceSelection {
  mainManuscript: string | null
  references: string[]
}

export interface ResearchSourceRoleLedger {
  getInput(scope: ConversationScope, runId: string): { userPrompt?: string; options?: RuntimeRunOptions }
  getControl<T>(collection: string, key: string): T | undefined
  putControl<T>(collection: string, key: string, value: T): void
}

const collection = 'research-source-roles'
export const MAX_RESEARCH_REFERENCES = 20
const documents = new Set(['docx', 'doc', 'pdf', 'md', 'tex'])
const data = new Set(['xlsx', 'csv'])
const figures = new Set(['png', 'jpg', 'jpeg', 'tiff', 'tif', 'svg', 'webp', 'bmp', 'gif'])
const extension = (path: string) => posix.extname(path).slice(1).toLowerCase()

export const isResearchManuscript = (path: string) => documents.has(extension(path))

export function researchSourceRole(
  path: string,
  selection?: ResearchSourceSelection,
): ResearchSourceRole | undefined {
  if (selection?.mainManuscript === path && isResearchManuscript(path)) return 'author-manuscript'
  if (selection?.references.includes(path)) return 'reference'
  const format = extension(path)
  if (documents.has(format)) return 'unclassified-document'
  if (data.has(format)) return 'data'
  if (figures.has(format)) return 'figure'
  if (format === 'pptx') return 'template-candidate'
}

export function readResearchSourceSelection(
  ledger: Pick<ResearchSourceRoleLedger, 'getControl' | 'getInput'>,
  scope: ConversationScope,
  runId: string,
): ResearchSourceSelection | undefined {
  const record = ledger.getControl<{
    scope: ConversationScope
    selection: ResearchSourceSelection
  }>(collection, runId)
  if (record && !sameRunScope(record.scope, scope)) return undefined
  return structuredSelection(ledger.getInput(scope, runId).options)
    ?? (record ? structuredClone(record.selection) : undefined)
}

function structuredSelection(options?: RuntimeRunOptions): ResearchSourceSelection | undefined {
  const task = options?.researchPresentation
  if (!task) return
  return {
    mainManuscript: task.mainManuscript ?? null,
    references: task.sourcePaths.filter(path => path !== task.mainManuscript &&
      path !== task.templatePath && isResearchManuscript(path)),
  }
}

function declaredPaths(userPrompt: string, paths: readonly string[]): ResearchSourceSelection {
  const roles = new Map<string, 'author-manuscript' | 'reference' | null>()
  // Parse positive explicit declarations in the original human message. Anything ambiguous needs a host answer.
  const lines = userPrompt.split(/[\n。；;]/u)
  for (const line of lines) {
    const clauses = line.split(/[,，]/u)
    for (const clause of clauses) {
      const entry =
        /^(主稿|作者主稿|參考資料|参考资料|參考|参考|author manuscript|main manuscript|reference(?: material)?)\s*[:：]\s*(.+)$/iu.exec(
          clause.trim(),
        )
      const assignment =
        /^(?:请|請)?\s*(?:用|使用|将|將|把|以)\s*(.+?)\s*(?:作为|作為|作为我的|作為我的|为|為|当作|當作)\s*(主稿|作者主稿|參考資料|参考资料|參考|参考)$/u.exec(
          clause.trim(),
        ) ??
        /^(?:please\s+)?(?:use|treat|select)\s+(.+?)\s+as\s+(?:the\s+|my\s+|a\s+)?(main manuscript|author manuscript|reference(?: material)?)$/iu.exec(
          clause.trim(),
        )
      const [role, named] = entry
        ? [entry[1], entry[2]]
        : assignment
          ? [assignment[2], assignment[1]]
          : []
      if (!role || !named) continue
      const label = named.trim()
      const unquoted = /^(?:\x60.+\x60|".+"|'.+'|“.+”|《.+》)$/u.test(label)
        ? label.slice(1, -1)
        : label
      const path = unquoted.replaceAll('\\', '/').replace(/^\.\//u, '')
      if (!paths.includes(path)) continue
      const value = /^(?:參考|参考|reference)/iu.test(role) ? 'reference' : 'author-manuscript'
      if (value === 'author-manuscript' && !isResearchManuscript(path)) continue
      roles.set(path, roles.has(path) && roles.get(path) !== value ? null : value)
    }
  }
  const authors = [...roles].filter(([, role]) => role === 'author-manuscript')
  return {
    mainManuscript: authors.length === 1 ? authors[0]![0] : null,
    references: [...roles].filter(([, role]) => role === 'reference').map(([path]) => path),
  }
}

export async function selectResearchSourceRoles(input: {
  ledger?: ResearchSourceRoleLedger
  context: RuntimeToolContext
  available: readonly string[]
  proposal: ResearchSourceSelection
  inherited?: ResearchSourceSelection
  language?: Lang
}): Promise<ResearchSourceSelection> {
  const { ledger, context, available, proposal, inherited } = input
  if (inherited) return structuredClone(inherited)
  const none: ResearchSourceSelection = { mainManuscript: null, references: [] }
  if (!ledger) return none
  const task = ledger.getInput(context.scope, context.runId)
  const structured = structuredSelection(task.options)
  if (structured) return structured
  const previous = readResearchSourceSelection(ledger, context.scope, context.runId) ?? none
  const userPrompt = task.userPrompt ?? ''
  const declared = declaredPaths(userPrompt, available)
  let mainManuscript = previous.mainManuscript ?? declared.mainManuscript
  const references = new Set([...previous.references, ...declared.references])
  const proposedMain =
    !mainManuscript && proposal.mainManuscript && !references.has(proposal.mainManuscript)
      ? proposal.mainManuscript
      : null
  const proposedReferences = proposal.references.filter(
    (path) => path !== mainManuscript && !references.has(path),
  )
  if (new Set([...references, ...proposedReferences]).size > MAX_RESEARCH_REFERENCES)
    throw new RuntimeError(
      'PAYLOAD_LIMIT',
      'Choose up to twenty distinct references for this task',
    )
  if (
    (proposedMain || proposedReferences.length) &&
    context.actor === 'root-coordinator' &&
    context.askUser
  ) {
    const decision = await context.askUser({
      kind: 'approval',
      prompt: researchRoleApprovalPrompt(input.language ?? 'en', {
        mainManuscript: proposedMain,
        references: proposedReferences,
      }),
    })
    if (!context.signal.aborted && 'answer' in decision && decision.answer === 'allow') {
      mainManuscript ??= proposedMain
      for (const path of proposedReferences) references.add(path)
    }
  }
  const latest = readResearchSourceSelection(ledger, context.scope, context.runId)
  if (mainManuscript && latest?.mainManuscript && mainManuscript !== latest.mainManuscript)
    throw new RuntimeError('CONFLICT', 'Another manuscript was confirmed for this task')
  mainManuscript = latest?.mainManuscript ?? mainManuscript
  const selection = {
    mainManuscript,
    references: [...new Set([...(latest?.references ?? []), ...references])].filter(
      (path) => path !== mainManuscript,
    ),
  }
  if (selection.references.length > MAX_RESEARCH_REFERENCES)
    throw new RuntimeError(
      'PAYLOAD_LIMIT',
      'Choose up to twenty distinct references for this task',
    )
  if (!context.signal.aborted && (selection.mainManuscript || selection.references.length))
    ledger.putControl(collection, context.runId, { scope: context.scope, selection })
  return selection
}
