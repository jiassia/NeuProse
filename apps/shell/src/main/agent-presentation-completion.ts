import { RuntimeError, type RuntimeRun, type RuntimeCompletionReport } from '../../../../packages/agent-runtime/src/types'

interface TrustedDocumentIndex {
  getDocument(accountScope: string, documentId: string): { kind: string }
}
interface PresentationCompletionService {
  verifyRun(
    run: RuntimeRun,
  ): Promise<RuntimeCompletionReport & { errorCode?: string }>
}

export async function verifyBoundPresentationCompletion(
  index: TrustedDocumentIndex,
  run: RuntimeRun,
  presentation: PresentationCompletionService | undefined,
) {
  const document = index.getDocument(run.scope.accountScope, run.scope.documentId)
  if (document.kind === 'slides') return presentation?.verifyRun(run)
  if (['docs', 'sheets', 'markdown', 'pdf', 'latex'].includes(document.kind)) return undefined
  throw new RuntimeError(
    'CAPABILITY_DENIED',
    'The trusted document kind for presentation completion is unavailable',
  )
}
