import { writtenQuantities } from '../../../../../packages/agent-runtime/src/focus-policy'
import type { Editor, JSONContent } from '@tiptap/core'
import type { Node as ProseNode } from '@tiptap/pm/model'
import type { SelectionScope } from './protocol'
import { AgentWorkspaceAuthorityError } from '../../../../../packages/electron-utils/src/agent-workspace-wire'

export function docsAuthoredJson(node: JSONContent): JSONContent {
  const attrs = node.attrs ? { ...node.attrs } : undefined
  if (attrs) delete attrs.aiChanged
  return {
    ...node,
    ...(attrs ? { attrs } : {}),
    ...(node.content ? { content: node.content.map(docsAuthoredJson) } : {}),
  }
}

function assertExactRange(
  editor: Editor,
  before: ProseNode,
  after: ProseNode,
  scope: SelectionScope,
): void {
  const from = scope.from!,
    to = scope.to!
  const left = editor.schema.nodeFromJSON(docsAuthoredJson(before.toJSON())),
    right = editor.schema.nodeFromJSON(docsAuthoredJson(after.toJSON()))
  const afterTo = to + right.content.size - left.content.size
  if (
    from < 0 ||
    to <= from ||
    to > left.content.size ||
    afterTo < from ||
    afterTo > right.content.size ||
    !left.slice(0, from).eq(right.slice(0, from)) ||
    !left.slice(to).eq(right.slice(afterTo))
  )
    throw new AgentWorkspaceAuthorityError(
      'CAPABILITY_DENIED',
      'The native Word transaction changes content outside the exact selection captured at Send',
    )
}

// Compare the written quantities in reading order. Formatting can split a
// number into multiple text runs, so scan whole text blocks rather than marks.
function numericContent(doc: ProseNode): string {
  const blocks: string[][] = []
  doc.descendants(node => {
    if (!node.isTextblock) return
    const tokens = writtenQuantities(node.textContent)
    if (tokens?.length) blocks.push(tokens)
    return false
  })
  return JSON.stringify(blocks)
}

export function withDocsSelectionFence<T>(
  editor: Editor,
  scope: SelectionScope | null,
  commit: boolean,
  action: () => T,
  preserveNumbers = false,
): T {
  if (!scope?.isRange && !preserveNumbers) return action()
  if (scope?.isRange && (scope.from === undefined || scope.to === undefined || scope.from >= scope.to))
    throw new AgentWorkspaceAuthorityError(
      'HANDLE_STALE',
      'The Word selection no longer has an exact live range',
    )
  const before = editor.state.doc,
    dispatch = editor.view.dispatch
  let mutations = 0
  editor.view.dispatch = (transaction) => {
    if (transaction.docChanged && ++mutations > 1)
      throw new AgentWorkspaceAuthorityError(
        'CAPABILITY_UNSUPPORTED',
        'A selected Word edit must commit as one native transaction',
      )
    const projected = editor.state.applyTransaction(transaction).state.doc
    if (scope?.isRange) assertExactRange(editor, before, projected, scope)
    if (preserveNumbers && numericContent(before) !== numericContent(projected))
      throw new AgentWorkspaceAuthorityError('CAPABILITY_DENIED',
        'The author asked to preserve numbers. This edit changes a written quantity. Present it separately for review.')
    if (commit) dispatch.call(editor.view, transaction)
  }
  try {
    return action()
  } finally {
    editor.view.dispatch = dispatch
  }
}
