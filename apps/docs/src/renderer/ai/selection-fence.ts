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

export function withDocsSelectionFence<T>(
  editor: Editor,
  scope: SelectionScope | null,
  commit: boolean,
  action: () => T,
): T {
  if (!scope?.isRange) return action()
  if (scope.from === undefined || scope.to === undefined || scope.from >= scope.to)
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
    assertExactRange(editor, before, projected, scope)
    if (commit) dispatch.call(editor.view, transaction)
  }
  try {
    return action()
  } finally {
    editor.view.dispatch = dispatch
  }
}
