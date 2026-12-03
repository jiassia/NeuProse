import type { AssistantTurnBlock } from './turn-grouping'
import type { AiToolActivity } from './types'

export type TodoStatus = 'pending' | 'in_progress' | 'completed' | 'unknown'

export interface TodoChecklistItem {
  readonly content: string
  readonly status: TodoStatus
}

export interface TodoChecklistSnapshot {
  readonly blockKey: string
  readonly items: readonly TodoChecklistItem[]
}

function readSuccessfulChecklist(tool: AiToolActivity): readonly TodoChecklistItem[] | undefined {
  if (
    tool.name !== 'todo_write' ||
    tool.phase !== 'done' ||
    tool.running ||
    tool.isError ||
    tool.error ||
    tool.argumentsStreaming ||
    tool.argumentsTruncated ||
    !tool.arguments
  ) return undefined

  try {
    const value: unknown = JSON.parse(tool.arguments)
    if (!value || typeof value !== 'object' || !('todos' in value) || !Array.isArray(value.todos))
      return undefined

    const items: TodoChecklistItem[] = []
    for (const entry of value.todos) {
      if (!entry || typeof entry !== 'object' || typeof entry.content !== 'string' || !entry.content.trim())
        return undefined
      const status: TodoStatus =
        entry.status === 'pending' || entry.status === 'in_progress' || entry.status === 'completed'
          ? entry.status
          : 'unknown'
      items.push({ content: entry.content.trim(), status })
    }
    return items
  } catch {
    return undefined
  }
}

export function latestTodoChecklist(blocks: readonly AssistantTurnBlock[]): TodoChecklistSnapshot | undefined {
  let latest: TodoChecklistSnapshot | undefined
  for (const block of blocks) {
    if (block.kind !== 'work-group') continue
    for (const tool of block.tools) {
      const items = readSuccessfulChecklist(tool)
      if (items) latest = { blockKey: block.key, items }
    }
  }
  return latest
}
