import type {
  AgentToolCategory,
  AgentToolPaletteEntry,
} from '../../../../packages/agent-runtime/src/ui-contracts'
import { RUNTIME_TOOL_ROWS, TOOL_META_ROWS } from './agent-tool-meta'

export interface ToolMeta {
  readonly name: string
  readonly summary: string
  readonly category: AgentToolCategory

  readonly internal?: boolean
}

export const TOOL_META: Readonly<Record<string, ToolMeta>> = Object.fromEntries(
  TOOL_META_ROWS.map(([toolId, name, summary, category, , , internal]) => [
    toolId,
    { name, summary, category, ...(internal ? { internal: true } : {}) },
  ]),
)

export const RUNTIME_TOOLS = RUNTIME_TOOL_ROWS

const CATEGORY_BY_PREFIX: readonly [RegExp, AgentToolCategory][] = [
  [/^slides_|^ppt_|^image2ppt_/, 'slides'],
  [/^sheets_|_cells$|_range$|^add_sheet$/, 'sheets'],
  [/^pdf_/, 'pdf'],
  [/^files_|^office_(open|duplicate|reveal|list_recent|list_open|export)/, 'files'],
  [/search|^resource_|^context_reference|^legacy_history/, 'search'],
  [/image|media|picture|chart/, 'media'],
  [/^tool_/, 'tools'],
  [/comment|revision|changes|note/, 'review'],
  [/style|format|page_setup|header_footer|watermark|layout|background/, 'format'],
  [/^insert_|_insert_/, 'insert'],
]

export function fallbackMeta(toolId: string, description: string): ToolMeta {
  const category = CATEGORY_BY_PREFIX.find(([pattern]) => pattern.test(toolId))?.[1] ?? 'content'
  const firstSentence = description.split(/(?<=[.。])\s/)[0]?.trim() ?? ''
  return {
    name: toolId,
    summary: firstSentence.length > 160 ? `${firstSentence.slice(0, 157)}…` : firstSentence,
    category,
  }
}

export function buildToolPalette(
  definitions: readonly {
    name: string
    description: string
    effect: 'read' | 'write'
    inputSchema: Record<string, unknown>
    catalogVersion?: string
  }[],
  moduleToolNames: ReadonlySet<string>,
  userToolNames: ReadonlyMap<string, string> = new Map(),
  platform: NodeJS.Platform = process.platform,
): AgentToolPaletteEntry[] {
  const entries: AgentToolPaletteEntry[] = []
  for (const definition of definitions) {
    const user = definition.catalogVersion?.startsWith('user:') === true
    const meta = user
      ? {
          name: userToolNames.get(definition.name) ?? definition.name,
          summary: definition.description.slice(0, 240),
          category: 'tools' as const,
        }
      : (TOOL_META[definition.name] ?? fallbackMeta(definition.name, definition.description))
    if ('internal' in meta && meta.internal) continue
    entries.push({
      toolId: definition.name,
      name: meta.name,
      summary: meta.summary,
      category: meta.category,
      effect: definition.effect,
      origin: user ? 'user' : moduleToolNames.has(definition.name) ? 'module' : 'host',
      inputSchema: definition.inputSchema,
    })
  }
  const posix = platform !== 'win32'
  for (const tool of RUNTIME_TOOLS) {
    if (tool.platform === 'win32' && posix) continue
    if (tool.platform === 'posix' && !posix) continue
    if (entries.some((entry) => entry.toolId === tool.toolId)) continue
    entries.push({
      toolId: tool.toolId,
      name: tool.name,
      summary: tool.summary,
      category: tool.category,
      effect: tool.effect,
      origin: 'runtime',
      inputSchema: tool.inputSchema,
    })
  }
  return entries
}
