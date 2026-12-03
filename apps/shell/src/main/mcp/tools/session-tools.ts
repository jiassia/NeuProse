import { isAbsolute } from 'node:path'
import { z } from 'zod'
import type { McpToolDefinition } from '../mcp-server'
import { familyLabel, withSaveExtension, type SessionFamily } from './formats'

export type { SessionFamily }

export type TargetResolver = (
  target: string,
  family: SessionFamily,
  options?: { focus?: boolean },
) => Promise<number>

export interface FamilyDriver {
  family: SessionFamily
  openBlankTab: () => Promise<number>
  save: (wcId: number, path: string, overwrite: boolean) => Promise<unknown>
}

interface ActiveSession {
  family: SessionFamily
  wcId: number
}

export interface SessionHost {
  begin: (family: SessionFamily, wcId: number) => void

  current: () => ActiveSession | null

  require: (family: SessionFamily) => number
  end: () => void
}

function saveFailure(result: unknown): string | null {
  if (!result || typeof result !== 'object') return null
  const { ok, reason, error } = result as { ok?: unknown; reason?: unknown; error?: unknown }
  if (ok !== false) return null
  const detail = typeof reason === 'string' ? reason : typeof error === 'string' ? error : undefined
  return detail ? `the file could not be saved: ${detail}` : 'the file could not be saved'
}

export function createSessionHost(): SessionHost {
  let active: ActiveSession | null = null
  return {
    begin(family, wcId) {
      active = { family, wcId }
    },
    current: () => active,
    require(family) {
      if (!active) throw new Error('no session is open — call create_session first')
      if (active.family !== family) {
        throw new Error(
          `the active session is a ${familyLabel(active.family)} — call create_session with family "${family}" first`,
        )
      }
      return active.wcId
    },
    end() {
      active = null
    },
  }
}

export function contentTarget(
  host: SessionHost,
  resolveTarget: TargetResolver | undefined,
  family: SessionFamily,
): (document?: unknown, options?: { focus?: boolean }) => Promise<number> {
  return async (document, options) => {
    if (typeof document !== 'string' || !document) return host.require(family)
    if (!resolveTarget) {
      throw new Error(
        'this build cannot target an open document; use create_session and its own tab instead',
      )
    }
    return resolveTarget(document, family, options)
  }
}

export function createSessionTools(
  drivers: FamilyDriver[],
  host: SessionHost,
): McpToolDefinition[] {
  if (drivers.length === 0) return []
  const byFamily = new Map(drivers.map((d) => [d.family, d]))
  const families = drivers.map((d) => d.family) as [SessionFamily, ...SessionFamily[]]
  const listing = drivers.map((d) => `${d.family} (${familyLabel(d.family)})`).join(', ')

  return [
    {
      name: 'create_session',
      description:
        `Open a new empty file in a visible Neuprose tab and start an editing session; family picks the editor: ${listing}. ` +
        "Then add content with that family's tools (docs: insert_content / replace_blocks / apply_ops; slides: apply_slide_ops; sheets: apply_sheet_ops) and finish with save_session. " +
        'One session is active at a time — a new create_session replaces it. The user watches each step in the app.',
      inputSchema: {
        family: z.enum(families).describe('which editor to open'),
      },
      handler: async (args) => {
        const family = args.family as SessionFamily
        const driver = byFamily.get(family)
        if (!driver) throw new Error(`unknown family "${family}"`)
        const wcId = await driver.openBlankTab()
        host.begin(family, wcId)
        return {
          ok: true,
          family,
          sessionId: wcId,
          message: `A new empty ${familyLabel(family)} is open in Neuprose. Add content, then call save_session.`,
        }
      },
    },
    {
      name: 'save_session',
      description:
        'Save the active session to an absolute path and end it. A path with no extension gets the ' +
        "active family's file format appended (docx: .docx; xlsx: .xlsx; pptx: .pptx); a different " +
        'extension is refused. Refuses to replace an existing file unless overwrite is true. This is ' +
        'the output step.',
      inputSchema: {
        path: z.string().describe('absolute output path for the file'),
        overwrite: z
          .boolean()
          .optional()
          .describe('allow replacing an existing file at `path`; default false'),
      },
      handler: async (args) => {
        const session = host.current()
        if (!session) throw new Error('no session is open — call create_session first')
        const driver = byFamily.get(session.family)
        if (!driver) throw new Error(`no driver for the active "${session.family}" session`)
        const requested = String(args.path ?? '')
        if (!isAbsolute(requested)) throw new Error('path must be absolute')
        const filePath = withSaveExtension(session.family, requested)
        const result = await driver.save(session.wcId, filePath, args.overwrite === true)

        const failure = saveFailure(result)
        if (failure) throw new Error(failure)
        host.end()

        const detail =
          result && typeof result === 'object' ? (result as Record<string, unknown>) : { result }
        return { ok: true, ...detail }
      },
    },
  ]
}
