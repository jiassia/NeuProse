import { existsSync, lstatSync, mkdirSync, readFileSync, readlinkSync } from 'node:fs'
import { basename, dirname, isAbsolute, join } from 'node:path'
import { agentConfigDir, type AgentId } from './agent-skills'
import { realizedPath, writeOutput } from './fs'
import { withCompactSchemas, type McpLaunch } from './mcp-launch'

export const MCP_SERVER_NAME = 'neuprose'

export type McpEntryStatus =

  | 'absent'

  | 'registered'

  | 'stale'

  | 'occupied'

  | 'manual'

export interface McpEntryState {
  status: McpEntryStatus

  command: string | null

  compactSchemas?: boolean
}

interface JsonShape {
  kind: 'json'

  key: string
  entry: (launch: McpLaunch) => Record<string, unknown>

  launchOf: (entry: unknown) => { command: string | null; args: string[] }
}

interface TomlShape {
  kind: 'toml'
}

interface YamlShape {
  kind: 'yaml-cordis'
}

interface McpAgentDef {
  id: AgentId

  file: (configDir: string, home: string, explicit: boolean) => string
  shape: JsonShape | TomlShape | YamlShape
}

const strings = (v: unknown): string[] =>
  Array.isArray(v) ? v.filter((x): x is string => typeof x === 'string') : []

const plainLaunch: JsonShape['launchOf'] = (entry) =>
  isRecord(entry)
    ? {
        command: typeof entry.command === 'string' ? entry.command : null,
        args: strings(entry.args),
      }
    : { command: null, args: [] }

const withEnv = (launch: McpLaunch) => (launch.env ? { env: launch.env } : {})

const stdioEntry: JsonShape = {
  kind: 'json',
  key: 'mcpServers',
  entry: (l) => ({ type: 'stdio', command: l.command, args: l.args, ...withEnv(l) }),
  launchOf: plainLaunch,
}

const bareEntry: JsonShape = {
  kind: 'json',
  key: 'mcpServers',
  entry: (l) => ({ command: l.command, args: l.args, ...withEnv(l) }),
  launchOf: plainLaunch,
}

const MCP_AGENTS: readonly McpAgentDef[] = [
  {
    id: 'claude-code',

    file: (dir, home, explicit) => join(explicit ? dir : home, '.claude.json'),
    shape: stdioEntry,
  },
  { id: 'codex', file: (dir) => join(dir, 'config.toml'), shape: { kind: 'toml' } },
  { id: 'cursor', file: (dir) => join(dir, 'mcp.json'), shape: stdioEntry },
  { id: 'gemini', file: (dir) => join(dir, 'settings.json'), shape: bareEntry },
  {
    id: 'copilot',
    file: (dir) => join(dir, 'mcp-config.json'),
    shape: {
      kind: 'json',
      key: 'mcpServers',
      entry: (l) => ({
        type: 'local',
        command: l.command,
        args: l.args,
        ...withEnv(l),
        tools: ['*'],
      }),
      launchOf: plainLaunch,
    },
  },
  {
    id: 'opencode',
    file: (dir) => join(dir, 'opencode.json'),
    shape: {
      kind: 'json',
      key: 'mcp',
      entry: (l) => ({
        type: 'local',
        command: [l.command, ...l.args],
        enabled: true,
        ...(l.env ? { environment: l.env } : {}),
      }),
      launchOf: (entry) => {
        const words = isRecord(entry) ? strings(entry.command) : []
        return { command: words[0] ?? null, args: words.slice(1) }
      },
    },
  },
  { id: 'windsurf', file: (dir) => join(dir, 'mcp_config.json'), shape: bareEntry },
  {
    id: 'dsh',

    file: (dir) => join(dir, 'cordis.patch.yml'),
    shape: { kind: 'yaml-cordis' },
  },
]

export function mcpAgentIds(): AgentId[] {
  return MCP_AGENTS.map((a) => a.id)
}

export interface McpConfigOptions {
  env?: NodeJS.ProcessEnv
  home?: string

  dir?: string
}

export function mcpConfigFile(id: AgentId, opts: McpConfigOptions = {}): string | null {
  const def = MCP_AGENTS.find((a) => a.id === id)
  if (!def) return null
  const env = opts.env ?? process.env
  const home = opts.home ?? homeOf(env)
  const dir = opts.dir ?? agentConfigDir(id, env, home)
  if (!dir) return null
  const explicit = opts.dir !== undefined || (id === 'claude-code' && !!env.CLAUDE_CONFIG_DIR)
  return def.file(dir, home, explicit)
}

function homeOf(env: NodeJS.ProcessEnv): string {
  return env.NEUPROSE_HOME || env.HOME || env.USERPROFILE || ''
}

export function mcpSnippet(id: AgentId, launch: McpLaunch): string {
  const def = MCP_AGENTS.find((a) => a.id === id)!
  if (def.shape.kind === 'toml') return tomlTable(launch)
  if (def.shape.kind === 'yaml-cordis') return cordisSnippet(launch)
  return JSON.stringify(
    { [def.shape.key]: { [MCP_SERVER_NAME]: def.shape.entry(launch) } },
    null,
    2,
  )
}

export function readMcpEntry(id: AgentId, file: string, launch: McpLaunch): McpEntryState {
  const def = MCP_AGENTS.find((a) => a.id === id)!
  if (!existsSync(file)) {
    return def.shape.kind === 'json' && existsSync(jsoncTwin(file))
      ? { status: 'manual', command: null }
      : { status: 'absent', command: null }
  }
  const text = readFileSync(file, 'utf-8')
  if (def.shape.kind === 'toml') return tomlState(text, launch)
  if (def.shape.kind === 'yaml-cordis') return cordisState(text, launch)
  if (!text.trim()) return { status: 'absent', command: null }
  const doc = parseJsonObject(text)
  if (!doc) return { status: 'manual', command: null }
  const map = doc[def.shape.key]
  if (map === undefined) return { status: 'absent', command: null }
  if (!isRecord(map)) return { status: 'manual', command: null }
  const entry = map[MCP_SERVER_NAME]
  if (entry === undefined) return { status: 'absent', command: null }
  const { command, args } = def.shape.launchOf(entry)

  for (const [compactSchemas, candidate] of [
    [false, launch],
    [true, withCompactSchemas(launch)],
  ] as const) {
    if (JSON.stringify(entry) === JSON.stringify(def.shape.entry(candidate))) {
      return compactSchemas
        ? { status: 'registered', command, compactSchemas: true }
        : { status: 'registered', command }
    }
  }
  return { status: isNeuproseLauncher(command, args) ? 'stale' : 'occupied', command }
}

export function writeMcpEntry(id: AgentId, file: string, launch: McpLaunch): void {
  const def = MCP_AGENTS.find((a) => a.id === id)!
  const text = existsSync(file) ? readFileSync(file, 'utf-8') : ''
  if (def.shape.kind === 'toml') {
    const stripped = removeTomlTable(text)
    const body = stripped.length && !stripped.endsWith('\n') ? `${stripped}\n` : stripped
    save(file, `${body}${body.trim().length ? '\n' : ''}${tomlTable(launch)}`)
    return
  }
  if (def.shape.kind === 'yaml-cordis') {
    save(file, cordisUpsert(text, launch))
    return
  }
  const doc = text.trim() ? parseJsonObject(text) : {}
  if (!doc) throw new Error(`${file} is not a JSON object`)
  const map = isRecord(doc[def.shape.key]) ? (doc[def.shape.key] as Record<string, unknown>) : {}
  doc[def.shape.key] = { ...map, [MCP_SERVER_NAME]: def.shape.entry(launch) }
  save(file, `${JSON.stringify(doc, null, 2)}\n`)
}

export function removeMcpEntry(id: AgentId, file: string): boolean {
  const def = MCP_AGENTS.find((a) => a.id === id)!
  if (!existsSync(file)) return false
  const text = readFileSync(file, 'utf-8')
  if (def.shape.kind === 'toml') {
    const next = removeTomlTable(text)
    if (next === text) return false
    save(file, next)
    return true
  }
  if (def.shape.kind === 'yaml-cordis') {
    const next = cordisRemove(text)
    if (next === text) return false
    save(file, next)
    return true
  }
  if (!text.trim()) return false
  const doc = parseJsonObject(text)
  if (!doc) throw new Error(`${file} is not a JSON object`)
  const map = doc[def.shape.key]
  if (!isRecord(map) || !(MCP_SERVER_NAME in map)) return false
  const { [MCP_SERVER_NAME]: _dropped, ...rest } = map
  doc[def.shape.key] = rest
  save(file, `${JSON.stringify(doc, null, 2)}\n`)
  return true
}

function yamlIndent(line: string): number {
  const trimmed = line.trimStart()
  return line.length - trimmed.length === 0 ? 0 : Math.floor((line.length - trimmed.length) / 2)
}

function yamlScalar(value: string): string {
  return `'${value.replace(/'/g, "''")}'`
}

function yamlPath(value: string): string {
  return value.replace(/\\/g, '/')
}

function cordisBlockRanges(lines: string[]): Array<[number, number]> {
  const starts: number[] = []
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]!
    if (line.trim() === '' || line.trim().startsWith('#')) continue
    if (yamlIndent(line) === 0 && line.trimStart().startsWith('- ')) starts.push(i)
  }
  return starts.map((start, k) => {
    const limit = k + 1 < starts.length ? starts[k + 1]! : lines.length
    let end = limit
    while (end > start) {
      const last = lines[end - 1]!.trim()
      if (last !== '' && !last.startsWith('#')) break
      end--
    }
    return [start, end] as [number, number]
  })
}

function cordisIsEmptyFlowSequence(lines: string[]): boolean {
  const content = lines.filter((line) => line.trim() !== '' && !line.trim().startsWith('#'))
  return content.length === 1 && content[0]!.trim() === '[]'
}

function cordisIsSequence(lines: string[]): boolean {
  if (cordisIsEmptyFlowSequence(lines)) return true
  for (const line of lines) {
    if (line.trim() === '' || line.trim().startsWith('#')) continue
    return yamlIndent(line) === 0 && line.trimStart().startsWith('- ')
  }
  return true
}

function cordisBlockInfo(block: string[]): { id: string | null; serverName: string | null } {
  let id: string | null = null
  let serverName: string | null = null
  for (const line of block) {
    const idMatch = /^\s*-?\s*id:\s*(.+)$/.exec(line)
    if (idMatch && id === null) id = idMatch[1]!.trim().replace(/^['"]|['"]$/g, '')
    const nameMatch = /^\s*serverName:\s*(.+)$/.exec(line)
    if (nameMatch && serverName === null)
      serverName = nameMatch[1]!.trim().replace(/^['"]|['"]$/g, '')
  }
  return { id, serverName }
}

function isNeuproseCordisBlock(block: string[]): boolean {
  const { id, serverName } = cordisBlockInfo(block)
  return id === 'mcp-neuprose' || serverName === MCP_SERVER_NAME
}

function cordisOwnRange(lines: string[]): [number, number] | null {
  for (const [start, end] of cordisBlockRanges(lines)) {
    if (isNeuproseCordisBlock(lines.slice(start, end))) return [start, end]
  }
  return null
}

function cordisLaunchOf(block: string[]): { command: string | null; args: string[] } {
  const commandLine = block.find((l) => /^\s*command:\s*/.test(l))
  const command = commandLine
    ? commandLine
        .replace(/^\s*command:\s*/, '')
        .trim()
        .replace(/^['"]|['"]$/g, '')
    : null
  const argsLine = block.find((l) => /^\s*args:\s*/.test(l))
  const args: string[] = []
  if (argsLine) {
    const raw = argsLine.replace(/^\s*args:\s*/, '').trim()
    const inner = raw.startsWith('[') && raw.endsWith(']') ? raw.slice(1, -1) : ''
    for (const part of inner.split(',')) {
      const value = part.trim().replace(/^['"]|['"]$/g, '')
      if (value) args.push(value)
    }
  }
  return { command, args }
}

function cordisState(text: string, launch: McpLaunch): McpEntryState {
  const lines = text.split('\n')
  if (!cordisIsSequence(lines)) return { status: 'manual', command: null }
  const own = cordisOwnRange(lines)
  if (!own) return { status: 'absent', command: null }
  const block = lines.slice(own[0], own[1])
  const { command, args } = cordisLaunchOf(block)

  const written = block.join('\n').trim()
  const entryText = (l: McpLaunch) => cordisEntryLines(l).join('\n').trim()
  if (written === entryText(launch)) return { status: 'registered', command }

  if (written === entryText(withCompactSchemas(launch)))
    return { status: 'registered', command, compactSchemas: true }

  return { status: isNeuproseLauncher(command, args) ? 'stale' : 'occupied', command }
}

function cordisEntryLines(launch: McpLaunch): string[] {
  const command = yamlPath(launch.command)
  const args = launch.args.map((a) => yamlScalar(yamlPath(a))).join(', ')
  const env = Object.entries(launch.env ?? {})
  return [
    '- insert:',
    '  - id: mcp-neuprose',
    "    name: '@deepseek-ai/dsh-mcp-client'",
    '    config:',
    '      serverName: neuprose',
    '      transport: stdio',
    `      command: ${command}`,
    `      args: [${args}]`,

    ...(env.length ? ['      env:', ...env.map(([k, v]) => `        ${k}: ${yamlScalar(v)}`)] : []),
    '      toolCallTimeoutMs: 180000',
    '      failOnStartupError: false',
  ]
}

function cordisSnippet(launch: McpLaunch): string {
  return cordisEntryLines(launch).join('\n')
}

function cordisUpsert(text: string, launch: McpLaunch): string {
  const lines = text.split('\n')
  if (!cordisIsSequence(lines)) return text
  const ours = cordisEntryLines(launch)
  const own = cordisOwnRange(lines)
  if (!own) {

    if (cordisIsEmptyFlowSequence(lines)) {
      const comments = lines.filter((line) => line.trim().startsWith('#'))
      return [...comments, ...ours].join('\n') + '\n'
    }
    const head = text.length === 0 || text.endsWith('\n') ? text : `${text}\n`
    return `${head}${ours.join('\n')}\n`
  }
  return [...lines.slice(0, own[0]), ...ours, ...lines.slice(own[1])].join('\n')
}

function cordisRemove(text: string): string {
  const lines = text.split('\n')
  if (!cordisIsSequence(lines)) return text
  const own = cordisOwnRange(lines)
  if (!own) return text
  return [...lines.slice(0, own[0]), ...lines.slice(own[1])].join('\n')
}

const LAUNCHER_NAMES = new Set(['neuprose', 'neuprose.cmd', 'neuprose.exe'])

export function isNeuproseLauncher(command: string | null, args: string[] = []): boolean {
  if (command && LAUNCHER_NAMES.has(fileName(command))) return true
  return args.some((a) => fileName(a) === 'neuprose.cjs')
}

function fileName(p: string): string {
  return p.slice(Math.max(p.lastIndexOf('/'), p.lastIndexOf('\\')) + 1).toLowerCase()
}

function save(file: string, content: string): void {
  const real = followLinks(file)
  mkdirSync(dirname(real), { recursive: true })
  writeOutput(real, content)
}

function followLinks(file: string): string {
  let cur = join(realizedPath(dirname(file)), basename(file))
  for (let i = 0; i < 32; i++) {
    let target: string
    try {
      if (!lstatSync(cur).isSymbolicLink()) return cur
      target = readlinkSync(cur)
    } catch {
      return cur
    }
    const next = isAbsolute(target) ? target : join(dirname(cur), target)
    cur = join(realizedPath(dirname(next)), basename(next))
  }
  return cur
}

function jsoncTwin(file: string): string {
  return file.replace(/\.json$/, '.jsonc')
}

function parseJsonObject(text: string): Record<string, unknown> | null {
  try {
    const raw: unknown = JSON.parse(text)
    return isRecord(raw) ? raw : null
  } catch {
    return null
  }
}

function isRecord(v: unknown): v is Record<string, unknown> {
  return !!v && typeof v === 'object' && !Array.isArray(v)
}

const TOML_HEADER =
  /^\s*\[\s*mcp_servers\s*\.\s*(?:"neuprose"|'neuprose'|neuprose)\s*(\.[^\]]*)?\]/

function tomlTable(launch: McpLaunch): string {
  const head = `[mcp_servers.${MCP_SERVER_NAME}]\ncommand = ${JSON.stringify(launch.command)}\nargs = ${JSON.stringify(launch.args)}\n`
  const env = Object.entries(launch.env ?? {})
  if (!env.length) return head
  const body = env.map(([k, v]) => `${k} = ${JSON.stringify(v)}`).join('\n')
  return `${head}\n[mcp_servers.${MCP_SERVER_NAME}.env]\n${body}\n`
}

function tomlTableLines(lines: string[]): Array<[number, number]> {
  const out: Array<[number, number]> = []
  for (let i = 0; i < lines.length; i++) {
    if (!TOML_HEADER.test(lines[i]!)) continue
    let end = i + 1
    while (end < lines.length && !/^\s*\[/.test(lines[end]!)) end++
    out.push([i, end])
    i = end - 1
  }
  return out
}

const meaningful = (lines: string[]) =>
  lines.map((l) => l.trim()).filter((l) => l && !l.startsWith('#'))

function tomlState(text: string, launch: McpLaunch): McpEntryState {
  const lines = text.split('\n')
  const ranges = tomlTableLines(lines)
  if (!ranges.length) return { status: 'absent', command: null }
  const own = ranges.find(([start]) => !TOML_HEADER.exec(lines[start]!)?.[1])
  const block = own ? lines.slice(own[0], own[1]) : []
  const command = tomlString(block, 'command')
  const written = ranges.flatMap(([s, e]) => meaningful(lines.slice(s, e))).join('\n')
  const tableText = (l: McpLaunch) => meaningful(tomlTable(l).split('\n')).join('\n')

  if (written === tableText(launch)) return { status: 'registered', command }
  if (written === tableText(withCompactSchemas(launch)))
    return { status: 'registered', command, compactSchemas: true }
  const args = tomlStrings(block, 'args')
  return { status: isNeuproseLauncher(command, args) ? 'stale' : 'occupied', command }
}

function tomlValue(block: string[], key: string): string | null {
  const line = block.find((l) => new RegExp(`^\\s*${key}\\s*=`).test(l))
  return line ? line.replace(new RegExp(`^\\s*${key}\\s*=\\s*`), '').trim() : null
}

function tomlString(block: string[], key: string): string | null {
  const m = /^("(?:[^"\\]|\\.)*"|'[^']*')\s*(?:#.*)?$/.exec(tomlValue(block, key) ?? '')
  if (!m) return null
  const lit = m[1]!
  if (lit.startsWith("'")) return lit.slice(1, -1)
  try {
    return JSON.parse(lit) as string
  } catch {
    return null
  }
}

function tomlStrings(block: string[], key: string): string[] {
  const raw = tomlValue(block, key)
  if (!raw) return []
  try {
    return strings(JSON.parse(raw.replace(/,\s*\]$/, ']')))
  } catch {
    return []
  }
}

function removeTomlTable(text: string): string {
  const lines = text.split('\n')
  const ranges = tomlTableLines(lines)
  if (!ranges.length) return text
  const keep: string[] = []
  let i = 0
  for (const [start, end] of ranges) {
    keep.push(...lines.slice(i, start))
    i = end
  }
  keep.push(...lines.slice(i))
  return keep.join('\n').replace(/\n{3,}/g, '\n\n')
}
