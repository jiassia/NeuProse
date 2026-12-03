import { McpServerService, DEFAULT_MCP_PORT, type McpToolDefinition } from './mcp-server'
import { McpLogger } from './mcp-logger'
import type { CliRunner } from './cli-runner'
import { createDocumentTools, documentDriver, type DocsControl } from './tools/document-tools'
import { createPdfTools } from './tools/pdf-tools'
import { createSlidesTools, slidesDriver, type SlidesControl } from './tools/slides-tools'
import { createSheetsTools, sheetsDriver, type SheetsControl } from './tools/sheets-tools'
import {
  createSessionHost,
  createSessionTools,
  type FamilyDriver,
  type TargetResolver,
} from './tools/session-tools'
import { createOpenDocumentTools, type OpenDocumentsControl } from './tools/open-documents-tools'
import { createAgentTaskTools } from './tools/agent-task-tools'
import type { AgentTaskControl } from '@neuprose/cli/control-protocol'

export interface McpRuntimeDeps {

  agentControl?: AgentTaskControl

  version: string

  defaultSaveDir: () => string

  openPath: (filePath: string) => boolean

  docsControl?: DocsControl

  slidesControl?: SlidesControl

  sheetsControl?: SheetsControl

  cliRunner?: CliRunner

  openDocumentsControl?: OpenDocumentsControl

  resolveTarget?: TargetResolver

  logFilePath?: string
}

export interface McpSettings {
  enabled: boolean
  port: number

  background: boolean

  logging: boolean
}

export interface McpStatus {
  running: boolean
  enabled: boolean
  port: number
  background: boolean
  logging: boolean
  url: string | null

  capabilities: string[]
}

let deps: McpRuntimeDeps | null = null
let service: McpServerService | null = null
let logger: McpLogger | null = null
let currentSettings: McpSettings = {
  enabled: false,
  port: DEFAULT_MCP_PORT,
  background: false,
  logging: false,
}

export function configureMcpRuntime(runtimeDeps: McpRuntimeDeps): void {
  deps = runtimeDeps
  logger = runtimeDeps.logFilePath ? new McpLogger(runtimeDeps.logFilePath) : null
}

function mcpLogger(message: string): void {
  if (!currentSettings.logging) return
  logger?.append(message)
}

export function mcpLogFilePath(): string | null {
  return deps?.logFilePath ?? null
}

export function getMcpRecentLogs(): string[] {
  return logger?.recent() ?? []
}

export function clearMcpLogs(): void {
  logger?.clear()
}

export function revealMcpLogFile(): void {
  logger?.ensureFile()
}

function buildTools(): McpToolDefinition[] {
  if (!deps) throw new Error('MCP runtime not configured')

  const extraFormats = [
    ...(deps.slidesControl ? ['pptx'] : []),
    ...(deps.sheetsControl ? ['xlsx'] : []),
  ]

  const host = createSessionHost()
  const drivers: FamilyDriver[] = [
    ...(deps.docsControl ? [documentDriver(deps.docsControl)] : []),
    ...(deps.slidesControl ? [slidesDriver(deps.slidesControl)] : []),
    ...(deps.sheetsControl ? [sheetsDriver(deps.sheetsControl)] : []),
  ]
  const cli = deps.cliRunner
  return [
    ...createAgentTaskTools(deps.agentControl),

    ...createSessionTools(drivers, host),
    ...createDocumentTools(
      {
        version: deps.version,
        defaultSaveDir: deps.defaultSaveDir,

        background: currentSettings.background,

        openInTab: (filePath) => {
          if (!deps) return
          const opened = deps.openPath(filePath)
          if (!opened) throw new Error(`could not open ${filePath} in Neuprose`)
        },
        docs: deps.docsControl,
        extraFormats,
        ...(cli ? { cli } : {}),
        ...(deps.resolveTarget ? { resolveTarget: deps.resolveTarget } : {}),
      },
      host,
    ),
    ...createSlidesTools(
      {
        defaultSaveDir: deps.defaultSaveDir,
        background: currentSettings.background,
        slides: deps.slidesControl,
        ...(cli ? { cli } : {}),
        ...(deps.resolveTarget ? { resolveTarget: deps.resolveTarget } : {}),
      },
      host,
    ),
    ...createSheetsTools(
      {
        defaultSaveDir: deps.defaultSaveDir,
        background: currentSettings.background,
        sheets: deps.sheetsControl,
        ...(cli ? { cli } : {}),
        ...(deps.resolveTarget ? { resolveTarget: deps.resolveTarget } : {}),
      },
      host,
    ),

    ...createPdfTools(),

    ...createOpenDocumentTools({
      defaultSaveDir: deps.defaultSaveDir,
      ...(deps.openDocumentsControl ? { control: deps.openDocumentsControl } : {}),
    }),
  ]
}

function ensureService(): McpServerService {
  if (!deps) throw new Error('MCP runtime not configured')
  if (!service) {
    service = new McpServerService({
      port: currentSettings.port,

      toolsFactory: buildTools,
      logger: mcpLogger,
      version: deps.version,
    })
  }
  return service
}

export async function startMcpFromSettings(settings: McpSettings): Promise<void> {
  currentSettings = normalize(settings)
  if (!currentSettings.enabled) return
  await ensureService().start(currentSettings.port)
}

export async function applyMcpSettings(settings: McpSettings): Promise<McpStatus> {
  const next = normalize(settings)
  const wasRunning = service?.isRunning() ?? false

  const portChanged = next.port !== currentSettings.port
  const backgroundChanged = next.background !== currentSettings.background
  currentSettings = next

  if (!next.enabled) {
    await service?.stop()
    return mcpStatus()
  }

  if (!wasRunning) {
    await ensureService().start(next.port)
  } else if (portChanged || backgroundChanged) {
    await service?.stop()
    service = null
    await ensureService().start(next.port)
  }
  return mcpStatus()
}

export async function stopMcp(): Promise<void> {
  await service?.stop()
}

export function stopMcpSync(): void {
  service?.stopSync()
}

export function mcpStatus(): McpStatus {
  const running = service?.isRunning() ?? false
  return {
    running,
    enabled: currentSettings.enabled,
    port: currentSettings.port,
    background: currentSettings.background,
    logging: currentSettings.logging,
    url: running ? service!.getUrl() : null,
    capabilities: [
      ...(deps?.agentControl ? ['agent'] : []),
      'docs',
      ...(deps?.slidesControl ? ['slides'] : []),
      ...(deps?.sheetsControl ? ['sheets'] : []),

      'pdf',
    ],
  }
}

function normalize(settings: McpSettings): McpSettings {
  const port =
    Number.isInteger(settings.port) && settings.port > 0 && settings.port < 65536
      ? settings.port
      : DEFAULT_MCP_PORT
  return {
    enabled: settings.enabled === true,
    port,
    background: settings.background === true,
    logging: settings.logging === true,
  }
}
