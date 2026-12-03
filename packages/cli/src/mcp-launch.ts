export interface McpLaunch {
  command: string
  args: string[]
  env?: Record<string, string>
}

export const COMPACT_SCHEMAS_ENV = 'NEUPROSE_MCP_COMPACT_SCHEMAS'

export function withCompactSchemas(launch: McpLaunch): McpLaunch {
  return { ...launch, env: { ...launch.env, [COMPACT_SCHEMAS_ENV]: '1' } }
}

const isWindowsPath = (p: string) => p.includes('\\')

export function mcpLaunch(
  cli: {
    status: string
    launcherDir: string
    pathHint?: string
  },
  opts: { compactSchemas?: boolean } = {},
): McpLaunch {
  const dir = cli.launcherDir
  if (isWindowsPath(dir)) return compact(windowsAppLaunch(dir), opts)
  const onPath = cli.status === 'present' && !cli.pathHint
  return compact({ command: onPath ? 'neuprose' : `${dir}/neuprose`, args: ['mcp'] }, opts)
}

function compact(launch: McpLaunch, opts: { compactSchemas?: boolean }): McpLaunch {
  return opts.compactSchemas ? withCompactSchemas(launch) : launch
}

function windowsAppLaunch(dir: string): McpLaunch {
  return {
    command: `${dir}\\..\\..\\Neuprose.exe`,
    args: [`${dir}\\neuprose.cjs`, 'mcp'],
    env: { ELECTRON_RUN_AS_NODE: '1' },
  }
}

export interface LauncherLaunchOptions {
  platform?: string

  exists?: (path: string) => boolean

  compactSchemas?: boolean
}

export function mcpLaunchFromLauncher(
  launcher: string,
  opts: LauncherLaunchOptions = {},
): McpLaunch {
  const win = isWindowsPath(launcher) || opts.platform === 'win32'
  if (!win) return compact({ command: launcher, args: ['mcp'] }, opts)
  const sep = isWindowsPath(launcher) ? '\\' : '/'
  const dir = launcher.slice(0, Math.max(launcher.lastIndexOf('\\'), launcher.lastIndexOf('/')))
  const exists = opts.exists ?? (() => false)
  if (exists(`${dir}${sep}..${sep}..${sep}Neuprose.exe`))
    return compact(windowsAppLaunch(dir), opts)
  const bundle = exists(`${dir}${sep}neuprose.cjs`)
    ? `${dir}${sep}neuprose.cjs`
    : `${dir}${sep}..${sep}dist${sep}neuprose.cjs`
  return compact({ command: 'node', args: [bundle, 'mcp'] }, opts)
}
