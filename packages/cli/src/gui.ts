import { existsSync, readFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { join } from 'node:path'
import { realizedPath } from './fs'
import { CliError, EXIT } from './result'

export function neuproseUserDataDir(env: NodeJS.ProcessEnv): string {
  const overrideUserData = env.NEUPROSE_USER_DATA
  if (overrideUserData) return overrideUserData

  const home = env.HOME || homedir()
  const base =
    process.platform === 'darwin'
      ? join(home, 'Library', 'Application Support')
      : process.platform === 'win32'
        ? env.APPDATA || join(home, 'AppData', 'Roaming')
        : env.XDG_CONFIG_HOME || join(home, '.config')
  return join(base, 'Neuprose')
}

export function neuproseUserDataDirs(env: NodeJS.ProcessEnv): string[] {
  const overrideUserData = env.NEUPROSE_USER_DATA
  if (overrideUserData) return [overrideUserData]
  const packaged = neuproseUserDataDir(env)
  return [packaged, `${packaged}-Dev`, `${packaged} Dev`]
}

export interface GuiOpenDocuments {
  pid: number
  paths: string[]
}

export function guiOpenDocuments(
  env: NodeJS.ProcessEnv,
  dirs = neuproseUserDataDirs(env),
): GuiOpenDocuments[] {
  const live: GuiOpenDocuments[] = []
  for (const dir of dirs) {
    const path = join(dir, 'open-documents.json')
    if (!existsSync(path)) continue
    try {
      const raw = JSON.parse(readFileSync(path, 'utf8')) as Partial<GuiOpenDocuments>
      if (typeof raw.pid !== 'number' || !Array.isArray(raw.paths)) continue
      if (!processAlive(raw.pid)) continue
      live.push({
        pid: raw.pid,
        paths: raw.paths.filter((p): p is string => typeof p === 'string'),
      })
    } catch {
      continue
    }
  }
  return live
}

function processAlive(pid: number): boolean {
  try {
    process.kill(pid, 0)
    return true
  } catch (err) {
    return (err as NodeJS.ErrnoException).code === 'EPERM'
  }
}

export function assertNotOpenInGui(abs: string, env: NodeJS.ProcessEnv): void {
  const target = realizedPath(abs)
  for (const open of guiOpenDocuments(env)) {
    if (!open.paths.some((p) => realizedPath(p) === target)) continue
    throw new CliError(
      EXIT.file,
      `Neuprose has this file open: ${abs}`,
      { gui_pid: open.pid },
      {
        reason: 'file_open_in_gui',
        suggestion:
          'close the tab in Neuprose first, or pass --force to write anyway (the editor may overwrite your change on its next save)',
      },
    )
  }
}
