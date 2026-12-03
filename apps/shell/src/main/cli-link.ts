import { mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { join } from 'node:path'
import { app } from 'electron'
import { installCliLink } from '@neuprose/cli/install'
import { writeAppSetting } from './app-settings'

const SETTING_KEY = 'cliLink'

interface CliLinkRecord {
  version: string
  status: string
  location?: string
}

export function installCliLinkBestEffort(settingsPath: string): void {
  if (!app.isPackaged) return
  try {
    if (isEphemeralInstall(process.resourcesPath, process.env)) {

      console.log('[neuprose] cli link skipped: app runs from a temporary mount')
      return
    }
    const dir = join(process.resourcesPath, 'cli')
    writeLauncherFile(launcherFilePath(process.env), dir)
    if (process.platform === 'win32') return
    const version = app.getVersion()
    const launcher = join(dir, 'neuprose')
    const outcome = installCliLink({ launcher })
    console.log(
      `[neuprose] cli link: ${outcome.status}${outcome.location ? ` (${outcome.location})` : ''}` +
        (outcome.pathHint ? `; not on PATH, add it with: ${outcome.pathHint}` : ''),
    )
    const record: CliLinkRecord = { version, status: outcome.status }
    if (outcome.location) record.location = outcome.location
    writeAppSetting(settingsPath, SETTING_KEY, record)
  } catch (err) {
    console.warn('[neuprose] cli link failed:', err instanceof Error ? err.message : err)
  }
}

export function isEphemeralInstall(resourcesPath: string, env: NodeJS.ProcessEnv): boolean {
  if (env.APPIMAGE) return true
  return /^\/Volumes\//.test(resourcesPath) || /\/\.mount_[^/]+\//.test(resourcesPath)
}

export function launcherFilePath(env: NodeJS.ProcessEnv): string {
  return join(env.NEUPROSE_AUTH_DIR || join(homedir(), '.neuprose'), 'launcher')
}

export function writeLauncherFile(file: string, launcherDir: string): boolean {
  const content = `${launcherDir}\n`
  try {
    if (readFileSync(file, 'utf-8') === content) return false
  } catch {}
  mkdirSync(join(file, '..'), { recursive: true })
  writeFileSync(file, content, 'utf-8')
  return true
}
