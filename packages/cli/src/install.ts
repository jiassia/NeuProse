import { spawnSync } from 'node:child_process'
import {
  accessSync,
  constants,
  existsSync,
  lstatSync,
  mkdirSync,
  readlinkSync,
  realpathSync,
  symlinkSync,
  unlinkSync,
} from 'node:fs'
import { basename, dirname, isAbsolute, join, resolve, win32 } from 'node:path'

export interface InstallOptions {

  launcher: string
  platform?: NodeJS.Platform

  candidateDirs?: string[]
  env?: NodeJS.ProcessEnv

  runPowerShell?: (script: string) => { ok: boolean; stdout: string }
}

export type InstallStatus =
  'linked' | 'present' | 'missing' | 'unwritable' | 'occupied' | 'unsupported'

export interface InstallOutcome {
  status: InstallStatus

  location?: string

  manual?: string

  pathHint?: string
}

export function defaultCandidateDirs(
  platform: NodeJS.Platform,
  env: NodeJS.ProcessEnv = process.env,
  exists: (path: string) => boolean = existsSync,
): string[] {
  if (platform !== 'darwin' && platform !== 'linux') return []
  const brew = new Set(homebrewBinDirs(platform, env, exists))
  return ['/usr/local/bin', ...userBinDirs(env)].filter((d) => !brew.has(d))
}

const HOMEBREW_ROOTS: Record<string, string[]> = {
  darwin: ['/opt/homebrew', '/usr/local'],
  linux: ['/home/linuxbrew/.linuxbrew'],
}

export function homebrewBinDirs(
  platform: NodeJS.Platform,
  env: NodeJS.ProcessEnv,
  exists: (path: string) => boolean = existsSync,
): string[] {
  const roots = new Set<string>()
  const fromEnv = env.HOMEBREW_PREFIX?.replace(/\/+$/, '')
  if (fromEnv && isAbsolute(fromEnv)) roots.add(fromEnv)
  for (const root of HOMEBREW_ROOTS[platform] ?? []) {
    if (exists(join(root, 'bin', 'brew'))) roots.add(root)
  }
  return [...roots].map((r) => join(r, 'bin'))
}

export function userBinDirs(env: NodeJS.ProcessEnv): string[] {
  const dirs: string[] = []
  if (env.XDG_BIN_HOME && isAbsolute(env.XDG_BIN_HOME)) dirs.push(env.XDG_BIN_HOME)
  if (env.HOME) dirs.push(join(env.HOME, '.local', 'bin'))
  return [...new Set(dirs)]
}

export function pathHint(dir: string, env: NodeJS.ProcessEnv): string | undefined {
  const entries = (env.PATH ?? '').split(':').map((p) => p.replace(/\/+$/, ''))
  if (entries.includes(dir.replace(/\/+$/, ''))) return undefined
  const home = env.HOME?.replace(/\/+$/, '')
  const shown = home && dir.startsWith(home + '/') ? '$HOME' + dir.slice(home.length) : dir
  return `export PATH="${shown}:$PATH"`
}

export function installCliLink(opts: InstallOptions): InstallOutcome {
  const platform = opts.platform ?? process.platform
  if (platform === 'win32') return installWindowsPath(opts)
  if (platform !== 'darwin' && platform !== 'linux') return { status: 'unsupported' }
  const env = opts.env ?? process.env
  const dirs = opts.candidateDirs ?? defaultCandidateDirs(platform, env)
  const userDirs = new Set(userBinDirs(env))
  const manual = manualCommand(opts.launcher)
  let occupied: string | undefined
  for (const dir of dirs) {
    const link = join(dir, 'neuprose')
    const state = linkState(link, opts.launcher)
    if (state === 'ours' && readlinkSync(link) === opts.launcher) {
      return withPathHint({ status: 'present', location: link }, dir, userDirs, env)
    }
    if (state === 'file' || state === 'foreign') {

      occupied = link
      continue
    }
    if (userDirs.has(dir) && !existsSync(dir)) {
      try {
        mkdirSync(dir, { recursive: true })
      } catch {
        continue
      }
    }
    if (!writable(dir)) continue
    try {

      if (state !== 'missing') unlinkSync(link)
      symlinkSync(opts.launcher, link)
      return withPathHint({ status: 'linked', location: link }, dir, userDirs, env)
    } catch {
      continue
    }
  }
  if (occupied) return { status: 'occupied', location: occupied, manual }
  return { status: 'unwritable', location: join(dirs[0] ?? '/usr/local/bin', 'neuprose'), manual }
}

export function inspectCliLink(opts: InstallOptions): InstallOutcome {
  const platform = opts.platform ?? process.platform
  if (platform === 'win32') return inspectWindowsPath(opts)
  if (platform !== 'darwin' && platform !== 'linux') return { status: 'unsupported' }
  const env = opts.env ?? process.env
  const dirs = opts.candidateDirs ?? defaultCandidateDirs(platform, env)
  const userDirs = new Set(userBinDirs(env))
  const manual = manualCommand(opts.launcher)
  let occupied: string | undefined

  for (const dir of dirs) {
    const link = join(dir, 'neuprose')
    const state = linkState(link, opts.launcher)
    if (state === 'ours' && readlinkSync(link) === opts.launcher) {
      return withPathHint({ status: 'present', location: link }, dir, userDirs, env)
    }
    if (state === 'file' || state === 'foreign') {
      occupied ??= link
      continue
    }
    if (writable(dir) || (userDirs.has(dir) && creatable(dir))) {
      return withPathHint({ status: 'missing', location: link, manual }, dir, userDirs, env)
    }
  }
  if (occupied) return { status: 'occupied', location: occupied, manual }
  return { status: 'unwritable', location: join(dirs[0] ?? '/usr/local/bin', 'neuprose'), manual }
}

function manualCommand(launcher: string): string {
  return `sudo mkdir -p /usr/local/bin && sudo ln -sf "${launcher}" /usr/local/bin/neuprose`
}

function linkState(
  path: string,
  launcher: string,
): 'missing' | 'ours' | 'dangling' | 'file' | 'foreign' {
  try {
    const st = lstatSync(path)
    if (!st.isSymbolicLink()) return 'file'
    const target = readlinkSync(path)
    if (target === launcher) return 'ours'
    const resolved = isAbsolute(target) ? target : resolve(dirname(path), target)
    if (!existsSync(resolved)) return 'dangling'
    return isOurLauncher(resolved, launcher) ? 'ours' : 'foreign'
  } catch {
    return 'missing'
  }
}

export function isOurLauncher(target: string, launcher: string): boolean {
  let real: string
  try {
    real = realpathSync(target)
  } catch {
    return false
  }
  try {
    if (real === realpathSync(launcher)) return true
  } catch {}
  if (basename(real) !== 'neuprose') return false
  const dir = dirname(real)
  return existsSync(join(dir, 'neuprose.cjs')) || existsSync(join(dir, 'neuprose.cmd'))
}

function writable(dir: string): boolean {
  try {
    accessSync(dir, constants.W_OK)
    return true
  } catch {
    return false
  }
}

function creatable(dir: string): boolean {
  let probe = dir
  while (!existsSync(probe)) {
    const parent = dirname(probe)
    if (parent === probe) return false
    probe = parent
  }
  return writable(probe)
}

function withPathHint(
  outcome: InstallOutcome,
  dir: string,
  userDirs: Set<string>,
  env: NodeJS.ProcessEnv,
): InstallOutcome {
  const hint = userDirs.has(dir) ? pathHint(dir, env) : undefined
  return hint ? { ...outcome, pathHint: hint } : outcome
}

const WIN_PATH_READ =
  "$key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Environment', $true); " +
  "$p = [string]$key.GetValue('Path', '', 'DoNotExpandEnvironmentNames'); "

const WIN_BROADCAST =
  'try { ' +
  'Add-Type -Namespace NeuprosePath -Name Native -MemberDefinition \'[DllImport("user32.dll", SetLastError=true, CharSet=CharSet.Auto)] public static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint Msg, UIntPtr wParam, string lParam, uint fuFlags, uint uTimeout, out UIntPtr lpdwResult);\'; ' +
  '$r = [UIntPtr]::Zero; ' +
  "[void][NeuprosePath.Native]::SendMessageTimeout([IntPtr]0xffff, 0x1A, [UIntPtr]::Zero, 'Environment', 2, 5000, [ref]$r) " +
  '} catch {}; '

function psQuote(text: string): string {
  return `'${text.replace(/'/g, "''")}'`
}

function installWindowsPath(opts: InstallOptions): InstallOutcome {
  const dir = win32.dirname(opts.launcher)
  const manual = `[Environment]::SetEnvironmentVariable('Path', [Environment]::GetEnvironmentVariable('Path','User') + ';${dir}', 'User')`
  const script =
    `$dir = ${psQuote(dir)}; ` +
    WIN_PATH_READ +
    "if (($p -split ';') -contains $dir) { 'present'; exit 0 }; " +
    "$next = (@($p, $dir) | Where-Object { $_ }) -join ';'; " +
    "$key.SetValue('Path', $next, [Microsoft.Win32.RegistryValueKind]::ExpandString); " +
    WIN_BROADCAST +
    "'linked'"
  const run = opts.runPowerShell ?? runPowerShell
  const r = run(script)
  if (!r.ok) return { status: 'unwritable', location: dir, manual }
  return { status: r.stdout.trim() === 'present' ? 'present' : 'linked', location: dir }
}

function inspectWindowsPath(opts: InstallOptions): InstallOutcome {
  const dir = win32.dirname(opts.launcher)
  const manual = `[Environment]::SetEnvironmentVariable('Path', [Environment]::GetEnvironmentVariable('Path','User') + ';${dir}', 'User')`
  const script =
    `$dir = ${psQuote(dir)}; ` +
    "$key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Environment'); " +
    "$p = [string]$key.GetValue('Path', '', 'DoNotExpandEnvironmentNames'); " +
    "if (($p -split ';') -contains $dir) { 'present' } else { 'missing' }"
  const run = opts.runPowerShell ?? runPowerShell
  const r = run(script)
  if (!r.ok) return { status: 'unwritable', location: dir, manual }
  return { status: r.stdout.trim() === 'present' ? 'present' : 'missing', location: dir, manual }
}

function runPowerShell(script: string): { ok: boolean; stdout: string } {
  const r = spawnSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', script], {
    encoding: 'utf-8',
    windowsHide: true,
    timeout: 15_000,
  })
  return { ok: r.status === 0, stdout: r.stdout ?? '' }
}
