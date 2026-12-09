import { appendFileSync, mkdirSync, renameSync, statSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { compareProductVersions, parseProductVersion, type ProductVersion } from '@neuprose/electron-utils/product-version'
import type { IpcMain, IpcMainInvokeEvent, WebContents } from 'electron'
import type { UpdateRelease, UpdateState, UpdaterStatus } from '../shared/app-updater'
import { LATEST_RELEASE_URL, RELEASES_URL } from '../shared/app-updater'
import { HOME_CHANNELS } from '../shared/home-api'
import { readAppSettings, writeAppSettings } from './app-settings'

/**
 * Prompted auto-update for the packaged Windows app, built on electron-updater.
 *
 * - Checks run 25 s after launch and every 6 h while "check automatically" is on. A check that finds a
 *   new version asks Home to show the update dialog (`promptSeq`), unless the user skipped that version
 *   or chose "remind me later" earlier in this launch (snooze lasts 24 h or until the next launch).
 * - Nothing downloads until the user picks "update now". Downloads are differential (NSIS blockmaps of
 *   the installed and the new installer); electron-updater falls back to a full download by itself.
 * - "Restart and install" goes through the normal quit path, so open documents still get their save
 *   prompts; the installer only starts once the app really quits. Otherwise the update installs
 *   silently when the app next quits (`autoInstallOnAppQuit`).
 * - The feed is the GitHub release list baked into `app-update.yml`. A test feed
 *   (`NEUPROSE_UPDATE_FEED_URL`) is honoured only with `NEUPROSE_E2E=1` or `NEUPROSE_UPDATE_TEST=1`.
 */

export const CHECK_DELAY_MS = 25_000
export const CHECK_INTERVAL_MS = 6 * 60 * 60 * 1000
export const REMIND_LATER_MS = 24 * 60 * 60 * 1000
const PROGRESS_THROTTLE_MS = 200
const LOG_LIMIT_BYTES = 2 * 1024 * 1024
const NOTES_LIMIT = 20_000
const ERROR_LIMIT = 200

export const SETTING_AUTO_CHECK = 'updateAutoCheck'
export const SETTING_SKIPPED_VERSION = 'updateSkippedVersion'
export const SETTING_REMIND_AFTER = 'updateRemindAfter'

interface ProgressLike {
  percent: number
  bytesPerSecond: number
  transferred: number
  total: number
}

interface UpdateInfoLike {
  version: string
  releaseDate?: string
  releaseNotes?: string | Array<{ version: string; note: string | null }> | null
}

interface LoggerLike {
  info(message?: unknown): void
  warn(message?: unknown): void
  error(message?: unknown): void
  debug?(message: string): void
}

export interface CancellationTokenLike {
  cancel(): void
  readonly cancelled: boolean
}

/** The subset of electron-updater's `AppUpdater` this module drives (kept narrow for unit tests). */
export interface UpdaterLike {
  autoDownload: boolean
  autoInstallOnAppQuit: boolean
  allowPrerelease: boolean
  allowDowngrade: boolean
  disableDifferentialDownload: boolean
  disableWebInstaller: boolean
  forceDevUpdateConfig: boolean
  logger: LoggerLike | null
  updateConfigPath: string | null
  setFeedURL(options: { provider: 'generic'; url: string }): void
  checkForUpdates(): Promise<unknown>
  downloadUpdate(token?: CancellationTokenLike): Promise<unknown>
  install(isSilent?: boolean, isForceRunAfter?: boolean): boolean
  on(event: string, listener: (...args: never[]) => void): unknown
}

export interface LoadedUpdater {
  updater: UpdaterLike
  createCancellationToken?: () => CancellationTokenLike
}

const LOOPBACK_HOSTS = new Set(['127.0.0.1', 'localhost', '[::1]'])

function testMode(env: NodeJS.ProcessEnv): boolean {
  return env.NEUPROSE_E2E === '1' || env.NEUPROSE_UPDATE_TEST === '1'
}

/**
 * The test feed URL, or null. Only test runs may redirect the updater, and plain HTTP is accepted
 * only for loopback servers.
 */
export function updateFeedOverride(env: NodeJS.ProcessEnv): string | null {
  if (!testMode(env)) return null
  const raw = env.NEUPROSE_UPDATE_FEED_URL?.trim()
  if (!raw) return null
  try {
    const url = new URL(raw)
    if (url.username || url.password || url.search || url.hash) return null
    if (url.protocol === 'https:') return url.href
    if (url.protocol === 'http:' && LOOPBACK_HOSTS.has(url.hostname)) return url.href
  } catch {
    // fall through
  }
  return null
}

function testDuration(env: NodeJS.ProcessEnv, name: string, min: number): number | null {
  if (!testMode(env) || !updateFeedOverride(env)) return null
  const raw = env[name]
  if (raw === undefined || raw.trim() === '') return null
  const value = Number(raw)
  return Number.isFinite(value) && value >= min ? value : null
}

/** Drops query strings (signed download URLs) and credentials-looking tokens from log text. */
export function redact(text: string): string {
  return text
    .replace(/(https?:\/\/[^\s"'?#]+)\?[^\s"'#]*/gi, '$1?<redacted>')
    .replace(/(authorization|x-github-token|token|access_token|password|secret)(["']?\s*[:=]\s*["']?)[^\s"',}]+/gi, '$1$2<redacted>')
    .replace(/\b(Bearer|token)\s+[A-Za-z0-9._~+/=-]{8,}/g, '$1 <redacted>')
    .replace(/\bgh[pousr]_[A-Za-z0-9]{20,}\b/g, '<redacted>')
}

function errorMessage(error: unknown): string {
  const raw = error instanceof Error ? error.message : String(error)
  const firstLine = redact(raw).split(/\r?\n/, 1)[0]?.trim() || 'Unknown error'
  return firstLine.length > ERROR_LIMIT ? `${firstLine.slice(0, ERROR_LIMIT - 1)}…` : firstLine
}

function isCancellation(error: unknown): boolean {
  return (
    !!error &&
    typeof error === 'object' &&
    ((error as { name?: unknown }).name === 'CancellationError' || /cancell?ed/i.test(String((error as Error).message)))
  )
}

const ENTITIES: Record<string, string> = { nbsp: ' ', lt: '<', gt: '>', quot: '"', '#39': "'", amp: '&' }

/**
 * GitHub's Atom feed carries the release body as rendered HTML. When the Markdown body cannot be
 * fetched, turn the common tags back into Markdown so the dialog still renders structure.
 */
export function htmlToMarkdown(html: string): string {
  return html
    .replace(/\r\n?/g, '\n')
    .replace(/<h([1-6])[^>]*>([\s\S]*?)<\/h\1>/gi, (_m, level: string, body: string) => `\n${'#'.repeat(Math.min(4, Number(level) + 1))} ${body.trim()}\n`)
    .replace(/<\s*br\s*\/?>/gi, '\n')
    .replace(/<li[^>]*>/gi, '\n- ')
    .replace(/<\/(p|div|ul|ol)>/gi, '\n\n')
    .replace(/<(strong|b)>([\s\S]*?)<\/\1>/gi, '**$2**')
    .replace(/<(em|i)>([\s\S]*?)<\/\1>/gi, '*$2*')
    .replace(/<code>([\s\S]*?)<\/code>/gi, '`$1`')
    .replace(/<a [^>]*href="([^"]+)"[^>]*>([\s\S]*?)<\/a>/gi, '[$2]($1)')
    .replace(/<[^>]+>/g, '')
    .replace(/&(nbsp|lt|gt|quot|#39|amp);/g, (_m, name: string) => ENTITIES[name] ?? '')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim()
}

export function feedNotes(notes: UpdateInfoLike['releaseNotes']): string {
  const raw = Array.isArray(notes)
    ? notes.map((entry) => entry.note ?? '').join('\n\n')
    : typeof notes === 'string'
      ? notes
      : ''
  const text = /<\/?[a-z][^>]*>/i.test(raw) ? htmlToMarkdown(raw) : raw.trim()
  return limitNotes(text)
}

function limitNotes(text: string): string {
  return text.length > NOTES_LIMIT ? `${text.slice(0, NOTES_LIMIT - 1)}…` : text
}

export function createUpdaterLog(path: string): LoggerLike {
  const write = (level: string, message: unknown) => {
    try {
      mkdirSync(dirname(path), { recursive: true })
      try {
        if (statSync(path).size > LOG_LIMIT_BYTES) renameSync(path, `${path}.old`)
      } catch {
        // no log yet
      }
      const text = message instanceof Error ? message.stack || message.message : String(message)
      appendFileSync(path, `${new Date().toISOString()} [${level}] ${redact(text)}\n`, 'utf8')
    } catch {
      // logging must never break updating
    }
  }
  return {
    info: (m) => write('info', m),
    warn: (m) => write('warn', m),
    error: (m) => write('error', m),
    debug: (m) => write('debug', m),
  }
}

/**
 * Old skipped-version preferences and GitHub tags can use vX.Y. Normalize
 * those for read compatibility only; never request a new machine tag this way.
 */
function historicalReleaseVersion(value: unknown): ProductVersion | null {
  if (typeof value !== 'string') return null
  const raw = value.startsWith('v') ? value.slice(1) : value
  const canonical = /^\d+\.\d+$/.test(raw) ? raw + '.0' : raw
  try { return parseProductVersion(canonical) } catch { return null }
}

function newerThan(a: string, b: string): boolean {
  const candidate = historicalReleaseVersion(a)
  const previous = historicalReleaseVersion(b)
  return !!candidate && (!previous || compareProductVersions(candidate.version, previous.version) > 0)
}

export interface AppUpdaterOptions {
  /** NSIS uses the Windows-only deferred install API. Other targets use manual releases. */
  platform?: NodeJS.Platform
  currentVersion: string
  packaged: boolean
  userData: string
  settingsPath: string
  env: NodeJS.ProcessEnv
  loadUpdater(): Promise<LoadedUpdater>
  /** Markdown body and publish date of the GitHub release for a version (production feed only). */
  fetchRelease?(version: string): Promise<{ notes: string; releaseDate: string } | null>
  onChanged(status: UpdaterStatus): void
  /** Asks the app to quit through its normal path (windows can still veto with save prompts). */
  requestQuit(): void
  /** Registers a handler that runs once the app really quits, before electron-updater's own. */
  onQuit(handler: () => void): void
  now?: () => number
  log?: LoggerLike
}

type CheckReason = 'auto' | 'manual'

export function createAppUpdater(options: AppUpdaterOptions) {
  const log = options.log ?? createUpdaterLog(join(options.userData, 'logs', 'updater.log'))
  const now = options.now ?? Date.now
  const feedOverride = updateFeedOverride(options.env)
  const supported = (options.platform ?? process.platform) === 'win32' && (options.packaged || feedOverride !== null)
  const initialDelay = testDuration(options.env, 'NEUPROSE_UPDATE_CHECK_DELAY_MS', 0) ?? CHECK_DELAY_MS
  const interval = testDuration(options.env, 'NEUPROSE_UPDATE_CHECK_INTERVAL_MS', 1000) ?? CHECK_INTERVAL_MS
  let state: UpdateState = { kind: 'idle' }
  let release: UpdateRelease | null = null
  let promptSeq = 0
  let loaded: LoadedUpdater | null = null
  let loading: Promise<LoadedUpdater> | null = null
  let checking: Promise<void> | null = null
  let checkReason: CheckReason = 'auto'
  let token: CancellationTokenLike | null = null
  let firstTimer: ReturnType<typeof setTimeout> | null = null
  let intervalTimer: ReturnType<typeof setInterval> | null = null
  let lastProgressSent = 0
  let lastLoggedBucket = -1
  let downloadStartedAt = 0
  let restartRequested = false
  let closed = false

  const prefs = () => {
    const saved = readAppSettings(options.settingsPath)
    const skipped = saved[SETTING_SKIPPED_VERSION]
    const remind = saved[SETTING_REMIND_AFTER]
    return {
      autoCheck: saved[SETTING_AUTO_CHECK] !== false,
      skippedVersion: historicalReleaseVersion(skipped)?.version ?? null,
      remindAfter: typeof remind === 'number' && Number.isFinite(remind) ? remind : null,
    }
  }

  const persist = (updates: Record<string, unknown>) => {
    try {
      writeAppSettings(options.settingsPath, updates)
    } catch (error) {
      log.warn(`could not save update preferences: ${errorMessage(error)}`)
    }
  }

  const status = (): UpdaterStatus => ({
    state,
    currentVersion: options.currentVersion,
    supported,
    canCancel: !!loaded?.createCancellationToken,
    release,
    promptSeq,
    ...prefs(),
  })

  const emit = () => {
    if (!closed) options.onChanged(status())
  }

  const setState = (next: UpdateState) => {
    state = next
    emit()
  }

  const busy = () => state.kind === 'downloading' || state.kind === 'downloaded'

  /** Whether an automatic check that found `version` should open the dialog. */
  const shouldPrompt = (version: string, reason: CheckReason): boolean => {
    if (reason === 'manual') return true
    const { skippedVersion, remindAfter } = prefs()
    if (skippedVersion && !newerThan(version, skippedVersion)) {
      log.info(`not prompting: ${version} was skipped`)
      return false
    }
    if (remindAfter !== null && now() < remindAfter) {
      log.info(`not prompting: reminded later until ${new Date(remindAfter).toISOString()}`)
      return false
    }
    return true
  }

  const reported = new WeakSet<object>()
  const fail = (error: unknown, during: 'check' | 'download') => {
    // The same error arrives twice (the `error` event and the rejected promise); record it once.
    if (error && typeof error === 'object') {
      if (reported.has(error)) return
      reported.add(error)
    }
    if (isCancellation(error)) return
    log.warn(`update state → error (${during}): ${errorMessage(error)}`)
    if (state.kind === 'downloaded') return
    // An automatic check that fails stays quiet in the UI apart from the Settings status row.
    setState({ kind: 'error', message: errorMessage(error), during })
  }

  const enrichRelease = (version: string) => {
    if (feedOverride || !options.fetchRelease) return
    void options
      .fetchRelease(version)
      .then((found) => {
        if (!found || release?.version !== version) return
        release = {
          version,
          releaseDate: found.releaseDate || release.releaseDate,
          notes: limitNotes(found.notes.trim()) || release.notes,
        }
        if (state.kind === 'available' && state.version === version) {
          state = { ...state, releaseDate: release.releaseDate, notes: release.notes }
        }
        emit()
      })
      .catch((error: unknown) => log.warn(`release notes fetch failed: ${errorMessage(error)}`))
  }

  const ensureUpdater = (): Promise<LoadedUpdater> => {
    if (loaded) return Promise.resolve(loaded)
    loading ??= options.loadUpdater().then((result) => {
      const instance = result.updater
      instance.logger = log
      instance.autoDownload = false
      // Turned on once a download completes (and only in an installed app: an unpackaged test run
      // has nothing to install over).
      instance.autoInstallOnAppQuit = false
      instance.allowPrerelease = false
      instance.allowDowngrade = false
      instance.disableDifferentialDownload = false
      instance.disableWebInstaller = true
      if (feedOverride) {
        if (!options.packaged) {
          // Unpackaged test runs have no app-update.yml; give electron-updater its own cache dir.
          const configPath = join(options.userData, 'updater-test', 'app-update.yml')
          mkdirSync(dirname(configPath), { recursive: true })
          writeFileSync(
            configPath,
            `provider: generic\nurl: ${feedOverride}\nupdaterCacheDirName: neuprose-test-updater\n`,
            'utf8',
          )
          instance.updateConfigPath = configPath
          instance.forceDevUpdateConfig = true
        }
        instance.setFeedURL({ provider: 'generic', url: feedOverride })
        log.info(`test feed override: ${feedOverride}`)
      }
      instance.on('update-available', (info: UpdateInfoLike) => {
        log.info(`update available: ${info.version} (${checkReason} check)`)
        lastLoggedBucket = -1
        if (busy()) return
        release = { version: info.version, releaseDate: info.releaseDate ?? '', notes: feedNotes(info.releaseNotes) }
        if (shouldPrompt(info.version, checkReason)) promptSeq++
        setState({ kind: 'available', ...release })
        enrichRelease(info.version)
      })
      instance.on('update-not-available', () => {
        log.info('no update available')
        if (!busy()) setState({ kind: 'not-available', checkedAt: now() })
      })
      instance.on('download-progress', (progress: ProgressLike) => {
        if (state.kind !== 'downloading') return
        const t = now()
        const done = progress.percent >= 100
        const bucket = Math.floor(progress.percent / 10)
        if (bucket !== lastLoggedBucket) {
          lastLoggedBucket = bucket
          log.info(
            `download progress ${progress.percent.toFixed(1)}% (${progress.transferred}/${progress.total} bytes, ${Math.round(progress.bytesPerSecond)} B/s)`,
          )
        }
        if (!done && t - lastProgressSent < PROGRESS_THROTTLE_MS) return
        lastProgressSent = t
        setState({
          kind: 'downloading',
          version: state.version,
          percent: Math.max(0, Math.min(100, progress.percent)),
          bytesPerSecond: Math.max(0, progress.bytesPerSecond),
          transferred: Math.max(0, progress.transferred),
          total: Math.max(0, progress.total),
        })
      })
      instance.on('update-downloaded', (info: UpdateInfoLike) => {
        const seconds = ((now() - downloadStartedAt) / 1000).toFixed(1)
        log.info(`update downloaded: ${info.version} in ${seconds} s`)
        token = null
        // Set synchronously inside the event: electron-updater registers its quit-time installer right
        // after this event only when autoInstallOnAppQuit is already true.
        instance.autoInstallOnAppQuit = options.packaged
        setState({ kind: 'downloaded', version: info.version })
      })
      instance.on('update-cancelled', (info: UpdateInfoLike) => {
        log.info(`download cancelled: ${info.version}`)
        token = null
        if (release) setState({ kind: 'available', ...release })
        else setState({ kind: 'idle' })
      })
      instance.on('error', (error: Error) => fail(error, state.kind === 'downloading' ? 'download' : 'check'))
      loaded = result
      return result
    }).catch((error: unknown) => {
      loading = null
      throw error
    })
    return loading
  }

  const check = async (reason: CheckReason): Promise<UpdaterStatus> => {
    if (!supported || closed) return status()
    if (busy()) {
      // A manual check while a download runs or waits for a restart just reopens the dialog.
      if (reason === 'manual') {
        promptSeq++
        emit()
      }
      return status()
    }
    if (!checking) {
      checkReason = reason
      log.info(`check (${reason}), current ${options.currentVersion}`)
      setState({ kind: 'checking', manual: reason === 'manual' })
      checking = (async () => {
        try {
          const { updater } = await ensureUpdater()
          const result = await updater.checkForUpdates()
          // `null` means electron-updater considers itself inactive (should not happen when supported).
          if (result == null && state.kind === 'checking') setState({ kind: 'not-available', checkedAt: now() })
        } catch (error) {
          fail(error, 'check')
        } finally {
          checking = null
        }
      })()
    } else if (reason === 'manual') {
      checkReason = 'manual'
    }
    await checking
    return status()
  }

  const download = async (): Promise<UpdaterStatus> => {
    if (!loaded || !release || (state.kind !== 'available' && state.kind !== 'error')) return status()
    const { updater, createCancellationToken } = loaded
    token = createCancellationToken?.() ?? null
    downloadStartedAt = now()
    lastLoggedBucket = -1
    log.info(`download requested: ${release.version}`)
    setState({ kind: 'downloading', version: release.version, percent: 0, bytesPerSecond: 0, transferred: 0, total: 0 })
    updater.downloadUpdate(token ?? undefined).catch((error: unknown) => fail(error, 'download'))
    return status()
  }

  const cancelDownload = (): UpdaterStatus => {
    if (state.kind === 'downloading' && token && !token.cancelled) {
      log.info('cancel download requested')
      token.cancel()
    }
    return status()
  }

  const clearTimers = () => {
    if (firstTimer) clearTimeout(firstTimer)
    if (intervalTimer) clearInterval(intervalTimer)
    firstTimer = null
    intervalTimer = null
  }

  const schedule = (delay: number) => {
    clearTimers()
    if (!supported || closed || !prefs().autoCheck) return
    firstTimer = setTimeout(() => {
      firstTimer = null
      void check('auto')
    }, delay)
    intervalTimer = setInterval(() => void check('auto'), interval)
  }

  options.onQuit(() => {
    if (!restartRequested || !loaded) return
    log.info('quit for update: running the installer silently, then relaunching')
    loaded.updater.install(true, true)
  })

  return {
    status,
    start() {
      if (!supported) {
        log.debug?.('updater inactive: unpackaged build without a test feed')
        return
      }
      // "Remind me later" lasts 24 h or until the next launch, whichever comes first.
      if (prefs().remindAfter !== null) persist({ [SETTING_REMIND_AFTER]: null })
      schedule(initialDelay)
    },
    check: (manual: boolean) => check(manual ? 'manual' : 'auto'),
    download,
    cancelDownload,
    quitAndInstall(): boolean {
      if (state.kind !== 'downloaded' || !loaded) return false
      if (!options.packaged) {
        log.warn('restart to update ignored: unpackaged build')
        return false
      }
      log.info(`restart requested to install ${state.version}`)
      restartRequested = true
      options.requestQuit()
      return true
    },
    remindLater(): UpdaterStatus {
      const until = now() + REMIND_LATER_MS
      log.info(`remind later until ${new Date(until).toISOString()}`)
      persist({ [SETTING_REMIND_AFTER]: until })
      emit()
      return status()
    },
    skipVersion(version: string): UpdaterStatus {
      const stable = historicalReleaseVersion(version)
      if (!stable) throw new Error('UPDATER_BAD_VERSION')
      log.info(`skip version ${stable.version}`)
      persist({ [SETTING_SKIPPED_VERSION]: stable.version })
      emit()
      return status()
    },
    setAutoCheck(enabled: boolean): UpdaterStatus {
      persist({ [SETTING_AUTO_CHECK]: enabled })
      schedule(initialDelay)
      emit()
      return status()
    },
    close() {
      closed = true
      clearTimers()
    },
  }
}

export type AppUpdaterController = ReturnType<typeof createAppUpdater>

const RELEASE_API = 'https://api.github.com/repos/jiassia/NeuProse/releases/tags/'
const RELEASE_FETCH_TIMEOUT_MS = 10_000

/**
 * Reads the Markdown body of the public GitHub release, including shortened stable tags.
 * The Atom feed electron-updater reads only carries rendered HTML.
 */
export async function fetchGitHubRelease(
  fetchImpl: (url: string, init: { headers: Record<string, string>; signal: AbortSignal }) => Promise<Response>,
  version: string,
): Promise<{ notes: string; releaseDate: string } | null> {
  const machine = historicalReleaseVersion(version)
  if (!machine) return null
  const init = {
    headers: { Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' },
    signal: AbortSignal.timeout(RELEASE_FETCH_TIMEOUT_MS),
  }
  let response = await fetchImpl(RELEASE_API + encodeURIComponent(machine.releaseTag), init)
  if (response.status === 404 && machine.publicVersion !== machine.version) {
    response = await fetchImpl(RELEASE_API + encodeURIComponent('v' + machine.publicVersion), init)
  }
  if (!response.ok) return null
  const body = (await response.json()) as { body?: unknown; published_at?: unknown; tag_name?: unknown }
  if (body.tag_name !== undefined && historicalReleaseVersion(body.tag_name)?.version !== machine.version) return null
  return {
    notes: typeof body.body === 'string' ? body.body : '',
    releaseDate: typeof body.published_at === 'string' ? body.published_at : '',
  }
}

/** Release-note links may only open GitHub pages over HTTPS. */
export function isAllowedNotesLink(raw: unknown): raw is string {
  if (typeof raw !== 'string' || raw.length > 2048) return false
  try {
    const url = new URL(raw)
    return url.protocol === 'https:' && url.hostname === 'github.com' && !url.username && !url.password
  } catch {
    return false
  }
}

/** Updater IPC for shell windows only (the Home window and the settings overlay). */
export function installAppUpdaterIpc(options: {
  ipcMain: IpcMain
  updater: AppUpdaterController
  allowed(sender: WebContents): boolean
  openExternal(url: string): Promise<void>
}) {
  const { ipcMain, updater } = options
  const allowed = (event: IpcMainInvokeEvent) =>
    !event.sender.isDestroyed() &&
    !!event.senderFrame &&
    event.senderFrame === event.sender.mainFrame &&
    options.allowed(event.sender)
  const handle = (channel: string, handler: (...args: unknown[]) => unknown) => {
    ipcMain.handle(channel, (event, ...args: unknown[]) => {
      if (!allowed(event)) throw new Error('UPDATER_FORBIDDEN')
      return handler(...args)
    })
    return channel
  }
  const channels = [
    handle(HOME_CHANNELS.updaterStatus, () => updater.status()),
    handle(HOME_CHANNELS.updaterCheck, (manual) => updater.check(manual === true)),
    handle(HOME_CHANNELS.updaterDownload, () => updater.download()),
    handle(HOME_CHANNELS.updaterCancel, () => updater.cancelDownload()),
    handle(HOME_CHANNELS.updaterInstall, () => updater.quitAndInstall()),
    handle(HOME_CHANNELS.updaterRemindLater, () => updater.remindLater()),
    handle(HOME_CHANNELS.updaterSkip, (version) => {
      if (typeof version !== 'string' || !historicalReleaseVersion(version)) throw new Error('UPDATER_BAD_VERSION')
      return updater.skipVersion(version)
    }),
    handle(HOME_CHANNELS.updaterSetAutoCheck, (enabled) => {
      if (typeof enabled !== 'boolean') throw new Error('UPDATER_BAD_VALUE')
      return updater.setAutoCheck(enabled)
    }),
    handle(HOME_CHANNELS.updaterOpenReleases, async (which) => {
      await options.openExternal(which === 'latest' ? LATEST_RELEASE_URL : RELEASES_URL)
    }),
    handle(HOME_CHANNELS.updaterOpenLink, async (url) => {
      if (!isAllowedNotesLink(url)) return false
      await options.openExternal(url)
      return true
    }),
  ]
  return () => {
    updater.close()
    for (const channel of channels) ipcMain.removeHandler(channel)
  }
}
