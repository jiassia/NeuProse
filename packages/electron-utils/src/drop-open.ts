import { ipcRenderer, webUtils } from 'electron'

export const DROP_OPEN_CHANNEL = 'app:open-dropped-files'

export const OPENABLE_DOC_RE =
  /\.(docx|odt|ott|xlsx|xlsm|xls|csv|tsv|ods|ots|pptx|odp|otp|pdf|md|markdown|tex|html|htm)$/i

export const KNOWN_UNSUPPORTED_DOC_RE = /\.(doc|rtf|ppt|pps|xlsb|pages|key|numbers)$/i

const MAX_DROPPED_FILES = 20

type PathResolver = (file: File) => string

function tryResolvePath(file: File, getPathForFile: PathResolver): string {
  try {
    return getPathForFile(file).trim()
  } catch {
    return ''
  }
}

export const MAX_RESOLVED_DROP_PATHS = 100
export const MAX_DROP_PATH_CHARS = 4096

export function droppableFilePaths(
  ev: Pick<DragEvent, 'dataTransfer'>,
  getPathForFile: PathResolver,
): string[] | null {
  const transfer = ev.dataTransfer
  if (!transfer || !transfer.types.includes('Files')) return null
  const paths: string[] = []
  for (const file of Array.from(transfer.files)) {
    if (paths.length >= MAX_RESOLVED_DROP_PATHS) break

    const path = tryResolvePath(file, getPathForFile)
    if (!path || path.length > MAX_DROP_PATH_CHARS) continue
    paths.push(path)
  }
  return paths
}

export function partitionDropPayload(raw: unknown): {
  supported: string[]
  unsupportedExts: string[]
} {
  const supported: string[] = []
  const unsupportedExts: string[] = []
  if (!Array.isArray(raw)) return { supported, unsupportedExts }
  const seen = new Set<string>()
  for (const entry of raw as unknown[]) {
    if (typeof entry !== 'string') continue
    const path = entry.trim()
    if (!path || seen.has(path)) continue
    seen.add(path)
    if (OPENABLE_DOC_RE.test(path)) {

      if (supported.length < MAX_DROPPED_FILES) supported.push(path)
    } else if (KNOWN_UNSUPPORTED_DOC_RE.test(path)) {
      const ext = path.slice(path.lastIndexOf('.') + 1).toLowerCase()
      if (!unsupportedExts.includes(ext)) unsupportedExts.push(ext)
    }
  }
  return { supported, unsupportedExts }
}

const INSTALLED = Symbol.for('neuprose.drop-open-installed')

export function installDropOpenBridge(): void {
  const holder = globalThis as Record<symbol, boolean | undefined>
  if (typeof window === 'undefined' || holder[INSTALLED]) return
  holder[INSTALLED] = true

  window.addEventListener('dragover', (ev: DragEvent) => {
    if (ev.defaultPrevented) return
    if (!ev.dataTransfer?.types.includes('Files')) return
    ev.preventDefault()
  })

  window.addEventListener('drop', (ev: DragEvent) => {

    if (ev.defaultPrevented) return
    const paths = droppableFilePaths(ev, (file) => webUtils.getPathForFile(file))
    if (!paths) return

    const payload = paths.filter((p) => OPENABLE_DOC_RE.test(p) || KNOWN_UNSUPPORTED_DOC_RE.test(p))
    ev.preventDefault()
    if (payload.length === 0) return
    ipcRenderer.send(DROP_OPEN_CHANNEL, payload.slice(0, MAX_DROPPED_FILES))
  })
}
