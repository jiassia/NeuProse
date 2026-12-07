/** Auto-update state shared by the shell main process and the shell renderers (Home, settings overlay). */
export type UpdateState =
  | { kind: 'idle' }
  | { kind: 'checking'; manual: boolean }
  | { kind: 'available'; version: string; releaseDate: string; notes: string }
  | {
      kind: 'downloading'
      version: string
      percent: number
      bytesPerSecond: number
      transferred: number
      total: number
    }
  | { kind: 'downloaded'; version: string }
  | { kind: 'not-available'; checkedAt: number }
  | { kind: 'error'; message: string; during: 'check' | 'download' }

/** The release the dialog describes (kept while downloading and after the download finishes). */
export interface UpdateRelease {
  version: string
  /** ISO date from the feed, or '' when the feed does not carry one. */
  releaseDate: string
  /** Release notes as Markdown (GitHub release body), or '' when there are none. */
  notes: string
}

export interface UpdaterStatus {
  state: UpdateState
  currentVersion: string
  /** False in unpackaged dev builds without the test feed override: checks are not possible. */
  supported: boolean
  /** Whether cancelling a running download is possible. */
  canCancel: boolean
  autoCheck: boolean
  skippedVersion: string | null
  /** Epoch ms before which automatic checks in this launch do not prompt again. */
  remindAfter: number | null
  release: UpdateRelease | null
  /**
   * Increments each time the main process wants the update dialog shown (an automatic check found a
   * version that is neither skipped nor snoozed, or a manual check found any update).
   */
  promptSeq: number
}

export const RELEASES_URL = 'https://github.com/jiassia/NeuProse/releases'
export const LATEST_RELEASE_URL = 'https://github.com/jiassia/NeuProse/releases/latest'
