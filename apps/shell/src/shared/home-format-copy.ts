export interface HomeFormatCopy {
  root: string
  path: string
  output: string
  /** Set only when accepting the preview. */
  version?: string
}

export interface HomeFormatReport {
  version: string
  before: Record<string, number>
  after: Record<string, number>
  needsReview: string[]
  savedPath?: string
}
