import {
  documentFontsSettled,
  headlessSleep,
  pollUntilReady,
  runHeadlessRendererExport,
  type HeadlessExportReport,
  type HeadlessWaitOptions,
} from '@neuprose/electron-utils/headless-export'
import { fontAliasesSettled } from './system-fonts'

interface PageDebug {
  pageCutSig?: string
}

const pageCutSig = (): string => {
  const debug = (window as unknown as { __pageDebug?: PageDebug }).__pageDebug
  return typeof debug?.pageCutSig === 'string' ? debug.pageCutSig : ''
}

export interface DocumentReadiness {

  opened: boolean

  failed: boolean
}

const UNREADABLE = 'the input document did not open (corrupt, unsupported or password-protected)'

export async function waitForDocumentSettled(
  readiness: () => DocumentReadiness,
  options: HeadlessWaitOptions = {},
): Promise<void> {
  const { timeoutMs = 180_000, pollMs = 300 } = options
  const deadline = Date.now() + timeoutMs

  await pollUntilReady(
    () => {
      if (readiness().failed) throw new Error(UNREADABLE)
      return readiness().opened
    },
    UNREADABLE,
    { timeoutMs, pollMs },
  )

  await fontAliasesSettled()

  await documentFontsSettled()
  let stable = 0
  let last = ''
  while (Date.now() <= deadline) {
    const sig = pageCutSig()
    if (sig !== '') {
      stable = sig === last ? stable + 1 : 0
      last = sig
      if (stable >= 2) return
    }
    await headlessSleep(pollMs)
  }

  if (last !== '') return
  throw new Error('pagination produced no pages')
}

export function runHeadlessDocumentExport(
  outPath: string,
  readiness: () => DocumentReadiness,
  exportFile: (outPath: string) => Promise<boolean>,
  options?: HeadlessWaitOptions,
): Promise<HeadlessExportReport> {
  return runHeadlessRendererExport(
    outPath,
    () => waitForDocumentSettled(readiness, options),
    exportFile,
  )
}
