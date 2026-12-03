import {
  documentFontsSettled,
  headlessSleep,
  pollUntilReady,
  runHeadlessRendererExport,
  type HeadlessExportReport,
  type HeadlessWaitOptions,
} from '@neuprose/electron-utils/headless-export'

export interface DeckReadiness {

  slideCount: number

  pendingImages: number

  failedImages?: number

  failed: boolean
}

const UNREADABLE = 'the input deck did not open (corrupt, unsupported or password-protected)'

export async function waitForDeckSettled(
  readiness: () => DeckReadiness,
  options: HeadlessWaitOptions = {},
): Promise<void> {
  const { timeoutMs = 180_000, pollMs = 200 } = options
  const deadline = Date.now() + timeoutMs
  const ready = () => {
    const { slideCount, pendingImages, failedImages, failed } = readiness()
    if (failed) throw new Error(UNREADABLE)
    if (failedImages) throw new Error(`Could not decode ${failedImages} image(s) required by the slide export`)
    return slideCount > 0 && pendingImages === 0
  }
  const stall = () => readiness().slideCount === 0 ? UNREADABLE : 'images never finished decoding into the slide render snapshot'

  await pollUntilReady(
    ready,
    stall,
    { timeoutMs, pollMs },
  )

  while (window.__neuproseDocFontsSynced === false && Date.now() <= deadline) {
    await headlessSleep(pollMs)
  }
  await documentFontsSettled()

  await pollUntilReady(ready, stall, { timeoutMs: Math.max(0, deadline - Date.now()), pollMs })
}

export function runHeadlessPdfExport(
  outPath: string,
  readiness: () => DeckReadiness,
  exportPdf: (outPath: string) => Promise<boolean>,
  options?: HeadlessWaitOptions,
): Promise<HeadlessExportReport> {
  return runHeadlessRendererExport(outPath, () => waitForDeckSettled(readiness, options), exportPdf)
}
