import { printHtmlDocument, type PrintDialogWindow } from '@neuprose/electron-utils'

export type PrintWindow = PrintDialogWindow

export async function printSlidesHtml(
  html: string,
  win: PrintWindow,
  platform: NodeJS.Platform = process.platform,
): Promise<{ ok: boolean; error?: string }> {
  const outcome = await printHtmlDocument({
    html,
    window: win,
    fileName: 'slides.html',
    dirPrefix: 'neuprose-slides-print-',
    platform,
  })
  if (!outcome.ok) return { ok: false, error: outcome.error }
  if ('canceled' in outcome) return { ok: false }
  return { ok: true }
}
