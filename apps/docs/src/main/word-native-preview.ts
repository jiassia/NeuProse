import { execFile } from 'node:child_process'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { promisify } from 'node:util'

const run = promisify(execFile)
const exportPdf = String.raw`
$ErrorActionPreference = 'Stop'
$word = $null
$doc = $null
$ownsSession = $false
try {
  $word = New-Object -ComObject Word.Application
  if ($word.Documents.Count -ne 0 -or $word.Visible) {
    throw 'Microsoft Word returned an interactive session.'
  }
  $ownsSession = $true
  $security = $word.AutomationSecurity
  $links = $word.Options.UpdateLinksAtOpen
  $word.AutomationSecurity = 3
  $word.DisplayAlerts = 0
  $word.Options.UpdateLinksAtOpen = $false
  $doc = $word.Documents.Open([ref]$env:NEUPROSE_PREVIEW_DOCX, [ref]$false, [ref]$true, [ref]$false)
  $doc.ExportAsFixedFormat($env:NEUPROSE_PREVIEW_PDF, 17)
} finally {
  try {
    if ($null -ne $doc) { $doc.Close([ref]0) }
  } finally {
    if ($ownsSession) {
      try {
        $word.Options.UpdateLinksAtOpen = $links
        $word.AutomationSecurity = $security
      } finally { $word.Quit([ref]0) }
    }
  }
}
`

let rendering = false

/** Render a disposable DOCX with the same layout engine as Microsoft Word. */
export async function renderNativeWordPreview(bytes: ArrayBuffer): Promise<Buffer> {
  if (process.platform !== 'win32') throw new Error('Microsoft Word rendering requires Windows.')
  if (rendering) throw new Error('Microsoft Word is already rendering a document.')
  rendering = true
  let directory: string | undefined
  try {
    directory = await mkdtemp(join(tmpdir(), 'neuprose-word-preview-'))
    const docx = join(directory, 'preview.docx')
    const pdf = join(directory, 'preview.pdf')
    await writeFile(docx, Buffer.from(bytes))
    await run(join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe'),
      ['-NoProfile', '-NonInteractive', '-Sta', '-EncodedCommand', Buffer.from(exportPdf, 'utf16le').toString('base64')], {
        windowsHide: true,
        timeout: 60_000,
        env: { ...process.env, NEUPROSE_PREVIEW_DOCX: docx, NEUPROSE_PREVIEW_PDF: pdf },
      })
    return await readFile(pdf)
  } catch (error) {
    const timedOut = error instanceof Error && 'killed' in error && error.killed
    throw new Error(timedOut ? 'Microsoft Word page rendering timed out.' :
      'Microsoft Word could not render this DOCX. Check that desktop Word is installed and opens the document.', { cause: error })
  } finally {
    if (directory) await rm(directory, { recursive: true, force: true }).catch(() => {})
    rendering = false
  }
}
