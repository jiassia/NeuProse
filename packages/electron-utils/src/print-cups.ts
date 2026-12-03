import { spawn } from 'node:child_process'
import { isValidOptionName, isValidOptionValue } from './printer-options'

export interface CupsPrintJob {

  deviceName?: string
  copies?: number
  collate?: boolean
  duplexMode?: 'simplex' | 'longEdge' | 'shortEdge'

  driverOptions?: readonly { readonly name: string; readonly value: string }[]
}

const SIDES: Record<NonNullable<CupsPrintJob['duplexMode']>, string> = {
  simplex: 'one-sided',
  longEdge: 'two-sided-long-edge',
  shortEdge: 'two-sided-short-edge',
}

export function lpArgumentsFor(job: CupsPrintJob): string[] {
  const args: string[] = []
  if (job.deviceName) args.push('-d', job.deviceName)
  if (job.copies !== undefined) args.push('-n', String(job.copies))
  if (job.collate !== undefined) args.push('-o', job.collate ? 'Collate=True' : 'Collate=False')
  if (job.duplexMode !== undefined) args.push('-o', `sides=${SIDES[job.duplexMode]}`)
  for (const option of job.driverOptions ?? []) {

    if (isValidOptionName(option.name) && isValidOptionValue(option.value))
      args.push('-o', `${option.name}=${option.value}`)
  }
  return args
}

export interface PrintToPdfRequest {
  widthIn?: number
  heightIn?: number
  landscape?: boolean
  marginsIn?: { top: number; bottom: number; left: number; right: number }
  scale?: number

  printBackground?: boolean
}

export function printToPdfOptionsFor(request: PrintToPdfRequest): {
  printBackground: boolean
  margins?: { top: number; bottom: number; left: number; right: number }
  pageSize?: { width: number; height: number }
  landscape?: boolean
  scale?: number
} {
  return {
    printBackground: request.printBackground ?? true,
    ...(request.marginsIn ? { margins: request.marginsIn } : {}),
    ...(request.widthIn !== undefined && request.heightIn !== undefined
      ? { pageSize: { width: request.widthIn, height: request.heightIn } }
      : {}),
    ...(request.landscape ? { landscape: true } : {}),
    ...(request.scale !== undefined && request.scale !== 1 ? { scale: request.scale } : {}),
  }
}

export async function printPdfViaCups(
  pdf: Uint8Array,
  job: CupsPrintJob,
  spawnFn: typeof spawn = spawn,
): Promise<{ ok: boolean; error?: string }> {
  return new Promise((resolve) => {
    const child = spawnFn('/usr/bin/lp', lpArgumentsFor(job), {
      stdio: ['pipe', 'pipe', 'pipe'],
    })
    let stderr = ''
    let stdout = ''
    let settled = false
    const settle = (result: { ok: boolean; error?: string }) => {
      if (!settled) {
        settled = true
        resolve(result)
      }
    }
    child.on('error', (err) => settle({ ok: false, error: err.message }))
    child.stdout.on('data', (chunk) => {
      stdout += chunk
    })
    child.stderr.on('data', (chunk) => {
      stderr += chunk
    })
    child.on('close', (code) => {
      if (code === 0) settle({ ok: true })
      else
        settle({
          ok: false,
          error: stderr.trim() || stdout.trim() || `lp exited with code ${code}`,
        })
    })

    child.stdin.on('error', () => undefined)
    child.stdin.end(Buffer.from(pdf))
  })
}

export function lpPageRange(pages: readonly number[]): string | undefined {
  const sorted = [...new Set(pages)]
    .filter((n) => Number.isInteger(n) && n >= 1 && n <= 1_000_000)
    .sort((a, b) => a - b)
  if (sorted.length === 0) return undefined
  const runs: string[] = []
  let start = sorted[0]!
  let prev = start
  for (const n of sorted.slice(1)) {
    if (n === prev + 1) {
      prev = n
      continue
    }
    runs.push(start === prev ? `${start}` : `${start}-${prev}`)
    start = n
    prev = n
  }
  runs.push(start === prev ? `${start}` : `${start}-${prev}`)
  return runs.join(',')
}

export async function printFileViaCups(
  path: string,
  job: CupsPrintJob,
  pages?: readonly number[],
  spawnFn: typeof spawn = spawn,
): Promise<{ ok: boolean; error?: string }> {
  const range = pages === undefined ? undefined : lpPageRange(pages)

  if (pages !== undefined && range === undefined) {
    return { ok: false, error: 'the page selection has no printable pages' }
  }

  const args = [...lpArgumentsFor(job), ...(range ? ['-P', range] : []), '--', path]
  return new Promise((resolve) => {
    const child = spawnFn('/usr/bin/lp', args, { stdio: ['pipe', 'pipe', 'pipe'] })
    let stderr = ''
    let stdout = ''
    let settled = false
    const settle = (result: { ok: boolean; error?: string }) => {
      if (!settled) {
        settled = true
        resolve(result)
      }
    }
    child.on('error', (err) => settle({ ok: false, error: err.message }))
    child.stdout.on('data', (chunk) => {
      stdout += chunk
    })
    child.stderr.on('data', (chunk) => {
      stderr += chunk
    })
    child.on('close', (code) => {
      if (code === 0) settle({ ok: true })
      else
        settle({
          ok: false,
          error: stderr.trim() || stdout.trim() || `lp exited with code ${code}`,
        })
    })
    child.stdin.on('error', () => undefined)
    child.stdin.end()
  })
}
