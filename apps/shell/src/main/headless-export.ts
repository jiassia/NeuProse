import { existsSync, realpathSync, statSync } from 'node:fs'
import { basename, dirname, join, resolve } from 'node:path'

import {
  HEADLESS_EXIT,
  HEADLESS_SUPPORTED_EXTENSIONS,
  HEADLESS_TARGETS,
  headlessModuleFor,
  type HeadlessExportFormat,
  type HeadlessExportModule,
  type HeadlessExportOutcome,
  type HeadlessExportRequest,
} from '@neuprose/electron-utils'

type HeadlessFailure = Extract<HeadlessExportOutcome, { ok: false }>

export type HeadlessExporters = Record<
  HeadlessExportModule,
  (input: string, outPath: string, format: HeadlessExportFormat) => Promise<void>
>

export interface HeadlessFs {
  exists(path: string): boolean
  isFile(path: string): boolean

  realpath?(path: string): string
  mtimeMs?(path: string): number
}

const realFs: HeadlessFs = {
  exists: existsSync,
  isFile: (path) => statSync(path).isFile(),
  realpath: (path) => {
    try {
      return realpathSync.native(path)
    } catch {
      return path
    }
  },
  mtimeMs: (path) => statSync(path).mtimeMs,
}

function canonical(path: string, fs: HeadlessFs): string {
  const real = fs.realpath ?? ((p: string) => p)
  const full = fs.exists(path) ? real(path) : join(real(dirname(path)), basename(path))
  return process.platform === 'win32' ? full.toLowerCase() : full
}

const MTIME_SLACK_MS = 2_000

export function validateHeadlessPaths(
  request: HeadlessExportRequest,
  fs: HeadlessFs = realFs,
): { ok: true; input: string; outPath: string; module: HeadlessExportModule } | HeadlessFailure {
  const input = resolve(request.input)
  if (!fs.exists(input)) {
    return { ok: false, code: HEADLESS_EXIT.inputError, message: `input file not found: ${input}` }
  }
  if (!fs.isFile(input)) {
    return { ok: false, code: HEADLESS_EXIT.inputError, message: `input is not a file: ${input}` }
  }
  const module = headlessModuleFor(input)
  if (!module) {
    return {
      ok: false,
      code: HEADLESS_EXIT.inputError,
      message: `cannot export ${input} (supported inputs: ${HEADLESS_SUPPORTED_EXTENSIONS})`,
    }
  }
  if (!HEADLESS_TARGETS[module].includes(request.targetFormat)) {
    return {
      ok: false,
      code: HEADLESS_EXIT.badArgs,
      message: `cannot export ${input} to ${request.targetFormat} (this input supports: ${HEADLESS_TARGETS[module].join(', ')})`,
    }
  }
  const outPath = resolve(request.outPath)
  if (!fs.exists(dirname(outPath))) {
    return {
      ok: false,
      code: HEADLESS_EXIT.badArgs,
      message: `output directory does not exist: ${dirname(outPath)}`,
    }
  }
  if (fs.exists(outPath) && !fs.isFile(outPath)) {
    return {
      ok: false,
      code: HEADLESS_EXIT.badArgs,
      message: `output path is a directory: ${outPath}`,
    }
  }
  if (canonical(input, fs) === canonical(outPath, fs)) {
    return {
      ok: false,
      code: HEADLESS_EXIT.badArgs,
      message: `output path must differ from the input: ${outPath}`,
    }
  }
  return { ok: true, input, outPath, module }
}

export async function runHeadlessExport(
  request: HeadlessExportRequest,
  exporters: HeadlessExporters,
  fs: HeadlessFs = realFs,
): Promise<HeadlessExportOutcome> {
  const checked = validateHeadlessPaths(request, fs)
  if (!checked.ok) return checked
  const startedAt = Date.now()
  try {
    await exporters[checked.module](checked.input, checked.outPath, request.targetFormat)
  } catch (err) {
    return {
      ok: false,
      code: HEADLESS_EXIT.conversionFailure,
      message: err instanceof Error ? err.message : String(err),
    }
  }
  if (!fs.exists(checked.outPath) || !fs.isFile(checked.outPath)) {
    return {
      ok: false,
      code: HEADLESS_EXIT.conversionFailure,
      message: `export reported success but wrote no file at ${checked.outPath}`,
    }
  }
  if (fs.mtimeMs && fs.mtimeMs(checked.outPath) < startedAt - MTIME_SLACK_MS) {
    return {
      ok: false,
      code: HEADLESS_EXIT.conversionFailure,
      message: `export reported success but left a stale file at ${checked.outPath}`,
    }
  }
  return { ok: true, input: checked.input, outPath: checked.outPath }
}
