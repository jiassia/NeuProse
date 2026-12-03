import { existsSync } from 'node:fs'
import { join } from 'node:path'

export function mergeOutputFileName(name: string): string {
  const base = name
    .split(/[\\/]/)
    .pop()!
    .replace(/[\\/:*?"<>|]/g, '_')
    .trim()
  const safe = base === '' || base === '.' || base === '..' ? 'document' : base
  return safe.toLowerCase().endsWith('.docx') ? safe : `${safe}.docx`
}

export function mergeOutputPath(dir: string, name: string): string {
  const fileName = mergeOutputFileName(name)
  const dot = fileName.lastIndexOf('.')
  const base = dot > 0 ? fileName.slice(0, dot) : fileName
  const ext = dot > 0 ? fileName.slice(dot) : ''
  let candidate = join(dir, fileName)
  for (let i = 2; existsSync(candidate); i += 1) {
    candidate = join(dir, `${base}-${i}${ext}`)
  }
  return candidate
}
