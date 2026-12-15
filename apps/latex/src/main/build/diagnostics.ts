export interface ManifestFile {
  readonly relativePath: string
  readonly fileId: string
  readonly revision: string
}

export interface BuildDiagnostic {
  readonly buildId: string
  readonly sourceSetId: string
  readonly stage: 'compile'
  readonly code: 'file-line' | 'tex-error' | 'tex-warning' | 'box-warning'
  readonly severity: 'error' | 'warning' | 'info'
  readonly message: string
  readonly source?: {
    readonly fileId: string
    readonly revision: string
    readonly line: number
    readonly column?: number
  }
}

export interface LogLimits {
  readonly maxCharacters: number
  readonly maxLines: number
  readonly maxLineCharacters: number
  readonly maxDiagnostics: number
}

/** 日志不可信；传给界面或助手前必须脱敏，并始终按纯文本处理。 */
export interface BuildLog {
  readonly text: string
  readonly truncated: boolean
  readonly diagnostics: readonly BuildDiagnostic[]
}

export function stripLogControls(text: string): string {
  return text
    // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
    .replace(/(?:\x1b\]|\x9d)[^\n\x07\x1b\x9c]*(?:\x07|\x1b\\|\x9c|(?=\n|$))/g, '')
    // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
    .replace(/(?:\x1b\[|\x9b)[0-?]*[ -/]*[@-~]/g, '')
    // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u202a-\u202e\u2066-\u2069]/g, '')
}

/** 只有构建清单中的相对路径才可成为源码引用。 */
export class LogCollector {
  private readonly chunks: string[] = []
  private size = 0
  private truncated = false

  constructor(private readonly limits: LogLimits) {}

  append(chunk: string): void {
    if (typeof chunk !== 'string' || !chunk.length) return
    const remaining = this.limits.maxCharacters - this.size
    if (chunk.length > remaining) this.truncated = true
    if (remaining <= 0) return
    const part = chunk.slice(0, remaining)
    this.chunks.push(part)
    this.size += part.length
  }

  finish(buildId: string, sourceSetId: string, manifest: readonly ManifestFile[]): BuildLog {
    const pathKey = (path: string) => {
      const normalized = path.replaceAll('\\', '/').replace(/^\.\//, '')
      return process.platform === 'win32' ? normalized.toLowerCase() : normalized
    }
    const byPath = new Map<string, ManifestFile | null>()
    for (const file of manifest) {
      const key = pathKey(file.relativePath)
      byPath.set(key, byPath.has(key) ? null : file)
    }
    const lines = stripLogControls(this.chunks.join('').replace(/\r\n?/g, '\n')).split('\n')
    let truncated = this.truncated || lines.length > this.limits.maxLines
    const diagnostics: BuildDiagnostic[] = []
    const seen = new Set<string>()
    let missingIndex = -1
    let missingCount = 0
    const missingExamples = new Set<string>()
    const missingFonts = new Set<string>()
    const visible = lines.slice(0, this.limits.maxLines).map((line, index) => {
      if (line.length > this.limits.maxLineCharacters) truncated = true
      const bounded = line.slice(0, this.limits.maxLineCharacters)
      if (/^Missing character:\s*/i.test(bounded)) {
        missingCount++
        if (missingCount === 1) {
          if (diagnostics.length >= this.limits.maxDiagnostics) truncated = true
          else {
            missingIndex = diagnostics.length
            diagnostics.push({ buildId, sourceSetId, stage: 'compile', code: 'tex-warning', severity: 'warning', message: '' })
          }
        }
        if (missingIndex !== -1) {
          // XeTeX wraps output at 79 characters, including inside font names.
          let complete = bounded
          let previous = line
          for (let next = index + 1; next < this.limits.maxLines && Array.from(previous).length === 79 && !previous.endsWith('!'); next++) {
            const continuation = lines[next]
            if (!continuation || /^(?:Missing character:|!\s|(?:LaTeX|Package|Class)\b)/i.test(continuation)) break
            complete += continuation.slice(0, this.limits.maxLineCharacters)
            previous = continuation
          }
          const detail = /^Missing character:\s*There is no (.+?) in font (.+?)(?:!|$)/i.exec(complete)
          if (detail) {
            if (missingExamples.size < 8) missingExamples.add(detail[1].slice(0, 80))
            if (missingFonts.size < 3) missingFonts.add(detail[2].slice(0, 160))
          }
        }
        return bounded
      }
      const match = /^((?:[A-Za-z]:[\\/])?[^:]+):(\d{1,9})(?::(\d{1,9}))?:\s*(.+)$/.exec(bounded)
      if (!match) {
        const error = /^!\s+(.+)/.exec(bounded)
        const classified = /^(?:LaTeX(?: Font)?|(?:Package|Class)\s+\S+) (Warning|Error):\s*.+/i.exec(bounded)
        const box = /^(?:Overfull|Underfull)\s+\\[hv]box\b/i.test(bounded)
        if (!error && !classified && !box) return bounded
        const severe = Boolean(error) || classified?.[1].toLowerCase() === 'error'
        let number: string | undefined
        if (error) {
          for (const next of lines.slice(index + 1, Math.min(index + 6, this.limits.maxLines))) {
            if (/^!\s/.test(next)) break
            number = /^l\.(\d{1,9})\b/.exec(next)?.[1]
            if (number) break
          }
        }
        // TeX 日志不一定记录当前文件；只显示行号线索，不生成未经验证的跳转。
        const message = (error?.[1] || bounded) + (number ? ` (line ${number})` : '')
        const key = `tex:${message}`
        if (seen.has(key)) return bounded
        seen.add(key)
        if (diagnostics.length >= this.limits.maxDiagnostics) truncated = true
        else diagnostics.push({
          buildId,
          sourceSetId,
          stage: 'compile',
          code: severe ? 'tex-error' : box ? 'box-warning' : 'tex-warning',
          severity: severe ? 'error' : 'warning',
          message,
        })
        return bounded
      }
      if (diagnostics.length >= this.limits.maxDiagnostics) {
        truncated = true
        return bounded
      }

      const lineNumber = Number(match[2])
      const column = match[3] === undefined ? undefined : Number(match[3])
      const file = byPath.get(pathKey(match[1].replace(/^"(.*)"$/, '$1')))
      const validPosition = lineNumber > 0 && (column === undefined || column > 0)
      const message = file && validPosition ? match[4] : bounded
      const key = `file:${bounded}`
      if (seen.has(key)) return bounded
      seen.add(key)
      const severity = /\berror\b/i.test(match[4])
        ? 'error'
        : /\bwarning\b/i.test(match[4])
          ? 'warning'
          : 'info'
      diagnostics.push({
        buildId,
        sourceSetId,
        stage: 'compile',
        code: 'file-line',
        severity,
        message,
        ...(file && validPosition
          ? {
              source: {
                fileId: file.fileId,
                revision: file.revision,
                line: lineNumber,
                ...(column === undefined ? {} : { column }),
              },
            }
          : {}),
      })
      return bounded
    })
    if (missingIndex !== -1) {
      const samples = missingExamples.size ? `; examples: ${Array.from(missingExamples).join(', ')}` : ''
      const fonts = missingFonts.size ? `; fonts: ${Array.from(missingFonts).join(', ')}` : ''
      diagnostics[missingIndex] = {
        ...diagnostics[missingIndex],
        message: `Missing character: ${missingCount} occurrence${missingCount === 1 ? '' : 's'} in compiler log${samples}${fonts}`,
      }
    }
    return { text: visible.join('\n'), truncated, diagnostics }
  }
}
