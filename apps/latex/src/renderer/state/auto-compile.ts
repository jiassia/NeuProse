export const AUTO_COMPILE_IDLE_MS = 900
const BURST_IDLE_MS = 1400
const UNFINISHED_IDLE_MS = 3500
export interface RunningCompile { serial: number; key: string; mode: 'auto' | 'manual'; cancelled: boolean }

export const autoCompilePreference = (stored: string | null) => stored === '1'

/** 只在用户停笔后扫描最后编辑的文件。注释、转义字符不参与配对。 */
export function unfinishedLatex(source: string, caret = source.length): boolean {
  let depth = 0, comment = false, trailingSlash = false, caretSlash = false
  const environments: string[] = []
  const environment = /(?:begin|end)\s*\{([^{}%\\\s]+)\}/y
  for (let i = 0; i < source.length; i++) {
    const ch = source[i]
    if (comment) { if (ch === '\n') comment = false; continue }
    if (ch === '%') { comment = true; continue }
    if (/\s/.test(ch!)) continue
    trailingSlash = false
    if (ch === '\\') {
      const next = source[i + 1]
      if (i + 1 === caret && (next === undefined || /\s/.test(next))) caretSlash = true
      if (next === undefined || /\s/.test(next)) { trailingSlash = true; continue }
      environment.lastIndex = i + 1
      const match = environment.exec(source)
      if (match) {
        if (match[0].startsWith('begin')) environments.push(match[1]!)
        else if (environments.at(-1) === match[1]) environments.pop()
        i = environment.lastIndex - 1
      } else if (!/[A-Za-z@]/.test(next)) i++
    } else if (ch === '{') depth++
    else if (ch === '}') depth = Math.max(0, depth - 1)
  }
  return trailingSlash || caretSlash || depth > 0 || environments.length > 0
}

/** 只保留一个待启动任务。滚动、普通选区和保存不会调用 edit。 */
export class AutoCompileQueue {
  ticket = 0
  private timer?: ReturnType<typeof setTimeout>
  private recent: number[] = []
  private editedAt?: number
  private inspect?: () => boolean
  private delay = AUTO_COMPILE_IDLE_MS
  private composing = false
  private key = ''
  private consumed = ''

  get pending() { return this.timer !== undefined }
  pause() { this.ticket++; clearTimeout(this.timer); this.timer = undefined }
  reset() {
    this.pause(); this.recent = []; this.editedAt = undefined; this.inspect = undefined
    this.delay = AUTO_COMPILE_IDLE_MS; this.composing = false; this.key = ''; this.consumed = ''
  }
  edit(inspect: () => boolean, count = true) {
    this.pause()
    const now = Date.now()
    this.recent = this.recent.filter(time => now - time <= 5000)
    if (count) this.recent = [...this.recent.slice(-2), now]
    this.editedAt = now; this.delay = this.recent.length >= 3 ? BURST_IDLE_MS : AUTO_COMPILE_IDLE_MS
    this.inspect = inspect; this.consumed = ''
  }
  composition(active: boolean) {
    this.pause(); this.composing = active
    if (!active && this.editedAt !== undefined) this.editedAt = Date.now()
  }
  schedule(key: string, blocked: boolean, start: () => void, inspectInitial?: () => boolean) {
    this.pause()
    if (!key || blocked || this.composing || key === this.consumed) return
    if (this.key !== key && this.editedAt === undefined) {
      this.editedAt = Date.now(); this.inspect = inspectInitial; this.delay = AUTO_COMPILE_IDLE_MS
    }
    this.key = key
    const since = this.editedAt ?? Date.now()
    const fire = () => {
      this.timer = undefined
      if (this.composing || this.key !== key || this.consumed === key) return
      const remaining = UNFINISHED_IDLE_MS - (Date.now() - since)
      if (remaining > 0 && this.inspect?.()) { this.delay = UNFINISHED_IDLE_MS; this.inspect = undefined; this.timer = setTimeout(fire, remaining); return }
      this.consume(key); start()
    }
    this.timer = setTimeout(fire, Math.max(0, since + this.delay - Date.now()))
  }
  consume(key: string) { this.pause(); this.consumed = key; this.editedAt = undefined; this.inspect = undefined }
  supersede(job: RunningCompile | null, serial: number, key: string, enabled: boolean) {
    if (!job || job.serial !== serial || job.mode !== 'auto' || job.cancelled || (enabled && job.key === key)) return false
    job.cancelled = true
    return true
  }
}

/** 在真正启动前比较源码，与保存序号和选区无关。新打开/关闭的干净文件仍以磁盘版本为准。 */
export interface SnapshotFile { text?: string; revision: string; dirty: boolean }
export interface CompileSnapshot { scope: string; files: Map<string, SnapshotFile> }
export function sameCompileSnapshot(a: CompileSnapshot, b: CompileSnapshot): boolean {
  if (a.scope !== b.scope || a.files.size !== b.files.size) return false
  for (const [id, previous] of a.files) {
    const next = b.files.get(id)
    if (!next) return false
    if (previous.text !== undefined && next.text !== undefined) {
      if (previous.text !== next.text) return false
    } else if (previous.dirty || next.dirty || previous.revision !== next.revision) return false
  }
  return true
}
