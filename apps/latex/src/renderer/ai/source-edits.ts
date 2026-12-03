import { AgentWorkspaceAuthorityError } from '@neuprose/electron-utils/agent-workspace-wire'

export interface PatchInput { from?: number; to?: number; startLine?: number; endLine?: number; oldText: string; newText: string }
export interface Patch { from: number; to: number; oldText: string; newText: string }
export interface Limits { from: number; to: number }
export const normalized = (text: string) => text.replace(/\r\n/g, '\n')
const reject = (code: string, message: string): never => { throw new AgentWorkspaceAuthorityError(code, message, 'none') }
const offsets = (text: string) => [0, ...Array.from(text.matchAll(/\n/g), match => match.index! + 1)]

export function locatePatches(inputs: PatchInput[], text: string, scope: Limits, revision: string): Patch[] {
  const lines = offsets(text)
  return inputs.map((patch, failedEditIndex) => {
    const { from, to, startLine, endLine } = patch
    const oldText = normalized(patch.oldText), newText = normalized(patch.newText)
    const error = (code: string, message: string, extra = {}) => reject(code, `${message} ${JSON.stringify({ failedEditIndex, revision, totalLines: lines.length, totalChars: text.length, ...extra })}`)
    if ((from === undefined) !== (to === undefined) || (from !== undefined && (startLine !== undefined || endLine !== undefined)))
      return error('INVALID_ARGUMENT', '坐标必须成对提供，不可混用行区间。')
    if ((from !== undefined && (to! < from || to! > text.length)) || (startLine ?? 1) > (endLine ?? lines.length) || (endLine ?? 1) > lines.length)
      return error('INVALID_ARGUMENT', '补丁区间越界。')
    let lo = scope.from, hi = scope.to
    if (from !== undefined) {
      if (from < lo || to! > hi) return error('RANGE_DENIED', '位置超出已授权选区。')
      const split = (at: number) => /[\uD800-\uDBFF]/.test(text.charAt(at - 1)) && /[\uDC00-\uDFFF]/.test(text.charAt(at))
      if (split(from) || split(to!)) return error('INVALID_ARGUMENT', '坐标切断了 UTF-16 代理对。')
      if (text.slice(from, to) === oldText) return { from, to: to!, oldText, newText }
      if (!oldText) return error('REVISION_CONFLICT', '空原文不能纠偏。')
      lo = Math.max(lo, from - 300); hi = Math.min(hi, from + 300 + oldText.length)
    } else {
      if (!text && !oldText && inputs.length === 1 && lo === 0 && hi === 0) return { from: 0, to: 0, oldText, newText }
      if (!oldText) return error('INVALID_ARGUMENT', '省略坐标时必须提供非空原文。')
      if (startLine !== undefined) lo = Math.max(lo, lines[startLine - 1]!)
      if (endLine !== undefined) hi = Math.min(hi, lines[endLine] ?? text.length)
      if (lo >= hi) return error('RANGE_DENIED', '行范围与已授权区域不相交。')
    }
    const area = text.slice(lo, hi), candidates: number[] = []
    let distance = Infinity
    for (let at = area.indexOf(oldText); at >= 0; at = area.indexOf(oldText, at + 1)) {
      const absolute = lo + at, d = from === undefined ? 0 : Math.abs(absolute - from)
      if (d < distance) { distance = d; candidates.length = 0 }
      if (d === distance && candidates.length < 20) candidates.push(absolute)
    }
    if (candidates.length !== 1) return error('REVISION_CONFLICT', candidates.length ? '原文有多处等距匹配，请缩小范围。' : '未找到原文。', {
      ...(from !== undefined ? { actual: text.slice(from, Math.min(to!, from + 120)) } : {}),
      candidateLines: candidates.map(at => text.slice(0, at).split('\n').length),
    })
    return { from: candidates[0]!, to: candidates[0]! + oldText.length, oldText, newText }
  })
}

export function batchLiteral(text: string, scope: Limits, search: string, replacement: string): Patch[] {
  if (!search) return reject('INVALID_ARGUMENT', '批量替换需要非空搜索文本。')
  const source = text.slice(scope.from, scope.to), patches: Patch[] = []
  for (let at = source.indexOf(search); at >= 0; at = source.indexOf(search, at + search.length)) {
    if (patches.length >= 1000) return reject('PAYLOAD_LIMIT', '替换匹配超过 1000 处，请缩小范围。')
    patches.push({ from: scope.from + at, to: scope.from + at + search.length, oldText: search, newText: replacement })
  }
  return patches
}

export async function batchRegex(text: string, scope: Limits, search: string, replacement: string): Promise<Patch[]> {
  if (!search) return reject('INVALID_ARGUMENT', '正则表达式不得为空。')
  // 隔离用户提供的表达式，超时后终止 worker；只传入授权选区的文本。
  const worker = new Worker(new URL('./regex-worker.ts', import.meta.url), { type: 'module' })
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    return await new Promise<Patch[]>((resolve, rejectPromise) => {
      const error = (code: string, message: string) => rejectPromise(new AgentWorkspaceAuthorityError(code, message, 'none'))
      timer = setTimeout(() => error('TIMEOUT', '正则匹配超时。'), 1500)
      worker.onerror = () => error('HOST_UNAVAILABLE', '正则工作线程不可用。')
      worker.onmessage = event => event.data.error ? error('INVALID_ARGUMENT', event.data.error) : resolve(event.data.patches)
      worker.postMessage({ source: text.slice(scope.from, scope.to), offset: scope.from, search, replacement })
    })
  } finally { clearTimeout(timer); worker.terminate() }
}
