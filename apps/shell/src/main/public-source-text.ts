import { RuntimeError } from '../../../../packages/agent-runtime/src/types'
import { fetchWithSsrfGuard } from '../../../../packages/electron-utils/src/safe-remote-url'
import { pdfToTextPages } from '@neuprose/file-parse'

export function publicHttpsSourceUrl(value: unknown): value is string {
  if (typeof value !== 'string' || !value.trim() || value.length > 1000) return false
  try {
    const url = new URL(value)
    return url.protocol === 'https:' && !url.username && !url.password && !url.port
  } catch {
    return false
  }
}

type SourceSegment = { text: string; page?: number; location?: string }
export type Source = { title: string; text: string; url?: string; segments?: SourceSegment[]; representation?: 'pdf' | 'html' | 'text' }

export const normalizeSourceText = (text: string) => text.normalize('NFKC').replace(/\s+/g, ' ').trim()
const textFromHtml = (html: string) =>
  html
    .replace(/<(script|style|noscript|svg)\b[^>]*>[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&(?:nbsp|ensp|emsp);/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&(?:quot|#34);/gi, '"')
    .replace(/&#(?:x([0-9a-f]{1,6})|(\d{1,7}));/gi, (_match, hex, decimal) => {
      const code = hex ? Number.parseInt(hex, 16) : Number(decimal)
      return code <= 0x10ffff ? String.fromCodePoint(code) : ' '
    })

export function pdfSource(title: string, pages: string[], url?: string, maxCharacters = 44_000): Source {
  let remaining = maxCharacters
  const segments: SourceSegment[] = []
  for (const [index, page] of pages.entries()) {
    const text = normalizeSourceText(page).slice(0, remaining)
    if (text) segments.push({ page: index + 1, text })
    remaining -= text.length
    if (remaining <= 0) break
  }
  if (segments.reduce((count, segment) => count + (segment.text.match(/[\p{L}\p{N}]/gu)?.length ?? 0), 0) < 30)
    throw new Error('PDF 没有可可靠识别的文本层。请提供可选中文字的版本或粘贴规范。')
  return { title, url, text: segments.map(segment => `[PDF page ${segment.page}] ${segment.text}`).join('\n'), segments }
}

function htmlSections(html: string): SourceSegment[] {
  const headings = [...html.matchAll(/<h[1-6]\b[^>]*>([\s\S]*?)<\/h[1-6]>/gi)]
  return headings.flatMap((heading, index) => {
    const location = normalizeSourceText(textFromHtml(heading[1])).slice(0, 100)
    const text = normalizeSourceText(textFromHtml(html.slice(heading.index, headings[index + 1]?.index))).slice(0, 10_000)
    return location && text ? [{ location, text }] : []
  })
}

export async function readPublic(
  url: string,
  signal: AbortSignal,
  options: { allowUrl?: (url: string) => boolean; maxPdfCharacters?: number } = {},
): Promise<Source> {
  const deadline = AbortSignal.timeout(20_000)
  const response = await fetchWithSsrfGuard(url, {
    allowUrl: options.allowUrl,
    signal: AbortSignal.any([signal, deadline]),
  }).catch(() => {
    if (signal.aborted) throw new RuntimeError('TASK_STOPPING', '读取公开来源已取消。')
    throw new RuntimeError(
      deadline.aborted ? 'SOURCE_TIMEOUT' : 'SOURCE_NETWORK_ERROR',
      deadline.aborted ? '公开来源连接超时，未读取全文。' : '连接公开来源失败，未读取全文。',
    )
  })
  if (!response)
    throw new RuntimeError('SOURCE_URL_UNAVAILABLE', '公开来源或跳转地址不可用，未读取全文。')
  if (!response.ok || !response.body || !publicHttpsSourceUrl(response.url)) {
    await response.body?.cancel()
    throw new RuntimeError(
      'SOURCE_HTTP_ERROR',
      '公开来源未返回可读正文（HTTP ' + response.status + '），未读取全文。',
    )
  }
  const mime = response.headers.get('content-type') ?? ''
  const pdf = /^application\/pdf\b/i.test(mime) ||
    (/^application\/octet-stream\b/i.test(mime) && /\.pdf$/i.test(new URL(response.url).pathname))
  if (!pdf && !/^text\/(?:html|plain)\b/i.test(mime)) {
    await response.body.cancel()
    throw new RuntimeError('SOURCE_UNSUPPORTED_FORMAT', '此链接没有返回可读取的网页、文字或 PDF。')
  }
  const reader = response.body.getReader()
  let bytes = 0
  let html = ''
  const chunks: Uint8Array[] = []
  const charset =
    response.headers.get('content-type')?.match(/charset=["']?([\w-]+)/i)?.[1] ?? 'utf-8'
  const decoder = pdf ? undefined : new TextDecoder(charset)
  try {
    for (;;) {
      const chunk = await reader.read()
      if (chunk.done) break
      bytes += chunk.value.byteLength
      if (bytes > (pdf ? 12_000_000 : 2_000_000)) throw new RuntimeError('PAYLOAD_LIMIT', '公开来源超出读取限额。')
      if (decoder) html += decoder.decode(chunk.value, { stream: true })
      else chunks.push(chunk.value)
    }
    if (decoder) html += decoder.decode()
  } catch (error) {
    if (error instanceof RuntimeError) throw error
    if (signal.aborted) throw new RuntimeError('TASK_STOPPING', '读取公开来源已取消。')
    throw new RuntimeError(
      deadline.aborted ? 'SOURCE_TIMEOUT' : 'SOURCE_READ_INTERRUPTED',
      deadline.aborted ? '公开来源读取超时，未核实全文。' : '公开来源读取中断，未核实全文。',
    )
  } finally {
    await reader.cancel().catch(() => undefined)
  }
  if (pdf) {
    const title = new URL(response.url).pathname.split('/').at(-1)?.slice(0, 180) || 'PDF'
    return { ...pdfSource(title, await pdfToTextPages(Buffer.concat(chunks), 100), response.url, options.maxPdfCharacters), representation: 'pdf' }
  }
  if (/^text\/plain\b/i.test(mime)) {
    const text = normalizeSourceText(html).slice(0, 44_000)
    if (!text) throw new Error('公开来源没有可读的正文。')
    return { title: new URL(response.url).hostname, text, url: response.url, representation: 'text' }
  }
  html = html.replace(/<(script|style|noscript|svg)\b[^>]*>[\s\S]*?<\/\1>/gi, ' ')
  const text = normalizeSourceText(textFromHtml(html)).slice(0, 44_000)
  if (!text) throw new Error('公开网页没有可读的正文。')
  return {
    title:
      normalizeSourceText(textFromHtml(html.match(/<title[^>]*>([\s\S]*?)<\/title>/i)?.[1] ?? '')).slice(
        0,
        180,
      ) || new URL(response.url).hostname,
    text,
    url: response.url,
    representation: 'html',
    segments: htmlSections(html),
  }
}
