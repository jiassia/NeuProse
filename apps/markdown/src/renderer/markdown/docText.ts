export interface DocEnvelope {

  frontmatter: string

  body: string
  eol: '\n' | '\r\n'

  trailingNewline: boolean

  bom: boolean
}

const FENCE = '---'

export function parseDocText(raw: string): DocEnvelope {
  const bom = raw.startsWith('\uFEFF')
  if (bom) raw = raw.slice(1)
  const eol: DocEnvelope['eol'] = raw.includes('\r\n') ? '\r\n' : '\n'
  const text = raw.replace(/\r\n/g, '\n')
  const trailingNewline = text === '' || text.endsWith('\n')

  let frontmatter = ''
  let body = text
  if (text.startsWith(`${FENCE}\n`)) {
    let searchFrom = FENCE.length
    for (;;) {
      const close = text.indexOf(`\n${FENCE}`, searchFrom)
      if (close < 0) break
      const closeEnd = close + 1 + FENCE.length

      if (closeEnd === text.length || text[closeEnd] === '\n') {
        let end = closeEnd
        while (text[end] === '\n') end++
        frontmatter = text.slice(0, end)
        body = text.slice(end)
        break
      }
      searchFrom = close + 1
    }
  }
  return { frontmatter, body, eol, trailingNewline, bom }
}

export function frontmatterInner(raw: string): string {
  if (!raw.startsWith(`${FENCE}\n`)) return ''
  const inner = raw.slice(FENCE.length + 1).replace(/\n+$/, '')
  return inner.endsWith(`\n${FENCE}`) ? inner.slice(0, -(FENCE.length + 1)) : ''
}

export function buildFrontmatterRaw(inner: string): string {
  const trimmed = inner.replace(/^\n+|\n+$/g, '')
  return trimmed === '' ? '' : `${FENCE}\n${trimmed}\n${FENCE}\n\n`
}

export function stripLegacyFencedDivs(body: string): string {
  const lines = body.split('\n')
  const out: string[] = []
  let codeFence: string | null = null
  let openDivs = 0
  for (const line of lines) {
    const fence = /^(`{3,}|~{3,})/.exec(line.trimStart())
    if (codeFence) {
      out.push(line)
      if (fence && fence[1][0] === codeFence[0] && fence[1].length >= codeFence.length) {
        codeFence = null
      }
      continue
    }
    if (fence) {
      codeFence = fence[1]
      out.push(line)
      continue
    }

    const open = /^:::(callout|toggle)\s*(\{.*\})?\s*$/.exec(line)
    if (open) {
      openDivs++
      const summary = open[2] ? /summary="((?:[^"\\]|\\.)*)"/.exec(open[2]) : null
      if (summary?.[1]) out.push(`**${summary[1].replace(/\\"/g, '"')}**`, '')
      continue
    }
    if (openDivs > 0 && /^:::\s*$/.test(line)) {
      openDivs--
      continue
    }
    out.push(line)
  }
  return out.join('\n')
}

export function serializeDocText(envelope: DocEnvelope, body: string): string {
  let text = envelope.frontmatter + body
  if (envelope.trailingNewline) {
    if (text !== '' && !text.endsWith('\n')) text += '\n'
  } else {
    text = text.replace(/\n+$/, '')
  }
  if (envelope.eol === '\r\n') text = text.replace(/\n/g, '\r\n')
  return envelope.bom ? `\uFEFF${text}` : text
}
