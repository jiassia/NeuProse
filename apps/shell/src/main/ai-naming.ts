const MAX_NAME_LENGTH = 60

export const NAMING_MAX_TOKENS = 2048

const RESERVED_STEMS = new Set([
  'con',
  'prn',
  'aux',
  'nul',
  'com1',
  'com2',
  'com3',
  'com4',
  'com5',
  'com6',
  'com7',
  'com8',
  'com9',
  'lpt1',
  'lpt2',
  'lpt3',
  'lpt4',
  'lpt5',
  'lpt6',
  'lpt7',
  'lpt8',
  'lpt9',
])

export function sanitizeFileStem(raw: string): string {
  let name =
    raw

      .replace(/[\r\n]+/g, ' ')
      .replace(/^[\s"'`#*\-–—•>]+/, '')
      .replace(/["'`]+$/, '')

      .split(/[/\\]/)
      .pop() ?? ''

  if (/^[^.]{2,}\.[A-Za-z0-9]{1,8}$/.test(name) || /^.{3,}\.[A-Za-z0-9]{1,8}$/.test(name)) {
    name = name.replace(/\.[A-Za-z0-9]{1,8}$/, '')
  }

  name = name.replace(/[<>:"|?*]/g, ' ')


  // eslint-disable-next-line no-control-regex
  name = name.replace(/[\u0000-\u001f\u007f]/g, ' ')
  name = name.replace(/\s+/g, ' ').trim()

  name = name.replace(/^\.+/, '').trim()
  if (name.length > MAX_NAME_LENGTH) {

    const head = name.slice(0, MAX_NAME_LENGTH + 1)
    const lastSpace = head.lastIndexOf(' ')
    name =
      lastSpace > MAX_NAME_LENGTH / 2
        ? head.slice(0, lastSpace).trim()
        : head.slice(0, MAX_NAME_LENGTH).trim()
  }

  name = name.replace(/[.\s]+$/, '')

  if (RESERVED_STEMS.has(name.toLowerCase())) name = `${name}-file`
  return name
}

export function buildNamingInstruction(content: string, lang: string): string {
  return [
    'Give this document a file name. Reply with the name only: no quotes, no extension, no path, no explanation.',
    `Write it in ${lang}. Use 2-6 words.`,
    'Base it on what the document is actually about, not on a generic description of its format.',
    '',
    'Document:',
    content,
  ].join('\n')
}

export function excerptForNaming(content: string, limit = 4000): string {
  const collapsed = content.replace(/\n{3,}/g, '\n\n').trim()
  if (collapsed.length <= limit) return collapsed
  return `${collapsed.slice(0, limit)}\n…`
}
