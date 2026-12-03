export interface SkillFrontmatter {
  name: string
  description: string

  body: string

  extra: Record<string, string>
}

export const SKILL_FORMAT_TOKENS: readonly string[] = [

  'docx',
  'doc',
  'xlsx',
  'xls',
  'xlsm',
  'csv',
  'pptx',
  'ppt',
  'pdf',
  'markdown',
  'html',
  'htm',
  'epub',
  'rtf',
  'odt',
  'ods',
  'odp',

  'word',
  'excel',
  'powerpoint',

  'spreadsheet',
  'workbook',
  'presentation',
  'deck',
  'slide',
  'slides',
  'handout',
  'brochure',
  'invoice',
  'resume',
  'memo',
  'newsletter',
]

export const SKILL_FORMAT_PHRASES: readonly string[] = [

  '\u6587\u6863',
  '\u6587\u7a3f',
  '\u8868\u683c',
  '\u5de5\u4f5c\u7c3f',
  '\u5e7b\u706f\u7247',
  '\u6f14\u793a\u6587\u7a3f',
  '\u7b80\u62a5',
  '\u62a5\u8868',
  '\u7b80\u5386',
  '\u53d1\u7968',

  '\u6587\u66f8',
  '\u30b9\u30e9\u30a4\u30c9',
  '\u30d7\u30ec\u30bc\u30f3',
  '\u8868\u8a08\u7b97',
  '\u8cc7\u6599',

  '\ubb38\uc11c',
  '\uc2a4\ud504\ub808\ub4dc\uc2dc\ud2b8',
  '\ud504\ub808\uc820\ud14c\uc774\uc158',
  '\uc2ac\ub77c\uc774\ub4dc',
]

export interface SkillRelevance {

  relevant: boolean

  matched: string[]
}

export function classifySkill(name: string, description: string): SkillRelevance {
  const haystack = ` ${name} ${description} `.toLowerCase()

  const words = haystack.match(/[a-z0-9]+(?:\.[a-z0-9]+)*/g) ?? []
  const seen = new Set<string>()
  for (const word of words) {

    const bare = word.replace(/^\./, '').split('.')
    for (const part of bare) {
      if (!part) continue
      if (SKILL_FORMAT_TOKENS.includes(part)) seen.add(part)
    }
  }
  for (const phrase of SKILL_FORMAT_PHRASES) {
    if (haystack.includes(phrase)) seen.add(phrase)
  }
  return { relevant: seen.size > 0, matched: [...seen].sort() }
}

export function parseSkillFrontmatter(source: string): SkillFrontmatter | null {
  const text = source.replace(/^\uFEFF/, '')

  const open = /^---[ \t]*\r?\n/.exec(text)
  if (!open) return null
  const afterOpen = text.slice(open[0].length)

  const close = /^---[ \t]*(\r?\n|$)/m.exec(afterOpen)
  if (!close) return null

  const block = afterOpen.slice(0, close.index)
  const body = afterOpen.slice(close.index + close[0].length)

  const flat: Record<string, string> = {}
  let lastKey: string | null = null
  for (const raw of block.split(/\r?\n/)) {
    const line = raw.replace(/\s+$/, '')
    if (!line.trim() || line.trimStart().startsWith('#')) continue
    const kv = /^([A-Za-z0-9_.-]+):[ \t]*(.*)$/.exec(line)

    if (kv) {
      lastKey = kv[1]!
      flat[lastKey] = unquote(kv[2]!.trim())
    } else if (lastKey && /^[ \t]/.test(raw)) {

      flat[lastKey] = `${flat[lastKey]} ${line.trim()}`.trim()
    }
  }

  const name = flat.name?.trim()
  const description = flat.description?.trim()
  if (!name || !description) return null

  const extra: Record<string, string> = {}
  for (const [k, v] of Object.entries(flat)) {
    if (k !== 'name' && k !== 'description') extra[k] = v
  }
  return { name, description, body: body.replace(/^\s*\n/, ''), extra }
}

function unquote(value: string): string {
  if (
    (value.startsWith('"') && value.endsWith('"') && value.length > 1) ||
    (value.startsWith("'") && value.endsWith("'") && value.length > 1)
  ) {
    return value.slice(1, -1).replace(/''/g, "'")
  }
  return value
}
