import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

const source = readFileSync(join(__dirname, '../src/main/markdown-main.ts'), 'utf8')

function localeBlock(locale: string): string {
  const start = source.search(new RegExp(`\\n {2}'?${locale}'?: \\{`))
  if (start < 0) throw new Error(`no ${locale} block in the dialog locale table`)
  const rest = source.slice(start + 1)
  const end = rest.search(/\n {2}\S+: \{/)
  return end < 0 ? rest : rest.slice(0, end)
}

function filterMarkdownIn(locale: string): string {
  const value = localeBlock(locale).match(/filterMarkdown: '([^']*)'/)?.[1]
  if (value === undefined) throw new Error(`no filterMarkdown in the ${locale} block`)
  return value
}

describe('the text-file save-dialog filter', () => {
  it.each([
    ['zh', '文本文件 (Markdown, TXT, JSON)'],
    ['zh-TW', '文字檔 (Markdown, TXT, JSON)'],
    ['en', 'Text Files (Markdown, TXT, JSON)'],
  ])('uses the translated filter for %s', (locale, expected) => {
    expect(filterMarkdownIn(locale)).toBe(expected)
  })
})
