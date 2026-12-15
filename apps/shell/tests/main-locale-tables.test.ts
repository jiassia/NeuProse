import { LANGS } from '@neuprose/i18n'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { strings } from '../src/renderer/src/strings'

const source = readFileSync(join(__dirname, '../src/main/index.ts'), 'utf8')

function localeBlock(locale: string): string {
  const start = source.search(new RegExp(`\\n {2}${locale}: \\{`))
  if (start < 0) throw new Error(`no ${locale} block in the main-process locale table`)
  const rest = source.slice(start + 1)
  const end = rest.search(/\n {2}\S+: \{/)
  return end < 0 ? rest : rest.slice(0, end)
}

function filterMarkdownIn(locale: string): string {
  const value = localeBlock(locale).match(/filterMarkdown: '([^']*)'/)?.[1]
  if (value === undefined) throw new Error(`no filterMarkdown in the ${locale} block`)
  return value
}

describe('the text-file dialog filter', () => {
  it.each([
    ['zh', '文本文件 (Markdown, TXT, JSON)'],
    ["'zh-TW'", '文字檔 (Markdown, TXT, JSON)'],
    ['en', 'Text Files (Markdown, TXT, JSON)'],
  ])('localizes the Markdown filter for %s', (key, label) => {
    expect(filterMarkdownIn(key)).toBe(label)
  })
})

describe('the File > New menu label', () => {
  it.each(LANGS)('matches the home-screen Markdown research note label in %s', (locale) => {
    const key = locale === 'zh-TW' ? "'zh-TW'" : locale
    const label = localeBlock(key).match(/menuNewMarkdown: '([^']*)'/)?.[1]
    expect(label).toBe(strings[locale].newMarkdown)
  })
})
