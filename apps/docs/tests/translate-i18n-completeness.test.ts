import { describe, expect, it } from 'vitest'
import { readFileSync, readdirSync } from 'node:fs'
import { join } from 'node:path'
import {
  TRANSLATE_LANGS,
  appLangKey,
  ribbonLangKey,
} from '../src/renderer/components/translate-langs'

import { LANGS as LOCALES } from '@neuprose/i18n'

const DOCS_APP = join(__dirname, '..', 'src', 'renderer', 'i18n', 'app')
const DOCS_RIBBON = join(__dirname, '..', 'src', 'renderer', 'i18n', 'ribbon')
const SLIDES_RIBBON = join(__dirname, '..', '..', 'slides', 'src', 'renderer', 'i18n', 'ribbon')

function keysIn(dir: string, file: string, family: 'appLang' | 'ribbonLang'): string[] {
  const src = readFileSync(join(dir, file), 'utf8')
  return [...src.matchAll(new RegExp(`\\b${family}[A-Za-z]+:`, 'g'))].map((m) =>
    m[0].replace(':', ''),
  )
}

function expectComplete(dir: string, family: 'appLang' | 'ribbonLang', label: string) {
  for (const locale of LOCALES) {
    const present = new Set(keysIn(dir, `${locale}.ts`, family))
    const missing = TRANSLATE_LANGS.map((l) =>
      family === 'appLang' ? appLangKey(l.code) : ribbonLangKey(l.code),
    ).filter((k) => !present.has(k))
    expect(missing, `${label}/${locale}.ts is missing ${missing.length}`).toEqual([])
  }
}

describe('translate target strings exist for every locale', () => {
  it('docs: the right-click menu has a name for all 22 languages, in each UI locale', () => {
    expectComplete(DOCS_APP, 'appLang', 'docs app i18n')
  })

  it('docs: the ribbon dropdown has a name for all 22 languages, in each UI locale', () => {
    expectComplete(DOCS_RIBBON, 'ribbonLang', 'docs ribbon i18n')
  })

  it('slides: the ribbon dropdown has a name for all 22 languages, in each UI locale', () => {
    expectComplete(SLIDES_RIBBON, 'ribbonLang', 'slides ribbon i18n')
  })
})

describe('no locale file is missing a language the menu offers', () => {
  it('the three i18n trees carry the same number of language names', () => {
    const counts = [
      keysIn(DOCS_APP, 'en.ts', 'appLang').length,
      keysIn(DOCS_RIBBON, 'en.ts', 'ribbonLang').length,
      keysIn(SLIDES_RIBBON, 'en.ts', 'ribbonLang').length,
    ]

    expect(new Set(counts).size).toBe(1)
    expect(counts[0]).toBe(TRANSLATE_LANGS.length)
  })

  it('every locale ships the same set, so no language appears in one UI and not another', () => {
    const baseline = new Set(keysIn(DOCS_APP, 'en.ts', 'appLang'))
    for (const locale of LOCALES) {
      expect(new Set(keysIn(DOCS_APP, `${locale}.ts`, 'appLang'))).toEqual(baseline)
    }
  })
})

describe('the shipped strings are translated, not raw keys or copies', () => {
  it('no locale defines a language name as an empty string', () => {
    for (const dir of [DOCS_APP, DOCS_RIBBON, SLIDES_RIBBON]) {
      for (const locale of LOCALES) {
        const src = readFileSync(join(dir, `${locale}.ts`), 'utf8')
        const empties = [...src.matchAll(/\b(?:app|ribbon)Lang\w+:\s*''/g)]
        expect(empties.length, `${dir}/${locale}.ts`).toBe(0)
      }
    }
  })

  it('zh-TW keeps the traditional forms', () => {
    const src = readFileSync(join(DOCS_APP, 'zh-TW.ts'), 'utf8')

    const italy = '\u7fa9\u5927\u5229'
    const traditional = '\u7e41\u9ad4\u4e2d\u6587'
    const koreanTraditional = '\u97d3\u6587'
    const koreanSimplified = '\u97e9\u6587'

    const row = (key: string) => new RegExp(`${key}:\\s*'[^']*'`).exec(src)?.[0] ?? ''
    expect(row('appLangItalian')).toContain(italy)
    expect(row('appLangTraditionalChinese')).toContain(traditional)
    expect(row('appLangKorean')).toContain(koreanTraditional)
    expect(row('appLangKorean')).not.toContain(koreanSimplified)
  })
})

describe('locale files are in step with each other', () => {
  it('every tree has each UI locale file, so no locale silently misses the new rows', () => {
    for (const dir of [DOCS_APP, DOCS_RIBBON, SLIDES_RIBBON]) {
      expect(readdirSync(dir).filter((f) => f.endsWith('.ts')).length).toBe(LOCALES.length)
    }
  })
})
