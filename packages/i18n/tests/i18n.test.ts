import { describe, expect, it } from 'vitest'
import {
  createI18n,
  format,
  htmlDir,
  htmlLang,
  isLang,
  isRtlLang,
  LANGS,
  macShortcutsToWin,
  normalizeLang,
  type Params,
} from '../src/index'

describe('normalizeLang', () => {
  it('maps zh variants to zh', () => {
    expect(normalizeLang('zh')).toBe('zh')
    expect(normalizeLang('zh-CN')).toBe('zh')
    expect(normalizeLang('zh-Hans-CN')).toBe('zh')
  })

  it('maps traditional-script zh variants to zh-TW', () => {
    expect(normalizeLang('zh-TW')).toBe('zh-TW')
    expect(normalizeLang('ZH-TW')).toBe('zh-TW')
    expect(normalizeLang('zh-Hant')).toBe('zh-TW')
    expect(normalizeLang('zh-Hant-TW')).toBe('zh-TW')
    expect(normalizeLang('zh-HK')).toBe('zh-TW')
    expect(normalizeLang('zh-MO')).toBe('zh-TW')
  })

  it.each(['ja-JP', 'ko-KR', 'fr-CA', 'de-DE', 'ar-SA', 'he-IL', 'vi', 'tr'])(
    'falls back to English for %s',
    (tag) => expect(normalizeLang(tag)).toBe('en'),
  )

  it('maps everything else (and missing) to en', () => {
    expect(normalizeLang('en-US')).toBe('en')
    expect(normalizeLang('en_US')).toBe('en')
    expect(normalizeLang('sv-SE')).toBe('en')
    expect(normalizeLang('')).toBe('en')
    expect(normalizeLang(undefined)).toBe('en')
    expect(normalizeLang(null)).toBe('en')
  })

  it('requires a BCP-47 boundary after the language code', () => {
    expect(normalizeLang('deleted')).toBe('en')
    expect(normalizeLang('french')).toBe('en')
    expect(normalizeLang('thread')).toBe('en')
    expect(normalizeLang('italian')).toBe('en')
    expect(normalizeLang('hebrew')).toBe('en')
    expect(normalizeLang('zhish')).toBe('en')
  })
})

describe('isLang', () => {
  it('accepts only supported languages', () => {
    expect(isLang('zh')).toBe(true)
    expect(isLang('en')).toBe(true)
    expect(LANGS).toEqual(['zh', 'zh-TW', 'en'])
    expect(isLang('ja')).toBe(false)
    expect(isLang('zh-TW')).toBe(true)
    expect(isLang('zh-CN')).toBe(false)
    expect(isLang(42)).toBe(false)
  })
})

describe('htmlLang', () => {
  it('maps every supported language to a BCP-47 tag', () => {
    expect(htmlLang('zh')).toBe('zh-CN')
    expect(htmlLang('en')).toBe('en-US')
    expect(htmlLang('zh-TW')).toBe('zh-TW')
    for (const lang of LANGS) expect(htmlLang(lang)).toMatch(/^[a-z]{2}-[A-Z]{2}$/)
  })
})

describe('format', () => {
  it('fills placeholders and keeps unknown ones', () => {
    expect(format('已选 {n} 项', { n: 3 })).toBe('已选 3 项')
    expect(format('{a} and {b}', { a: 'x' })).toBe('x and {b}')
    expect(format('no params')).toBe('no params')
  })

  it('leaves the placeholder in place for a nullish param value', () => {

    expect(format('Deleted {n} files', { n: undefined } as unknown as Params)).toBe(
      'Deleted {n} files',
    )
    expect(format('Deleted {n} files', { n: null } as unknown as Params)).toBe('Deleted {n} files')
  })

  it('does not leak prototype properties into placeholders', () => {
    expect(format('{toString}', {})).toBe('{toString}')
    expect(format('{constructor} and {valueOf}', {})).toBe('{constructor} and {valueOf}')
    expect(format('{n}', { n: 1 })).toBe('1')
  })
})

describe('macShortcutsToWin', () => {
  it('rewrites single-modifier chords', () => {
    expect(macShortcutsToWin('剪切 (⌘X)')).toBe('剪切 (Ctrl+X)')
    expect(macShortcutsToWin('Save (⌘S).')).toBe('Save (Ctrl+S).')
    expect(macShortcutsToWin('⌘1')).toBe('Ctrl+1')
  })

  it('rewrites multi-modifier chords in Ctrl, Alt, Shift order', () => {
    expect(macShortcutsToWin('⇧⌘G')).toBe('Ctrl+Shift+G')
    expect(macShortcutsToWin('⌘⇧V')).toBe('Ctrl+Shift+V')
    expect(macShortcutsToWin('⌥⌘I')).toBe('Ctrl+Alt+I')
    expect(macShortcutsToWin('⌥⇧⌘Z')).toBe('Ctrl+Alt+Shift+Z')
  })

  it('dedupes command and control into one Ctrl', () => {
    expect(macShortcutsToWin('⌃⌘F')).toBe('Ctrl+F')
  })

  it('handles function keys, arrows and named keys', () => {
    expect(macShortcutsToWin('⇧F5')).toBe('Shift+F5')
    expect(macShortcutsToWin('⌘⇧↑')).toBe('Ctrl+Shift+↑')
    expect(macShortcutsToWin('⌘⇧⌫')).toBe('Ctrl+Shift+Backspace')
    expect(macShortcutsToWin('⌫')).toBe('Backspace')
    expect(macShortcutsToWin('⌦')).toBe('Delete')
    expect(macShortcutsToWin('⏎')).toBe('Enter')
    expect(macShortcutsToWin('↩')).toBe('Enter')
    expect(macShortcutsToWin('␣')).toBe('Space')
  })

  it('keeps the Ctrl side of dual-platform listings', () => {
    expect(macShortcutsToWin('⌘/Ctrl+Enter 发送')).toBe('Ctrl+Enter 发送')
    expect(macShortcutsToWin('⌘/Strg+Eingabetaste')).toBe('Strg+Eingabetaste')
  })

  it('rewrites modifier+word combos and bare modifiers', () => {
    expect(macShortcutsToWin('⌘+Click to follow')).toBe('Ctrl+Click to follow')
    expect(macShortcutsToWin('按住 ⌘ 并单击')).toBe('按住 Ctrl 并单击')
  })

  it('keeps a chord embedded before non-Latin text intact', () => {
    expect(macShortcutsToWin('⌘S로 저장')).toBe('Ctrl+S로 저장')
  })

  it('leaves strings without Mac symbols untouched', () => {
    const plain = 'Ctrl+S saves the file'
    expect(macShortcutsToWin(plain)).toBe(plain)
    expect(macShortcutsToWin('文件')).toBe('文件')
  })
})

describe('shortcut rewrite order', () => {
  it('rewrites the template before interpolation so values keep their glyphs', () => {
    const template = 'Saved {name} (⌘S)'
    const params = { name: 'Plan ⇧Final.xlsx' }
    expect(format(macShortcutsToWin(template), params)).toBe('Saved Plan ⇧Final.xlsx (Ctrl+S)')
    expect(macShortcutsToWin(format(template, params))).toBe('Saved Plan Shift+Final.xlsx (Ctrl+S)')
  })
})

describe('createI18n', () => {
  const t = createI18n({
    zh: { hello: '你好 {name}', plain: '文件' },
    en: { hello: 'Hello {name}', plain: 'Files' },
    'zh-TW': { hello: '你好 {name}', plain: '檔案' },
  })

  it('translates per language with interpolation', () => {
    expect(t('zh', 'hello', { name: '世界' })).toBe('你好 世界')
    expect(t('en', 'hello', { name: 'world' })).toBe('Hello world')
    expect(t('en', 'plain')).toBe('Files')
    expect(t('zh-TW', 'plain')).toBe('檔案')
  })

  it('falls back en -> zh -> key for a missing entry', () => {
    const partial = createI18n({
      zh: { a: 'zh-a', b: 'zh-b', c: 'zh-c' },
      en: { a: 'en-a', b: 'en-b' },
      'zh-TW': { a: 'tw-a' },
    } as unknown as Parameters<typeof createI18n>[0])
    expect(partial('zh-TW', 'a')).toBe('tw-a')
    expect(partial('zh-TW', 'b')).toBe('en-b')
    expect(partial('zh-TW', 'c')).toBe('zh-c')
    expect(partial('zh-TW', 'd' as 'a')).toBe('d')
    expect(partial(normalizeLang('vi'), 'a')).toBe('en-a')
  })
})

describe('interface direction', () => {
  it.each([...LANGS, 'ar', 'he', null, undefined])('uses LTR for %s after fallback', (lang) => {
    expect(isRtlLang(lang)).toBe(false)
    expect(htmlDir(lang)).toBe('ltr')
  })
})
