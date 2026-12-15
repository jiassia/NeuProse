import { describe, expect, it } from 'vitest'
import { strings } from '../src/renderer/i18n/strings'

const OUTLINE_KEYS = [
  'outline',
  'outlineAdd',
  'outlineRename',
  'outlineDelete',
  'outlineNewTitle',
  'outlineEdit',
  'outlineGenerated',
] as const

describe('the outline strings', () => {
  it.each(OUTLINE_KEYS)('translates %s in both Chinese interfaces', (key) => {
    expect(strings.zh[key]).toMatch(/\p{Script=Han}/u)
    expect(strings['zh-TW'][key]).toMatch(/\p{Script=Han}/u)
    expect(strings.en[key]).not.toMatch(/\p{Script=Han}/u)
  })
})
