import { Schema } from '@tiptap/pm/model'
import { describe, expect, it } from 'vitest'
import { normalizeWordCompletion } from '../src/renderer/editor/inline-completion'

describe('Word completion prefix echoes', () => {
  const prefix = '每天晚饭后，我会读十分钟纸质书。读完以后，我会在笔记本里先'
  const continuation = '记录下自己的感受和思考。'

  it('inserts only new text when the model repeats the current paragraph prefix', () => {
    expect(normalizeWordCompletion(prefix + continuation, { prefix })).toBe(continuation)
  })

  it('removes an exact echo of the full multi-paragraph prefix before taking the first line', () => {
    const manuscriptPrefix = `阅读计划\n${prefix}`
    expect(normalizeWordCompletion(`  ${manuscriptPrefix}${continuation}\n另一段`, { prefix: manuscriptPrefix })).toBe(continuation)
  })

  it('recognizes an exact echo starting partway through the paragraph', () => {
    expect(normalizeWordCompletion(`读完以后，我会在笔记本里先${continuation}`, { prefix })).toBe(continuation)
    expect(normalizeWordCompletion(prefix, { prefix })).toBe('')
  })

  it('keeps leading spaces and short repetitions in ordinary insertions', () => {
    expect(normalizeWordCompletion(' a new entry  ', { prefix: 'The next step is to add' })).toBe(' a new entry')
    expect(normalizeWordCompletion('先记录内容。', { prefix })).toBe('先记录内容。')
  })

  it('rejects markup even after removing the echoed prefix', () => {
    expect(normalizeWordCompletion(`${prefix}<p>${continuation}</p>`, { prefix })).toBe('')
  })
})

describe('Word completion document replay', () => {
  const title = '样点观测窗口研究综述'
  const paragraph = '本段是合成验证材料。模拟样点在三种观测窗口中重复采样，逐项核对记录并保留原始数据，用于检查自动排版后的正文格式、分页和对象完整性。'
  const schema = new Schema({ nodes: {
    doc: { content: 'paragraph+' }, paragraph: { content: 'text*' }, text: {},
  } })
  const document = schema.node('doc', null, [title, paragraph].map(text => schema.node('paragraph', null, schema.text(text))))
  const snapshot = { prefix: '下一轮复核时，我们首先需要核对各组的' }

  it('suppresses a complete long paragraph even outside the bounded prefix', () => {
    expect(normalizeWordCompletion(paragraph, snapshot, document)).toBe('')
  })

  it('suppresses a heading followed by a full copied paragraph', () => {
    expect(normalizeWordCompletion(`${title}\n\n摘要\n${paragraph}`, snapshot, document)).toBe('')
  })

  it('retains short exact repeats, excerpts, and new text using repeated words', () => {
    expect(normalizeWordCompletion(title, snapshot, document)).toBe(title)
    expect(normalizeWordCompletion('模拟样点在三种观测窗口中重复采样', snapshot, document)).toBe('模拟样点在三种观测窗口中重复采样')
    expect(normalizeWordCompletion(`${paragraph}记录按窗口整理。`, snapshot, document)).toBe(`${paragraph}记录按窗口整理。`)
  })
})
