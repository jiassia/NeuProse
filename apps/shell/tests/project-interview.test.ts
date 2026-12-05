import { describe, expect, it } from 'vitest'
import { projectInterviewTools } from '../src/main/project-interview'
import type { RuntimeToolContext } from '../../../packages/agent-runtime/src/types'

describe('text interview notes', () => {
  it('keeps actual words separate from interpretations and withholds an invented quote', async () => {
    const turns = [{ id: 'first', text: '暂不确定负责人名字。' }, { id: 'second', text: '更正，首期共259城。跳过姓名。' }]
    let saved = ''
    const defs = projectInterviewTools({ turns: () => turns, saveFile: async (_, content) => { saved = content; return {} } })
    const ctx = { scope: {}, signal: new AbortController().signal } as RuntimeToolContext
    const args = { output: '访谈.md', title: '试点访谈', language: 'zh', unconfirmed: ['负责人姓名'], answers: [
      { turn: 'second', topic: '试点范围', quote: '首期共259城。', interpretation: '采用更正后的范围。' }] }
    expect(await defs[0]!.execute({}, ctx)).toMatchObject({ answers: turns })
    await expect(defs[1]!.execute({ ...args, answers: [{ ...args.answers[0], quote: '董事会批准。' }] }, ctx)).rejects.toThrow('does not match')
    expect(saved).toBe('')
    await defs[1]!.execute(args, ctx)
    expect(saved).toContain('> 首期共259城。')
    expect(saved).toContain('## 待确认\n\n- 负责人姓名')
    expect(saved).toContain('整理意见 — 采用更正后的范围。')
  })
})
