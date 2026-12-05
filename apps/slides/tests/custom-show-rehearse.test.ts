import { recordedSlideTargets } from '../src/shared/rehearsal'
import { estimateNotesSeconds, speakingPlan } from '../src/shared/speaking-plan'
import { describe, expect, it } from 'vitest'
import {
  computePlayOrder,
  finishRehearse,
  formatClock,
  startRehearse,
  switchRehearsePage,
} from '../src/renderer/slideshow-utils'
import {
  patchSlideAdvanceTimeXml,
  patchSlideTransitionXml,
  readSlideAdvanceTimeXml,
} from '@neuprose/pptx-engine'

describe('computePlayOrder (playback order)', () => {
  const slides = [{}, { hidden: true }, {}, {}, { hidden: true }]

  it('default order skips hidden slides', () => {
    expect(computePlayOrder(slides, 0)).toEqual([0, 2, 3])
  })

  it('starting from a hidden slide keeps that slide', () => {
    expect(computePlayOrder(slides, 1)).toEqual([0, 1, 2, 3])
  })

  it('custom show plays in the specified order', () => {
    expect(computePlayOrder(slides, 3, [3, 0, 2])).toEqual([3, 0, 2])
  })

  it('custom show filters out hidden slides and out-of-range indices', () => {
    expect(computePlayOrder(slides, 3, [3, 1, 99, 0])).toEqual([3, 0])
  })

  it('falls back to the starting slide when the result is empty', () => {
    expect(computePlayOrder([{ hidden: true }], 0, [99])).toEqual([0])
  })

  it('returns no order for an out-of-range start slide', () => {
    expect(computePlayOrder([], 0)).toEqual([])
    expect(computePlayOrder([{}, {}], 5)).toEqual([])
    expect(computePlayOrder([{}, {}], -1)).toEqual([])
    expect(computePlayOrder([{}, {}], 1)).toEqual([0, 1])
  })
})

describe('rehearsal timer accumulation', () => {
  it('page turns accumulate the previous slide dwell time; revisiting keeps accumulating', () => {
    let t = startRehearse(3, 0, 1000)
    t = switchRehearsePage(t, 1, 3500)
    expect(t.perPageMs).toEqual([2500, 0, 0])
    t = switchRehearsePage(t, 0, 4000)
    expect(t.perPageMs).toEqual([2500, 500, 0])

    expect(finishRehearse(t, 6000)).toEqual([5, 1, 0])
  })

  it('clock going backwards never produces negatives', () => {
    const t = startRehearse(1, 0, 5000)
    expect(finishRehearse(t, 4000)).toEqual([0])
  })

  it('formatClock outputs m:ss', () => {
    expect(formatClock(0)).toBe('0:00')
    expect(formatClock(65_000)).toBe('1:05')
    expect(formatClock(600_000)).toBe('10:00')
  })
})

describe('advTm (auto-advance time) pptx patch', () => {
  const SUFFIX = '</p:spTree></p:cSld><p:clrMapOvr><a:overrideClrMapping/></p:clrMapOvr></p:sld>'

  it('with no transition effect, creates an empty transition with only advTm, readable back', () => {
    const out = patchSlideAdvanceTimeXml(SUFFIX, 3000)
    expect(out).toContain('</p:clrMapOvr><p:transition advTm="3000"/>')
    expect(readSlideAdvanceTimeXml(out)).toBe(3000)
  })

  it('with an existing transition, adds advTm on its opening tag; ms=null removes it', () => {
    const withFade = patchSlideTransitionXml(SUFFIX, 'fade')
    const out = patchSlideAdvanceTimeXml(withFade, 5000)
    expect(out).toContain('<p:transition advTm="5000"><p:fade/></p:transition>')
    const cleared = patchSlideAdvanceTimeXml(out, null)
    expect(readSlideAdvanceTimeXml(cleared)).toBeNull()
    expect(cleared).toContain('<p:transition><p:fade/></p:transition>')
  })

  it('rewriting overwrites the old value instead of stacking attributes', () => {
    const out = patchSlideAdvanceTimeXml(patchSlideAdvanceTimeXml(SUFFIX, 3000), 8000)
    expect(out.match(/advTm=/g)?.length).toBe(1)
    expect(readSlideAdvanceTimeXml(out)).toBe(8000)
  })

  it('changing the transition keeps advTm; setting it to none keeps it too', () => {
    const timed = patchSlideAdvanceTimeXml(patchSlideTransitionXml(SUFFIX, 'fade'), 4000)
    const pushed = patchSlideTransitionXml(timed, 'push')
    expect(pushed).toContain('<p:push dir="u"/>')
    expect(readSlideAdvanceTimeXml(pushed)).toBe(4000)
    const none = patchSlideTransitionXml(timed, 'none')
    expect(none).toContain('<p:transition advTm="4000"/>')
  })

  it('writes advTm to both Choice/Fallback transitions inside morph AlternateContent', () => {
    const morph = patchSlideTransitionXml(SUFFIX, 'morph')
    const out = patchSlideAdvanceTimeXml(morph, 6000)
    expect(out.match(/advTm="6000"/g)?.length).toBe(2)
    expect(readSlideAdvanceTimeXml(out)).toBe(6000)
  })
})

describe('speaking notes and saved rehearsal identities', () => {
  it('estimates mixed scripts, leaves unprepared slides unknown and separates estimates from measurements', () => {
    const notes = '报'.repeat(220) + ' ' + 'study '.repeat(130) + '\n\n报告.docx: source:run-007'
    expect(estimateNotesSeconds(notes)).toBe(120)
    const plan = speakingPlan([{ slideId: 'A', notes }, { slideId: 'B', notes: '…' }], 1)
    expect(plan).toEqual({ estimates: [{ slideId: 'A', seconds: 120 }, { slideId: 'B', seconds: null }],
      seconds: 120, over: 60, missing: 1, longest: 'A' })
    expect(speakingPlan([], 1)).toMatchObject({ over: 0, longest: null })
  })

  it('writes a recorded take to the same native slides after reorder and refuses a partially missing take', () => {
    const captured = { documentPath: 'talk.pptx', partPaths: ['a.xml', 'b.xml', 'c.xml'] }
    const slides = [{ path: 'b.xml' }, { path: 'a.xml' }]
    const records = [{ slideIndex: 1, ms: 1200 }, { slideIndex: 0, ms: 5400 }]
    expect(recordedSlideTargets(captured, 'talk.pptx', slides, records)).toEqual([{ slideIndex: 0, ms: 1200 }, { slideIndex: 1, ms: 5400 }])
    expect(recordedSlideTargets(captured, 'other.pptx', slides, records)).toBeNull()
    expect(recordedSlideTargets(captured, 'talk.pptx', slides, [...records, { slideIndex: 2, ms: 100 }])).toBeNull()
  })
})
