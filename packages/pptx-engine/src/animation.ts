import type { Slide, SlideElement } from './types'

export type AnimEffectKind =

  | 'appear'
  | 'fade'
  | 'flyIn'
  | 'wipe'
  | 'wipeDown'
  | 'splitIn'
  | 'bounce'
  | 'flipIn'
  | 'zoom'

  | 'pulse'
  | 'spin'
  | 'grow'
  | 'teeter'

  | 'disappear'
  | 'fadeOut'
  | 'flyOut'
  | 'wipeOut'
  | 'shrink'
  | 'zoomOut'

  | 'motionPath'

  | 'mediaPlay'
  | 'mediaPause'
  | 'mediaStop'

export type AnimTrigger = 'onClick' | 'withPrev' | 'afterPrev'

export type AnimDirection = 'top' | 'bottom' | 'left' | 'right'
export const ANIM_DIRECTIONS: readonly AnimDirection[] = ['top', 'bottom', 'left', 'right']

export const ANIM_TRIGGERS: readonly AnimTrigger[] = ['onClick', 'withPrev', 'afterPrev']
export type AnimClass = 'entrance' | 'emphasis' | 'exit' | 'path' | 'media'

export interface SlideAnimation {

  spid: number
  effect: AnimEffectKind
  trigger: AnimTrigger
  durationMs: number
  delayMs: number

  motionPath?: string

  paragraph?: number

  direction?: AnimDirection

  presetXml?: string

  preset?: { id: number; cls: string; sub: number }

  mediaKind?: 'video' | 'audio'
}

export function isMediaEffect(effect: AnimEffectKind): boolean {
  return effect === 'mediaPlay' || effect === 'mediaPause' || effect === 'mediaStop'
}

export function animClassOf(effect: AnimEffectKind): AnimClass {
  switch (effect) {
    case 'appear':
    case 'fade':
    case 'flyIn':
    case 'wipe':
    case 'wipeDown':
    case 'splitIn':
    case 'bounce':
    case 'flipIn':
    case 'zoom':
      return 'entrance'
    case 'pulse':
    case 'spin':
    case 'grow':
    case 'teeter':
      return 'emphasis'
    case 'motionPath':
      return 'path'
    case 'mediaPlay':
    case 'mediaPause':
    case 'mediaStop':
      return 'media'
    default:
      return 'exit'
  }
}

export function elementSpid(el: SlideElement): number | null {
  const m = /<p:cNvPr\s[^>]*\bid=["'](\d+)["']/.exec(el.anchor.originalXml)
  return m ? Number(m[1]) : null
}

const PRESET: Record<
  AnimEffectKind,
  { id: number; cls: 'entr' | 'emph' | 'exit' | 'path' | 'mediacall'; sub: number }
> = {
  appear: { id: 1, cls: 'entr', sub: 0 },
  fade: { id: 10, cls: 'entr', sub: 0 },
  flyIn: { id: 2, cls: 'entr', sub: 4 },
  wipe: { id: 22, cls: 'entr', sub: 1 },
  wipeDown: { id: 22, cls: 'entr', sub: 4 },
  splitIn: { id: 16, cls: 'entr', sub: 21 },
  bounce: { id: 26, cls: 'entr', sub: 0 },
  flipIn: { id: 30, cls: 'entr', sub: 0 },
  zoom: { id: 23, cls: 'entr', sub: 16 },
  pulse: { id: 26, cls: 'emph', sub: 0 },
  spin: { id: 8, cls: 'emph', sub: 0 },
  grow: { id: 6, cls: 'emph', sub: 0 },
  teeter: { id: 32, cls: 'emph', sub: 0 },
  disappear: { id: 1, cls: 'exit', sub: 0 },
  fadeOut: { id: 10, cls: 'exit', sub: 0 },
  flyOut: { id: 2, cls: 'exit', sub: 4 },
  wipeOut: { id: 22, cls: 'exit', sub: 1 },
  shrink: { id: 30, cls: 'exit', sub: 0 },
  zoomOut: { id: 23, cls: 'exit', sub: 16 },
  motionPath: { id: 0, cls: 'path', sub: 0 },
  mediaPause: { id: 1, cls: 'mediacall', sub: 0 },
  mediaPlay: { id: 2, cls: 'mediacall', sub: 0 },
  mediaStop: { id: 3, cls: 'mediacall', sub: 0 },
}

const MEDIA_CMD: Record<'mediaPlay' | 'mediaPause' | 'mediaStop', string> = {
  mediaPlay: 'playFrom(0.0)',
  mediaPause: 'togglePause',
  mediaStop: 'stop',
}

function mediaEffectFromCmd(cmd: string): AnimEffectKind | null {
  if (cmd.startsWith('playFrom')) return 'mediaPlay'
  if (cmd === 'togglePause') return 'mediaPause'
  if (cmd === 'stop') return 'mediaStop'
  return null
}

export const ANIM_EFFECTS = Object.keys(PRESET) as readonly AnimEffectKind[]

const DIRECTIONAL: ReadonlySet<AnimEffectKind> = new Set(['flyIn', 'flyOut', 'wipe', 'wipeOut'])

const FLY_SUB: Record<AnimDirection, number> = { top: 1, bottom: 4, left: 8, right: 2 }
const WIPE_SUB: Record<AnimDirection, number> = { top: 4, bottom: 1, left: 8, right: 2 }

function presetSubtypeOf(a: SlideAnimation): number {
  if (!a.direction || !DIRECTIONAL.has(a.effect)) return PRESET[a.effect].sub
  return a.effect === 'flyIn' || a.effect === 'flyOut'
    ? FLY_SUB[a.direction]
    : WIPE_SUB[a.direction]
}

function directionFromPreset(effect: AnimEffectKind, sub: number): AnimDirection | undefined {
  if (!DIRECTIONAL.has(effect)) return undefined
  const table = effect === 'flyIn' || effect === 'flyOut' ? FLY_SUB : WIPE_SUB
  return (Object.keys(table) as AnimDirection[]).find((d) => table[d] === sub)
}

function modeledEffect(cls: string, id: number, sub: number): AnimEffectKind | null {
  if (cls === 'path') return 'motionPath'
  if (cls === 'mediacall') return id === 1 ? 'mediaPause' : id === 3 ? 'mediaStop' : 'mediaPlay'

  const bySub: Record<string, AnimEffectKind> = {
    'entr:22:1': 'wipe',
    'entr:22:4': 'wipe',
  }
  const exact: Record<string, AnimEffectKind> = {
    'entr:1': 'appear',
    'entr:10': 'fade',
    'entr:2': 'flyIn',
    'entr:22': 'wipe',
    'entr:16': 'splitIn',
    'entr:26': 'bounce',
    'entr:30': 'flipIn',
    'entr:23': 'zoom',
    'emph:26': 'pulse',
    'emph:8': 'spin',
    'emph:6': 'grow',
    'emph:32': 'teeter',
    'exit:1': 'disappear',
    'exit:10': 'fadeOut',
    'exit:2': 'flyOut',
    'exit:22': 'wipeOut',
    'exit:30': 'shrink',
    'exit:23': 'zoomOut',
  }
  return bySub[`${cls}:${id}:${sub}`] ?? exact[`${cls}:${id}`] ?? null
}

function effectFromPreset(cls: string, id: number, sub: number): AnimEffectKind {
  const hit = modeledEffect(cls, id, sub)
  if (hit) return hit
  if (cls === 'exit') return 'fadeOut'
  if (cls === 'emph') return 'pulse'
  return 'fade'
}

const NODE_TYPE: Record<AnimTrigger, string> = {
  onClick: 'clickEffect',
  withPrev: 'withEffect',
  afterPrev: 'afterEffect',
}

interface IdGen {
  next: () => number
}

function tgtElXml(a: SlideAnimation): string {
  const inner =
    a.paragraph == null
      ? `<p:spTgt spid="${a.spid}"/>`
      : `<p:spTgt spid="${a.spid}"><p:txEl><p:pgRg st="${a.paragraph}" end="${a.paragraph}"/></p:txEl></p:spTgt>`
  return `<p:tgtEl>${inner}</p:tgtEl>`
}

function setVisibilityXml(gen: IdGen, tgt: string, visible: boolean, delayMs: number): string {
  return (
    '<p:set><p:cBhvr>' +
    `<p:cTn id="${gen.next()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${delayMs}"/></p:stCondLst></p:cTn>` +
    tgt +
    '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>' +
    `</p:cBhvr><p:to><p:strVal val="${visible ? 'visible' : 'hidden'}"/></p:to></p:set>`
  )
}

function keyframeAnimXml(
  gen: IdGen,
  tgt: string,
  dur: number,
  attr: string,
  frames: Array<[tm: number, val: string]>,
): string {
  const tavs = frames
    .map(([tm, val]) => `<p:tav tm="${tm}"><p:val><p:strVal val="${val}"/></p:val></p:tav>`)
    .join('')
  return (
    '<p:anim calcmode="lin" valueType="num">' +
    `<p:cBhvr additive="base"><p:cTn id="${gen.next()}" dur="${dur}" fill="hold"/>` +
    tgt +
    `<p:attrNameLst><p:attrName>${attr}</p:attrName></p:attrNameLst></p:cBhvr>` +
    `<p:tavLst>${tavs}</p:tavLst></p:anim>`
  )
}

function moveAnimXml(
  gen: IdGen,
  tgt: string,
  dur: number,
  attr: 'ppt_x' | 'ppt_y',
  from: string,
  to: string,
): string {
  return keyframeAnimXml(gen, tgt, dur, attr, [
    [0, from],
    [100000, to],
  ])
}

export const DEFAULT_MOTION_PATH = 'M 0 0 L 0.25 0'

function flyOffscreen(d: AnimDirection): { x: string; y: string } {
  switch (d) {
    case 'top':
      return { x: '#ppt_x', y: '0-#ppt_h/2' }
    case 'left':
      return { x: '0-#ppt_w/2', y: '#ppt_y' }
    case 'right':
      return { x: '1+#ppt_w/2', y: '#ppt_y' }
    default:
      return { x: '#ppt_x', y: '1+#ppt_h/2' }
  }
}

const WIPE_IN_FILTER: Record<AnimDirection, string> = {
  top: 'down',
  bottom: 'up',
  left: 'right',
  right: 'left',
}
const WIPE_OUT_FILTER: Record<AnimDirection, string> = {
  top: 'up',
  bottom: 'down',
  left: 'left',
  right: 'right',
}

function motionAnimXml(gen: IdGen, tgt: string, dur: number, path: string): string {
  const p = path.trim() || DEFAULT_MOTION_PATH
  const pathAttr = /\bE$/.test(p) ? p : `${p} E`
  return (
    `<p:animMotion origin="layout" path="${pathAttr}" pathEditMode="relative">` +
    `<p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}" fill="hold"/>` +
    tgt +
    '<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>' +
    '</p:cBhvr></p:animMotion>'
  )
}

function effectBehaviorsXml(gen: IdGen, a: SlideAnimation): string {
  const dur = Math.max(1, Math.round(a.durationMs))
  const target = tgtElXml(a)
  const show = setVisibilityXml(gen, target, true, 0)
  const hideAtEnd = setVisibilityXml(gen, target, false, Math.max(0, dur - 1))
  switch (a.effect) {
    case 'mediaPlay':
    case 'mediaPause':
    case 'mediaStop':
      return (
        `<p:cmd type="call" cmd="${MEDIA_CMD[a.effect]}"><p:cBhvr>` +
        `<p:cTn id="${gen.next()}" dur="1" fill="hold"/>${target}</p:cBhvr></p:cmd>`
      )
    case 'appear':
      return show
    case 'fade':
      return (
        show +
        `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}"/>${target}</p:cBhvr></p:animEffect>`
      )
    case 'flyIn': {
      const off = flyOffscreen(a.direction ?? 'bottom')
      return (
        show +
        moveAnimXml(gen, target, dur, 'ppt_x', off.x, '#ppt_x') +
        moveAnimXml(gen, target, dur, 'ppt_y', off.y, '#ppt_y')
      )
    }
    case 'wipe':
      return (
        show +
        `<p:animEffect transition="in" filter="wipe(${WIPE_IN_FILTER[a.direction ?? 'bottom']})"><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}"/>${target}</p:cBhvr></p:animEffect>`
      )
    case 'wipeDown':
      return (
        show +
        `<p:animEffect transition="in" filter="wipe(down)"><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}"/>${target}</p:cBhvr></p:animEffect>`
      )
    case 'splitIn':
      return (
        show +
        `<p:animEffect transition="in" filter="split(inHorizontal)"><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}"/>${target}</p:cBhvr></p:animEffect>`
      )
    case 'bounce':

      return (
        show +
        keyframeAnimXml(gen, target, dur, 'ppt_y', [
          [0, '#ppt_y-0.25'],
          [55000, '#ppt_y'],
          [70000, '#ppt_y-0.08'],
          [85000, '#ppt_y'],
          [92000, '#ppt_y-0.03'],
          [100000, '#ppt_y'],
        ])
      )
    case 'flipIn':

      return (
        show +
        `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}"/>${target}</p:cBhvr></p:animEffect>` +
        `<p:animScale><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}" fill="hold"/>${target}</p:cBhvr>` +
        '<p:from x="0" y="100000"/><p:to x="100000" y="100000"/></p:animScale>'
      )
    case 'zoom':
      return (
        show +
        `<p:animScale><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}" fill="hold"/>${target}</p:cBhvr>` +
        '<p:from x="0" y="0"/><p:to x="100000" y="100000"/></p:animScale>'
      )
    case 'pulse':
      return (
        `<p:animScale><p:cBhvr><p:cTn id="${gen.next()}" dur="${Math.max(1, Math.round(dur / 2))}" autoRev="1" fill="hold"/>${target}</p:cBhvr>` +
        '<p:by x="106000" y="106000"/></p:animScale>'
      )
    case 'spin':
      return (
        `<p:animRot by="21600000"><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}" fill="hold"/>${target}` +
        '<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>'
      )
    case 'grow':
      return (
        `<p:animScale><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}" fill="hold"/>${target}</p:cBhvr>` +
        '<p:by x="150000" y="150000"/></p:animScale>'
      )
    case 'teeter':

      return keyframeAnimXml(gen, target, dur, 'ppt_r', [
        [0, '#ppt_r'],
        [12500, '#ppt_r-9'],
        [37500, '#ppt_r+9'],
        [62500, '#ppt_r-6'],
        [87500, '#ppt_r+3'],
        [100000, '#ppt_r'],
      ])
    case 'disappear':
      return setVisibilityXml(gen, target, false, 0)
    case 'fadeOut':
      return (
        `<p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}"/>${target}</p:cBhvr></p:animEffect>` +
        hideAtEnd
      )
    case 'flyOut': {
      const off = flyOffscreen(a.direction ?? 'bottom')
      return (
        moveAnimXml(gen, target, dur, 'ppt_x', '#ppt_x', off.x) +
        moveAnimXml(gen, target, dur, 'ppt_y', '#ppt_y', off.y) +
        hideAtEnd
      )
    }
    case 'wipeOut':
      return (
        `<p:animEffect transition="out" filter="wipe(${WIPE_OUT_FILTER[a.direction ?? 'bottom']})"><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}"/>${target}</p:cBhvr></p:animEffect>` +
        hideAtEnd
      )
    case 'shrink':

      return (
        `<p:animScale><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}" fill="hold"/>${target}</p:cBhvr>` +
        '<p:from x="100000" y="100000"/><p:to x="1000" y="1000"/></p:animScale>' +
        `<p:animRot by="-5400000"><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}" fill="hold"/>${target}` +
        '<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>' +
        hideAtEnd
      )
    case 'zoomOut':
      return (
        `<p:animScale><p:cBhvr><p:cTn id="${gen.next()}" dur="${dur}" fill="hold"/>${target}</p:cBhvr>` +
        '<p:from x="100000" y="100000"/><p:to x="1000" y="1000"/></p:animScale>' +
        hideAtEnd
      )
    case 'motionPath':
      return motionAnimXml(gen, target, dur, a.motionPath ?? DEFAULT_MOTION_PATH)
  }
}

interface Placed {
  a: SlideAnimation
  startMs: number
  grpId: number
}

function placeAnims(
  anims: SlideAnimation[],
  grpBase?: Map<number, number>,
): Array<{ auto: boolean; items: Placed[] }> {
  const groups: Array<{ auto: boolean; items: Placed[] }> = []
  const grpCount = new Map<number, number>(grpBase ?? [])
  let prevStart = 0
  let prevEnd = 0
  for (const a of anims) {
    if (a.trigger === 'onClick' || groups.length === 0) {
      groups.push({ auto: a.trigger !== 'onClick', items: [] })
      prevStart = 0
      prevEnd = 0
    }
    const base = a.trigger === 'afterPrev' ? prevEnd : a.trigger === 'withPrev' ? prevStart : 0
    const start = base + Math.max(0, Math.round(a.delayMs))

    const grpId = grpCount.get(a.spid) ?? 0
    if (!isMediaEffect(a.effect)) grpCount.set(a.spid, grpId + 1)
    groups[groups.length - 1]!.items.push({ a, startMs: start, grpId })
    prevStart = start
    prevEnd = start + Math.max(1, Math.round(a.durationMs))
  }
  return groups
}

function effectParXml(gen: IdGen, p: Placed): string {
  if (p.a.presetXml) return placePresetXml(gen, p)
  const preset = PRESET[p.a.effect]
  return (
    '<p:par>' +
    `<p:cTn id="${gen.next()}" presetID="${preset.id}" presetClass="${preset.cls}" presetSubtype="${presetSubtypeOf(p.a)}" fill="hold" grpId="${p.grpId}" nodeType="${NODE_TYPE[p.a.trigger]}">` +
    `<p:stCondLst><p:cond delay="${p.startMs}"/></p:stCondLst>` +
    `<p:childTnLst>${effectBehaviorsXml(gen, p.a)}</p:childTnLst>` +
    '</p:cTn></p:par>'
  )
}

function readPresetOrigDurMs(xml: string): number {
  let dur = 0
  const durRe = /\bdur="(\d+)"/g
  let dm: RegExpExecArray | null
  while ((dm = durRe.exec(xml)) !== null) dur = Math.max(dur, Number(dm[1]))
  if (/\bautoRev="1"/.test(xml)) dur *= 2
  return dur
}

function placePresetXml(gen: IdGen, p: Placed): string {
  let xml = p.a.presetXml!.replace(
    /(<p:cTn\b[^>]*?\bid=")\d+(")/g,
    (_m, a, b) => `${a}${gen.next()}${b}`,
  )
  xml = xml.replace(/<p:cTn\b[^>]*>/, (open) => {
    let o = open.replace(/\s(?:grpId|nodeType)="[^"]*"/g, '')
    o = o.replace(/>$/, ` grpId="${p.grpId}" nodeType="${NODE_TYPE[p.a.trigger]}">`)
    return o
  })
  xml = xml.replace(
    /(<p:stCondLst><p:cond\b[^>]*?\bdelay=")[^"]*(")/,
    (_m, a, b) => `${a}${p.startMs}${b}`,
  )

  const targetDur = Math.max(0, Math.round(p.a.durationMs))
  const origDur = readPresetOrigDurMs(p.a.presetXml!)
  if (
    !isMediaEffect(p.a.effect) &&
    p.a.effect !== 'appear' &&
    p.a.effect !== 'disappear' &&
    origDur > 1 &&
    targetDur > 0 &&
    targetDur !== origDur
  ) {
    const ratio = targetDur / origDur
    xml = xml.replace(/\bdur="(\d+)"/g, (full, raw) => {
      const n = Number(raw)
      if (!Number.isFinite(n) || n <= 1) return full
      return `dur="${Math.max(1, Math.round(n * ratio))}"`
    })
  }
  return xml
}

function groupParXml(gen: IdGen, g: { auto: boolean; items: Placed[] }): string {
  const effects = g.items.map((p) => effectParXml(gen, p)).join('')
  return (
    '<p:par>' +
    `<p:cTn id="${gen.next()}" fill="hold">` +
    `<p:stCondLst><p:cond delay="${g.auto ? '0' : 'indefinite'}"/></p:stCondLst>` +
    '<p:childTnLst><p:par>' +
    `<p:cTn id="${gen.next()}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>` +
    `<p:childTnLst>${effects}</p:childTnLst></p:cTn>` +
    '</p:par></p:childTnLst></p:cTn></p:par>'
  )
}

function bldPsXml(all: SlideAnimation[]): string {
  const anims = all.filter((a) => !isMediaEffect(a.effect))
  const paraSpids = new Set(anims.filter((a) => a.paragraph != null).map((a) => a.spid))
  const bldSeen = new Set<string>()
  return anims
    .map((a, i) => {
      if (paraSpids.has(a.spid)) {
        const key = `p:${a.spid}`
        if (bldSeen.has(key)) return ''
        bldSeen.add(key)

        return `<p:bldP spid="${a.spid}" grpId="0" uiExpand="1" build="p"/>`
      }

      const before = anims.slice(0, i).filter((x) => x.spid === a.spid).length
      const key = `${a.spid}:${before}`
      if (bldSeen.has(key)) return ''
      bldSeen.add(key)
      return `<p:bldP spid="${a.spid}" grpId="${before}"/>`
    })
    .join('')
}

function mediaNodeXml(gen: IdGen, spid: number, kind: 'video' | 'audio'): string {
  const tag = kind === 'video' ? 'p:video' : 'p:audio'
  return (
    `<${tag}><p:cMediaNode vol="80000">` +
    `<p:cTn id="${gen.next()}" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>` +
    '<p:endCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst></p:cTn>' +
    `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cMediaNode></${tag}>`
  )
}

function missingMediaNodesXml(gen: IdGen, anims: SlideAnimation[], existing: string): string {
  const seen = new Set<number>()
  let out = ''
  for (const a of anims) {
    if (!isMediaEffect(a.effect) || !a.mediaKind || seen.has(a.spid)) continue
    seen.add(a.spid)
    const has = [...existing.matchAll(/<p:(?:video|audio)>[\s\S]*?<\/p:(?:video|audio)>/g)].some(
      (m) => new RegExp(`<p:spTgt spid="${a.spid}"`).test(m[0]),
    )
    if (!has) out += mediaNodeXml(gen, a.spid, a.mediaKind)
  }
  return out
}

export function buildTimingXml(anims: SlideAnimation[]): string {
  if (anims.length === 0) return ''
  let idCounter = 0
  const gen: IdGen = { next: () => ++idCounter }
  const rootId = gen.next()
  const seqId = gen.next()

  const groupXml = placeAnims(anims)
    .map((g) => groupParXml(gen, g))
    .join('')

  const bldPs = bldPsXml(anims)
  const mediaNodes = missingMediaNodesXml(gen, anims, '')

  return (
    '<p:timing><p:tnLst><p:par>' +
    `<p:cTn id="${rootId}" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>` +
    '<p:seq concurrent="1" nextAc="seek">' +
    `<p:cTn id="${seqId}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${groupXml}</p:childTnLst></p:cTn>` +
    '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>' +
    '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>' +
    `</p:seq>${mediaNodes}</p:childTnLst></p:cTn>` +
    '</p:par></p:tnLst>' +
    (bldPs ? `<p:bldLst>${bldPs}</p:bldLst>` : '') +
    '</p:timing>'
  )
}

const TIMING_RE = /<p:timing\b[^>]*\/>|<p:timing\b[^>]*>[\s\S]*?<\/p:timing>/

function mainSeqSpan(timing: string): { start: number; end: number } | null {
  const m = /<p:cTn\b[^>]*\bnodeType="mainSeq"[^>]*>/.exec(timing)
  if (!m) return null
  const start = m.index + m[0].length
  return { start, end: findCTnEnd(timing, start) }
}

function rootChildTnLstEmpty(timing: string): boolean {
  const rootM = /<p:cTn\b[^>]*\bnodeType="tmRoot"[^>]*>/.exec(timing)
  if (!rootM) return true
  const childOpen = timing.indexOf('<p:childTnLst>', rootM.index + rootM[0].length)
  if (childOpen < 0) return true
  const childClose = findBalancedClose(timing, childOpen, 'p:childTnLst')
  if (childClose < 0) return true
  return !timing.slice(childOpen + '<p:childTnLst>'.length, childClose).trim()
}

function rebuildBldLst(timing: string, anims: SlideAnimation[]): string {
  const ours = bldPsXml(anims)
  const bldOpen = /<p:bldLst\b[^>]*>/.exec(timing)
  if (!bldOpen) {
    if (!ours) return timing
    const tEnd = timing.lastIndexOf('</p:timing>')
    if (tEnd < 0) return timing
    return timing.slice(0, tEnd) + `<p:bldLst>${ours}</p:bldLst>` + timing.slice(tEnd)
  }
  const close = findBalancedClose(timing, bldOpen.index, 'p:bldLst')
  if (close < 0) return timing
  const inner = timing.slice(bldOpen.index + bldOpen[0].length, close)
  const kept = inner.replace(/<p:bldP\b[^>]*\/>|<p:bldP\b[^>]*>[\s\S]*?<\/p:bldP>/g, '')
  const newInner = ours + kept
  const replacement = newInner ? `<p:bldLst>${newInner}</p:bldLst>` : ''
  return timing.slice(0, bldOpen.index) + replacement + timing.slice(close + '</p:bldLst>'.length)
}

function rebuildTimingPreservingXml(timing: string, anims: SlideAnimation[]): string | null {
  const seqCtnM = /<p:cTn\b[^>]*\bnodeType="mainSeq"[^>]*>/.exec(timing)
  let newTiming: string
  if (anims.length === 0) {
    if (!seqCtnM) return rebuildBldLst(timing, anims)
    const seqStart = timing.lastIndexOf('<p:seq', seqCtnM.index)
    if (seqStart < 0) return null
    const seqClose = findBalancedClose(timing, seqStart, 'p:seq')
    if (seqClose < 0) return null
    newTiming = timing.slice(0, seqStart) + timing.slice(seqClose + '</p:seq>'.length)
    newTiming = rebuildBldLst(newTiming, anims)
    return rootChildTnLstEmpty(newTiming) ? '' : newTiming
  }

  const gen = makeGenAfterMaxId(timing)
  const groupXml = placeAnims(anims)
    .map((g) => groupParXml(gen, g))
    .join('')
  if (seqCtnM) {
    const childOpen = timing.indexOf('<p:childTnLst>', seqCtnM.index + seqCtnM[0].length)
    if (childOpen < 0) return null
    const childClose = findBalancedClose(timing, childOpen, 'p:childTnLst')
    if (childClose < 0) return null
    newTiming =
      timing.slice(0, childOpen + '<p:childTnLst>'.length) + groupXml + timing.slice(childClose)
  } else {

    const rootM = /<p:cTn\b[^>]*\bnodeType="tmRoot"[^>]*>/.exec(timing)
    if (!rootM) return null
    const childOpen = timing.indexOf('<p:childTnLst>', rootM.index + rootM[0].length)
    if (childOpen < 0) return null
    const childClose = findBalancedClose(timing, childOpen, 'p:childTnLst')
    if (childClose < 0) return null
    const seqXml =
      '<p:seq concurrent="1" nextAc="seek">' +
      `<p:cTn id="${gen.next()}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${groupXml}</p:childTnLst></p:cTn>` +
      '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>' +
      '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>' +
      '</p:seq>'
    newTiming = timing.slice(0, childClose) + seqXml + timing.slice(childClose)
  }
  newTiming = appendMissingMediaNodes(newTiming, anims, gen)
  return rebuildBldLst(newTiming, anims)
}

function appendMissingMediaNodes(timing: string, anims: SlideAnimation[], gen: IdGen): string {
  const rootM = /<p:cTn\b[^>]*\bnodeType="tmRoot"[^>]*>/.exec(timing)
  if (!rootM) return timing
  const childOpen = timing.indexOf('<p:childTnLst>', rootM.index + rootM[0].length)
  if (childOpen < 0) return timing
  const childClose = findBalancedClose(timing, childOpen, 'p:childTnLst')
  if (childClose < 0) return timing
  const add = missingMediaNodesXml(gen, anims, timing.slice(childOpen, childClose))
  return add ? timing.slice(0, childClose) + add + timing.slice(childClose) : timing
}

export function patchSlideTimingXml(bodySuffix: string, anims: SlideAnimation[]): string {
  const timingM = TIMING_RE.exec(bodySuffix)
  if (timingM) {
    const rebuilt = rebuildTimingPreservingXml(timingM[0], anims)
    if (rebuilt != null)
      return (
        bodySuffix.slice(0, timingM.index) +
        rebuilt +
        bodySuffix.slice(timingM.index + timingM[0].length)
      )
  }
  const stripped = bodySuffix.replace(TIMING_RE, '')
  if (anims.length === 0) return stripped
  const xml = buildTimingXml(anims)

  const ext = stripped.lastIndexOf('<p:extLst')
  const sldEnd = stripped.lastIndexOf('</p:sld>')
  const at = ext >= 0 ? ext : sldEnd
  if (at < 0) return stripped
  return stripped.slice(0, at) + xml + stripped.slice(at)
}

function findCTnEnd(xml: string, openEnd: number): number {
  const re = /<p:cTn\b[^>]*?(\/?)>|<\/p:cTn>/g
  re.lastIndex = openEnd
  let depth = 1
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if (m[0] === '</p:cTn>') {
      depth--
      if (depth === 0) return m.index
    } else if (m[1] !== '/') {
      depth++
    }
  }
  return xml.length
}

export function readSlideTimingXml(bodySuffix: string): SlideAnimation[] {
  const timing = TIMING_RE.exec(bodySuffix)?.[0]
  if (!timing) return []

  const seq = mainSeqSpan(timing)
  if (!seq) return []
  const out: SlideAnimation[] = []
  const re = /<p:cTn\b([^>]*\bpresetClass="[^"]*"[^>]*)>/g
  re.lastIndex = seq.start
  let m: RegExpExecArray | null
  let prevStart = 0
  let prevEnd = 0
  while ((m = re.exec(timing)) !== null && m.index < seq.end) {
    const attrs = m[1]!
    const cls = /\bpresetClass="([^"]*)"/.exec(attrs)?.[1] ?? 'entr'
    const pid = Number(/\bpresetID="(\d+)"/.exec(attrs)?.[1] ?? '0')
    const psub = Number(/\bpresetSubtype="(\d+)"/.exec(attrs)?.[1] ?? '0')
    const nodeType = /\bnodeType="([^"]*)"/.exec(attrs)?.[1] ?? 'clickEffect'
    const trigger: AnimTrigger =
      nodeType === 'withEffect' ? 'withPrev' : nodeType === 'afterEffect' ? 'afterPrev' : 'onClick'
    const bodyEnd = findCTnEnd(timing, re.lastIndex)
    const body = timing.slice(re.lastIndex, bodyEnd)
    re.lastIndex = bodyEnd

    const spidM = /<p:spTgt\s[^>]*\bspid="(\d+)"/.exec(body)
    if (!spidM) continue
    const spid = Number(spidM[1])

    const startMs = Number(/^\s*<p:stCondLst><p:cond delay="(\d+)"/.exec(body)?.[1] ?? '0')

    let durationMs = 0
    const durRe = /\bdur="(\d+)"/g
    let dm: RegExpExecArray | null
    while ((dm = durRe.exec(body)) !== null) durationMs = Math.max(durationMs, Number(dm[1]))

    if (/\bautoRev="1"/.test(body)) durationMs *= 2
    let effect = effectFromPreset(cls, pid, psub)
    let modeled = modeledEffect(cls, pid, psub) != null
    if (cls === 'mediacall') {

      const cmd = /<p:cmd\b[^>]*\bcmd="([^"]*)"/.exec(body)?.[1] ?? ''
      effect = mediaEffectFromCmd(cmd) ?? effect
      if (cmd.startsWith('playFrom') && cmd !== MEDIA_CMD.mediaPlay) modeled = false
    }
    if (effect === 'appear' || effect === 'disappear' || isMediaEffect(effect)) durationMs = 0
    const parStart = timing.lastIndexOf('<p:par', m.index)
    const parClose = parStart >= 0 ? findBalancedClose(timing, parStart, 'p:par') : -1

    if (trigger === 'onClick') {
      prevStart = 0
      prevEnd = 0
    }
    const base = trigger === 'afterPrev' ? prevEnd : trigger === 'withPrev' ? prevStart : 0
    const delayMs = Math.max(0, startMs - base)
    prevStart = startMs
    prevEnd = startMs + Math.max(1, durationMs)

    const anim: SlideAnimation = { spid, effect, trigger, durationMs, delayMs }
    const direction = directionFromPreset(effect, psub)
    if (direction && psub !== PRESET[effect].sub) anim.direction = direction
    if (!modeled && parStart >= 0 && parClose >= 0) {
      anim.presetXml = timing.slice(parStart, parClose + '</p:par>'.length)
      anim.preset = { id: pid, cls, sub: psub }
    }
    const pgM = /<p:pgRg\s[^>]*\bst="(\d+)"/.exec(body)
    if (pgM) anim.paragraph = Number(pgM[1])
    if (effect === 'motionPath') {

      const path = /<p:animMotion\b[^>]*\bpath="([^"]*)"/.exec(body)?.[1]
      anim.motionPath = (path ?? DEFAULT_MOTION_PATH).replace(/\s*E$/, '').trim()
    }
    out.push(anim)
  }
  return out
}

function animEq(x: SlideAnimation, y: SlideAnimation): boolean {
  return (
    x.spid === y.spid &&
    x.effect === y.effect &&
    x.trigger === y.trigger &&
    x.durationMs === y.durationMs &&
    x.delayMs === y.delayMs &&
    (x.motionPath ?? null) === (y.motionPath ?? null) &&
    (x.paragraph ?? null) === (y.paragraph ?? null) &&
    (x.direction ?? null) === (y.direction ?? null) &&
    (x.presetXml ?? null) === (y.presetXml ?? null)
  )
}

function findBalancedClose(xml: string, openStart: number, tag: string): number {
  const re = new RegExp(`<${tag}\\b[^>]*?(/?)>|</${tag}>`, 'g')
  re.lastIndex = openStart
  let depth = 0
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if (m[0].startsWith(`</`)) {
      depth--
      if (depth === 0) return m.index
    } else if (m[1] !== '/') {
      depth++
    }
  }
  return -1
}

function nthEffectParSpan(timing: string, n: number): { start: number; end: number } | null {
  const seq = mainSeqSpan(timing)
  if (!seq) return null
  const re = /<p:cTn\b[^>]*\bpresetClass="[^"]*"[^>]*>/g
  re.lastIndex = seq.start
  let m: RegExpExecArray | null
  let i = 0
  while ((m = re.exec(timing)) !== null && m.index < seq.end) {
    if (i++ < n) {
      re.lastIndex = findCTnEnd(timing, re.lastIndex)
      continue
    }
    const parStart = timing.lastIndexOf('<p:par', m.index)
    if (parStart < 0) return null
    const closeAt = findBalancedClose(timing, parStart, 'p:par')
    if (closeAt < 0) return null
    return { start: parStart, end: closeAt + '</p:par>'.length }
  }
  return null
}

function absStarts(anims: SlideAnimation[]): number[] {
  const out: number[] = []
  let prevStart = 0
  let prevEnd = 0
  for (const a of anims) {
    if (a.trigger === 'onClick') {
      prevStart = 0
      prevEnd = 0
    }
    const base = a.trigger === 'afterPrev' ? prevEnd : a.trigger === 'withPrev' ? prevStart : 0
    const start = base + Math.max(0, Math.round(a.delayMs))
    out.push(start)
    prevStart = start
    prevEnd = start + Math.max(1, Math.round(a.durationMs))
  }
  return out
}

function makeGenAfterMaxId(timing: string): IdGen {
  let maxId = 0
  for (const m of timing.matchAll(/\bid="(\d+)"/g)) maxId = Math.max(maxId, Number(m[1]))
  let c = maxId
  return { next: () => ++c }
}

function appendBldPs(timing: string, items: Placed[]): string {
  const seen = new Set<string>()
  for (const m of timing.matchAll(/<p:bldP\b[^>]*\bspid="(\d+)"[^>]*\bgrpId="(\d+)"/g)) {
    seen.add(`${m[1]}:${m[2]}`)
  }

  const paraSeen = new Set<string>()
  for (const m of timing.matchAll(/<p:bldP\b[^>]*\bspid="(\d+)"[^>]*\bbuild="p"/g))
    paraSeen.add(m[1]!)
  const parts: string[] = []
  for (const p of items) {
    if (p.a.paragraph != null) {
      const k = String(p.a.spid)
      if (paraSeen.has(k)) continue
      paraSeen.add(k)
      parts.push(`<p:bldP spid="${p.a.spid}" grpId="${p.grpId}" uiExpand="1" build="p"/>`)
    } else {
      const k = `${p.a.spid}:${p.grpId}`
      if (seen.has(k)) continue
      seen.add(k)
      parts.push(`<p:bldP spid="${p.a.spid}" grpId="${p.grpId}"/>`)
    }
  }
  const add = parts.join('')
  if (!add) return timing
  const bldEnd = timing.lastIndexOf('</p:bldLst>')
  if (bldEnd >= 0) return timing.slice(0, bldEnd) + add + timing.slice(bldEnd)
  const tEnd = timing.lastIndexOf('</p:timing>')
  if (tEnd < 0) return timing
  return timing.slice(0, tEnd) + `<p:bldLst>${add}</p:bldLst>` + timing.slice(tEnd)
}

export function patchSlideTimingIncrementalXml(
  bodySuffix: string,
  anims: SlideAnimation[],
): string | null {
  const timingM = TIMING_RE.exec(bodySuffix)
  if (!timingM) return null
  const timing = timingM[0]
  const old = readSlideTimingXml(bodySuffix)
  if (!old.length || !anims.length) return null
  const splice = (newTiming: string) =>
    bodySuffix.slice(0, timingM.index) + newTiming + bodySuffix.slice(timingM.index + timing.length)

  if (anims.length > old.length && old.every((o, i) => animEq(o, anims[i]!))) {
    const added = anims.slice(old.length)
    if (added[0]!.trigger !== 'onClick') return null

    const kindBySpid = new Map<number, number>()
    for (const a of anims)
      kindBySpid.set(a.spid, (kindBySpid.get(a.spid) ?? 0) | (a.paragraph == null ? 1 : 2))
    if (added.some((a) => kindBySpid.get(a.spid) === 3)) return null
    const seqM = /<p:cTn\b[^>]*\bnodeType="mainSeq"[^>]*>/.exec(timing)
    if (!seqM) return null
    const childOpen = timing.indexOf('<p:childTnLst>', seqM.index + seqM[0].length)
    if (childOpen < 0) return null
    const childClose = findBalancedClose(timing, childOpen, 'p:childTnLst')
    if (childClose < 0) return null

    const gen = makeGenAfterMaxId(timing)
    const grpBase = new Map<number, number>()
    for (const a of old) {
      if (!isMediaEffect(a.effect)) grpBase.set(a.spid, (grpBase.get(a.spid) ?? 0) + 1)
    }
    const groups = placeAnims(added, grpBase)
    const groupsXml = groups.map((g) => groupParXml(gen, g)).join('')
    let newTiming = timing.slice(0, childClose) + groupsXml + timing.slice(childClose)
    newTiming = appendMissingMediaNodes(newTiming, added, gen)
    newTiming = appendBldPs(
      newTiming,
      groups.flatMap((g) => g.items.filter((p) => !isMediaEffect(p.a.effect))),
    )
    return splice(newTiming)
  }

  if (anims.length === old.length) {
    const diffIdx = anims.flatMap((a, i) => (animEq(a, old[i]!) ? [] : [i]))
    if (diffIdx.length !== 1) return null
    const i = diffIdx[0]!
    const o = old[i]!
    const a = anims[i]!

    if (o.trigger !== a.trigger || o.spid !== a.spid) return null
    if ((o.paragraph ?? null) !== (a.paragraph ?? null)) return null
    const next = anims[i + 1]
    if (next && next.trigger !== 'onClick') return null
    const span = nthEffectParSpan(timing, i)
    if (!span) return null
    const gen = makeGenAfterMaxId(timing)

    const origGrpId = /\bgrpId="(\d+)"/.exec(timing.slice(span.start, span.end))?.[1]
    const grpId =
      origGrpId != null
        ? Number(origGrpId)
        : anims.slice(0, i).filter((x) => x.spid === a.spid && !isMediaEffect(x.effect)).length
    const par = effectParXml(gen, { a, startMs: absStarts(anims)[i]!, grpId })
    return splice(timing.slice(0, span.start) + par + timing.slice(span.end))
  }

  return null
}

export function setSlideAnimations(slide: Slide, anims: SlideAnimation[]): void {
  slide.bodySuffix =
    patchSlideTimingIncrementalXml(slide.bodySuffix, anims) ??
    patchSlideTimingXml(slide.bodySuffix, anims)
  slide.structureDirty = true
}

export function getSlideAnimations(slide: Slide): SlideAnimation[] {
  return readSlideTimingXml(slide.bodySuffix)
}

function enclosingTagSpan(
  xml: string,
  at: number,
  tag: string,
): { start: number; end: number } | null {
  const re = new RegExp(`<${tag}\\b[^>]*>|</${tag}>`, 'g')
  const stack: number[] = []
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if (m[0][1] !== '/') {
      if (!m[0].endsWith('/>')) stack.push(m.index)
    } else {
      const start = stack.pop()
      if (start === undefined) return null
      if (start <= at && at < re.lastIndex) return { start, end: re.lastIndex }
    }
  }
  return null
}

function wrappedBy(xml: string, at: number, tag: string): boolean {
  let from = at
  for (;;) {
    const open = xml.lastIndexOf(`<${tag}`, from)
    if (open < 0) return false
    const gt = xml.indexOf('>', open)
    if (gt < 0) return false
    if (xml[gt - 1] === '/') {
      from = open - 1
      continue
    }
    return xml.indexOf(`</${tag}>`, gt) > at
  }
}

function isTriggerRef(xml: string, at: number): boolean {
  return wrappedBy(xml, at, 'p:cond')
}

const MAX_TIMING_COLLAPSE_PASSES = 64

export function pruneTimingForSpids(slide: Slide, spids: ReadonlySet<number>): boolean {
  if (!spids.size) return false
  const timing = /<p:timing>[\s\S]*?<\/p:timing>/.exec(slide.bodySuffix)?.[0]
  if (!timing) return false
  let xml = timing
  let changed = false
  const spTgt = /<p:spTgt spid="(\d+)"/g
  let from = 0
  for (;;) {
    spTgt.lastIndex = from
    let removed = false
    let blockedAt = Infinity
    let hit: RegExpExecArray | null
    while ((hit = spTgt.exec(xml)) !== null) {
      if (!spids.has(Number(hit[1]))) continue
      const at = hit.index
      let span: { start: number; end: number } | null = null
      if (isTriggerRef(xml, at)) {
        const seq = enclosingTagSpan(xml, at, 'p:seq')
        if (seq) {
          const head = xml.slice(seq.start, seq.start + 400)
          if (head.includes('nodeType="interactiveSeq"')) span = seq
        }
      }
      if (!span) {
        const candidates = ['p:video', 'p:audio', 'p:par']
          .map((t) => enclosingTagSpan(xml, at, t))
          .filter((sp): sp is { start: number; end: number } => sp !== null)
          .sort((a, b) => a.end - a.start - (b.end - b.start))
        span =
          candidates.find(
            (sp) =>
              ![...xml.slice(sp.start, sp.end).matchAll(/<p:spTgt spid="(\d+)"/g)].some(
                (m) => !spids.has(Number(m[1])),
              ),
          ) ?? null
      }
      if (!span) {
        blockedAt = Math.min(blockedAt, at)
        continue
      }
      xml = xml.slice(0, span.start) + xml.slice(span.end)
      changed = true
      removed = true
      from = Math.min(span.start, blockedAt)
      break
    }
    if (!removed) break
  }
  for (const id of spids) {
    const re = new RegExp(
      `<p:bldP spid="${id}"[^>]*/>|<p:bldP spid="${id}"[^>]*>[\\s\\S]*?</p:bldP>`,
      'g',
    )
    if (re.test(xml)) {
      xml = xml.replace(re, '')
      changed = true
    }
  }
  if (!changed) return false
  xml = xml.replace(/<p:bldLst\s*\/>|<p:bldLst\s*>\s*<\/p:bldLst>/g, '')
  if (/<p:spTgt\b/.test(xml)) {
    for (let pass = 0; pass < MAX_TIMING_COLLAPSE_PASSES; pass++) {
      const prev = xml
      xml = xml.replace(/<p:par\b[^>]*>(?:(?!<p:par\b|<\/p:par>)[\s\S])*?<\/p:par>/g, (blk) =>
        /<p:spTgt\b/.test(blk) ? blk : '',
      )
      if (xml === prev) break
    }
  }
  slide.bodySuffix =
    /<p:spTgt\b/.test(xml) || /<p:bldDgm\b/.test(xml)
      ? slide.bodySuffix.replace(timing, xml)
      : slide.bodySuffix.replace(timing, '')
  slide.structureDirty = true
  return true
}

export function cNvPrIdsInXml(xml: string): Set<number> {
  const out = new Set<number>()
  for (const m of xml.matchAll(/<p:cNvPr\b[^>]*?\bid=["'](\d+)["']/g)) out.add(Number(m[1]))
  return out
}
