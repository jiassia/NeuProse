import {
  ensureCreationId,
  materializeSlide,
  patchSlideXml,
  type OpenedPptx,
  type Slide,
} from '@neuprose/pptx-engine'
import { opUsage } from '../op-docs'
import {
  assertXmlSafeStrings,
  GuidedError,
  lookup,
  resolveElement,
  resolveSlide,
  slideDurableId,
  type Op,
  type OpRecord,
  type OpContext,
} from './registry'
import { normalizeLengthUnits } from './units'

function applyStamped(op: Op, ctx: OpContext): OpRecord {
  let slideId: string | undefined
  if (!op.target?.part && op.target?.slide != null) {
    try {
      slideId = slideDurableId(resolveSlide(ctx, op).slide)
    } catch {

    }
  }
  const rec = lookup(op.op).apply(op, ctx)
  return slideId ? { ...rec, slideId } : rec
}

export interface TxnRequest {

  isolation?: 'atomic' | 'per_op'

  dryRun?: boolean

  parts?: Map<string, Slide>
  ops: Op[]
}

export interface OpFailure {
  index: number
  op: Op

  error: string
}

export interface TxnResult {
  applied: boolean
  dryRun?: boolean
  records?: OpRecord[]

  plan?: string[]
  failures?: OpFailure[]
}

interface Snapshot {
  slides: OpenedPptx['deck']['slides']
  entries: Map<string, unknown>
  size: OpenedPptx['deck']['size']
}

function takeSnapshot(opened: OpenedPptx): Snapshot {
  return {
    slides: structuredClone(opened.deck.slides),
    entries: new Map(opened.archive.entries as Map<string, unknown>),
    size: { ...opened.deck.size },
  }
}

function restoreSnapshot(opened: OpenedPptx, snap: Snapshot): void {
  opened.deck.slides = snap.slides
  opened.deck.size = snap.size
  const entries = opened.archive.entries as Map<string, unknown>
  entries.clear()
  for (const [k, v] of snap.entries) entries.set(k, v)
}

function planLine(i: number, op: Op): string {
  const t = op.target ? ` s${op.target.slide}${op.target.el ? `/${op.target.el}` : ''}` : ''
  return `[${i}] ${op.op}${t}`
}

function message(e: unknown): string {
  return e instanceof Error ? e.message : String(e)
}

function hardenTargetIdentity(op: Op, ctx: OpContext): void {
  if (typeof op.target?.el !== 'string') return
  try {
    ensureCreationId(resolveElement(ctx, op, { allowPart: true }).el)
  } catch {

  }
}

function withUsage(op: Op, msg: string): string {
  const usage = op && typeof op.op === 'string' ? opUsage(op.op) : undefined
  return usage ? `${msg}\n${usage}` : msg
}

function flushTouchedParts(opened: OpenedPptx, ctx: OpContext): void {
  if (ctx.touchedParts.size === 0) return
  const entries = opened.archive.entries as Map<string, unknown>
  for (const part of ctx.touchedParts) {
    const slide = ctx.parts.get(part)
    if (slide) entries.set(part, Buffer.from(patchSlideXml(slide), 'utf8'))
  }
  for (let i = 0; i < opened.deck.slides.length; i++) materializeSlide(opened, i)
}

export function runTxn(opened: OpenedPptx, req: TxnRequest): TxnResult {
  if (!Array.isArray(req.ops) || req.ops.length === 0) {
    return {
      applied: false,
      failures: [{ index: 0, op: { op: '(none)' }, error: 'ops must be a non-empty array.' }],
    }
  }
  const ctx: OpContext = { opened, parts: new Map(req.parts ?? []), touchedParts: new Set() }
  const isolation = req.isolation ?? 'atomic'

  const plan: string[] = []
  const planFailures: OpFailure[] = []
  req.ops.forEach((op, i) => {
    try {
      if (typeof op !== 'object' || op === null || typeof op.op !== 'string') {
        throw new GuidedError('each op must be an object with an "op" name field.')
      }
      assertXmlSafeStrings(op)
      normalizeLengthUnits(op)
      lookup(op.op).validate(op, ctx)
      plan.push(planLine(i, op))
    } catch (e) {
      planFailures.push({ index: i, op, error: withUsage(op, message(e)) })
    }
  })

  if (req.dryRun) {
    return {
      applied: false,
      dryRun: true,
      plan,
      ...(planFailures.length ? { failures: planFailures } : {}),
    }
  }
  if (isolation === 'atomic' && planFailures.length) {
    return {
      applied: false,
      failures: planFailures.map((f) => ({
        ...f,
        error: `${f.error} Nothing was applied (atomic) — fix this op and resend the whole transaction.`,
      })),
    }
  }

  ctx.touchedParts.clear()
  if (isolation === 'atomic') {
    const snap = takeSnapshot(opened)
    const records: OpRecord[] = []
    for (const [i, op] of req.ops.entries()) {
      try {
        records.push(applyStamped(op, ctx))
        hardenTargetIdentity(op, ctx)
      } catch (e) {
        restoreSnapshot(opened, snap)
        return {
          applied: false,
          failures: [
            {
              index: i,
              op,
              error: withUsage(
                op,
                `${message(e)} Nothing was applied (atomic) — fix this op and resend the whole transaction.`,
              ),
            },
          ],
        }
      }
    }
    flushTouchedParts(opened, ctx)
    return { applied: true, records }
  }

  const records: OpRecord[] = []
  const failures: OpFailure[] = [...planFailures]
  const failedIdx = new Set(planFailures.map((f) => f.index))
  for (const [i, op] of req.ops.entries()) {
    if (failedIdx.has(i)) continue
    try {
      records.push(applyStamped(op, ctx))
      hardenTargetIdentity(op, ctx)
    } catch (e) {
      failures.push({ index: i, op, error: withUsage(op, message(e)) })
    }
  }
  if (records.length > 0) flushTouchedParts(opened, ctx)
  failures.sort((a, b) => a.index - b.index)
  return {
    applied: records.length > 0,
    records,
    ...(failures.length ? { failures } : {}),
  }
}
