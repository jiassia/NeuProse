export const PAGE_CONFIDENCE_MIN = 0.5

const BAD_UNICODE_WEIGHT = 3

const BAD_UNICODE_PENALTY_MAX = 0.45

const STREAM_TABLE_WEIGHT = 0.5

const WARNING_PENALTY = 0.06

const WARNING_PENALTY_MAX = 0.3

const FLOW_ONLY_WARNING_RE = /^overlapping blocks/

export const isFlowOnlyWarning = (warning: string): boolean => FLOW_ONLY_WARNING_RE.test(warning)

export interface ConfidenceSignals {

  badUnicodeRatio: number

  streamTableConfidences: readonly number[]

  warningCount: number
}

export function pageConfidence(s: ConfidenceSignals): number {
  let conf = 1
  conf -= Math.min(BAD_UNICODE_PENALTY_MAX, Math.max(0, s.badUnicodeRatio) * BAD_UNICODE_WEIGHT)
  if (s.streamTableConfidences.length > 0) {
    const weakest = Math.min(...s.streamTableConfidences)
    conf -= STREAM_TABLE_WEIGHT * Math.max(0, 1 - weakest)
  }
  conf -= Math.min(WARNING_PENALTY_MAX, WARNING_PENALTY * Math.max(0, s.warningCount))
  return Math.max(0, Math.min(1, conf))
}
