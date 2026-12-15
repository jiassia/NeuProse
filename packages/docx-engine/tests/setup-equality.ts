import { expect } from 'vitest'

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v)

expect.addEqualityTesters([
  function effectiveAgnostic(a, b) {
    if (!isRecord(a) || !isRecord(b)) return undefined
    const inA = 'effective' in a
    const inB = 'effective' in b
    if (inA === inB) return undefined
    const strip = ({ effective: _effective, ...rest }: Record<string, unknown>) => rest

    return this.equals(inA ? strip(a) : a, inB ? strip(b) : b) || undefined
  },
])
