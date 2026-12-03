const EMU_PER: Record<string, number> = {
  emu: 1,
  in: 914400,
  cm: 360000,
  mm: 36000,
  pt: 12700,
  pc: 152400,
  px: 9525,
}

const LENGTH = /^\s*(-?\d+(?:\.\d+)?)\s*(emu|in|cm|mm|pt|pc|px)\s*$/i

const GEOMETRY_KEYS = new Set(['x', 'y', 'cx', 'cy', 'dx', 'dy'])
const INSET_KEYS = new Set(['l', 't', 'r', 'b'])

function isLengthKey(key: string, parent?: string): boolean {
  if (key.endsWith('Emu') || GEOMETRY_KEYS.has(key)) return true
  return INSET_KEYS.has(key) && (parent === 'insets' || parent === 'insetsEmu')
}

export function parseLength(value: string): number | undefined {
  const m = LENGTH.exec(value)
  if (!m) return undefined
  const result = Math.round(Number(m[1]) * EMU_PER[m[2]!.toLowerCase()]!)
  return Number.isFinite(result) ? result : undefined
}

export function normalizeLengthUnits(value: unknown, key?: string, parent?: string): unknown {
  if (typeof value === 'string') {
    if (key === undefined || !isLengthKey(key, parent)) return value
    return parseLength(value) ?? value
  }
  if (Array.isArray(value)) {
    for (let i = 0; i < value.length; i++) value[i] = normalizeLengthUnits(value[i], key, parent)
    return value
  }

  if (value && typeof value === 'object' && !ArrayBuffer.isView(value)) {
    const record = value as Record<string, unknown>
    for (const k of Object.keys(record)) record[k] = normalizeLengthUnits(record[k], k, key)
    return value
  }
  return value
}
