export interface AgentNativeCheckpointState {
  readonly state: unknown

  readonly fingerprint: unknown
  readonly complete: true
}
export interface AgentNativeCheckpointAdapter {
  readonly adapterVersion: string
  readonly components: readonly string[]
  capture(): AgentNativeCheckpointState
  validate?(state: unknown): void
  restore(state: unknown): void
}
export interface AgentNativeCheckpointEnvelope {
  readonly schemaVersion: 1
  readonly adapterVersion: string
  readonly kind: 'docs' | 'slides' | 'sheets' | 'markdown' | 'pdf' | 'latex'
  readonly components: readonly string[]
  readonly complete: true
  readonly previousRevision: string
  readonly revision: string
  readonly beforeFingerprint: unknown
  readonly afterFingerprint: unknown
  readonly state: unknown
}
export interface AgentNativeCheckpointCurrent extends AgentNativeCheckpointState {
  readonly adapterVersion: string
  readonly components: readonly string[]
}
export interface AgentNativeCheckpointRecovery {
  readonly checkpointId: string
  readonly adapterVersion: string
  readonly nativeStateHash: string
  readonly expectedFingerprintHash: string
  readonly state: unknown
  readonly expectedFingerprint: unknown
}
export interface AgentNativeCheckpointReceipt {
  readonly checkpointId: string
  readonly operationId: string
  readonly runId: string
  readonly revision: string
  readonly previousRevision: string
  readonly adapterVersion: string
  readonly nativeStateHash: string
  readonly beforeFingerprint: string
  readonly afterFingerprint: string
  readonly components: readonly string[]
  readonly durability: 'native-checkpoint'
}

export function canonicalNativeFingerprint(value: unknown): string {
  const path = new Set<object>()
  let nodes = 0,
    bytes = 0
  const take = (text: string) => {
    bytes += text.length
    if (bytes > 512 * 1024 * 1024)
      throw new Error('CHECKPOINT_LIMIT: native fingerprint exceeds budget')
    return text
  }
  const binary = (array: Uint8Array) => {
    let out = ''
    for (let start = 0; start < array.length; start += 32768)
      out += String.fromCharCode(...array.subarray(start, start + 32768))
    return btoa(out)
  }
  const visit = (input: unknown, depth: number): unknown => {
    if (++nodes > 2_000_000 || depth > 128)
      throw new Error('CHECKPOINT_LIMIT: native fingerprint exceeds node/depth budget')
    if (input === undefined) return ['undefined']
    if (input === null || typeof input === 'boolean') return input
    if (typeof input === 'string') return take(input)
    if (typeof input === 'number') {
      if (!Number.isFinite(input))
        throw new Error('CHECKPOINT_INVALID: native fingerprint contains a nonfinite number')
      return Object.is(input, -0) ? ['negative-zero'] : input
    }
    if (typeof input === 'bigint') return ['bigint', input.toString()]
    if (typeof input !== 'object')
      throw new Error('CHECKPOINT_INVALID: native fingerprint contains executable data')
    if (path.has(input))
      throw new Error('CHECKPOINT_INVALID: authored fingerprint must not contain cycles')
    path.add(input)
    let result: unknown
    if (input instanceof Date) {
      if (!Number.isFinite(input.getTime()))
        throw new Error('CHECKPOINT_INVALID: invalid native date')
      result = ['date', input.toISOString()]
    } else if (input instanceof ArrayBuffer) result = ['bytes', take(binary(new Uint8Array(input)))]
    else if (ArrayBuffer.isView(input))
      result = [
        'binary',
        input instanceof Uint8Array ? 'Uint8Array' : input.constructor.name,
        take(binary(new Uint8Array(input.buffer, input.byteOffset, input.byteLength))),
      ]
    else if (Array.isArray(input)) result = ['array', input.map((item) => visit(item, depth + 1))]
    else if (input instanceof Map) {
      const entries = [...input].map(([key, item]) => [
        visit(key, depth + 1),
        visit(item, depth + 1),
      ])
      entries.sort((a, b) => {
        const x = JSON.stringify(a[0]),
          y = JSON.stringify(b[0])
        return x < y ? -1 : x > y ? 1 : 0
      })
      result = ['map', entries]
    } else if (input instanceof Set) {
      const items = [...input].map((item) => visit(item, depth + 1))
      items.sort((a, b) => {
        const x = JSON.stringify(a),
          y = JSON.stringify(b)
        return x < y ? -1 : x > y ? 1 : 0
      })
      result = ['set', items]
    } else if (
      Object.getPrototypeOf(input) === Object.prototype ||
      Object.getPrototypeOf(input) === null
    ) {
      const entries = Object.keys(input)
        .sort()
        .map((key) => {
          const descriptor = Object.getOwnPropertyDescriptor(input, key)!
          if (!('value' in descriptor))
            throw new Error('CHECKPOINT_INVALID: native fingerprint cannot execute getters')
          return [take(key), visit(descriptor.value, depth + 1)]
        })
      result = ['object', entries]
    } else
      throw new Error('CHECKPOINT_INVALID: native fingerprint requires explicit plain author state')
    path.delete(input)
    return result
  }
  return JSON.stringify(visit(value, 0))
}

export function captureNativeCheckpoint(
  adapter: AgentNativeCheckpointAdapter,
): AgentNativeCheckpointCurrent {
  if (
    !adapter.adapterVersion ||
    adapter.adapterVersion.length > 128 ||
    !adapter.components.length ||
    adapter.components.length > 128 ||
    new Set(adapter.components).size !== adapter.components.length ||
    adapter.components.some(
      (component) => typeof component !== 'string' || !component || component.length > 128,
    )
  )
    throw new Error('CHECKPOINT_INVALID: adapter identity and complete component set are required')
  if (
    adapter.capture.constructor.name === 'AsyncFunction' ||
    adapter.restore.constructor.name === 'AsyncFunction'
  )
    throw new Error('CHECKPOINT_INVALID: authority checkpoint callbacks must be synchronous')
  const captured = adapter.capture()
  if (
    !captured ||
    captured.complete !== true ||
    typeof (captured as { then?: unknown }).then === 'function'
  )
    throw new Error(
      'CHECKPOINT_INCOMPLETE: adapter did not synchronously capture complete native author state',
    )
  const clone = structuredClone(captured)
  canonicalNativeFingerprint(clone.fingerprint)
  return { ...clone, adapterVersion: adapter.adapterVersion, components: [...adapter.components] }
}
