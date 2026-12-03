interface JsonStringToken {
  key: string

  valueStart: number

  kind: 'string' | 'number'

  value: string

  closed: boolean
}

function decodePartialJsonString(src: string, startAfterQuote: number): { value: string; nextIndex: number; closed: boolean } {
  let out = ''
  let i = startAfterQuote
  while (i < src.length) {
    const ch = src[i]!
    if (ch === '"') {
      return { value: out, nextIndex: i + 1, closed: true }
    }
    if (ch === '\\') {
      if (i + 1 >= src.length) {

        return { value: out, nextIndex: src.length, closed: false }
      }
      const next = src[i + 1]!
      if (next === 'n') {
        out += '\n'
        i += 2
      } else if (next === 'r') {
        out += '\r'
        i += 2
      } else if (next === 't') {
        out += '\t'
        i += 2
      } else if (next === 'b') {
        out += '\b'
        i += 2
      } else if (next === 'f') {
        out += '\f'
        i += 2
      } else if (next === '"' || next === '\\' || next === '/') {
        out += next
        i += 2
      } else if (next === 'u') {
        if (i + 6 > src.length) {
          return { value: out, nextIndex: src.length, closed: false }
        }
        const hex = src.slice(i + 2, i + 6)
        const code = Number.parseInt(hex, 16)
        if (!Number.isNaN(code)) out += String.fromCharCode(code)
        i += 6
      } else {
        out += next
        i += 2
      }
      continue
    }
    out += ch
    i += 1
  }
  return { value: out, nextIndex: i, closed: false }
}

function scanJsonProperties(partialJson: string): JsonStringToken[] {
  const tokens: JsonStringToken[] = []
  let i = 0
  const n = partialJson.length

  while (i < n) {
    const ch = partialJson[i]!
    if (ch === '"') {
      const keyResult = decodePartialJsonString(partialJson, i + 1)
      i = keyResult.nextIndex
      if (!keyResult.closed) break
      let j = i
      while (j < n && /\s/.test(partialJson[j]!)) j += 1
      if (j < n && partialJson[j] === ':') {
        j += 1
        while (j < n && /\s/.test(partialJson[j]!)) j += 1
        if (j < n && partialJson[j] === '"') {
          const valResult = decodePartialJsonString(partialJson, j + 1)
          tokens.push({
            key: keyResult.value,
            valueStart: j + 1,
            kind: 'string',
            value: valResult.value,
            closed: valResult.closed,
          })

          i = valResult.nextIndex
          continue
        }
        if (j < n && /[-0-9]/.test(partialJson[j]!)) {
          let k = j + 1
          while (k < n && /[0-9]/.test(partialJson[k]!)) k += 1

          tokens.push({
            key: keyResult.value,
            valueStart: j,
            kind: 'number',
            value: partialJson.slice(j, k),
            closed: k < n && /[\s,}\]]/.test(partialJson[k]!),
          })
          i = k
          continue
        }
      }
      continue
    }
    i += 1
  }

  return tokens
}

export function extractStreamingJsonString(
  partialJson: string,
  keys: readonly string[],
): { value: string; closed: boolean; key: string } | undefined {
  if (!partialJson) return undefined
  const tokens = scanJsonProperties(partialJson)
  for (let idx = tokens.length - 1; idx >= 0; idx -= 1) {
    const token = tokens[idx]!
    if (token.kind === 'string' && keys.includes(token.key)) {
      return { value: token.value, closed: token.closed, key: token.key }
    }
  }
  return undefined
}

export function extractAllStreamingJsonStrings(
  partialJson: string,
  keys: readonly string[],
): Array<{ key: string; value: string; closed: boolean }> {
  if (!partialJson) return []
  return scanJsonProperties(partialJson)
    .filter((token) => token.kind === 'string' && keys.includes(token.key))
    .map(({ key, value, closed }) => ({ key, value, closed }))
}

export function extractStreamingJsonInt(partialJson: string, keys: readonly string[]): number | undefined {
  if (!partialJson) return undefined
  const tokens = scanJsonProperties(partialJson)
  for (let idx = tokens.length - 1; idx >= 0; idx -= 1) {
    const token = tokens[idx]!
    if (token.kind === 'number' && token.closed && keys.includes(token.key)) {
      const parsed = Number.parseInt(token.value, 10)
      if (Number.isFinite(parsed)) return parsed
    }
  }
  return undefined
}
