const STORAGE_MARKERS = /^(?:_XLFN\.|_XLWS\.)+/

function isIdentifierStart(character: string): boolean {
  return /[\p{L}_]/u.test(character)
}

function isIdentifierPart(character: string): boolean {
  return /[\p{L}\p{N}_.]/u.test(character)
}

function isBlank(character: string): boolean {
  return character === ' ' || character === '\t' || character === '\r' || character === '\n'
}

function skipQuoted(formula: string, index: number, quote: string): number {
  let cursor = index + 1
  while (cursor < formula.length) {
    if (formula[cursor] !== quote) {
      cursor += 1
      continue
    }
    if (formula[cursor + 1] === quote) {
      cursor += 2
      continue
    }
    return cursor + 1
  }
  return cursor
}

function skipBracketed(formula: string, index: number): number {
  let depth = 0
  let cursor = index
  while (cursor < formula.length) {
    const character = formula[cursor]
    if (character === '[') depth += 1
    else if (character === ']') {
      depth -= 1
      if (depth === 0) return cursor + 1
    }
    cursor += 1
  }
  return cursor
}

export function canonicalFunctionName(identifier: string): string {
  return identifier.toUpperCase().replace(STORAGE_MARKERS, '')
}

export function extractFunctionNames(formula: string): string[] {
  const names = new Set<string>()
  const length = formula.length
  let index = 0
  while (index < length) {
    const character = formula[index] ?? ''
    if (character === '"' || character === "'") {
      index = skipQuoted(formula, index, character)
      continue
    }
    if (character === '[') {
      index = skipBracketed(formula, index)
      continue
    }
    if (!isIdentifierStart(character)) {
      index += 1
      continue
    }
    let end = index + 1
    while (end < length && isIdentifierPart(formula[end] ?? '')) end += 1

    const previous = index === 0 ? '' : (formula[index - 1] ?? '')
    if (!/[\p{N}.]/u.test(previous)) {
      let after = end
      while (after < length && isBlank(formula[after] ?? '')) after += 1
      if (formula[after] === '(') names.add(canonicalFunctionName(formula.slice(index, end)))
    }
    index = end
  }
  return [...names]
}
