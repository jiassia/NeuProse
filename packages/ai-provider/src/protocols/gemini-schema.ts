type Json = Record<string, unknown>

const GEMINI_SCHEMA_KEYS = new Set([
  'type',
  'format',
  'title',
  'description',
  'nullable',
  'enum',
  'items',
  'properties',
  'required',
  'anyOf',
  'minimum',
  'maximum',
  'minItems',
  'maxItems',
  'minLength',
  'maxLength',
  'minProperties',
  'maxProperties',
  'pattern',
  'default',
  'example',
  'propertyOrdering',
])

const MAX_DEPTH = 32

function isJson(v: unknown): v is Json {
  return typeof v === 'object' && v !== null && !Array.isArray(v)
}

function resolveRef(root: Json, ref: string): Json | null {
  if (!ref.startsWith('#/')) return null
  let node: unknown = root
  for (const raw of ref.slice(2).split('/')) {
    const key = raw.replace(/~1/g, '/').replace(/~0/g, '~')
    if (!isJson(node) || !(key in node)) return null
    node = node[key]
  }
  return isJson(node) ? node : null
}

function convert(schema: unknown, root: Json, depth: number, refStack: string[]): Json {

  if (!isJson(schema) || depth > MAX_DEPTH) return {}

  if (typeof schema.$ref === 'string') {
    const ref = schema.$ref
    const target = refStack.includes(ref) ? null : resolveRef(root, ref)
    if (!target) return {}

    const siblings = Object.fromEntries(Object.entries(schema).filter(([k]) => k !== '$ref'))
    return convert({ ...target, ...siblings }, root, depth + 1, [...refStack, ref])
  }

  const out: Json = {}
  for (const [key, value] of Object.entries(schema)) {
    if (GEMINI_SCHEMA_KEYS.has(key)) out[key] = value
  }

  if (Array.isArray(schema.type)) {
    const types = schema.type.filter((t): t is string => typeof t === 'string')
    const nonNull = types.filter((t) => t !== 'null')
    if (types.length !== nonNull.length) out.nullable = true
    if (nonNull.length === 1) out.type = nonNull[0]
    else {
      delete out.type
      if (nonNull.length > 1 && !Array.isArray(schema.anyOf)) {
        out.anyOf = nonNull.map((t) => ({ type: t }))
      }
    }
  }

  if (Array.isArray(schema.oneOf) && !Array.isArray(out.anyOf)) out.anyOf = schema.oneOf

  if (schema.const !== undefined && !Array.isArray(out.enum)) out.enum = [schema.const]
  if (Array.isArray(out.enum)) out.enum = out.enum.map((v) => String(v))

  if (isJson(out.properties)) {
    out.properties = Object.fromEntries(
      Object.entries(out.properties).map(([name, sub]) => [
        name,
        convert(sub, root, depth + 1, refStack),
      ]),
    )
  }
  if (out.items !== undefined) {

    out.items = Array.isArray(out.items)
      ? { anyOf: out.items.map((sub) => convert(sub, root, depth + 1, refStack)) }
      : convert(out.items, root, depth + 1, refStack)
  } else if (out.type === 'array') {

    out.items = { type: 'object' }
  }
  if (Array.isArray(out.anyOf)) {
    out.anyOf = out.anyOf.map((sub) => convert(sub, root, depth + 1, refStack))
  }
  return out
}

export function toGeminiSchema(inputSchema: Record<string, unknown>): Record<string, unknown> {
  return convert(inputSchema, inputSchema, 0, [])
}
