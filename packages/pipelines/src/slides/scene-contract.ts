import { createHash } from 'node:crypto'

export interface SceneLimits {
  maxBytes: number
  maxDepth: number
  maxSlides: number
  maxElements: number
  maxNodes: number
}
export class SceneValidationError extends Error {
  constructor(
    readonly code: string,
    readonly path: string,
    message: string,
  ) {
    super(`${code} at ${path}: ${message}`)
    this.name = 'SceneValidationError'
  }
}
export interface SceneBox {
  x: number
  y: number
  width: number
  height: number
}
export interface SceneSource {
  id: string
  kind: 'document' | 'attachment' | 'url' | 'user' | 'demo'
  label: string
  locator: string
  snapshotRevision?: string
}
export interface SceneClaim {
  id: string
  text: string
  sourceIds: string[]
  required: boolean
  tableRow?: { tableId: string; rowIndex: number }
}
export interface SceneSourceTable {
  id: string
  sourceId: string
  sourceHash: string
  tableHash: string
  headerRows: 1
  rows: string[][]
  locator: { startLine: number; endLine: number }
}
export interface SceneDataset {
  id: string
  categories: string[]
  series: { name: string; values: (number | null)[]; xValues?: (number | null)[] }[]
  unit: string
  sourceIds: string[]
}
export interface SceneAsset {
  id: string
  resourceId: string
  kind: 'photo' | 'illustration' | 'source-figure' | 'logo' | 'background'
  sha256: string
  sourceIds: string[]
  preserveOriginal: boolean
}
interface ElementBase {
  id: string
  box: SceneBox
  z: number
  sourceIds: string[]
  claimIds: string[]
  role: 'title' | 'body' | 'evidence' | 'decoration' | 'source' | 'label'
}
export type SceneElement = ElementBase &
  (
    | {
        type: 'text'
        editableKind: 'native-text'
        runs: { text: string; bold?: boolean; italic?: boolean; color?: string }[]
        fontFamily: string
        fontSizePt: number
        color: string
        align: 'left' | 'center' | 'right'
        lineHeight?: number
        paddingPt?: number
        containerId?: string
      }
    | {
        type: 'shape'
        editableKind: 'native-shape'
        shape: 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'chevron'
        fill: string
        stroke?: string
        strokeWidthPt?: number
      }
    | {
        type: 'image'
        editableKind: 'editable-image'
        assetRef: string
        fit: 'contain' | 'cover'
        alt: string
      }
    | {
        type: 'chart'
        editableKind: 'native-chart'
        chartType: 'column' | 'bar' | 'line' | 'pie' | 'area' | 'scatter'
        dataRef: string
        showLegend: boolean
        categoryAxisTitle?: string
        valueAxisTitle?: string
        valueAxisMin?: number
        valueAxisMax?: number
        axisJustification?: string
        title?: string
        dataLabels?: boolean
        categoryAxisReversed?: boolean
        fontSizePt?: number
        fontFamily?: string
      }
    | {
        type: 'table'
        editableKind: 'native-table'
        rows: string[][]
        headerRows: number
        columnWidthsPt: number[]
        fontSizePt: number
        verticalAlign?: 'top' | 'middle' | 'bottom'
        color?: string
        fill?: string
        headerColor?: string
        headerFill?: string
        borderColor?: string
        borderWidthPt?: number
      }
    | {
        type: 'connector'
        editableKind: 'native-connector'
        fromId: string
        toId: string
        fromAnchor: 'left' | 'right' | 'top' | 'bottom' | 'auto'
        toAnchor: 'left' | 'right' | 'top' | 'bottom' | 'auto'
        routing: 'straight' | 'orthogonal'
        arrowEnd: boolean
        color: string
        widthPt: number
      }
    | {
        type: 'equation'
        editableKind: 'native-equation'
        latex: string
        fontSizePt: number
        color: string
      }
  )

export const SCENE_ANIMATION_EFFECTS = [
  'appear',
  'fade',
  'flyIn',
  'wipe',
  'wipeDown',
  'splitIn',
  'bounce',
  'flipIn',
  'zoom',
  'pulse',
  'spin',
  'grow',
  'teeter',
  'disappear',
  'fadeOut',
  'flyOut',
  'wipeOut',
  'shrink',
  'zoomOut',
  'motionPath',
] as const
export const SCENE_ANIMATION_TRIGGERS = ['onClick', 'withPrev', 'afterPrev'] as const
export const SCENE_ANIMATION_DIRECTIONS = ['top', 'bottom', 'left', 'right'] as const
export type SceneAnimationEffect = (typeof SCENE_ANIMATION_EFFECTS)[number]
export type SceneAnimationTrigger = (typeof SCENE_ANIMATION_TRIGGERS)[number]
export type SceneAnimationDirection = (typeof SCENE_ANIMATION_DIRECTIONS)[number]

export interface SceneAnimation {
  elementId: string
  effect: SceneAnimationEffect
  trigger: SceneAnimationTrigger
  durationMs: number
  delayMs: number
  direction?: SceneAnimationDirection
  paragraph?: number
  motionPath?: string
}

export interface AcademicSlideNotes {
  locale?: 'en' | 'zh' | 'zh-TW'
  questions?: {
    question: string
    /** A verbatim passage contained in a host-verified excerpt bound to this slide. */
    answer: string
    source: { sha256: string; anchor: string }
  }[]
}

export interface SceneSlide {
  id: string
  title: string
  purpose: string
  sourceIds: string[]
  claimIds: string[]
  notes: { text: string; sourceIds: string[]; academic?: AcademicSlideNotes }
  elements: SceneElement[]
  animations?: SceneAnimation[]
  intentionalOverlapPairs?: [string, string][]
}
export interface Scene {
  schemaVersion: '2.0'
  deckId: string
  title: string
  mode: 'native' | 'image-guided'
  canvas: { width: number; height: number; unit: 'pt' }
  tokens: {
    fontFamily: string
    fallbackFonts: string[]
    background: string
    foreground: string
    accent: string
    titlePt: number
    bodyPt: number
    sourcePt: number
    marginPt: number
  }
  sources: SceneSource[]
  claims: SceneClaim[]
  assets: SceneAsset[]
  datasets: SceneDataset[]
  slides: SceneSlide[]
  ledgerRef: { id: string; revision: number; sha256: string }
}
interface RequirementBase {
  id: string
  slideId: string
  elementId: string
  claimId: string
}
export type SceneRequirement = RequirementBase &
  (
    | { kind: 'exact-text'; expectedText: string; minFontPt: number; containerId?: string }
    | { kind: 'chart-data'; dataRef: string }
    | { kind: 'flow-edge'; fromId: string; toId: string }
    | { kind: 'source-image'; assetRef: string }
    | {
        kind: 'table-row'
        sourceTableId: string
        sourceId: string
        sourceTableHash: string
        rowIndex: number
        expectedCells: string[]
        headerRows: 1
        minFontPt: number
      }
  )
export interface TrustedLedger {
  schemaVersion: '1.0'
  ledgerId: string
  revision: number
  sourceStatus: 'demo' | 'source-grounded' | 'unverified'
  sources: SceneSource[]
  claims: SceneClaim[]
  datasets: SceneDataset[]
  slideOrder: string[]
  requirements: SceneRequirement[]
  sourceTables?: SceneSourceTable[]
}

const defaults: SceneLimits = {
  maxBytes: 8 * 1024 * 1024,
  maxDepth: 32,
  maxSlides: 200,
  maxElements: 10000,
  maxNodes: 200000,
}
function fail(path: string, message: string, code = 'INVALID_SCENE'): never {
  throw new SceneValidationError(code, path, message)
}
function canonical(value: unknown): string {
  if (Array.isArray(value)) return `[${value.map(canonical).join(',')}]`
  if (value !== null && typeof value === 'object')
    return `{${Object.keys(value)
      .sort()
      .map((k) => `${JSON.stringify(k)}:${canonical((value as Record<string, unknown>)[k])}`)
      .join(',')}}`
  return JSON.stringify(value)
}
export function ledgerHash(ledger: TrustedLedger): string {
  return createHash('sha256').update(canonical(ledger)).digest('hex')
}
export function sourceTableHash(rows: string[][], headerRows: 1): string {
  return createHash('sha256').update(canonical({ rows, headerRows })).digest('hex')
}

function strictJson(input: string, limits: SceneLimits): unknown {
  if (Buffer.byteLength(input, 'utf8') > limits.maxBytes)
    fail('$', 'Payload exceeds byte limit', 'SCENE_LIMIT')
  let i = 0,
    nodes = 0
  const white = () => {
    // eslint-disable-next-line no-control-regex -- This pattern intentionally matches control characters.
    while (i < input.length && /[\x20\x09\x0a\x0d]/.test(input[i])) i++
  }
  const string = (): string => {
    const start = i++
    while (i < input.length) {
      const c = input[i++]
      if (c === '"') {
        try {
          return JSON.parse(input.slice(start, i)) as string
        } catch {
          fail('$', 'Invalid JSON string')
        }
      }
      if (c === '\\') i++
    }
    return fail('$', 'Unterminated string')
  }
  const value = (depth: number): unknown => {
    if (depth > limits.maxDepth || ++nodes > limits.maxNodes)
      fail('$', 'JSON nesting or node limit exceeded', 'SCENE_LIMIT')
    white()
    const c = input[i]
    if (c === '"') return string()
    if (c === '{') {
      i++
      white()
      const out: Record<string, unknown> = Object.create(null)
      const seen = new Set<string>()
      if (input[i] === '}') {
        i++
        return out
      }
      while (i < input.length) {
        white()
        if (input[i] !== '"') fail('$', 'Expected object key')
        const key = string()
        if (seen.has(key)) fail('$', `Duplicate key ${key}`, 'DUPLICATE_KEY')
        seen.add(key)
        white()
        if (input[i++] !== ':') fail('$', 'Expected colon')
        out[key] = value(depth + 1)
        white()
        const end = input[i++]
        if (end === '}') return out
        if (end !== ',') fail('$', 'Expected comma')
      }
      fail('$', 'Unterminated object')
    }
    if (c === '[') {
      i++
      white()
      const out: unknown[] = []
      if (input[i] === ']') {
        i++
        return out
      }
      while (i < input.length) {
        out.push(value(depth + 1))
        white()
        const end = input[i++]
        if (end === ']') return out
        if (end !== ',') fail('$', 'Expected comma')
      }
      fail('$', 'Unterminated array')
    }
    for (const [token, result] of [
      ['true', true],
      ['false', false],
      ['null', null],
    ] as const) {
      if (input.startsWith(token, i)) {
        i += token.length
        return result
      }
    }
    const number = /^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?/.exec(input.slice(i))
    if (!number) fail('$', 'Expected JSON value')
    i += number[0].length
    const result = Number(number[0])
    if (!Number.isFinite(result)) fail('$', 'Non-finite number')
    return result
  }
  const result = value(0)
  white()
  if (i !== input.length) fail('$', 'Trailing JSON content')
  return result
}
function boundedClone(input: unknown, limits: SceneLimits): unknown {
  let count = 0,
    bytes = 0
  const seen = new Set<object>()
  const walk = (value: unknown, depth: number): unknown => {
    if (depth > limits.maxDepth || ++count > limits.maxNodes)
      fail('$', 'Object nesting or node limit exceeded', 'SCENE_LIMIT')
    if (typeof value === 'number' && !Number.isFinite(value)) fail('$', 'Non-finite number')
    if (typeof value === 'string') {
      bytes += Buffer.byteLength(value, 'utf8')
      if (bytes > limits.maxBytes) fail('$', 'Payload exceeds byte limit', 'SCENE_LIMIT')
      return value
    }
    if (value === null || typeof value === 'number' || typeof value === 'boolean') return value
    if (typeof value !== 'object') fail('$', 'Only JSON data is accepted')
    if (seen.has(value)) fail('$', 'Cyclic object')
    seen.add(value)
    let result: unknown
    if (Array.isArray(value)) {
      if (Object.getPrototypeOf(value) !== Array.prototype) fail('$', 'Non-JSON array')
      if (Object.keys(value).some((key) => !/^\d+$/.test(key) || Number(key) >= value.length))
        fail('$', 'Array has non-JSON properties')
      const out: unknown[] = []
      for (let index = 0; index < value.length; index++) {
        const property = Object.getOwnPropertyDescriptor(value, String(index))
        if (!property || !('value' in property))
          fail('$', 'Sparse arrays and accessors are not JSON data')
        out.push(walk(property.value, depth + 1))
      }
      result = out
    } else {
      if (
        Object.getPrototypeOf(value) !== Object.prototype &&
        Object.getPrototypeOf(value) !== null
      )
        fail('$', 'Non-JSON object')
      const out: Record<string, unknown> = Object.create(null)
      for (const key of Object.keys(value)) {
        const property = Object.getOwnPropertyDescriptor(value, key)
        if (!property || !('value' in property)) fail('$', 'Accessors are not JSON data')
        bytes += Buffer.byteLength(key, 'utf8')
        out[key] = walk(property.value, depth + 1)
      }
      result = out
    }
    seen.delete(value)
    return result
  }
  const result = walk(input, 0)
  if (Buffer.byteLength(JSON.stringify(result), 'utf8') > limits.maxBytes)
    fail('$', 'Payload exceeds byte limit', 'SCENE_LIMIT')
  return result
}
type Schema = Record<string, unknown>

export function sceneJsonSchema(): Record<string, unknown> {
  return structuredClone(sceneSchema)
}

export function scenePatchJsonSchema(): Record<string, unknown> {
  const scene = sceneJsonSchema(),
    properties = scene.properties as Record<string, unknown>
  return {
    $schema: scene.$schema,
    description:
      'Only a new generated draft at the expected revision accepts this patch. Replacement page IDs must exactly match targetSlideIds. Supply complete SceneSlide objects. Before the first compilation, pass the original complete Scene resourceId as baseSceneResourceId to ppt_patch_scene (not inside this patch). A patch preserves every other page and cannot change root tokens, ledger bindings or claims. Compile a full Scene for global styling changes while preserving the trusted ledger.',
    type: 'object',
    properties: {
      schemaVersion: { const: 'neuprose-scene-patch/1.0' },
      slides: properties.slides,
    },
    required: ['schemaVersion', 'slides'],
    additionalProperties: false,
    $defs: scene.$defs,
  }
}
function validate(value: unknown, schema: Schema, root: Schema, path: string): void {
  if (schema.$ref) {
    const key = String(schema.$ref).split('/').pop()!
    validate(value, (root.$defs as Record<string, Schema>)[key], root, path)
    return
  }
  if (schema.oneOf) {
    let passed = 0
    for (const branch of schema.oneOf as Schema[]) {
      try {
        validate(value, branch, root, path)
        passed++
      } catch (error) {
        if (!(error instanceof SceneValidationError)) throw error
      }
    }
    if (passed !== 1) fail(path, 'Expected exactly one schema variant')
    return
  }
  if ('const' in schema && value !== schema.const) fail(path, `Expected ${String(schema.const)}`)
  if (schema.enum && !(schema.enum as unknown[]).includes(value))
    fail(path, 'Value is outside allowed enum')
  const actual = value === null ? 'null' : Array.isArray(value) ? 'array' : typeof value
  if (schema.type) {
    const types = Array.isArray(schema.type) ? schema.type : [schema.type]
    if (
      !types.some(
        (t) =>
          t === actual ||
          (t === 'integer' && typeof value === 'number' && Number.isSafeInteger(value)),
      )
    )
      fail(path, `Expected ${types.join('|')}`)
  }
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) fail(path, 'Non-finite number')
    if (typeof schema.minimum === 'number' && value < schema.minimum) fail(path, 'Below minimum')
    if (typeof schema.exclusiveMinimum === 'number' && value <= schema.exclusiveMinimum)
      fail(path, 'Below exclusive minimum')
    if (typeof schema.maximum === 'number' && value > schema.maximum) fail(path, 'Above maximum')
  }
  if (typeof value === 'string') {
    if (typeof schema.minLength === 'number' && value.length < schema.minLength)
      fail(path, 'String is too short')
    if (typeof schema.maxLength === 'number' && value.length > schema.maxLength)
      fail(path, 'String is too long')
    if (schema.pattern && !new RegExp(String(schema.pattern)).test(value))
      fail(path, 'String pattern mismatch')
  }
  if (Array.isArray(value)) {
    if (typeof schema.minItems === 'number' && value.length < schema.minItems)
      fail(path, 'Too few items')
    if (typeof schema.maxItems === 'number' && value.length > schema.maxItems)
      fail(path, 'Too many items')
    if (schema.uniqueItems && new Set(value.map(canonical)).size !== value.length)
      fail(path, 'Duplicate array item')
    if (schema.items)
      value.forEach((v, n) => validate(v, schema.items as Schema, root, `${path}[${n}]`))
  }
  if (value !== null && typeof value === 'object' && !Array.isArray(value)) {
    const obj = value as Record<string, unknown>
    const properties = (schema.properties ?? {}) as Record<string, Schema>
    const missing = ((schema.required ?? []) as string[]).filter((required) => !Object.hasOwn(obj, required))
    if (missing.length)
      fail(
        path,
        `Missing ${missing[0]} (required property).` +
          (missing.length > 1 ? ` Other missing properties: ${missing.slice(1).join(', ')}.` : '') +
          (path === '$' ? ' Read ppt_get_contract with kind="scene" and provide a complete Scene with the required property types.' : ''),
      )
    for (const [key, v] of Object.entries(obj)) {
      if (!Object.hasOwn(properties, key)) {
        if (schema.additionalProperties === false) fail(`${path}.${key}`, 'Unknown property')
      } else validate(v, properties[key], root, `${path}.${key}`)
    }
  }
  for (const clause of (schema.allOf ?? []) as Schema[]) {
    if (clause.if) {
      let match = true
      try {
        validate(value, clause.if as Schema, root, path)
      } catch (error) {
        if (!(error instanceof SceneValidationError)) throw error
        match = false
      }
      if (match && clause.then) validate(value, clause.then as Schema, root, path)
    } else validate(value, clause, root, path)
  }
}
function unique<T extends { id: string }>(items: T[], path: string): Map<string, T> {
  const result = new Map<string, T>()
  for (const item of items) {
    if (result.has(item.id)) fail(path, `Duplicate ID ${item.id}`)
    result.set(item.id, item)
  }
  return result
}
function within(box: SceneBox, canvas: Scene['canvas']): boolean {
  return (
    box.x >= 0 &&
    box.y >= 0 &&
    box.x + box.width <= canvas.width + 0.01 &&
    box.y + box.height <= canvas.height + 0.01
  )
}
function rgb(color: string): number[] {
  return [1, 3, 5].map((n) => parseInt(color.slice(n, n + 2), 16) / 255)
}
function luminance(color: string): number {
  return rgb(color)
    .map((v) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4))
    .reduce((a, b, i) => a + b * [0.2126, 0.7152, 0.0722][i], 0)
}

function knownIds(map: Map<string, unknown>): string {
  const ids = [...map.keys()]
  if (!ids.length) return '(none)'
  return ids.slice(0, 12).join(', ') + (ids.length > 12 ? `, ... (${ids.length} total)` : '')
}

export interface RequiredElementSummary {
  requirementId: string
  kind: SceneRequirement['kind']
  slideId: string
  elementId: string
  elementType: 'text' | 'chart' | 'connector' | 'image' | 'table'
  claimId: string
  expectedText?: string
  minFontPt?: number
  containerId?: string
  dataRef?: string
  fromId?: string
  toId?: string
  assetRef?: string
  sourceTableId?: string
  rowIndex?: number
  expectedCells?: string[]
}

export function describeRequiredElements(
  ledger: Pick<TrustedLedger, 'requirements'>,
  maxTextLength?: number,
): RequiredElementSummary[] {
  const clip = (text: string): string =>
    maxTextLength !== undefined && text.length > maxTextLength
      ? `${text.slice(0, maxTextLength)}...[truncated]`
      : text
  const types = {
    'exact-text': 'text',
    'chart-data': 'chart',
    'flow-edge': 'connector',
    'source-image': 'image',
    'table-row': 'table',
  } as const
  return ledger.requirements.map((req) => {
    const base = {
      requirementId: req.id,
      kind: req.kind,
      slideId: req.slideId,
      elementId: req.elementId,
      elementType: types[req.kind],
      claimId: req.claimId,
    }
    switch (req.kind) {
      case 'exact-text':
        return {
          ...base,
          expectedText: clip(req.expectedText),
          minFontPt: req.minFontPt,
          ...(req.containerId !== undefined ? { containerId: req.containerId } : {}),
        }
      case 'chart-data':
        return { ...base, dataRef: req.dataRef }
      case 'flow-edge':
        return { ...base, fromId: req.fromId, toId: req.toId }
      case 'source-image':
        return { ...base, assetRef: req.assetRef }
      case 'table-row':
        return {
          ...base,
          sourceTableId: req.sourceTableId,
          rowIndex: req.rowIndex,
          expectedCells: req.expectedCells.map(clip),
          minFontPt: req.minFontPt,
        }
    }
  })
}

export function sameRequiredText(actual: string, expected: string): boolean {
  return actual.replace(/\s+/g, '') === expected.replace(/\s+/g, '')
}

export function bindSceneSourceAliases<T>(content: T, ledger: Pick<TrustedLedger, 'sources'>): T {
  if (!content || typeof content !== 'object' || Array.isArray(content) ||
      !ledger || !Array.isArray(ledger.sources)) return content
  const aliases = new Map<string, string>()
  for (const [alias, kind] of [['request', 'user'], ['source', 'document']] as const) {

    if (ledger.sources.some((source) => source?.id === alias)) continue
    const candidates = ledger.sources.filter((source) =>
      typeof source?.id === 'string' && source.id.startsWith(`${alias}:`) &&
      source.id.length > alias.length + 1,
    )
    const candidate = candidates[0]
    if (candidates.length === 1 && candidate?.kind === kind && candidate.locator === candidate.id)
      aliases.set(alias, candidate.id)
  }
  if (!aliases.size) return content

  const copy = structuredClone(content) as Record<string, unknown>
  let changed = false
  const bindRefs = (value: unknown): void => {
    if (!value || typeof value !== 'object' || Array.isArray(value)) return
    const object = value as Record<string, unknown>
    if (!Array.isArray(object.sourceIds)) return
    const input = object.sourceIds
    const uniqueInput = new Set(input).size === input.length
    const resolved = input.map((id: unknown) => {
      const actual = typeof id === 'string' ? aliases.get(id) : undefined
      if (actual === undefined) return id
      changed = true
      return actual
    })

    object.sourceIds = uniqueInput ? [...new Set(resolved)] : resolved
  }
  if (Array.isArray(copy.assets)) for (const asset of copy.assets) bindRefs(asset)
  if (Array.isArray(copy.slides)) for (const raw of copy.slides) {
    if (!raw || typeof raw !== 'object' || Array.isArray(raw)) continue
    const slide = raw as Record<string, unknown>
    bindRefs(slide)
    bindRefs(slide.notes)
    if (Array.isArray(slide.elements)) for (const element of slide.elements) bindRefs(element)
  }
  return changed ? (copy as T) : content
}

export interface RequiredSceneTextCorrection {
  requirementId: string
  slideId: string
  elementId: string
}

export function bindRequiredSceneText<T>(
  content: T,
  ledger: Pick<TrustedLedger, 'requirements'>,
): { content: T; corrections: RequiredSceneTextCorrection[] } {
  const corrections: RequiredSceneTextCorrection[] = []
  const root = content as { slides?: unknown } | null
  if (!root || typeof root !== 'object' || !Array.isArray(root.slides))
    return { content, corrections }

  const copy = structuredClone(content) as { slides: unknown[] }
  for (const req of ledger.requirements) {
    if (req.kind !== 'exact-text') continue
    const slide = copy.slides.find(
      (value): value is { id: string; elements: unknown[] } =>
        !!value && typeof value === 'object' &&
        (value as { id?: unknown }).id === req.slideId &&
        Array.isArray((value as { elements?: unknown }).elements),
    )
    const element = slide?.elements.find(
      (value): value is { id: string; type: string; runs: unknown[] } =>
        !!value && typeof value === 'object' &&
        (value as { id?: unknown }).id === req.elementId,
    )
    if (!element || element.type !== 'text' || !Array.isArray(element.runs)) continue
    const runs = element.runs as { text?: unknown; bold?: unknown; italic?: unknown; color?: unknown }[]
    if (runs.some((run) => !run || typeof run !== 'object' || typeof run.text !== 'string'))
      continue
    if (sameRequiredText(runs.map((run) => run.text as string).join(''), req.expectedText)) continue
    const first = runs[0]
    element.runs = [{
      text: req.expectedText,
      ...(typeof first?.bold === 'boolean' ? { bold: first.bold } : {}),
      ...(typeof first?.italic === 'boolean' ? { italic: first.italic } : {}),
      ...(typeof first?.color === 'string' ? { color: first.color } : {}),
    }]
    corrections.push({ requirementId: req.id, slideId: req.slideId, elementId: req.elementId })
  }
  return { content: corrections.length ? (copy as T) : content, corrections }
}

export function parseScene(
  input: string | unknown,
  trustedLedger: TrustedLedger,
  custom: Partial<SceneLimits> = {},
): Scene {
  const limits = { ...defaults, ...custom }
  for (const n of Object.values(limits))
    if (!Number.isSafeInteger(n) || n < 1) fail('$', 'Invalid parser limit')
  const data = typeof input === 'string' ? strictJson(input, limits) : boundedClone(input, limits)
  const ledger = boundedClone(trustedLedger, limits) as TrustedLedger
  validate(data, sceneSchema, sceneSchema, '$')
  validate(ledger, ledgerSchema, ledgerSchema, '$ledger')
  const scene = data as Scene
  if (
    scene.slides.length > limits.maxSlides ||
    scene.slides.reduce((n, s) => n + s.elements.length, 0) > limits.maxElements
  )
    fail('$', 'Scene complexity exceeds task budget', 'SCENE_LIMIT')
  const expectedLedgerHash = ledgerHash(ledger)
  if (
    scene.ledgerRef.id !== ledger.ledgerId ||
    scene.ledgerRef.revision !== ledger.revision ||
    scene.ledgerRef.sha256 !== expectedLedgerHash
  )
    fail(
      '$.ledgerRef',
      `Trusted ledger identity/hash mismatch; the draft's plan expects ledgerHash=${expectedLedgerHash} (revision ${ledger.revision}) but the Scene is bound to ledgerHash=${String(scene.ledgerRef.sha256)} (revision ${String(scene.ledgerRef.revision)}). A Scene resource is bound to the draft named in its draft_put_json call: validate it with the draftId from that sceneBinding, or call draft_put_json again with this draftId. After ppt_register_plan returns a new planId, older drafts keep the superseded plan; use the draft created from the latest planId.`,
      'LEDGER_MISMATCH',
    )
  for (const key of ['sources', 'claims', 'datasets'] as const)
    if (canonical(scene[key]) !== canonical(ledger[key]))
      fail(`$.${key}`, 'Scene changed the trusted ledger mirror', 'LEDGER_MISMATCH')
  const sceneOrder = scene.slides.map((s) => s.id)
  if (canonical(sceneOrder) !== canonical(ledger.slideOrder)) {
    const absent = ledger.slideOrder.filter((id) => !sceneOrder.includes(id))
    const extra = sceneOrder.filter((id) => !ledger.slideOrder.includes(id))
    fail(
      '$.slides',
      `Page count/order differs from host plan; Scene.slides must contain exactly ${ledger.slideOrder.length} slides with ids in this order: ${JSON.stringify(ledger.slideOrder)}; received ${sceneOrder.length}: ${JSON.stringify(sceneOrder)}${
        absent.length ? `; missing: ${JSON.stringify(absent)}` : ''
      }${extra.length ? `; not in plan: ${JSON.stringify(extra)}` : ''}. Fix the Scene; do not register a new plan for this.`,
      'LEDGER_MISMATCH',
    )
  }
  const sources = unique(scene.sources, '$.sources'),
    claims = unique(scene.claims, '$.claims'),
    datasets = unique(scene.datasets, '$.datasets'),
    assets = unique(scene.assets, '$.assets'),
    slides = unique(scene.slides, '$.slides')
  unique(ledger.requirements, '$ledger.requirements')
  const sourceTables = unique(ledger.sourceTables ?? [], '$ledger.sourceTables')
  const refs = (ids: string[], map: Map<string, unknown>, path: string) => {
    for (const id of ids)
      if (!map.has(id))
        fail(path, `Unresolved reference ${id}; known ids: ${knownIds(map)}`)
  }
  for (const source of scene.sources)
    if (source.kind === 'url') {
      let url: URL
      try {
        url = new URL(source.locator)
      } catch {
        fail(`source:${source.id}`, 'Invalid source URL')
      }
      if (
        !['http:', 'https:'].includes(url.protocol) ||
        !url.hostname ||
        url.username ||
        url.password
      )
        fail(`source:${source.id}`, 'URL must have host and no credentials')
    }
  for (const collection of [scene.claims, scene.datasets, scene.assets])
    for (const item of collection) refs(item.sourceIds, sources, `${item.id}.sourceIds`)
  for (const table of sourceTables.values()) {
    if (
      !sources.has(table.sourceId) ||
      table.locator.endLine < table.locator.startLine ||
      table.rows.some((row) => row.length !== table.rows[0]!.length) ||
      table.tableHash !== sourceTableHash(table.rows, table.headerRows)
    )
      fail(table.id, 'Invalid trusted source table identity, grid or locator')
  }
  for (const claim of scene.claims) {
    if (!claim.tableRow) continue
    const table = sourceTables.get(claim.tableRow.tableId)
    if (
      !table ||
      !table.rows[claim.tableRow.rowIndex] ||
      !claim.sourceIds.includes(table.sourceId) ||
      !ledger.requirements.some(
        (req) =>
          req.kind === 'table-row' &&
          req.claimId === claim.id &&
          req.sourceTableId === table.id &&
          req.rowIndex === claim.tableRow!.rowIndex,
      )
    )
      fail(claim.id, 'Required source table claim binding missing')
  }
  for (const dataset of scene.datasets)
    for (const series of dataset.series) {
      if (series.values.length !== dataset.categories.length)
        fail(dataset.id, 'Series/category length mismatch')
      if (series.xValues && series.xValues.length !== series.values.length)
        fail(dataset.id, 'Scatter coordinate length mismatch')
    }
  const allElements: SceneElement[] = []
  for (const slide of scene.slides) {
    refs(slide.sourceIds, sources, slide.id)
    refs(slide.claimIds, claims, slide.id)
    refs(slide.notes.sourceIds, sources, `${slide.id}.notes`)
    const elements = unique(slide.elements, slide.id)
    allElements.push(...slide.elements)
    for (const pair of slide.intentionalOverlapPairs ?? []) {
      refs(pair, elements, slide.id)
      if (pair[0] === pair[1]) fail(slide.id, 'Overlap pair refers to itself')
    }

    const directionalEffects = new Set(['flyIn', 'flyOut', 'wipe', 'wipeOut'])
    for (const [animIndex, anim] of (slide.animations ?? []).entries()) {
      const targetEl = elements.get(anim.elementId)
      if (!targetEl) fail(`${slide.id}.animations[${animIndex}]`, `Unknown animation target ${anim.elementId}`)
      if (anim.direction !== undefined && !directionalEffects.has(anim.effect))
        fail(
          `${slide.id}.animations[${animIndex}]`,
          `Direction is only supported for flyIn, flyOut, wipe, or wipeOut`,
        )
      if (anim.effect === 'motionPath') {
        if (!anim.motionPath?.trim() || !/^\s*[Mm][MmZzLlHhVvCcSsQqTtAa0-9.,\s+-]*$/.test(anim.motionPath))
          fail(
            `${slide.id}.animations[${animIndex}]`,
            'motionPath effect requires a valid SVG path string starting with M',
          )
      } else if (anim.motionPath !== undefined) {
        fail(`${slide.id}.animations[${animIndex}]`, 'motionPath is only supported when effect is motionPath')
      }
      if (anim.paragraph !== undefined && targetEl.type !== 'text')
        fail(`${slide.id}.animations[${animIndex}]`, 'paragraph animation target must be a text element')
    }
    for (const el of slide.elements) {
      refs(el.sourceIds, sources, el.id)
      refs(el.claimIds, claims, el.id)
      if (el.role !== 'decoration' && !within(el.box, scene.canvas))
        fail(el.id, 'Visible content falls outside canvas')
      if (el.type === 'text' && el.containerId) {
        const parent = elements.get(el.containerId)
        if (parent?.type !== 'shape') fail(el.id, 'Text container must be a same-page shape')
        if (
          el.box.x < parent.box.x ||
          el.box.y < parent.box.y ||
          el.box.x + el.box.width > parent.box.x + parent.box.width + 0.01 ||
          el.box.y + el.box.height > parent.box.y + parent.box.height + 0.01
        )
          fail(el.id, 'Text does not fit its container')
      }
      if (el.type === 'connector') {
        const from = elements.get(el.fromId),
          to = elements.get(el.toId)
        if (!from || !to || from.type === 'connector' || to.type === 'connector' || from === to)
          fail(el.id, 'Connector requires distinct same-page nodes')
      }
      if (el.type === 'image' && !assets.has(el.assetRef)) fail(el.id, 'Unknown image asset')
      if (el.type === 'table') {
        const columns = el.rows[0].length
        if (
          el.rows.some((row) => row.length !== columns) ||
          el.columnWidthsPt.length !== columns ||
          el.headerRows > el.rows.length
        )
          fail(el.id, 'Nonrectangular table or invalid header/columns')
        if (Math.abs(el.columnWidthsPt.reduce((a, b) => a + b, 0) - el.box.width) > 0.1)
          fail(el.id, 'Column widths differ from table width')
        if ((el.headerColor !== undefined || el.headerFill !== undefined) && el.headerRows === 0)
          fail(el.id, 'Header colors require a header row')
        if (el.borderWidthPt !== undefined && el.borderColor === undefined)
          fail(el.id, 'Table border width requires borderColor')
      }
      if (el.type === 'chart') {
        if (el.categoryAxisReversed !== undefined && el.chartType !== 'bar')
          fail(el.id, 'categoryAxisReversed is only supported for bar charts')
        const d = datasets.get(el.dataRef)
        if (!d)
          fail(
            el.id,
            datasets.size
              ? `Unknown chart dataset ${el.dataRef}; use one of the host ledger datasets: ${knownIds(datasets)}`
              : 'Unknown chart dataset; the host ledger has no structured datasets, so use a native table or shapes instead of a chart',
          )
        for (const series of d.series) {
          if (el.chartType === 'scatter') {
            if (!series.xValues) fail(el.id, 'Scatter requires xValues')
            if (series.values.some((v, i) => (v === null) !== (series.xValues![i] === null)))
              fail(el.id, 'Scatter coordinates must be paired')
          } else if (series.xValues) fail(el.id, 'xValues only apply to scatter')
        }
        if (
          el.chartType === 'pie' &&
          (d.series.length !== 1 ||
            d.series[0].values.some((v) => v === null || v < 0) ||
            d.series[0].values.reduce<number>((a, b) => a + (b ?? 0), 0) <= 0)
        )
          fail(el.id, 'Pie requires one nonnegative complete positive-total series')
        if (
          ['column', 'bar', 'area'].includes(el.chartType) &&
          el.valueAxisMin !== undefined &&
          el.valueAxisMin !== 0 &&
          !el.axisJustification?.trim()
        )
          fail(el.id, 'Truncated axis requires justification')
        if (
          el.valueAxisMin !== undefined &&
          el.valueAxisMax !== undefined &&
          el.valueAxisMin >= el.valueAxisMax
        )
          fail(el.id, 'Axis min must be below max')
        const typography = (sceneSchema.$defs as Record<string, Schema>).chart.properties as Record<
          string,
          Schema
        >
        if (el.fontSizePt === undefined)
          validate(scene.tokens.bodyPt, typography.fontSizePt, sceneSchema, '$.tokens.bodyPt')
        if (el.fontFamily === undefined)
          validate(
            scene.tokens.fontFamily,
            typography.fontFamily,
            sceneSchema,
            '$.tokens.fontFamily',
          )
      }
    }
  }
  const elementSlides = new Map<string, string[]>()
  for (const slide of scene.slides)
    for (const el of slide.elements)
      elementSlides.set(el.id, [...(elementSlides.get(el.id) ?? []), slide.id])
  for (const [id, owners] of elementSlides)
    if (owners.length > 1) {
      const owned = ledger.requirements.filter((req) => req.elementId === id)
      fail(
        '$.elements',
        `Duplicate ID ${id}; element IDs must be unique across the whole Scene; found on slides ${JSON.stringify(owners)}.${
          owned.length
            ? ` This ID is a host requirement elementId that belongs only to slide ${JSON.stringify([...new Set(owned.map((req) => req.slideId))])}; on other slides use a different free-form ID (or the slide's own requirement elementId listed in requiredElements).`
            : ' Rename the extra copies.'
        }`,
      )
    }
  const missing = ledger.requirements.filter(
    (req) => !slides.get(req.slideId)?.elements.some((e) => e.id === req.elementId),
  )
  if (missing.length) {
    const listed = describeRequiredElements({ ...ledger, requirements: missing }, 160)
      .slice(0, 20)
      .map((entry) => {
        const elsewhere = elementSlides.get(entry.elementId)
        return elsewhere ? { ...entry, foundOnSlides: elsewhere } : entry
      })
    fail(
      missing[0]!.id,
      `Required native object missing; ${missing.length} host requirement(s) have no element with the required elementId on their slide. Add each listed object on slideId with exactly this elementId and elementType, include claimId in its claimIds, and for exact-text set runs text exactly to expectedText (full text: Scene.claims entry claimId). Before first compilation, repair the candidate with ppt_patch_scene using its original sceneResourceId as baseSceneResourceId, or store a complete corrected Scene. Missing: ${JSON.stringify(listed)}${
        missing.length > 20 ? ` ... (${missing.length} total; see requiredElements from draft_put_json)` : ''
      }`,
    )
  }
  for (const req of ledger.requirements) {
    const slide = slides.get(req.slideId),
      el = slide?.elements.find((e) => e.id === req.elementId)
    if (!slide || !el) fail(req.id, 'Required native object missing')
    if (!claims.has(req.claimId) || !el.claimIds.includes(req.claimId))
      fail(req.id, 'Required claim binding missing')
    if (el.role === 'decoration' || !within(el.box, scene.canvas))
      fail(req.id, 'Required object must be visible content')
    if (req.kind === 'exact-text') {
      const binding = `requirementId=${req.id}; slideId=${req.slideId}; elementId=${req.elementId}; claimId=${req.claimId}`
      if (el.type !== 'text')
        fail(
          req.id,
          `Required native text type mismatch; ${binding}; expectedType=text; actualType=${el.type}. Inspect the complete original returned trustedPlan.ledger.requirements. requirementId is not an element ID; use the returned elementId for the native object.${
            el.type === 'table'
              ? ' For native table evidence, use the host-published sourceTables to create a new plan proposal with a header claim and one claim per complete source row excerpt, each with explicit tableRow={tableId,rowIndex}; register the new plan and use its newly returned ledger with the corresponding draft and Scene. The existing draft remains bound to its original plan. Keep Scene.claims and Scene.sources identical to the returned ledger.'
              : ''
          }`,
        )
      const actualText = el.runs.map((r) => r.text).join('')
      if (!sameRequiredText(actualText, req.expectedText)) {
        const excerpt = (text: string): string => {
          const escaped = JSON.stringify(text),
            marker = '...[truncated]'
          return escaped.length <= 256 ? escaped : escaped.slice(0, 256 - marker.length) + marker
        }
        fail(
          req.id,
          `Required native text value mismatch; ${binding}; expectedExcerpt=${excerpt(req.expectedText)}; actualExcerpt=${excerpt(actualText)}; full expectedText: trustedPlan.ledger.requirements entry id=${req.id}.expectedText; JSON-escaped excerpts are limited to 256 characters and truncation is marked [truncated].`,
        )
      }
      if (el.fontSizePt < req.minFontPt)
        fail(
          req.id,
          `Required native text font size mismatch; ${binding}; actualFontSizePt=${el.fontSizePt}; minFontPt=${req.minFontPt}. Inspect the complete original returned trustedPlan.ledger.requirements entry id=${req.id}.`,
        )
      if (req.containerId !== undefined && el.containerId !== req.containerId)
        fail(req.id, 'Required node label container mismatch')
      let background: SceneElement | undefined
      if (el.containerId !== undefined) {
        background = slide.elements.find((e) => e.id === el.containerId)
      } else {

        for (const under of slide.elements)
          if (
            under !== el &&
            under.type === 'shape' &&
            under.z < el.z &&
            under.box.x <= el.box.x &&
            under.box.y <= el.box.y &&
            under.box.x + under.box.width >= el.box.x + el.box.width &&
            under.box.y + under.box.height >= el.box.y + el.box.height &&
            typeof under.fill === 'string' &&
            Boolean(under.fill.trim()) &&
            (background === undefined || under.z > background.z)
          )
            background = under
      }
      const bg = background?.type === 'shape' ? background.fill : scene.tokens.background

      const visibleColors = new Set(el.runs.filter((run) => /\S/.test(run.text)).map((run) => run.color ?? el.color))
      for (const color of visibleColors) {
        const l1 = luminance(color),
          l2 = luminance(bg)
        const ratio = (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05)
        if (ratio < 3)
          fail(req.id, `Required text has insufficient contrast; ${binding}; foreground=${color}; background=${bg}; contrast=${ratio.toFixed(2)}:1; minimum=3:1. Change the effective text/run color or, if the text is on a shape, set containerId to that actual background shape.`)
      }

      for (const cover of slide.elements)
        if (
          cover !== el &&
          cover.z > el.z &&
          ['shape', 'image', 'table', 'chart'].includes(cover.type) &&
          cover.box.x <= el.box.x &&
          cover.box.y <= el.box.y &&
          cover.box.x + cover.box.width >= el.box.x + el.box.width &&
          cover.box.y + cover.box.height >= el.box.y + el.box.height
        )
          fail(req.id, 'Required text is covered by a later object')
    } else if (req.kind === 'chart-data') {
      if (el.type !== 'chart' || el.dataRef !== req.dataRef || !datasets.has(req.dataRef))
        fail(req.id, 'Required native chart/data mismatch')
    } else if (req.kind === 'flow-edge') {
      if (el.type !== 'connector' || el.fromId !== req.fromId || el.toId !== req.toId)
        fail(req.id, 'Required flow endpoints mismatch')
    } else if (req.kind === 'source-image') {
      if (el.type !== 'image' || el.assetRef !== req.assetRef || !assets.has(req.assetRef))
        fail(req.id, 'Required source image mismatch')
    } else if (req.kind === 'table-row') {
      const table = sourceTables.get(req.sourceTableId),
        claim = claims.get(req.claimId)
      if (
        !table ||
        table.sourceId !== req.sourceId ||
        table.tableHash !== req.sourceTableHash ||
        table.headerRows !== req.headerRows ||
        canonical(table.rows[req.rowIndex]) !== canonical(req.expectedCells) ||
        claim?.tableRow?.tableId !== table.id ||
        claim.tableRow.rowIndex !== req.rowIndex ||
        !claim.sourceIds.includes(req.sourceId) ||
        !slide.sourceIds.includes(req.sourceId) ||
        !slide.claimIds.includes(req.claimId) ||
        !el.sourceIds.includes(req.sourceId)
      ) {
        const issues: string[] = []
        if (!table) {
          issues.push('trusted sourceTables does not contain sourceTableId')
        } else {
          if (table.sourceId !== req.sourceId)
            issues.push('trusted source table sourceId differs from requirement.sourceId')
          if (table.tableHash !== req.sourceTableHash)
            issues.push('trusted source table tableHash differs from requirement.sourceTableHash')
          if (table.headerRows !== req.headerRows)
            issues.push('trusted source table headerRows differs from requirement.headerRows')
          if (canonical(table.rows[req.rowIndex]) !== canonical(req.expectedCells))
            issues.push('trusted source table row differs from requirement.expectedCells or rowIndex is out of range')
        }
        if (!claim) {
          issues.push('trusted claims does not contain claimId')
        } else {
          if (!claim.tableRow) {
            issues.push('trusted claim.tableRow is missing')
          } else {
            if (table && claim.tableRow.tableId !== table.id)
              issues.push('trusted claim.tableRow.tableId differs from sourceTableId')
            if (claim.tableRow.rowIndex !== req.rowIndex)
              issues.push('trusted claim.tableRow.rowIndex differs from requirement.rowIndex')
          }
          if (!claim.sourceIds.includes(req.sourceId))
            issues.push('trusted claim.sourceIds is missing sourceId')
        }
        if (!slide.sourceIds.includes(req.sourceId))
          issues.push('slide.sourceIds is missing sourceId')
        if (!slide.claimIds.includes(req.claimId))
          issues.push('slide.claimIds is missing claimId')
        if (!el.sourceIds.includes(req.sourceId))
          issues.push('element.sourceIds is missing sourceId')
        fail(
          req.id,
          `Required source table row/claim/source binding mismatch; requirementId=${req.id}; slideId=${req.slideId}; elementId=${req.elementId}; claimId=${req.claimId}; sourceId=${req.sourceId}; sourceTableId=${req.sourceTableId}; issues: ${issues.join('; ')}. Restore missing Scene references using these trusted IDs. If trusted ledger fields disagree, register a corrected source-backed plan instead of changing the ledger.`,
        )
      }
      if (
        el.type !== 'table' ||
        canonical(el.rows) !== canonical(table.rows) ||
        el.headerRows !== table.headerRows ||
        el.fontSizePt < req.minFontPt ||
        el.color === undefined ||
        el.fill === undefined
      )
        fail(req.id, 'Required native table/grid/header/font/style mismatch')
      const rowHeight = el.box.height / el.rows.length
      for (const [rowIndex, row] of el.rows.entries()) {
        const foreground = luminance(
            rowIndex < el.headerRows ? (el.headerColor ?? el.color) : el.color,
          ),
          background = luminance(rowIndex < el.headerRows ? (el.headerFill ?? el.fill) : el.fill)
        if (
          (Math.max(foreground, background) + 0.05) / (Math.min(foreground, background) + 0.05) <
          3
        )
          fail(req.id, 'Required table text has insufficient contrast')
        let x = el.box.x
        for (const [columnIndex] of row.entries()) {
          const width = el.columnWidthsPt[columnIndex]!,
            y = el.box.y + rowIndex * rowHeight
          for (const cover of slide.elements)
            if (
              cover !== el &&
              (cover.z > el.z ||
                (cover.z === el.z && slide.elements.indexOf(cover) > slide.elements.indexOf(el))) &&
              ['shape', 'image', 'table', 'chart'].includes(cover.type) &&
              cover.box.x <= x &&
              cover.box.y <= y &&
              cover.box.x + cover.box.width >= x + width &&
              cover.box.y + cover.box.height >= y + rowHeight
            )
              fail(req.id, 'Required table cell is covered by a later object')
          x += width
        }
      }
    }
  }
  for (const claim of ledger.claims)
    if (claim.required && !ledger.requirements.some((req) => req.claimId === claim.id))
      fail(claim.id, 'Required claim lacks host semantic requirements')
  return scene
}

const sceneSchema: Schema = {
  $schema: 'https://json-schema.org/draft/2020-12/schema',
  $id: 'urn:neuprose:ppt-scene:2',
  title: 'Neuprose authoring scene 2.0 (V3 design)',
  description:
    '生成用子集，不是既有PPT的完整真相源。严格JSON解析、独立宿主账本和语义/原生/视觉检查同时必需。',
  type: 'object',
  properties: {
    schemaVersion: { const: '2.0' },
    deckId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
    title: { type: 'string', maxLength: 100000 },
    mode: { enum: ['native', 'image-guided'] },
    canvas: {
      type: 'object',
      properties: {
        width: { type: 'number', exclusiveMinimum: 0, maximum: 14400 },
        height: { type: 'number', exclusiveMinimum: 0, maximum: 14400 },
        unit: { const: 'pt' },
      },
      required: ['width', 'height', 'unit'],
      additionalProperties: false,
    },
    tokens: { $ref: '#/$defs/tokens' },
    sources: { type: 'array', items: { $ref: '#/$defs/source' }, maxItems: 10000 },
    claims: { type: 'array', items: { $ref: '#/$defs/claim' }, maxItems: 10000 },
    assets: { type: 'array', items: { $ref: '#/$defs/asset' }, maxItems: 10000 },
    datasets: { type: 'array', items: { $ref: '#/$defs/dataset' }, maxItems: 10000 },
    slides: { type: 'array', items: { $ref: '#/$defs/slide' }, minItems: 1, maxItems: 200 },
    ledgerRef: {
      type: 'object',
      properties: {
        id: { type: 'string', minLength: 1, maxLength: 128 },
        revision: { type: 'integer', minimum: 1 },
        sha256: { type: 'string', pattern: '^[a-f0-9]{64}$', maxLength: 100000 },
      },
      required: ['id', 'revision', 'sha256'],
      additionalProperties: false,
    },
  },
  required: [
    'schemaVersion',
    'deckId',
    'title',
    'mode',
    'canvas',
    'tokens',
    'sources',
    'claims',
    'assets',
    'datasets',
    'slides',
    'ledgerRef',
  ],
  additionalProperties: false,
  $defs: {
    box: {
      type: 'object',
      properties: {
        x: { type: 'number' },
        y: { type: 'number' },
        width: { type: 'number', exclusiveMinimum: 0 },
        height: { type: 'number', exclusiveMinimum: 0 },
      },
      required: ['x', 'y', 'width', 'height'],
      additionalProperties: false,
    },
    connectorBox: {
      oneOf: [
        {
          type: 'object',
          properties: {
            x: { type: 'number' },
            y: { type: 'number' },
            width: { type: 'number', exclusiveMinimum: 0 },
            height: { type: 'number', minimum: 0 },
          },
          required: ['x', 'y', 'width', 'height'],
          additionalProperties: false,
        },
        {
          type: 'object',
          properties: {
            x: { type: 'number' },
            y: { type: 'number' },
            width: { type: 'number', const: 0 },
            height: { type: 'number', exclusiveMinimum: 0 },
          },
          required: ['x', 'y', 'width', 'height'],
          additionalProperties: false,
        },
      ],
    },
    run: {
      type: 'object',
      properties: {
        text: { type: 'string', minLength: 1, maxLength: 100000 },
        bold: { type: 'boolean' },
        italic: { type: 'boolean' },
        color: { type: 'string', pattern: '^#[A-Fa-f0-9]{6}$', maxLength: 100000 },
      },
      required: ['text'],
      additionalProperties: false,
    },
    notes: {
      type: 'object',
      properties: {
        text: { type: 'string', maxLength: 100000 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        academic: {
          type: 'object',
          description:
            'Adds a timed rehearsal section after the authored script. Optional defense answers must quote an admitted passage at the specified source revision and anchor.',
          properties: {
            locale: { enum: ['en', 'zh', 'zh-TW'] },
            questions: {
              type: 'array',
              minItems: 1,
              maxItems: 2,
              items: {
                type: 'object',
                properties: {
                  question: { type: 'string', minLength: 1, maxLength: 500 },
                  answer: { type: 'string', minLength: 1, maxLength: 1200 },
                  source: {
                    type: 'object',
                    properties: {
                      sha256: { type: 'string', pattern: '^[a-f0-9]{64}$' },
                      anchor: { type: 'string', minLength: 1, maxLength: 256 },
                    },
                    required: ['sha256', 'anchor'],
                    additionalProperties: false,
                  },
                },
                required: ['question', 'answer', 'source'],
                additionalProperties: false,
              },
            },
          },
          additionalProperties: false,
        },
      },
      required: ['text', 'sourceIds'],
      additionalProperties: false,
    },
    source: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        kind: { enum: ['document', 'attachment', 'url', 'user', 'demo'] },
        label: { type: 'string', maxLength: 100000 },
        locator: { type: 'string', maxLength: 100000 },
        snapshotRevision: { type: 'string', maxLength: 100000 },
      },
      required: ['id', 'kind', 'label', 'locator'],
      additionalProperties: false,
      allOf: [
        {
          if: { properties: { kind: { const: 'url' } }, required: ['kind'] },
          then: {
            properties: { locator: { type: 'string', pattern: '^https?://', maxLength: 4096 } },
          },
        },
      ],
    },
    claim: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        text: { type: 'string', maxLength: 100000 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        required: { type: 'boolean' },
        tableRow: {
          type: 'object',
          properties: {
            tableId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
            rowIndex: { type: 'integer', minimum: 0, maximum: 9999 },
          },
          required: ['tableId', 'rowIndex'],
          additionalProperties: false,
        },
      },
      required: ['id', 'text', 'sourceIds', 'required'],
      additionalProperties: false,
    },
    asset: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        resourceId: {
          type: 'string',
          pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
          maxLength: 100000,
        },
        kind: { enum: ['photo', 'illustration', 'source-figure', 'logo', 'background'] },
        sha256: { type: 'string', pattern: '^[a-f0-9]{64}$', maxLength: 100000 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        preserveOriginal: { type: 'boolean' },
      },
      required: ['id', 'resourceId', 'kind', 'sourceIds', 'preserveOriginal', 'sha256'],
      additionalProperties: false,
    },
    series: {
      type: 'object',
      properties: {
        name: { type: 'string', maxLength: 100000 },
        values: {
          type: 'array',
          items: { type: ['number', 'null'] },
          minItems: 1,
          maxItems: 10000,
        },
        xValues: {
          type: 'array',
          items: { type: ['number', 'null'] },
          minItems: 1,
          maxItems: 10000,
        },
      },
      required: ['name', 'values'],
      additionalProperties: false,
    },
    dataset: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        categories: {
          type: 'array',
          items: { type: 'string', maxLength: 100000 },
          minItems: 1,
          maxItems: 10000,
        },
        series: { type: 'array', items: { $ref: '#/$defs/series' }, minItems: 1, maxItems: 10000 },
        unit: { type: 'string', maxLength: 100000 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
      },
      required: ['id', 'categories', 'series', 'unit', 'sourceIds'],
      additionalProperties: false,
    },
    tokens: {
      type: 'object',
      properties: {
        fontFamily: { type: 'string', maxLength: 100000 },
        fallbackFonts: {
          type: 'array',
          items: { type: 'string', maxLength: 100000 },
          maxItems: 10000,
        },
        background: { type: 'string', pattern: '^#[A-Fa-f0-9]{6}$', maxLength: 100000 },
        foreground: { type: 'string', pattern: '^#[A-Fa-f0-9]{6}$', maxLength: 100000 },
        accent: { type: 'string', pattern: '^#[A-Fa-f0-9]{6}$', maxLength: 100000 },
        titlePt: { type: 'number', exclusiveMinimum: 0 },
        bodyPt: { type: 'number', exclusiveMinimum: 0 },
        sourcePt: { type: 'number', exclusiveMinimum: 0 },
        marginPt: { type: 'number', minimum: 0 },
      },
      required: [
        'fontFamily',
        'fallbackFonts',
        'background',
        'foreground',
        'accent',
        'titlePt',
        'bodyPt',
        'sourcePt',
        'marginPt',
      ],
      additionalProperties: false,
    },
    text: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        type: { const: 'text' },
        box: { $ref: '#/$defs/box' },
        z: { type: 'integer', minimum: 0 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        claimIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        role: { enum: ['title', 'body', 'evidence', 'decoration', 'source', 'label'] },
        editableKind: { const: 'native-text' },
        runs: { type: 'array', items: { $ref: '#/$defs/run' }, minItems: 1, maxItems: 10000 },
        fontFamily: { type: 'string', maxLength: 100000 },
        fontSizePt: { type: 'number', exclusiveMinimum: 0 },
        color: { type: 'string', pattern: '^#[A-Fa-f0-9]{6}$', maxLength: 100000 },
        align: { enum: ['left', 'center', 'right'] },
        lineHeight: { type: 'number', minimum: 1 },
        paddingPt: { type: 'number', minimum: 0 },
        containerId: {
          type: 'string',
          pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
          maxLength: 100000,
        },
      },
      required: [
        'id',
        'type',
        'box',
        'z',
        'sourceIds',
        'claimIds',
        'role',
        'editableKind',
        'runs',
        'fontFamily',
        'fontSizePt',
        'color',
        'align',
      ],
      additionalProperties: false,
    },
    shape: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        type: { const: 'shape' },
        box: { $ref: '#/$defs/box' },
        z: { type: 'integer', minimum: 0 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        claimIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        role: { enum: ['title', 'body', 'evidence', 'decoration', 'source', 'label'] },
        editableKind: { const: 'native-shape' },
        shape: { enum: ['rect', 'roundRect', 'ellipse', 'triangle', 'chevron'] },
        fill: { type: 'string', pattern: '^#[A-Fa-f0-9]{6}$', maxLength: 100000 },
        stroke: { type: 'string', pattern: '^#[A-Fa-f0-9]{6}$', maxLength: 100000 },
        strokeWidthPt: { type: 'number', minimum: 0 },
      },
      required: [
        'id',
        'type',
        'box',
        'z',
        'sourceIds',
        'claimIds',
        'role',
        'editableKind',
        'shape',
        'fill',
      ],
      additionalProperties: false,
    },
    image: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        type: { const: 'image' },
        box: { $ref: '#/$defs/box' },
        z: { type: 'integer', minimum: 0 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        claimIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        role: { enum: ['title', 'body', 'evidence', 'decoration', 'source', 'label'] },
        editableKind: { const: 'editable-image' },
        assetRef: {
          type: 'string',
          pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
          maxLength: 100000,
        },
        fit: { enum: ['contain', 'cover'] },
        alt: { type: 'string', maxLength: 100000 },
      },
      required: [
        'id',
        'type',
        'box',
        'z',
        'sourceIds',
        'claimIds',
        'role',
        'editableKind',
        'assetRef',
        'fit',
        'alt',
      ],
      additionalProperties: false,
    },
    chart: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        type: { const: 'chart' },
        box: { $ref: '#/$defs/box' },
        z: { type: 'integer', minimum: 0 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        claimIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        role: { enum: ['title', 'body', 'evidence', 'decoration', 'source', 'label'] },
        editableKind: { const: 'native-chart' },
        chartType: { enum: ['column', 'bar', 'line', 'pie', 'area', 'scatter'] },
        dataRef: {
          type: 'string',
          pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
          maxLength: 100000,
        },
        showLegend: { type: 'boolean' },
        categoryAxisTitle: { type: 'string', maxLength: 100000 },
        valueAxisTitle: { type: 'string', maxLength: 100000 },
        valueAxisMin: { type: 'number' },
        valueAxisMax: { type: 'number' },
        axisJustification: { type: 'string', minLength: 1, maxLength: 2000 },
        title: { type: 'string', minLength: 1, maxLength: 1000, pattern: '\\S' },
        dataLabels: { type: 'boolean' },
        categoryAxisReversed: {
          type: 'boolean',
          description: 'Only valid for chartType=bar; does not reorder the source dataset.',
        },
        fontSizePt: {
          type: 'number',
          minimum: 1,
          maximum: 4000,
          description: 'Chart text size in pt; uses tokens.bodyPt when omitted.',
        },
        fontFamily: {
          type: 'string',
          minLength: 1,
          maxLength: 256,
          pattern: '^(?=[\\s\\S]*\\S)[^\\u0000-\\u001F\\u007F-\\u009F]+(?![\\s\\S])',
          description:
            'Chart text family; uses tokens.fontFamily when omitted. Preserve the original valid string without trimming or normalization.',
        },
      },
      required: [
        'id',
        'type',
        'box',
        'z',
        'sourceIds',
        'claimIds',
        'role',
        'editableKind',
        'chartType',
        'dataRef',
        'showLegend',
      ],
      additionalProperties: false,
    },
    table: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        type: { const: 'table' },
        box: { $ref: '#/$defs/box' },
        z: { type: 'integer', minimum: 0 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        claimIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        role: { enum: ['title', 'body', 'evidence', 'decoration', 'source', 'label'] },
        editableKind: { const: 'native-table' },
        rows: {
          type: 'array',
          items: {
            type: 'array',
            items: { type: 'string', maxLength: 100000 },
            minItems: 1,
            maxItems: 10000,
          },
          minItems: 1,
          maxItems: 10000,
        },
        headerRows: { type: 'integer', minimum: 0 },
        columnWidthsPt: {
          type: 'array',
          items: { type: 'number', exclusiveMinimum: 0 },
          minItems: 1,
          maxItems: 10000,
        },
        fontSizePt: { type: 'number', exclusiveMinimum: 0 },
        verticalAlign: {
          enum: ['top', 'middle', 'bottom'],
          description:
            'Vertical alignment of text in every native table cell; omitted keeps the top default.',
        },
        color: { type: 'string', pattern: '^#[A-Fa-f0-9]{6}$' },
        fill: { type: 'string', pattern: '^#[A-Fa-f0-9]{6}$' },
        headerColor: {
          type: 'string',
          pattern: '^#[A-Fa-f0-9]{6}$',
          description: 'Text color for header rows; falls back to color. Requires headerRows>0.',
        },
        headerFill: {
          type: 'string',
          pattern: '^#[A-Fa-f0-9]{6}$',
          description: 'Cell fill for header rows; falls back to fill. Requires headerRows>0.',
        },
        borderColor: {
          type: 'string',
          pattern: '^#[A-Fa-f0-9]{6}$',
          description: 'Explicit color for all four edges of every native table cell.',
        },
        borderWidthPt: {
          type: 'number',
          exclusiveMinimum: 0,
          maximum: 7.2,
          description:
            'Requires borderColor. Defaults to 1 pt when omitted. The compiler also checks actual cell insets before accepting a border width.',
        },
      },
      required: [
        'id',
        'type',
        'box',
        'z',
        'sourceIds',
        'claimIds',
        'role',
        'editableKind',
        'rows',
        'headerRows',
        'columnWidthsPt',
        'fontSizePt',
      ],
      additionalProperties: false,
    },
    connector: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        type: { const: 'connector' },
        box: { $ref: '#/$defs/connectorBox' },
        z: { type: 'integer', minimum: 0 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        claimIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        role: { enum: ['title', 'body', 'evidence', 'decoration', 'source', 'label'] },
        editableKind: { const: 'native-connector' },
        fromId: {
          type: 'string',
          pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
          maxLength: 100000,
        },
        toId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        fromAnchor: { enum: ['left', 'right', 'top', 'bottom', 'auto'] },
        toAnchor: { enum: ['left', 'right', 'top', 'bottom', 'auto'] },
        routing: { enum: ['straight', 'orthogonal'] },
        arrowEnd: { type: 'boolean' },
        color: { type: 'string', pattern: '^#[A-Fa-f0-9]{6}$', maxLength: 100000 },
        widthPt: { type: 'number', exclusiveMinimum: 0 },
      },
      required: [
        'id',
        'type',
        'box',
        'z',
        'sourceIds',
        'claimIds',
        'role',
        'editableKind',
        'fromId',
        'toId',
        'fromAnchor',
        'toAnchor',
        'routing',
        'arrowEnd',
        'color',
        'widthPt',
      ],
      additionalProperties: false,
    },
    equation: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        type: { const: 'equation' },
        box: { $ref: '#/$defs/box' },
        z: { type: 'integer', minimum: 0 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        claimIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        role: { enum: ['title', 'body', 'evidence', 'decoration', 'source', 'label'] },
        editableKind: { const: 'native-equation' },
        latex: { type: 'string', maxLength: 100000 },
        fontSizePt: { type: 'number', exclusiveMinimum: 0 },
        color: { type: 'string', pattern: '^#[A-Fa-f0-9]{6}$', maxLength: 100000 },
      },
      required: [
        'id',
        'type',
        'box',
        'z',
        'sourceIds',
        'claimIds',
        'role',
        'editableKind',
        'latex',
        'fontSizePt',
        'color',
      ],
      additionalProperties: false,
    },
    element: {
      oneOf: [
        { $ref: '#/$defs/text' },
        { $ref: '#/$defs/shape' },
        { $ref: '#/$defs/image' },
        { $ref: '#/$defs/chart' },
        { $ref: '#/$defs/table' },
        { $ref: '#/$defs/connector' },
        { $ref: '#/$defs/equation' },
      ],
    },
    animation: {
      type: 'object',
      properties: {
        elementId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },

        effect: {
          enum: [
            'appear',
            'fade',
            'flyIn',
            'wipe',
            'wipeDown',
            'splitIn',
            'bounce',
            'flipIn',
            'zoom',
            'pulse',
            'spin',
            'grow',
            'teeter',
            'disappear',
            'fadeOut',
            'flyOut',
            'wipeOut',
            'shrink',
            'zoomOut',
            'motionPath',
          ],
        },
        trigger: { enum: ['onClick', 'withPrev', 'afterPrev'] },
        durationMs: { type: 'integer', minimum: 0, maximum: 60000 },
        delayMs: { type: 'integer', minimum: 0, maximum: 60000 },
        direction: { enum: ['top', 'bottom', 'left', 'right'] },
        paragraph: { type: 'integer', minimum: 0, maximum: 500 },
        motionPath: { type: 'string', maxLength: 4000 },
      },
      required: ['elementId', 'effect', 'trigger', 'durationMs', 'delayMs'],
      additionalProperties: false,
    },
    slide: {
      type: 'object',
      properties: {
        id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
        title: { type: 'string', maxLength: 100000 },
        purpose: { type: 'string', maxLength: 100000 },
        sourceIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        claimIds: {
          type: 'array',
          items: {
            type: 'string',
            pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
            maxLength: 100000,
          },
          uniqueItems: true,
          maxItems: 10000,
        },
        notes: { $ref: '#/$defs/notes' },
        elements: { type: 'array', items: { $ref: '#/$defs/element' }, minItems: 1, maxItems: 500 },
        animations: { type: 'array', items: { $ref: '#/$defs/animation' }, maxItems: 500 },
        intentionalOverlapPairs: {
          type: 'array',
          items: {
            type: 'array',
            items: {
              type: 'string',
              pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
              maxLength: 100000,
            },
            minItems: 2,
            maxItems: 2,
          },
          maxItems: 10000,
        },
      },
      required: ['id', 'title', 'purpose', 'sourceIds', 'claimIds', 'notes', 'elements'],
      additionalProperties: false,
    },
  },
}
const ledgerSchema: Schema = {
  $schema: 'https://json-schema.org/draft/2020-12/schema',
  $id: 'urn:neuprose:trusted-content-ledger:1',
  title: 'Reference host-owned immutable content ledger',
  type: 'object',
  properties: {
    schemaVersion: { const: '1.0' },
    ledgerId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
    revision: { type: 'integer', minimum: 1 },
    sourceStatus: { enum: ['demo', 'source-grounded', 'unverified'] },
    sources: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
          kind: { enum: ['document', 'attachment', 'url', 'user', 'demo'] },
          label: { type: 'string', maxLength: 100000 },
          locator: { type: 'string', maxLength: 100000 },
          snapshotRevision: { type: 'string', maxLength: 100000 },
        },
        required: ['id', 'kind', 'label', 'locator'],
        additionalProperties: false,
        allOf: [
          {
            if: { properties: { kind: { const: 'url' } }, required: ['kind'] },
            then: {
              properties: { locator: { type: 'string', pattern: '^https?://', maxLength: 4096 } },
            },
          },
        ],
      },
      maxItems: 10000,
    },
    claims: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
          text: { type: 'string', maxLength: 100000 },
          sourceIds: {
            type: 'array',
            items: {
              type: 'string',
              pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
              maxLength: 100000,
            },
            uniqueItems: true,
            maxItems: 10000,
          },
          required: { type: 'boolean' },
          tableRow: {
            type: 'object',
            properties: {
              tableId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              rowIndex: { type: 'integer', minimum: 0, maximum: 9999 },
            },
            required: ['tableId', 'rowIndex'],
            additionalProperties: false,
          },
        },
        required: ['id', 'text', 'sourceIds', 'required'],
        additionalProperties: false,
      },
      maxItems: 10000,
    },
    datasets: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$', maxLength: 100000 },
          categories: {
            type: 'array',
            items: { type: 'string', maxLength: 100000 },
            minItems: 1,
            maxItems: 10000,
          },
          series: {
            type: 'array',
            items: { $ref: '#/$defs/series' },
            minItems: 1,
            maxItems: 10000,
          },
          unit: { type: 'string', maxLength: 100000 },
          sourceIds: {
            type: 'array',
            items: {
              type: 'string',
              pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
              maxLength: 100000,
            },
            uniqueItems: true,
            maxItems: 10000,
          },
        },
        required: ['id', 'categories', 'series', 'unit', 'sourceIds'],
        additionalProperties: false,
      },
      maxItems: 10000,
    },
    sourceTables: {
      type: 'array',
      maxItems: 10000,
      items: {
        type: 'object',
        properties: {
          id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
          sourceId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
          sourceHash: { type: 'string', pattern: '^[a-f0-9]{64}$' },
          tableHash: { type: 'string', pattern: '^[a-f0-9]{64}$' },
          headerRows: { const: 1 },
          rows: {
            type: 'array',
            items: {
              type: 'array',
              items: { type: 'string', maxLength: 100000 },
              minItems: 2,
              maxItems: 10000,
            },
            minItems: 2,
            maxItems: 10000,
          },
          locator: {
            type: 'object',
            properties: {
              startLine: { type: 'integer', minimum: 1 },
              endLine: { type: 'integer', minimum: 1 },
            },
            required: ['startLine', 'endLine'],
            additionalProperties: false,
          },
        },
        required: ['id', 'sourceId', 'sourceHash', 'tableHash', 'headerRows', 'rows', 'locator'],
        additionalProperties: false,
      },
    },
    slideOrder: {
      type: 'array',
      items: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
      minItems: 1,
      maxItems: 200,
      uniqueItems: true,
    },
    requirements: {
      type: 'array',
      items: {
        oneOf: [
          {
            type: 'object',
            properties: {
              id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              slideId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              elementId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              claimId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              kind: { const: 'table-row' },
              sourceTableId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              sourceId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              sourceTableHash: { type: 'string', pattern: '^[a-f0-9]{64}$' },
              rowIndex: { type: 'integer', minimum: 0, maximum: 9999 },
              expectedCells: {
                type: 'array',
                items: { type: 'string', maxLength: 100000 },
                minItems: 2,
                maxItems: 10000,
              },
              headerRows: { const: 1 },
              minFontPt: { type: 'number', exclusiveMinimum: 0, maximum: 200 },
            },
            required: [
              'id',
              'slideId',
              'elementId',
              'claimId',
              'kind',
              'sourceTableId',
              'sourceId',
              'sourceTableHash',
              'rowIndex',
              'expectedCells',
              'headerRows',
              'minFontPt',
            ],
            additionalProperties: false,
          },
          {
            type: 'object',
            properties: {
              id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              slideId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              elementId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              claimId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              kind: { const: 'exact-text' },
              expectedText: { type: 'string', minLength: 1, maxLength: 100000 },
              minFontPt: { type: 'number', exclusiveMinimum: 0, maximum: 200 },
              containerId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
            },
            required: [
              'id',
              'slideId',
              'elementId',
              'claimId',
              'kind',
              'expectedText',
              'minFontPt',
            ],
            additionalProperties: false,
          },
          {
            type: 'object',
            properties: {
              id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              slideId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              elementId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              claimId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              kind: { const: 'chart-data' },
              dataRef: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
            },
            required: ['id', 'slideId', 'elementId', 'claimId', 'kind', 'dataRef'],
            additionalProperties: false,
          },
          {
            type: 'object',
            properties: {
              id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              slideId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              elementId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              claimId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              kind: { const: 'flow-edge' },
              fromId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              toId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
            },
            required: ['id', 'slideId', 'elementId', 'claimId', 'kind', 'fromId', 'toId'],
            additionalProperties: false,
          },
          {
            type: 'object',
            properties: {
              id: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              slideId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              elementId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              claimId: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
              kind: { const: 'source-image' },
              assetRef: { type: 'string', pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$' },
            },
            required: ['id', 'slideId', 'elementId', 'claimId', 'kind', 'assetRef'],
            additionalProperties: false,
          },
        ],
      },
      minItems: 1,
      maxItems: 10000,
    },
  },
  required: [
    'schemaVersion',
    'ledgerId',
    'revision',
    'sourceStatus',
    'sources',
    'claims',
    'datasets',
    'slideOrder',
    'requirements',
  ],
  additionalProperties: false,
  $defs: {
    series: {
      type: 'object',
      properties: {
        name: { type: 'string', maxLength: 100000 },
        values: {
          type: 'array',
          items: { type: ['number', 'null'] },
          minItems: 1,
          maxItems: 10000,
        },
        xValues: {
          type: 'array',
          items: { type: ['number', 'null'] },
          minItems: 1,
          maxItems: 10000,
        },
      },
      required: ['name', 'values'],
      additionalProperties: false,
    },
  },
}
