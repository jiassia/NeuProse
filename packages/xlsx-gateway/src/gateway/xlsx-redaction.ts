import { shiftCellArea, type StructuralOp } from './xlsx-structure'

import { nextFreeRelationshipId } from './xlsx-sheets'
import { appendDefinedNames, escapeXmlText, unescapeXml } from './xlsx-defined-names'

export class RedactionError extends Error {}

export interface RedactionMark {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
  readonly label: string

  readonly previousFill?: string | null | undefined
}

export interface SheetRedactionState {
  readonly sheetName: string
  readonly marks: readonly RedactionMark[]
}

export const REDACTION_PART_PATH = 'xl/gxRedactions.json'
const REDACTION_CONTENT_TYPE = 'application/json'
const REDACTION_REL_TYPE = 'urn:neuprose:relationships:redactions:2026'
const REDACTION_RELATIONSHIP = /<Relationship\b(?=[^>]*\bTarget=(["'])(?:\/?xl\/|\.\/)?gxRedactions\.json\1)[^>]*\/\s*>/g
const WORKBOOK_RELS_PATH = 'xl/_rels/workbook.xml.rels'
const CONTENT_TYPES_PATH = '[Content_Types].xml'
const PART_VERSION = 1

export interface RedactionPackage {
  has(path: string): Promise<boolean>
  readText(path: string): Promise<string>
  write(path: string, content: string): void
  add(path: string, content: string): void
  remove(path: string): void
}

function isNonNegativeInteger(value: unknown): value is number {
  return typeof value === 'number' && Number.isInteger(value) && value >= 0
}

export function parseRedactionPart(text: string): SheetRedactionState[] {
  let parsed: unknown
  try {
    parsed = JSON.parse(text)
  } catch (err) {
    throw new RedactionError(
      `${REDACTION_PART_PATH} is not valid JSON — refusing to save, because reading it as ` +
        `"no withheld cells" would reveal the values it records. (${err instanceof Error ? err.message : String(err)})`,
    )
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) {
    throw new RedactionError(`${REDACTION_PART_PATH} must hold an object.`)
  }
  const root = parsed as Record<string, unknown>
  if (root.version !== PART_VERSION) {
    throw new RedactionError(
      `${REDACTION_PART_PATH} has version ${JSON.stringify(root.version)}, but this ` +
        `version of Neuprose only understands ${PART_VERSION}. Refusing to save.`,
    )
  }
  const sheets = root.sheets
  if (!Array.isArray(sheets)) {
    throw new RedactionError(`${REDACTION_PART_PATH} has no "sheets" array.`)
  }
  return sheets.map((entry, sheetIndex) => {
    if (typeof entry !== 'object' || entry === null) {
      throw new RedactionError(`${REDACTION_PART_PATH} sheets[${sheetIndex}] is not an object.`)
    }
    const sheet = entry as Record<string, unknown>
    if (typeof sheet.name !== 'string' || sheet.name === '') {
      throw new RedactionError(`${REDACTION_PART_PATH} sheets[${sheetIndex}] has no sheet name.`)
    }

    const sheetName = sheet.name
    const marks = sheet.marks
    if (!Array.isArray(marks)) {
      throw new RedactionError(`${REDACTION_PART_PATH} sheet "${sheetName}" has no "marks" array.`)
    }
    return {
      sheetName,
      marks: marks.map((mark, markIndex) => parseMark(sheetName, mark, markIndex)),
    }
  })
}

function parseMark(sheetName: string, mark: unknown, markIndex: number): RedactionMark {
  const where = `${REDACTION_PART_PATH} sheet "${sheetName}" marks[${markIndex}]`
  if (typeof mark !== 'object' || mark === null) {
    throw new RedactionError(`${where} is not an object.`)
  }
  const record = mark as Record<string, unknown>

  const { startRow, endRow, startColumn, endColumn } = record
  if (!isNonNegativeInteger(startRow))
    throw new RedactionError(`${where} has an invalid "startRow".`)
  if (!isNonNegativeInteger(endRow)) throw new RedactionError(`${where} has an invalid "endRow".`)
  if (!isNonNegativeInteger(startColumn)) {
    throw new RedactionError(`${where} has an invalid "startColumn".`)
  }
  if (!isNonNegativeInteger(endColumn)) {
    throw new RedactionError(`${where} has an invalid "endColumn".`)
  }
  if (endRow < startRow || endColumn < startColumn) {
    throw new RedactionError(`${where} ends before it starts.`)
  }
  if (typeof record.label !== 'string' || record.label === '') {
    throw new RedactionError(`${where} has no label. The label is what the model reads.`)
  }

  const previousFill = record.previousFill
  return {
    startRow,
    endRow,
    startColumn,
    endColumn,
    label: record.label,
    ...(typeof previousFill === 'string' || previousFill === null ? { previousFill } : {}),
  }
}

export function serializeRedactionPart(states: readonly SheetRedactionState[]): string {

  const sheets = statesInWriteOrder(states).map((state) => ({
    name: state.sheetName,
    marks: [...state.marks]
      .sort(
        (left, right) =>
          left.startRow - right.startRow ||
          left.startColumn - right.startColumn ||
          left.endRow - right.endRow ||
          left.endColumn - right.endColumn,
      )
      .map((mark) => ({
        startRow: mark.startRow,
        endRow: mark.endRow,
        startColumn: mark.startColumn,
        endColumn: mark.endColumn,
        label: mark.label,

        ...('previousFill' in mark ? { previousFill: mark.previousFill ?? null } : {}),
      })),
  }))
  return `${JSON.stringify({ version: PART_VERSION, sheets }, null, 2)}\n`
}

export function rekeyRedactionStates(
  states: readonly SheetRedactionState[],
  renames: readonly { readonly sheetName: string; readonly newName: string }[],
  removals: readonly string[],
  structuralOps: readonly {
    readonly sheetName: string
    readonly ops: readonly StructuralOp[]
  }[] = [],
): SheetRedactionState[] {
  const renamed = new Map(renames.map((rename) => [rename.sheetName, rename.newName]))
  const removed = new Set(removals)
  return states
    .filter((state) => !removed.has(state.sheetName))
    .map((state) => {
      const newName = renamed.get(state.sheetName)
      const renamedState = newName === undefined ? state : { ...state, sheetName: newName }
      const ops = structuralOps.find((entry) => entry.sheetName === renamedState.sheetName)?.ops
      if (!ops || ops.length === 0) return renamedState

      const marks = renamedState.marks.flatMap((mark) => {
        const moved = shiftCellArea(mark, ops)
        return moved === null ? [] : [{ ...mark, ...moved }]
      })
      return { ...renamedState, marks }
    })
}

async function removeRedactionPart(
  pkg: RedactionPackage,
  touchedEntries: Set<string>,
): Promise<void> {
  if (!(await pkg.has(REDACTION_PART_PATH))) return
  pkg.remove(REDACTION_PART_PATH)
  touchedEntries.add(REDACTION_PART_PATH)

  const relationships = await pkg.readText(WORKBOOK_RELS_PATH)
  const withoutRel = relationships.replace(REDACTION_RELATIONSHIP, '')
  if (withoutRel !== relationships) {
    pkg.write(WORKBOOK_RELS_PATH, withoutRel)
    touchedEntries.add(WORKBOOK_RELS_PATH)
  }

  const contentTypes = await pkg.readText(CONTENT_TYPES_PATH)
  const withoutOverride = contentTypes.replace(
    new RegExp(`<Override\\b[^>]*PartName="/${REDACTION_PART_PATH}"[^>]*/>`),
    '',
  )
  if (withoutOverride !== contentTypes) {
    pkg.write(CONTENT_TYPES_PATH, withoutOverride)
    touchedEntries.add(CONTENT_TYPES_PATH)
  }
}

export async function applyRedactionPart(
  pkg: RedactionPackage,
  touchedEntries: Set<string>,
  states: readonly SheetRedactionState[],
): Promise<void> {

  if (states.every((state) => state.marks.length === 0)) {
    await removeRedactionPart(pkg, touchedEntries)
    return
  }

  const content = serializeRedactionPart(states)
  if (await pkg.has(REDACTION_PART_PATH)) {

    pkg.write(REDACTION_PART_PATH, content)
  } else {
    pkg.add(REDACTION_PART_PATH, content)
  }
  touchedEntries.add(REDACTION_PART_PATH)

  const relationships = await pkg.readText(WORKBOOK_RELS_PATH)
  let foundRelationship = false
  let nextRelationships = relationships.replace(REDACTION_RELATIONSHIP, (relationship) => {
    if (foundRelationship) return ''
    foundRelationship = true
    return /\bType=(["'])[^"']*\1/.test(relationship)
      ? relationship.replace(/\bType=(["'])[^"']*\1/, `Type="${REDACTION_REL_TYPE}"`)
      : relationship.replace(/\/\s*>$/, ` Type="${REDACTION_REL_TYPE}"/>`)
  })
  if (!foundRelationship) {
    const relationship =
      `<Relationship Id="${nextFreeRelationshipId(relationships)}" ` +
      `Type="${REDACTION_REL_TYPE}" Target="gxRedactions.json"/>`
    nextRelationships = relationships.replace('</Relationships>', `${relationship}</Relationships>`)
  }
  if (nextRelationships !== relationships) {
    pkg.write(
      WORKBOOK_RELS_PATH,
      nextRelationships,
    )
    touchedEntries.add(WORKBOOK_RELS_PATH)
  }

  const contentTypes = await pkg.readText(CONTENT_TYPES_PATH)
  if (!contentTypes.includes(`PartName="/${REDACTION_PART_PATH}"`)) {
    const override = `<Override PartName="/${REDACTION_PART_PATH}" ContentType="${REDACTION_CONTENT_TYPE}"/>`
    pkg.write(CONTENT_TYPES_PATH, contentTypes.replace('</Types>', `${override}</Types>`))
    touchedEntries.add(CONTENT_TYPES_PATH)
  }
}

export const REDACTION_MIRROR_PREFIX = '_gxRedaction_'
const MIRROR_VERSION = 1

const MIRROR_FORMULA_LIMIT = 255
const MIRROR_TRUNCATION_MARK = '…'

interface MirrorPayload {
  readonly v: number
  readonly sheet: number
  readonly from: readonly [number, number]
  readonly to: readonly [number, number]
  readonly label: string
}

function mirrorFormula(payload: MirrorPayload): string {
  return `"${JSON.stringify(payload).replaceAll('"', '""')}"`
}

function unmirrorFormula(body: string): string {
  const text = body.trim()
  return text.length >= 2 && text.startsWith('"') && text.endsWith('"')
    ? text.slice(1, -1).replaceAll('""', '"')
    : text
}

function labelFitter(payload: Omit<MirrorPayload, 'label'>): (label: string) => string {
  const overhead = Array.from(mirrorFormula({ ...payload, label: '' })).length
  const room = MIRROR_FORMULA_LIMIT - overhead
  return (label) => {
    const characters = Array.from(label)
    if (characters.length <= room) return label
    const kept = Math.max(0, room - 1)
    return characters.slice(0, kept).join('') + MIRROR_TRUNCATION_MARK
  }
}

function statesInWriteOrder(states: readonly SheetRedactionState[]): SheetRedactionState[] {
  return [...states]
    .filter((state) => state.marks.length > 0)
    .sort((left, right) =>
      left.sheetName < right.sheetName ? -1 : left.sheetName > right.sheetName ? 1 : 0,
    )
}

export function applyRedactionNameMirror(
  workbookXml: string,
  states: readonly SheetRedactionState[],
  sheetOrder: readonly string[],
): string {
  const stripped = workbookXml.replace(MIRROR_ELEMENT, '')
  const entries: string[] = []
  for (const state of statesInWriteOrder(states)) {
    const sheet = sheetOrder.indexOf(state.sheetName)
    if (sheet < 0) continue
    for (const mark of state.marks) {
      const payload = {
        v: MIRROR_VERSION,
        sheet,
        from: [mark.startRow, mark.startColumn],
        to: [mark.endRow, mark.endColumn],
      } as const
      const formula = mirrorFormula({ ...payload, label: labelFitter(payload)(mark.label) })
      entries.push(
        `<definedName name="${REDACTION_MIRROR_PREFIX}${entries.length + 1}" hidden="1">` +
          `${escapeXmlText(formula)}</definedName>`,
      )
    }
  }
  if (entries.length === 0) return stripped
  return appendDefinedNames(stripped, entries.join(''))
}

const MIRROR_ELEMENT = new RegExp(
  `<definedName\\b[^>]*\\bname="${REDACTION_MIRROR_PREFIX}\\d+"[^>]*>` +
    `(?:[\\s\\S]*?</definedName>|)`,
  'g',
)

export function parseRedactionNameMirror(
  workbookXml: string,
  sheetOrder: readonly string[],
): SheetRedactionState[] {
  const bySheet = new Map<string, RedactionMark[]>()
  for (const match of workbookXml.matchAll(MIRROR_ELEMENT)) {
    const element = match[0]
    const name = /\bname="([^"]*)"/.exec(element)?.[1] ?? '(unnamed)'
    const body = /<definedName\b[^>]*>([\s\S]*?)<\/definedName>/.exec(element)?.[1] ?? ''
    let payload: unknown
    try {
      payload = JSON.parse(unmirrorFormula(unescapeXml(body)))
    } catch (err) {
      throw new RedactionError(
        `Defined name "${name}" does not hold a redaction mirror this version can read — ` +
          `refusing to open the workbook as if nothing were withheld. (${
            err instanceof Error ? err.message : String(err)
          })`,
      )
    }
    const mark = mirrorMarkOf(name, payload, sheetOrder)
    const sheetName = mark[0]
    const marks = bySheet.get(sheetName)
    if (marks) marks.push(mark[1])
    else bySheet.set(sheetName, [mark[1]])
  }
  return [...bySheet].map(([sheetName, marks]) => ({ sheetName, marks }))
}

function mirrorMarkOf(
  name: string,
  payload: unknown,
  sheetOrder: readonly string[],
): [string, RedactionMark] {
  const where = `Defined name "${name}"`
  if (typeof payload !== 'object' || payload === null || Array.isArray(payload)) {
    throw new RedactionError(`${where} does not hold a redaction mirror.`)
  }
  const record = payload as Record<string, unknown>
  if (record.v !== MIRROR_VERSION) {
    throw new RedactionError(
      `${where} holds mirror version ${JSON.stringify(record.v)}, but this version of ` +
        `Neuprose only understands ${MIRROR_VERSION}. Refusing to open the workbook.`,
    )
  }
  if (!isNonNegativeInteger(record.sheet)) {
    throw new RedactionError(`${where} has no sheet position.`)
  }
  const sheetName = sheetOrder[record.sheet]
  if (sheetName === undefined) {
    throw new RedactionError(
      `${where} names sheet position ${record.sheet}, but the workbook has ` +
        `${sheetOrder.length} sheet(s) — the mirror and the file disagree about their shape.`,
    )
  }
  const from = mirrorCell(record.from, `${where} "from"`)
  const to = mirrorCell(record.to, `${where} "to"`)
  if (to[0] < from[0] || to[1] < from[1]) {
    throw new RedactionError(`${where} ends before it starts.`)
  }
  if (typeof record.label !== 'string' || record.label === '') {
    throw new RedactionError(`${where} has no label. The label is what the model reads.`)
  }
  return [
    sheetName,
    {
      startRow: from[0],
      startColumn: from[1],
      endRow: to[0],
      endColumn: to[1],
      label: record.label,
    },
  ]
}

function mirrorCell(value: unknown, where: string): [number, number] {
  if (
    !Array.isArray(value) ||
    value.length !== 2 ||
    !isNonNegativeInteger(value[0]) ||
    !isNonNegativeInteger(value[1])
  ) {
    throw new RedactionError(`${where} is not a cell corner.`)
  }
  return [value[0], value[1]]
}
