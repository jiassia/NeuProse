//! Breaking external workbook links (neuprose#2109): turns every formula
//! that references a broken [n] link into the literal its cached value
//! already holds, removes the link's parts and references, and renumbers the
//! [m] indices of the surviving links (the index is the position in
//! <externalReferences>, so removing one shifts every later one).
//!
//! References live in more places than the cell formulas: a defined name, a
//! conditional-formatting rule, a data-validation formula and a chart range can
//! all carry a [n]Sheet!ref too. Those are renumbered with the surviving links;
//! a reference to a link being broken cannot become a literal in place, so the
//! whole break is refused explicitly rather than silently leaving a dangling
//! [n] behind.

import { removePartOverride, removeRelationshipById } from './xlsx-sheets'
import type { EntrySource, MutationPlan } from './xlsx-gateway'

const QUOTED_REF = /'\[(\d+)\]((?:[^']|'')*)'/g
const BARE_REF = /\[(\d+)\]([^\s!(),;"'^&*<>=+\-*/[\]]+)/g

function referencedLinks(body: string): Set<number> {
  const found = new Set<number>()
  for (const re of [QUOTED_REF, BARE_REF]) {
    re.lastIndex = 0
    for (const match of body.matchAll(re)) {
      found.add(Number(match[1]))
    }
  }
  return found
}

function renumber(index: number, broken: readonly number[]): number {
  return index - broken.filter((n) => n < index).length
}

function renumberFormulaRefs(xml: string, broken: readonly number[]): string {
  return xml
    .replace(QUOTED_REF, (match, index: string, tail: string) => {
      const n = Number(index)
      return broken.includes(n) ? match : "'[" + renumber(n, broken) + ']' + tail + "'"
    })
    .replace(BARE_REF, (match, index: string, tail: string) => {
      const n = Number(index)
      return broken.includes(n) ? match : '[' + renumber(n, broken) + ']' + tail
    })
}

function referencesBroken(body: string, broken: readonly number[]): boolean {
  for (const n of referencedLinks(body)) {
    if (broken.includes(n)) return true
  }
  return false
}

const SHEET_FORMULA_BODY = /<(f|formula|formula1|formula2|xm:f)\b([^>]*)>([\s\S]*?)<\/\1>/g

function renumberSheetFormulaBodies(xml: string, broken: readonly number[]): string {
  return xml.replace(SHEET_FORMULA_BODY, (all, tag: string, attributes: string, body: string) => {
    if (referencesBroken(body, broken)) return all
    const next = renumberFormulaRefs(body, broken)
    return next === body ? all : '<' + tag + attributes + '>' + next + '</' + tag + '>'
  })
}

function assertNoBrokenSheetRefs(xml: string, broken: readonly number[]): void {
  for (const match of xml.matchAll(SHEET_FORMULA_BODY)) {
    if (!referencesBroken(match[3]!, broken)) continue
    const tag = match[1]!
    const where =
      tag === 'formula'
        ? 'a conditional-formatting rule'
        : tag === 'f'
          ? 'a cell formula'
          : tag === 'xm:f'
            ? 'an extension-list (x14) rule'
            : 'a data-validation rule'
    throw new Error(
      'the sheet has ' +
        where +
        ' that references the external link to break; remove or rewrite that reference first',
    )
  }

  const rest = xml
    .replace(/<is>[\s\S]*?<\/is>/g, '<is/>')
    .replace(/<v\b[^>]*>[\s\S]*?<\/v>/g, '')
    .replace(/<t\b[^>]*>[\s\S]*?<\/t>/g, '')
    .replace(SHEET_FORMULA_BODY, '')
  if (referencesBroken(rest, broken)) {
    throw new Error(
      'the sheet references the external link to break outside cell formulas, ' +
        'conditional formatting and data validation; remove or rewrite that reference first',
    )
  }
}

function literalAttributes(cellXml: string): string {
  return (/^<c\b([^>]*)>/.exec(cellXml)?.[1] ?? '')
    .replace(/\s+t="[^"]*"/g, '')
    .replace(/\s+cm="[^"]*"/g, '')
}

function literalCell(cellXml: string): string {
  const attributes = literalAttributes(cellXml)
  const kind = /\bt="(\w+)"/.exec(cellXml)?.[1]
  const cached = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(cellXml)
  if (cached === null) return '<c' + attributes + ' t="e"><v>#REF!</v></c>'
  const value = cached[1] ?? ''
  if (kind === 'str' || kind === 's' || kind === 'inlineStr') {

    return (
      '<c' + attributes + ' t="inlineStr"><is><t xml:space="preserve">' + value + '</t></is></c>'
    )
  }
  if (kind === 'b' || kind === 'e') {
    return '<c' + attributes + ' t="' + kind + '"><v>' + value + '</v></c>'
  }

  if (value === '') return '<c' + attributes + ' t="e"><v>#REF!</v></c>'
  return '<c' + attributes + '><v>' + value + '</v></c>'
}

export function transformSheetForLinkBreak(xml: string, broken: readonly number[]): string {

  const sharedBodies = new Map<string, string>()
  for (const match of xml.matchAll(/<f t="shared"[^>]*\bsi="(\d+)"[^>]*>([\s\S]*?)<\/f>/g)) {
    sharedBodies.set(match[1]!, match[2]!)
  }
  for (const match of xml.matchAll(/<f t="shared"[^>]*\bsi="(\d+)"[^>]*\/>/g)) {
    const body = sharedBodies.get(match[1]!)
    if (body !== undefined && referencesBroken(body, broken)) {
      throw new Error(
        'a shared formula references the link to break; re-enter that cell ' +
          'as a literal first (edit the formula, then break the link)',
      )
    }
  }

  const cellPattern = /<c\b[^>]*?(?:\/>|>(?:(?!<\/c>)[\s\S])*<\/c>)/g
  const transformed = xml.replace(cellPattern, (cellXml) => {
    if (cellXml.endsWith('/>')) return cellXml
    const body = /<f\b[^>]*>([\s\S]*?)<\/f>/.exec(cellXml)?.[1]
    if (body === undefined || !referencesBroken(body, broken)) return cellXml
    return literalCell(cellXml)
  })

  assertNoBrokenSheetRefs(transformed, broken)
  return renumberSheetFormulaBodies(transformed, broken)
}

export function transformWorkbookForLinkBreak(
  workbookXml: string,
  broken: readonly number[],
): string {
  return workbookXml.replace(
    /<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g,
    (all, attributes: string, body: string) => {
      if (referencesBroken(body, broken)) {
        throw new Error(
          'a defined name references the external link to break; rewrite or ' +
            'remove that name first',
        )
      }
      const next = renumberFormulaRefs(body, broken)
      return next === body ? all : '<definedName' + attributes + '>' + next + '</definedName>'
    },
  )
}

export function transformChartForLinkBreak(chartXml: string, broken: readonly number[]): string {
  return chartXml.replace(/<c:f>([\s\S]*?)<\/c:f>/g, (all, body: string) => {
    if (referencesBroken(body, broken)) {
      throw new Error(
        'a chart range references the external link to break; remove the chart ' +
          'or rewrite its data range first',
      )
    }
    const next = renumberFormulaRefs(body, broken)
    return next === body ? all : '<c:f>' + next + '</c:f>'
  })
}

export function orderedExternalLinkParts(
  workbookXml: string,
  relsXml: string,
): { n: number; rId: string; part: string | null }[] {

  const ordered: { n: number; rId: string }[] = []
  for (const match of workbookXml.matchAll(/<externalReference\b[^>]*\br:id="([^"]+)"/g)) {
    ordered.push({ n: ordered.length + 1, rId: match[1]! })
  }
  return ordered.map((entry) => {
    const element =
      new RegExp(`<Relationship\\b[^>]*\\bId="${entry.rId}"[^>]*/>`).exec(relsXml)?.[0] ?? ''
    const type = /\bType="([^"]+)"/.exec(element)?.[1] ?? ''
    if (!type.endsWith('/externalLink')) return { ...entry, part: null }
    const target = /\bTarget="([^"]+)"/.exec(element)?.[1] ?? ''
    return { ...entry, part: target.startsWith('/') ? target.slice(1) : `xl/${target}` }
  })
}

export function applyWorkbookLinkBreak(
  workbookXml: string,
  relsXml: string,
  broken: readonly number[],
): { workbookXml: string; relsXml: string; parts: string[] } {
  const links = orderedExternalLinkParts(workbookXml, relsXml)
  const brokenEntries = broken
    .map((n) => links.find((link) => link.n === n))
    .filter((link): link is { n: number; rId: string; part: string | null } => link !== undefined)
  let nextWorkbookXml = workbookXml
  let nextRelsXml = relsXml
  const parts: string[] = []
  for (const entry of brokenEntries) {

    nextWorkbookXml = nextWorkbookXml.replace(
      new RegExp(`<externalReference\\b[^>]*\\bid="${entry.rId}"[^>]*/>`),
      '',
    )
    nextRelsXml = removeRelationshipById(nextRelsXml, entry.rId)
    if (entry.part !== null) parts.push(entry.part)
  }
  if (!/<externalReference\b/.test(nextWorkbookXml)) {
    nextWorkbookXml = nextWorkbookXml.replace(
      /<externalReferences\b[^>]*>[\s\S]*?<\/externalReferences>/,
      '',
    )
  }
  return { workbookXml: nextWorkbookXml, relsXml: nextRelsXml, parts }
}

export function retargetExternalLinkRels(relsXml: string, target: string): string {
  const escaped = target
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
  let done = false
  const next = relsXml.replace(
    /<Relationship\b[^>]*\bType="[^"]*\/externalLinkPath"[^>]*>/,
    (element) => {
      done = true
      if (/\bTarget="/.test(element))
        return element.replace(/\bTarget="[^"]*"/, `Target="${escaped}"`)
      return element.replace(/\/>$/, ` Target="${escaped}"/>`)
    },
  )
  if (!done) {
    throw new Error('the external link has no source-path relationship to point elsewhere')
  }
  return next
}

export async function planExternalLinkBreak(
  source: EntrySource,
  breakIndices: readonly number[],
): Promise<MutationPlan> {
  const broken = [...new Set(breakIndices)].sort((a, b) => a - b)
  if (broken.length === 0 || broken.some((n) => !Number.isInteger(n) || n < 1)) {
    throw new Error('external link indices must be positive integers')
  }
  const workbookXml = await source.readText('xl/workbook.xml')
  const relsXml = await source.readText('xl/_rels/workbook.xml.rels')

  const ordered: { n: number; rId: string }[] = []
  for (const match of workbookXml.matchAll(/<externalReference\b[^>]*\br:id="([^"]+)"/g)) {
    ordered.push({ n: ordered.length + 1, rId: match[1]! })
  }
  for (const n of broken) {
    if (n > ordered.length) {
      throw new Error('no external link ' + n + ': the workbook has ' + ordered.length)
    }
  }
  const brokenEntries = broken.map((n) => ({
    n,
    rId: ordered[n - 1]!.rId,
  }))
  const relationshipFor = (rId: string) =>
    new RegExp('<Relationship\\b[^>]*\\bId="' + rId + '"[^>]*/>').exec(relsXml)?.[0] ?? ''
  const partOf = (rId: string): string | null => {
    const element = relationshipFor(rId)
    const type = /\bType="([^"]+)"/.exec(element)?.[1] ?? ''
    if (!type.endsWith('/externalLink')) return null
    const target = /\bTarget="([^"]+)"/.exec(element)?.[1] ?? ''
    return target.startsWith('/') ? target.slice(1) : 'xl/' + target
  }
  const brokenParts = brokenEntries
    .map((entry) => ({ ...entry, part: partOf(entry.rId) }))
    .filter((entry): entry is { n: number; rId: string; part: string } => entry.part !== null)

  const replaced = new Map<string, string>()
  const removedEntries: string[] = []
  let nextWorkbookXml = workbookXml
  let nextRelsXml = relsXml
  for (const entry of brokenEntries) {

    nextWorkbookXml = nextWorkbookXml.replace(
      new RegExp('<externalReference\\b[^>]*\\bid="' + entry.rId + '"[^>]*/>'),
      '',
    )
    nextRelsXml = removeRelationshipById(nextRelsXml, entry.rId)
  }
  if (!/<externalReference\b/.test(nextWorkbookXml)) {
    nextWorkbookXml = nextWorkbookXml.replace(
      /<externalReferences\b[^>]*>[\s\S]*?<\/externalReferences>/,
      '',
    )
  }

  nextWorkbookXml = transformWorkbookForLinkBreak(nextWorkbookXml, broken)
  replaced.set('xl/workbook.xml', nextWorkbookXml)
  replaced.set('xl/_rels/workbook.xml.rels', nextRelsXml)

  let contentTypesXml: string | null = null
  if (await source.has('[Content_Types].xml')) {
    contentTypesXml = await source.readText('[Content_Types].xml')
  }
  const touched = ['xl/workbook.xml', 'xl/_rels/workbook.xml.rels']
  for (const entry of brokenParts) {
    removedEntries.push(entry.part, entry.part.replace(/([^/]+)$/, '_rels/$1') + '.rels')
    if (contentTypesXml !== null) {
      contentTypesXml = removePartOverride(contentTypesXml, entry.part)
    }
  }
  if (contentTypesXml !== null) {
    replaced.set('[Content_Types].xml', contentTypesXml)
    touched.push('[Content_Types].xml')
  }

  for (const path of await source.paths()) {
    if (!/^xl\/worksheets\/[^/]+\.xml$/.test(path)) continue
    const xml = await source.readText(path)
    const transformed = transformSheetForLinkBreak(xml, broken)
    if (transformed !== xml) {
      replaced.set(path, transformed)
      touched.push(path)
    }
  }

  for (const path of await source.paths()) {
    if (!/^xl\/charts\/[^/]+\.xml$/.test(path)) continue
    const xml = await source.readText(path)
    const transformed = transformChartForLinkBreak(xml, broken)
    if (transformed !== xml) {
      replaced.set(path, transformed)
      touched.push(path)
    }
  }
  return {
    replaced,
    added: new Map(),
    addedBinary: new Map(),
    removedEntries,
    addedEntries: [],
    touchedEntries: touched,
  }
}
