import type {
  PivotDataField,
  PivotDefinition,
  PivotFieldItem,
  PivotLayoutLine,
  PivotSharedItem,
} from '../gateway/xlsx-pivot'
import { allowedByValueFilter, matchesLabelFilter } from './pivot-filters'
import { evaluatePivotFormula, parsePivotFormula, type PivotFormulaAst } from './pivot-formula'
import { groupLabel } from './pivot-grouping'
import { showDataAsNeedsBaseField } from './pivot-value-modes'

export class PivotRefreshError extends Error {}

export interface PivotRecomputeResult {

  readonly data: readonly (readonly (number | null)[])[]
}

type SourceCell = string | number | boolean | null | undefined

function groupKey(value: PivotSharedItem | SourceCell): string {
  if (value === null || value === undefined || value === '') return '\u0000blank'
  if (typeof value === 'number') return `n:${value}`
  if (typeof value === 'boolean') return `b:${value}`
  const numeric = Number(value)
  if (String(value).trim() !== '' && Number.isFinite(numeric)) return `n:${numeric}`
  return `s:${String(value).trim().toLowerCase()}`
}

interface AxisPredicate {
  readonly field: number
  readonly key: string
}

function sourceKey(definition: PivotDefinition, field: number, value: SourceCell): string {
  const grouping = definition.fields[field]?.grouping
  return groupKey(grouping ? groupLabel(grouping, value) : value)
}

function linePredicates(
  definition: PivotDefinition,
  axisFields: readonly number[],
  line: PivotLayoutLine,
): { predicates: AxisPredicate[]; dataField: number } {
  const predicates: AxisPredicate[] = []
  let dataField = line.dataField
  const levels = line.t === 'data' ? axisFields.length : line.depth
  for (let level = 0; level < levels; level += 1) {
    const field = axisFields[level]
    const member = line.members[level]
    if (field === undefined || member === null || member === undefined) continue
    if (field === -2) {
      dataField = member
      continue
    }
    const item = definition.fieldItems[field]?.[member]
    if (!item || item.x === null) {
      throw new PivotRefreshError(`Item ${member} of field ${field} cannot be resolved.`)
    }
    const shared = definition.fields[field]?.sharedItems[item.x]
    if (shared === undefined) {
      throw new PivotRefreshError(`Shared item ${item.x} of field ${field} is missing.`)
    }
    predicates.push({ field, key: groupKey(shared) })
  }
  return { predicates, dataField }
}

function aggregate(subtotal: string, values: readonly SourceCell[]): number | null {
  if (subtotal === 'count') {
    return values.filter((value) => value !== null && value !== undefined && value !== '').length
  }
  const numbers = values
    .map((value) => (typeof value === 'number' ? value : Number(String(value ?? '').trim())))
    .filter((value, index) => {
      const raw = values[index]
      return raw !== null && raw !== undefined && raw !== '' && Number.isFinite(value)
    })
  switch (subtotal) {
    case 'countNums':
      return numbers.length
    case 'sum':
      return numbers.reduce((total, value) => total + value, 0)
    case 'average':
      return numbers.length === 0 ? null : numbers.reduce((t, v) => t + v, 0) / numbers.length
    case 'max':
      return numbers.length === 0
        ? null
        : numbers.reduce((max, value) => Math.max(max, value), -Infinity)
    case 'min':
      return numbers.length === 0
        ? null
        : numbers.reduce((min, value) => Math.min(min, value), Infinity)
    case 'product':
      return numbers.length === 0 ? null : numbers.reduce((t, v) => t * v, 1)
    case 'var':
    case 'stdDev': {

      if (numbers.length < 2) return null
      const mean = numbers.reduce((t, v) => t + v, 0) / numbers.length
      const variance =
        numbers.reduce((t, v) => t + (v - mean) * (v - mean), 0) / (numbers.length - 1)
      return subtotal === 'var' ? variance : Math.sqrt(variance)
    }
    case 'varp':
    case 'stdDevp': {
      if (numbers.length === 0) return null
      const mean = numbers.reduce((t, v) => t + v, 0) / numbers.length
      const variance = numbers.reduce((t, v) => t + (v - mean) * (v - mean), 0) / numbers.length
      return subtotal === 'varp' ? variance : Math.sqrt(variance)
    }
    default:
      throw new PivotRefreshError(`Aggregation "${subtotal}" does not support recompute.`)
  }
}

function assertSourceMatchesCache(
  definition: PivotDefinition,
  sourceValues: readonly (readonly SourceCell[])[],
): void {
  if (definition.unsupported.length > 0) {
    throw new PivotRefreshError(
      `This pivot table does not support recompute: ${definition.unsupported.join('; ')}`,
    )
  }

  const sourceFieldCount = definition.fields.filter((field) => field.formula === undefined).length
  const header = sourceValues[0]
  if (!header || header.length < sourceFieldCount) {
    throw new PivotRefreshError(
      'The source data region is narrower than the pivot cache field count — the data source may have moved.',
    )
  }
  definition.fields.forEach((field, index) => {
    if (field.formula !== undefined) return
    const label = String(header[index] ?? '').trim()
    if (label.toLowerCase() !== field.name.trim().toLowerCase()) {
      throw new PivotRefreshError(
        `Source data column ${index + 1} header "${label}" does not match cache field "${field.name}" — the data source may have moved.`,
      )
    }
  })
}

function axisFields(definition: PivotDefinition): Set<number> {
  const fields = new Set<number>([
    ...definition.rowFields,
    ...definition.colFields,
    ...definition.pageFields.map((page) => page.field),
  ])
  fields.delete(-2)
  return fields
}

export function recomputePivotData(
  definition: PivotDefinition,
  sourceValues: readonly (readonly SourceCell[])[],
): PivotRecomputeResult {
  assertSourceMatchesCache(definition, sourceValues)
  const rows = sourceValues.slice(1)

  const axisFieldSet = axisFields(definition)
  for (const field of axisFieldSet) {
    const known = new Set(definition.fields[field]?.sharedItems.map(groupKey) ?? [])
    for (const row of rows) {
      if (!known.has(sourceKey(definition, field, row[field]))) {
        throw new PivotRefreshError(
          `The source data column "${definition.fields[field]?.name}" contains a new item not in the cache ` +
            `("${String(row[field])}") — refresh the layout in Excel before it can be recomputed.`,
        )
      }
    }
  }

  const hiddenKeys = new Map<number, Set<string>>()
  for (const field of axisFieldSet) {
    const hidden = new Set<string>()
    for (const item of definition.fieldItems[field] ?? []) {
      if (!item.hidden || item.x === null) continue
      const shared = definition.fields[field]?.sharedItems[item.x]
      if (shared !== undefined) hidden.add(groupKey(shared))
    }
    if (hidden.size > 0) hiddenKeys.set(field, hidden)
  }
  const pagePredicates: AxisPredicate[] = []
  for (const page of definition.pageFields) {
    if (page.item === null) continue
    const item = definition.fieldItems[page.field]?.[page.item]
    const shared =
      item?.x === null || item === undefined
        ? undefined
        : definition.fields[page.field]?.sharedItems[item.x]
    if (shared === undefined) {
      throw new PivotRefreshError('The selected report filter item cannot be resolved.')
    }
    pagePredicates.push({ field: page.field, key: groupKey(shared) })
  }

  const visibleRows = rows.filter((row) => {
    for (const [field, hidden] of hiddenKeys) {
      if (hidden.has(sourceKey(definition, field, row[field]))) return false
    }
    for (const page of pagePredicates) {
      if (sourceKey(definition, page.field, row[page.field]) !== page.key) return false
    }
    return true
  })

  const matchingValues = (predicates: readonly AxisPredicate[], field: number): SourceCell[] =>
    visibleRows
      .filter((row) =>
        predicates.every(
          (predicate) =>
            sourceKey(definition, predicate.field, row[predicate.field]) === predicate.key,
        ),
      )
      .map((row) => row[field])

  const fieldIndexByName = new Map<string, number>()
  definition.fields.forEach((field, index) => {
    if (field.formula === undefined) fieldIndexByName.set(field.name, index)
  })
  const formulaAsts: (PivotFormulaAst | null)[] = definition.dataFields.map((dataField) => {
    if (dataField.formula === undefined) return null
    try {
      return parsePivotFormula(dataField.formula, [...fieldIndexByName.keys()])
    } catch (error) {
      throw new PivotRefreshError(
        `The formula of calculated field "${dataField.name}" cannot be parsed: ` +
          `${error instanceof Error ? error.message : String(error)}`,
      )
    }
  })

  const aggregateCell = (
    dataFieldIndex: number,
    predicates: readonly AxisPredicate[],
  ): number | null => {
    const dataField = definition.dataFields[dataFieldIndex]
    if (!dataField) throw new PivotRefreshError(`Data field ${dataFieldIndex} is missing.`)
    const ast = formulaAsts[dataFieldIndex]
    if (ast) {
      return evaluatePivotFormula(ast, (name) =>
        aggregate('sum', matchingValues(predicates, fieldIndexByName.get(name)!)),
      )
    }
    return aggregate(dataField.subtotal, matchingValues(predicates, dataField.field))
  }

  const baseCache = new Map<string, number | null>()
  const aggregateBase = (
    cacheKey: string,
    dataFieldIndex: number,
    predicates: readonly AxisPredicate[],
  ): number | null => {
    const key = `${cacheKey}:${dataFieldIndex}`
    if (!baseCache.has(key)) {
      baseCache.set(key, aggregateCell(dataFieldIndex, predicates))
    }
    return baseCache.get(key)!
  }

  const showAsBases = definition.dataFields.map((dataField) => {
    const mode = dataField.showDataAs
    if (mode === undefined || !showDataAsNeedsBaseField(mode)) return undefined
    const baseField = dataField.baseField
    if (baseField === undefined) return undefined
    const rowLevel = definition.rowFields.indexOf(baseField)
    const columnLevel = definition.colFields.indexOf(baseField)
    if (rowLevel < 0 && columnLevel < 0) return undefined
    const axis: 'row' | 'column' = rowLevel >= 0 ? 'row' : 'column'
    const level = rowLevel >= 0 ? rowLevel : columnLevel
    const visible: number[] = []
    const keys = new Map<number, string>()
    ;(definition.fieldItems[baseField] ?? []).forEach((item, member) => {
      if (item.x === null || item.hidden) return
      const shared = definition.fields[baseField]?.sharedItems[item.x]
      if (shared === undefined) return
      visible.push(member)
      keys.set(member, groupKey(shared))
    })
    return {
      field: baseField,
      axis,
      level,
      visible,
      keyOf: (member: number): string => keys.get(member) ?? '',
      baseItem: dataField.baseItem,
    }
  })

  const showAsRuns = new Map<string, { cum: number[]; values: (number | null)[] }>()

  const predicateKey = (predicates: readonly AxisPredicate[]): string =>
    predicates.map((predicate) => `${predicate.field}=${predicate.key}`).join(';')

  const data: (number | null)[][] = []
  definition.rowLines.forEach((rowLine, rowIndex) => {
    if (rowLine.t === 'blank') {
      data.push(new Array(definition.colLines.length).fill(null))
      return
    }
    const rowPart = linePredicates(definition, definition.rowFields, rowLine)
    const line: (number | null)[] = []
    definition.colLines.forEach((colLine, colIndex) => {
      if (colLine.t === 'blank') {
        line.push(null)
        return
      }
      const colPart = linePredicates(definition, definition.colFields, colLine)
      const dataFieldIndex = Math.max(rowPart.dataField, colPart.dataField)
      const dataField = definition.dataFields[dataFieldIndex]
      if (!dataField) throw new PivotRefreshError(`Data field ${dataFieldIndex} is missing.`)
      const raw = aggregateCell(dataFieldIndex, [...rowPart.predicates, ...colPart.predicates])
      if (dataField.showDataAs === undefined || raw === null) {
        line.push(raw)
        return
      }

      const ratio = (base: number | null): number | null =>
        base === null || base === 0 ? null : raw / base
      switch (dataField.showDataAs) {
        case 'percentOfTotal':
          line.push(ratio(aggregateBase('total', dataFieldIndex, [])))
          break
        case 'percentOfRow':
          line.push(ratio(aggregateBase(`row${rowIndex}`, dataFieldIndex, rowPart.predicates)))
          break
        case 'percentOfCol':
          line.push(ratio(aggregateBase(`col${colIndex}`, dataFieldIndex, colPart.predicates)))
          break
        case 'percentOfParentRow':
          line.push(
            ratio(
              aggregateBase(`prow${rowIndex}:${colIndex}`, dataFieldIndex, [
                ...rowPart.predicates.slice(0, -1),
                ...colPart.predicates,
              ]),
            ),
          )
          break
        case 'percentOfParentCol':
          line.push(
            ratio(
              aggregateBase(`pcol${rowIndex}:${colIndex}`, dataFieldIndex, [
                ...rowPart.predicates,
                ...colPart.predicates.slice(0, -1),
              ]),
            ),
          )
          break
        case 'index': {
          const grand = aggregateBase('total', dataFieldIndex, [])
          const rowTotal = aggregateBase(`row${rowIndex}`, dataFieldIndex, rowPart.predicates)
          const colTotal = aggregateBase(`col${colIndex}`, dataFieldIndex, colPart.predicates)
          const denominator =
            rowTotal === null || colTotal === null || grand === null ? null : rowTotal * colTotal
          line.push(denominator === null || denominator === 0 ? null : (raw * grand!) / denominator)
          break
        }
        case 'difference':
        case 'percentDiff':
        case 'percentOf': {

          const base = showAsBases[dataFieldIndex]
          const ownPart = base?.axis === 'column' ? colPart : rowPart
          const otherPart = base?.axis === 'column' ? rowPart : colPart
          if (!base || base.baseItem === undefined || ownPart.predicates.length <= base.level) {
            line.push(null)
            break
          }
          const baseKey = base.keyOf(base.baseItem)
          const ownKey = ownPart.predicates[base.level]!.key
          if (dataField.showDataAs !== 'percentOf' && ownKey === baseKey) {
            line.push(null)
            break
          }
          const basePredicates = [
            ...ownPart.predicates.slice(0, base.level),
            { field: base.field, key: baseKey },
            ...ownPart.predicates.slice(base.level + 1),
          ]
          const baseValue = aggregateCell(dataFieldIndex, [
            ...otherPart.predicates,
            ...basePredicates,
          ])
          if (baseValue === null) line.push(null)
          else if (dataField.showDataAs === 'difference') line.push(raw - baseValue)
          else if (baseValue === 0) line.push(null)
          else if (dataField.showDataAs === 'percentOf') line.push(raw / baseValue)
          else line.push((raw - baseValue) / baseValue)
          break
        }
        case 'percentOfParent': {

          const base = showAsBases[dataFieldIndex]
          if (!base) {
            line.push(null)
            break
          }
          const ownPart = base.axis === 'column' ? colPart : rowPart
          const otherPart = base.axis === 'column' ? rowPart : colPart
          const parent = aggregateBase(
            `parent:${predicateKey([...otherPart.predicates, ...ownPart.predicates.slice(0, base.level)])}`,
            dataFieldIndex,
            [...otherPart.predicates, ...ownPart.predicates.slice(0, base.level)],
          )
          line.push(parent === null || parent === 0 ? null : raw / parent)
          break
        }
        case 'runTotal':
        case 'percentOfRunningTotal':
        case 'rankAscending':
        case 'rankDescending': {
          const base = showAsBases[dataFieldIndex]
          const ownPart = base?.axis === 'column' ? colPart : rowPart
          const otherPart = base?.axis === 'column' ? rowPart : colPart
          if (!base || ownPart.predicates.length <= base.level) {
            line.push(null)
            break
          }
          const ownKey = ownPart.predicates[base.level]!.key
          const at = base.visible.findIndex((member) => base.keyOf(member) === ownKey)
          if (at < 0) {
            line.push(null)
            break
          }
          const groupPredicates = [
            ...otherPart.predicates,
            ...ownPart.predicates.slice(0, base.level),
            ...ownPart.predicates.slice(base.level + 1),
          ]
          const runKey = `${dataFieldIndex}:${predicateKey(groupPredicates)}`
          let run = showAsRuns.get(runKey)
          if (run === undefined) {
            const values = base.visible.map((member) =>
              aggregateCell(dataFieldIndex, [
                ...otherPart.predicates,
                ...ownPart.predicates.slice(0, base.level),
                { field: base.field, key: base.keyOf(member) },
                ...ownPart.predicates.slice(base.level + 1),
              ]),
            )
            let sum = 0
            const cum = values.map((value) => (sum += value ?? 0))
            run = { values, cum }
            showAsRuns.set(runKey, run)
          }
          if (dataField.showDataAs === 'runTotal') {
            line.push(run.cum[at]!)
            break
          }
          if (dataField.showDataAs === 'percentOfRunningTotal') {
            const total = aggregateBase(
              `parent:${predicateKey([...otherPart.predicates, ...ownPart.predicates.slice(0, base.level)])}`,
              dataFieldIndex,
              [...otherPart.predicates, ...ownPart.predicates.slice(0, base.level)],
            )
            line.push(total === null || total === 0 ? null : run.cum[at]! / total)
            break
          }

          const better = run.values.filter(
            (value, index) =>
              index !== at &&
              value !== null &&
              (dataField.showDataAs === 'rankAscending' ? value < raw : value > raw),
          ).length
          line.push(better + 1)
          break
        }
      }
    })
    data.push(line)
  })
  return { data }
}

export interface PivotGrowth {

  readonly definition: PivotDefinition
  readonly grown: boolean
}

export function growPivotDefinition(
  definition: PivotDefinition,
  sourceValues: readonly (readonly SourceCell[])[],
): PivotGrowth {
  assertSourceMatchesCache(definition, sourceValues)
  const rows = sourceValues.slice(1)

  const additionsByField = new Map<number, PivotSharedItem[]>()
  for (const field of axisFields(definition)) {
    const grouping = definition.fields[field]?.grouping
    const known = new Set(definition.fields[field]?.sharedItems.map(groupKey) ?? [])
    const additions: PivotSharedItem[] = []
    for (const row of rows) {
      const value = grouping ? groupLabel(grouping, row[field]) : row[field]
      const key = groupKey(value)
      if (known.has(key)) continue
      known.add(key)

      additions.push(value === undefined || value === '' ? null : value)
    }
    if (additions.length > 0) additionsByField.set(field, additions)
  }

  let grownBase = definition
  if (additionsByField.size > 0) {
    const fields = definition.fields.map((field, index) => {
      const additions = additionsByField.get(index)
      return additions ? { ...field, sharedItems: [...field.sharedItems, ...additions] } : field
    })
    const fieldItems = definition.fieldItems.map((items, index) => {
      const additions = additionsByField.get(index)
      if (!additions) return items
      const base = definition.fields[index]!.sharedItems.length
      return [...items, ...additions.map((_, offset) => ({ x: base + offset, hidden: false }))]
    })
    grownBase = { ...definition, fields, fieldItems }
  }

  const reapplied = reapplyPivotFilters(grownBase, rows)
  if (reapplied.changedFields.size > 0) {
    grownBase = { ...grownBase, fieldItems: reapplied.fieldItems }
  }

  if (additionsByField.size === 0 && reapplied.changedFields.size === 0) {
    return { definition, grown: false }
  }

  const affected = (field: number): boolean =>
    additionsByField.has(field) || reapplied.changedFields.has(field)
  const rowAffected = definition.rowFields.some(affected)
  const colAffected = definition.colFields.some(affected)
  return {
    definition: {
      ...grownBase,
      rowLines: rowAffected
        ? rebuildAxisLines(grownBase, definition.rowFields, definition.rowLines, rows)
        : definition.rowLines,
      colLines: colAffected
        ? rebuildAxisLines(grownBase, definition.colFields, definition.colLines, rows)
        : definition.colLines,
    },
    grown: true,
  }
}

export function applyPivotSlicer(
  definition: PivotDefinition,
  sourceValues: readonly (readonly SourceCell[])[],
  field: number,
  selectedMembers: readonly number[] | null,
): PivotDefinition {
  assertSourceMatchesCache(definition, sourceValues)
  if (!axisFields(definition).has(field)) {
    throw new PivotRefreshError(
      'A slicer can only bind to a dimension field in rows/columns/report filters.',
    )
  }
  const items = definition.fieldItems[field] ?? []
  const selected = selectedMembers === null ? null : new Set(selectedMembers)
  if (selected !== null) {
    for (const member of selected) {
      if (items[member] === undefined || items[member]!.x === null) {
        throw new PivotRefreshError(`Slicer-selected member ${member} does not exist.`)
      }
    }
  }
  let changed = false
  const nextItems = items.map((item, member) => {
    if (item.x === null) return item
    const hidden = selected !== null && !selected.has(member)
    if (hidden !== item.hidden) changed = true
    return hidden === item.hidden ? item : { ...item, hidden }
  })
  if (!changed) return definition
  const fieldItems = definition.fieldItems.map((existing, index) =>
    index === field ? nextItems : existing,
  )
  const base: PivotDefinition = { ...definition, fieldItems }

  const rows = sourceValues.slice(1)
  return {
    ...base,
    rowLines: definition.rowFields.includes(field)
      ? rebuildAxisLines(base, definition.rowFields, definition.rowLines, rows)
      : definition.rowLines,
    colLines: definition.colFields.includes(field)
      ? rebuildAxisLines(base, definition.colFields, definition.colLines, rows)
      : definition.colLines,
  }
}

function reapplyPivotFilters(
  definition: PivotDefinition,
  rows: readonly (readonly SourceCell[])[],
): {
  fieldItems: readonly (readonly PivotFieldItem[])[]
  changedFields: Set<number>
} {
  const changedFields = new Set<number>()
  if (definition.filters.length === 0) {
    return { fieldItems: definition.fieldItems, changedFields }
  }

  const itemsOf = (field: number): readonly PivotFieldItem[] => definition.fieldItems[field] ?? []
  const memberLabel = (field: number, item: PivotFieldItem): string => {
    const shared = item.x === null ? undefined : definition.fields[field]?.sharedItems[item.x]
    return shared === null || shared === undefined ? '' : String(shared)
  }

  const allowedByField = new Map<number, Set<number>>()
  const ensureAllowed = (field: number): Set<number> => {
    let allowed = allowedByField.get(field)
    if (!allowed) {
      allowed = new Set<number>()
      itemsOf(field).forEach((item, member) => {
        if (item.x !== null) allowed!.add(member)
      })
      allowedByField.set(field, allowed)
    }
    return allowed
  }

  for (const filter of definition.filters) {
    if (filter.kind !== 'label') continue
    const allowed = ensureAllowed(filter.field)
    itemsOf(filter.field).forEach((item, member) => {
      if (item.x === null || !allowed.has(member)) return
      if (!matchesLabelFilter(filter, memberLabel(filter.field, item))) allowed.delete(member)
    })
  }

  const pagePredicates: AxisPredicate[] = []
  for (const page of definition.pageFields) {
    if (page.item === null) continue
    const item = definition.fieldItems[page.field]?.[page.item]
    const shared =
      item?.x === null || item === undefined
        ? undefined
        : definition.fields[page.field]?.sharedItems[item.x]
    if (shared === undefined)
      throw new PivotRefreshError('The selected report filter item cannot be resolved.')
    pagePredicates.push({ field: page.field, key: groupKey(shared) })
  }

  const memberKeys = new Map<number, Map<string, number>>()
  const ensureMemberKeys = (field: number): Map<string, number> => {
    let keys = memberKeys.get(field)
    if (!keys) {
      keys = new Map<string, number>()
      itemsOf(field).forEach((item, member) => {
        if (item.x === null) return
        const shared = definition.fields[field]?.sharedItems[item.x]
        if (shared !== undefined) keys!.set(groupKey(shared), member)
      })
      memberKeys.set(field, keys)
    }
    return keys
  }
  const rowPassesBase = (row: readonly SourceCell[]): boolean => {
    for (const page of pagePredicates) {
      if (sourceKey(definition, page.field, row[page.field]) !== page.key) return false
    }
    for (const [field, allowed] of allowedByField) {
      const member = ensureMemberKeys(field).get(sourceKey(definition, field, row[field]))
      if (member === undefined || !allowed.has(member)) return false
    }
    return true
  }
  for (const filter of definition.filters) {
    if (filter.kind !== 'value') continue
    const dataField = definition.dataFields[filter.dataField]
    if (!dataField)
      throw new PivotRefreshError(
        `The data field ${filter.dataField} referenced by the value filter is missing.`,
      )
    const allowed = ensureAllowed(filter.field)
    const keys = ensureMemberKeys(filter.field)
    const baseRows = rows.filter(rowPassesBase)
    const totals = [...allowed]
      .sort((a, b) => a - b)
      .map((member) => ({
        key: member,
        total: aggregateDataFieldOverRows(
          definition,
          dataField,
          baseRows.filter(
            (row) => keys.get(sourceKey(definition, filter.field, row[filter.field])) === member,
          ),
        ),
      }))
    const kept = allowedByValueFilter(filter, totals)
    for (const member of [...allowed]) {
      if (!kept.has(member)) allowed.delete(member)
    }
  }

  const fieldItems = definition.fieldItems.map((items, field) => {
    const allowed = allowedByField.get(field)
    if (!allowed) return items
    let changed = false
    const next = items.map((item, member) => {
      if (item.x === null) return item
      const hidden = !allowed.has(member)
      if (hidden !== item.hidden) changed = true
      return hidden === item.hidden ? item : { ...item, hidden }
    })
    if (!changed) return items
    changedFields.add(field)
    return next
  })
  return { fieldItems, changedFields }
}

function aggregateDataFieldOverRows(
  definition: PivotDefinition,
  dataField: PivotDataField,
  rows: readonly (readonly SourceCell[])[],
): number | null {
  if (dataField.formula !== undefined) {
    const indexByName = new Map<string, number>()
    definition.fields.forEach((field, index) => {
      if (field.formula === undefined) indexByName.set(field.name, index)
    })
    try {
      const ast = parsePivotFormula(dataField.formula, [...indexByName.keys()])
      return evaluatePivotFormula(ast, (name) =>
        aggregate(
          'sum',
          rows.map((row) => row[indexByName.get(name)!]),
        ),
      )
    } catch (error) {
      throw new PivotRefreshError(
        `The formula of calculated field "${dataField.name}" cannot be parsed: ` +
          `${error instanceof Error ? error.message : String(error)}`,
      )
    }
  }
  return aggregate(
    dataField.subtotal,
    rows.map((row) => row[dataField.field]),
  )
}

function rebuildAxisLines(
  definition: PivotDefinition,
  axis: readonly number[],
  oldLines: readonly PivotLayoutLine[],
  rows: readonly (readonly SourceCell[])[],
): PivotLayoutLine[] {
  if (oldLines.some((line) => line.t === 'blank')) {
    throw new PivotRefreshError(
      'Pivot layouts containing blank lines do not support automatic growth — refresh in Excel.',
    )
  }
  const levels = axis.length

  if (oldLines.some((line) => line.t === 'data' && line.depth !== levels)) {
    throw new PivotRefreshError(
      'Compact/outline pivot layouts do not support automatic growth yet — refresh in Excel.',
    )
  }

  const orderPerLevel = axis.map((field) => {
    if (field === -2) {
      return definition.dataFields.map((_, index) => ({ member: index, key: `d${index}` }))
    }
    const entries: { member: number; key: string }[] = []
    definition.fieldItems[field]?.forEach((item, member) => {
      if (item.hidden || item.x === null) return
      const shared = definition.fields[field]?.sharedItems[item.x]
      if (shared !== undefined) entries.push({ member, key: groupKey(shared) })
    })
    return entries
  })

  const realLevels = axis
    .map((field, level) => ({ field, level }))
    .filter((entry) => entry.field !== -2)
  const prefixes = new Set<string>()
  const joinKeys = (keys: readonly string[]): string => keys.join('\u0000')
  const addCombo = (keys: readonly string[]): void => {
    for (let length = 1; length <= keys.length; length += 1) {
      prefixes.add(joinKeys(keys.slice(0, length)))
    }
  }
  const memberKeys = new Map<string, string>()
  orderPerLevel.forEach((entries, level) => {
    const field = axis[level]!
    if (field === -2) return
    for (const entry of entries) memberKeys.set(`${field}:${entry.member}`, entry.key)
  })
  for (const line of oldLines) {
    if (line.t !== 'data') continue
    const keys: string[] = []
    let resolvable = true
    for (const { field, level } of realLevels) {
      const member = line.members[level]
      const key =
        member === null || member === undefined ? undefined : memberKeys.get(`${field}:${member}`)
      if (key === undefined) {
        resolvable = false
        break
      }
      keys.push(key)
    }

    if (resolvable) addCombo(keys)
  }
  for (const row of rows) {
    addCombo(realLevels.map(({ field }) => sourceKey(definition, field, row[field])))
  }

  const subtotalDepths = new Set(
    oldLines.filter((line) => line.t === 'default').map((line) => line.depth),
  )
  const rebuilt: PivotLayoutLine[] = []
  const emit = (
    level: number,
    members: readonly (number | null)[],
    realKeys: readonly string[],
    dataField: number,
  ): void => {
    const field = axis[level]!
    for (const entry of orderPerLevel[level]!) {
      const nextKeys = field === -2 ? realKeys : [...realKeys, entry.key]
      if (field !== -2 && !prefixes.has(joinKeys(nextKeys))) continue
      const nextMembers = members.map((member, index) => (index === level ? entry.member : member))
      const nextDataField = field === -2 ? entry.member : dataField
      if (level === levels - 1) {
        rebuilt.push({ t: 'data', members: nextMembers, depth: levels, dataField: nextDataField })
      } else {
        emit(level + 1, nextMembers, nextKeys, nextDataField)
        if (subtotalDepths.has(level + 1)) {
          rebuilt.push({
            t: 'default',
            members: nextMembers.map((member, index) => (index <= level ? member : null)),
            depth: level + 1,
            dataField: nextDataField,
          })
        }
      }
    }
  }
  if (levels > 0) emit(0, new Array(levels).fill(null), [], 0)

  for (const line of oldLines) {
    if (line.t === 'grand') rebuilt.push(line)
  }
  return rebuilt
}
