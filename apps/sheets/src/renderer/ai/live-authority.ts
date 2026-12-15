import { z } from 'zod'
import {
  createLiveAuthorityHandler,
  type LiveAuthoritySource,
  type LiveAuthorityVisualHandler,
  type LiveAuthorityReadTool,
  type LiveAuthorityWriteTool,
} from '@neuprose/electron-utils/agent-workspace-live'
import { AgentWorkspaceAuthorityError } from '@neuprose/electron-utils/agent-workspace-wire'
import type {
  AgentWorkspaceApi,
  AgentNativeCheckpointAdapter,
} from '@neuprose/electron-utils/agent-workspace-wire'
import type { AgentWorkspaceRequest } from '@neuprose/electron-utils/agent-workspace-wire'
import type { createSheetsLiveFocus } from './live-focus'
import type { AgentNativeSaveAdapter } from '@neuprose/electron-utils/agent-workspace-save-wire'
import { analysisColumnSchema, analysisError, analysisFieldSchema, assertEmptyAnalysisCells, inspectAnalysisQuality,
  planGroupedTotals, type AnalysisCell } from './data-analysis'

declare global {
  interface Window {
    agentWorkspace?: AgentWorkspaceApi
  }
}

const range = z
  .object({
    sheetId: z.string().min(1),
    structureRevision: z.string().min(1),
    rowStart: z.number().int().min(0).max(1048575),
    rowEnd: z.number().int().min(1).max(1048576),
    columnStart: z.number().int().min(0).max(16383),
    columnEnd: z.number().int().min(1).max(16384),
  })
  .strict()
  .refine(
    (x) =>
      x.rowEnd > x.rowStart &&
      x.columnEnd > x.columnStart &&
      (x.rowEnd - x.rowStart) * (x.columnEnd - x.columnStart) <= 2000,
    'Read at most 2000 cells',
  )
export const sheetsLiveRangeSchema = range
const scalar = z.union([z.string().max(32767), z.number().finite(), z.boolean(), z.null()])
const cell = z.discriminatedUnion('mode', [
  z
    .object({
      mode: z.literal('literal'),
      row: z.number().int().nonnegative(),
      column: z.number().int().nonnegative(),
      value: scalar,
    })
    .strict(),
  z
    .object({
      mode: z.literal('formula'),
      row: z.number().int().nonnegative(),
      column: z.number().int().nonnegative(),
      formula: z.string().min(2).max(8192).startsWith('='),
    })
    .strict(),
  z
    .object({
      mode: z.literal('clear-content'),
      row: z.number().int().nonnegative(),
      column: z.number().int().nonnegative(),
    })
    .strict(),
])
export const sheetsLivePatchSchema = z
  .object({ range, cells: z.array(cell).min(1).max(2000), expectedRevision: z.string().min(1).optional(), requireEmpty: z.literal(true).optional() })
  .strict()
  .superRefine((x, ctx) => {
    if (x.requireEmpty && x.expectedRevision === undefined)
      ctx.addIssue({ code: 'custom', message: 'An empty-target patch requires the planned workbook revision' })
    const keys = new Set<string>()
    for (const c of x.cells) {
      const key = `${c.row}:${c.column}`
      if (
        keys.has(key) ||
        c.row < x.range.rowStart ||
        c.row >= x.range.rowEnd ||
        c.column < x.range.columnStart ||
        c.column >= x.range.columnEnd
      )
        ctx.addIssue({
          code: 'custom',
          message: 'Cells must be unique and inside the authorized range',
        })
      keys.add(key)
    }
  })
const dataQualitySchema = z.object({ range, hasHeader: z.boolean().optional(), fields: z.array(analysisFieldSchema).min(1).max(16) }).strict()
const groupedTotalsSchema = z.object({ range, destination: range, hasHeader: z.boolean().optional(),
  idColumn: analysisColumnSchema, amountColumn: analysisColumnSchema, dateColumn: analysisColumnSchema.optional(),
  unit: z.object({ column: analysisColumnSchema, expected: z.string().trim().min(1).max(80) }).strict().optional() }).strict()
const styleColorSchema = z.union([
  z.string().min(1).max(64),
  z
    .object({
      theme: z.union([z.number().int().min(0).max(11), z.string().min(1).max(32)]),
      tint: z.number().min(-1).max(1).optional(),
    })
    .strict(),
])
const borderPatchSchema = z
  .object({
    type: z.enum(['all', 'top', 'bottom', 'left', 'right', 'none']),
    color: styleColorSchema.optional(),
  })
  .strict()
const formatPatchSchema = z
  .object({
    bold: z.boolean().nullable().optional(),
    italic: z.boolean().nullable().optional(),
    underline: z.boolean().nullable().optional(),
    strikethrough: z.boolean().nullable().optional(),
    fontFamily: z.string().min(1).max(128).nullable().optional(),
    fontSize: z.number().min(1).max(409).nullable().optional(),
    fontColor: styleColorSchema.nullable().optional(),
    fillColor: styleColorSchema.nullable().optional(),
    numberFormat: z.string().min(1).max(255).nullable().optional(),
    horizontalAlign: z.enum(['left', 'center', 'right']).nullable().optional(),
    verticalAlign: z.enum(['top', 'center', 'bottom']).nullable().optional(),
    wrapText: z.boolean().nullable().optional(),
    textRotation: z
      .union([z.number().int().min(-90).max(90), z.literal('vertical')])
      .nullable()
      .optional(),
    indent: z.number().int().min(0).max(250).nullable().optional(),
    border: borderPatchSchema.optional(),
  })
  .strict()
  .refine((patch) => Object.values(patch).some((value) => value !== undefined), {
    message: 'format must set at least one property',
  })
const batchFormatPatchSchema = z
  .object({
    rowStart: z.number().int().min(0).max(1048575),
    rowEnd: z.number().int().min(1).max(1048576),
    columnStart: z.number().int().min(0).max(16383),
    columnEnd: z.number().int().min(1).max(16384),
    format: formatPatchSchema,
  })
  .strict()
  .refine(
    (x) =>
      x.rowEnd > x.rowStart &&
      x.columnEnd > x.columnStart &&
      (x.rowEnd - x.rowStart) * (x.columnEnd - x.columnStart) <= 2000,
    'Format patch covers at most 2000 cells',
  )

const singleFormatSchema = z
  .object({
    range,
    format: formatPatchSchema,
  })
  .strict()

const batchFormatSchema = z
  .object({
    sheetId: z.string().min(1),
    structureRevision: z.string().min(1),
    patches: z.array(batchFormatPatchSchema).min(1).max(2000),
  })
  .strict()
  .refine(
    (x) =>
      x.patches.reduce(
        (sum, item) => sum + (item.rowEnd - item.rowStart) * (item.columnEnd - item.columnStart),
        0,
      ) <= 20000,
    'Batch format covers at most 20000 cells in total',
  )

const sheetsLiveFormatSchema = z.union([singleFormatSchema, batchFormatSchema])
const sheetNameSchema = z
  .string()
  .trim()
  .min(1)
  .max(31)
  .refine((name) => !/[:\\/?*[\]]/.test(name), 'Sheet name contains invalid characters')

const sheetsLiveAddSheetSchema = z
  .object({
    name: sheetNameSchema,
    structureRevision: z.string().min(1),
    rows: z.number().int().min(1).max(1048576).optional(),
    columns: z.number().int().min(1).max(16384).optional(),
  })
  .strict()

const sheetsLiveRenameSheetSchema = z
  .object({
    sheetId: z.string().min(1),
    name: sheetNameSchema,
    structureRevision: z.string().min(1),
  })
  .strict()

const sheetsLiveDeleteSheetSchema = z
  .object({
    sheetId: z.string().min(1),
    structureRevision: z.string().min(1),
  })
  .strict()

const sheetsLiveSortRangeSchema = z
  .object({
    range,
    byColumn: z.union([
      z.number().int().min(0).max(16383),
      z.string().trim().regex(/^[A-Za-z]{1,3}$/, 'Column must be A1 column letters or 0-based index'),
    ]),
    order: z.enum(['asc', 'desc']),
    hasHeader: z.boolean().optional(),
  })
  .strict()

const sheetsLiveFreezePanesSchema = z
  .object({
    sheetId: z.string().min(1),
    structureRevision: z.string().min(1),
    rows: z.number().int().min(0).max(1048575),
    columns: z.number().int().min(0).max(16383),
  })
  .strict()

const sheetsLiveAutofitColumnsSchema = z
  .object({
    sheetId: z.string().min(1),
    structureRevision: z.string().min(1),
    columnStart: z.number().int().min(0).max(16383),
    columnEnd: z.number().int().min(1).max(16384),
  })
  .strict()
  .refine(
    (x) => x.columnEnd > x.columnStart && x.columnEnd - x.columnStart <= 200,
    'Autofit at most 200 columns at once',
  )

const sheetsLiveInsertChartSchema = z
  .object({
    sheetId: z.string().min(1),
    structureRevision: z.string().min(1),
    chartType: z.enum([
      'column',
      'bar',
      'line',
      'area',
      'pie',
      'doughnut',
      'scatter',
      'radar',
      'combo',
    ]),
    dataRange: z
      .string()
      .trim()
      .regex(/^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*:\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/),
    columns: z
      .array(z.string().trim().regex(/^[A-Za-z]{1,3}$/))
      .min(2)
      .max(13)
      .optional(),
    title: z.string().trim().min(1).max(255).optional(),
    anchorCell: z
      .string()
      .trim()
      .regex(/^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/)
      .optional(),
  })
  .strict()

export type SheetsLiveRange = z.infer<typeof range>
export type SheetsLivePatch = z.infer<typeof sheetsLivePatchSchema>
export type SheetsLiveFormat = z.infer<typeof sheetsLiveFormatSchema>
export type SheetsLiveFormatEntry = {
  readonly range: SheetsLiveRange
  readonly format: z.infer<typeof formatPatchSchema>
}

export function normalizeSheetsFormatEntries(patch: SheetsLiveFormat): readonly SheetsLiveFormatEntry[] {
  if ('patches' in patch) {
    return patch.patches.map((item) => ({
      range: {
        sheetId: patch.sheetId,
        structureRevision: patch.structureRevision,
        rowStart: item.rowStart,
        rowEnd: item.rowEnd,
        columnStart: item.columnStart,
        columnEnd: item.columnEnd,
      },
      format: item.format,
    }))
  }
  return [{ range: patch.range, format: patch.format }]
}
export type SheetsLiveAddSheet = z.infer<typeof sheetsLiveAddSheetSchema>
export type SheetsLiveRenameSheet = z.infer<typeof sheetsLiveRenameSheetSchema>
export type SheetsLiveDeleteSheet = z.infer<typeof sheetsLiveDeleteSheetSchema>
export type SheetsLiveSortRange = z.infer<typeof sheetsLiveSortRangeSchema>
export type SheetsLiveFreezePanes = z.infer<typeof sheetsLiveFreezePanesSchema>
export type SheetsLiveAutofitColumns = z.infer<typeof sheetsLiveAutofitColumnsSchema>
export type SheetsLiveInsertChart = z.infer<typeof sheetsLiveInsertChartSchema>
export interface SheetsLiveDependencies {
  visual?: LiveAuthorityVisualHandler
  readTools?: readonly LiveAuthorityReadTool[]
  writeTools?: readonly LiveAuthorityWriteTool[]
  save?: AgentNativeSaveAdapter
  checkpoint?: AgentNativeCheckpointAdapter
  focus?: ReturnType<typeof createSheetsLiveFocus>
  currentRevision(): string
  structureRevision(): string
  snapshot(): Record<string, unknown>
  source(): Promise<LiveAuthoritySource>
  readRange(range: SheetsLiveRange): Promise<unknown>
  selectionQuote?(captured: ReturnType<NonNullable<SheetsLiveDependencies['focus']>['reference']>): Promise<{ label: string; excerpt?: string } | null>

  preparePatch(patch: SheetsLivePatch): Promise<void>

  commitPatch(patch: SheetsLivePatch): unknown

  prepareFormat?(patch: SheetsLiveFormat): Promise<void>

  commitFormat?(patch: SheetsLiveFormat): unknown

  prepareAddSheet?(input: SheetsLiveAddSheet): Promise<void>

  commitAddSheet?(input: SheetsLiveAddSheet): unknown
  prepareRenameSheet?(input: SheetsLiveRenameSheet): Promise<void>
  commitRenameSheet?(input: SheetsLiveRenameSheet): unknown
  prepareDeleteSheet?(input: SheetsLiveDeleteSheet): Promise<void>
  commitDeleteSheet?(input: SheetsLiveDeleteSheet): unknown
  prepareSortRange?(input: SheetsLiveSortRange): Promise<void>
  commitSortRange?(input: SheetsLiveSortRange): unknown
  prepareFreezePanes?(input: SheetsLiveFreezePanes): Promise<void>
  commitFreezePanes?(input: SheetsLiveFreezePanes): unknown
  prepareAutofitColumns?(input: SheetsLiveAutofitColumns): Promise<void>
  commitAutofitColumns?(input: SheetsLiveAutofitColumns): unknown
  prepareInsertChart?(input: SheetsLiveInsertChart): Promise<unknown>
  commitInsertChart?(prepared: unknown, input: SheetsLiveInsertChart): unknown
}
function validate<T>(schema: z.ZodType<T>, input: unknown): T {
  const result = schema.safeParse(input)
  if (!result.success)
    throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', result.error.issues.map(issue => `${issue.path.join('.') || 'input'}: ${issue.message}`).join('; '), 'none')
  return result.data
}
export function createSheetsLiveAuthority(deps: SheetsLiveDependencies) {
  const snapshotFor = async (request: AgentWorkspaceRequest) => {
    const input = request.params.input as { referenceOnly?: unknown; limitToFocus?: unknown } | undefined
    if (input?.referenceOnly === true) {
      if (request.guard || input.limitToFocus !== undefined || !deps.focus || !deps.selectionQuote)
        throw new AgentWorkspaceAuthorityError('CAPABILITY_DENIED', 'Reference lookup requires a live workbook focus.')
      const captured = deps.focus.reference(request)
      const revision = deps.currentRevision()
      const selectionQuote = await deps.selectionQuote(captured)
      if (deps.currentRevision() !== revision)
        throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', 'Workbook changed while reading the selection.')
      return { selectionQuote }
    }
    const live = deps.snapshot(),
      scope = deps.focus?.resolve(request)
    if (!scope) return { ...live, revision: deps.currentRevision(), structureRevision: deps.structureRevision() }
    const sheets = (live.sheets ?? []) as { id: string; name: string }[]
    const {
      sheetId: liveSheetId,
      sheetName: liveSheetName,
      selection: _liveSelection,
      features,
      merges,
      loadedRange,
      knownAddresses,
      ...workbook
    } = live
    return {
      ...workbook,
      liveView: {
        sheetId: liveSheetId,
        sheetName: liveSheetName,
        features,
        merges,
        loadedRange,
        knownAddresses,
      },
      scope,
      sheetId: scope.attentionSheetId,
      sheetName:
        sheets.find((sheet) => sheet.id === scope.attentionSheetId)?.name ?? scope.attentionSheetId,
      selection: scope.range,
      revision: deps.currentRevision(),
      structureRevision: deps.structureRevision(),
    }
  }
  const checkStructure = (input: { structureRevision: string }) => {
    if (input.structureRevision !== deps.structureRevision())
      throw new AgentWorkspaceAuthorityError(
        'REVISION_CONFLICT',
        `Worksheet structure changed; current structureRevision=${deps.structureRevision()}. Read the workbook context again.`, 'none',
      )
  }
  const checkRevision = (expected: string | undefined) => {
    if (expected !== undefined && expected !== deps.currentRevision())
      throw new AgentWorkspaceAuthorityError('REVISION_CONFLICT', 'Workbook changed. Read the range and review the plan again.')
  }
  const analysisCells = async (area: SheetsLiveRange) => {
    const result = await deps.readRange(area) as { cells: AnalysisCell[] }
    return result.cells
  }
  const assertWholeWorkbookScope = (request: AgentWorkspaceRequest, opLabel: string) => {
    if (deps.focus?.resolve(request).limitToFocus)
      throw new AgentWorkspaceAuthorityError(
        'CAPABILITY_DENIED',
        `${opLabel} is not permitted when the task is constrained to a cell selection.`,
      )
  }
  const native = createLiveAuthorityHandler({
    kind: 'sheets',
    ...(deps.visual ? { visual: deps.visual } : {}),
    ...(deps.save ? { save: deps.save } : {}),
    ...(deps.checkpoint ? { checkpoint: deps.checkpoint } : {}),
    currentRevision: deps.currentRevision,
    snapshot: (_binding, request) => snapshotFor(request),
    source: () => deps.source(),
    readTools: [
      ...(deps.readTools ?? []),
      {
        definition: {
          name: 'get_workbook_context',
          description:
            'Read live workbook and sheet IDs, structure revision, selection and data extent.',
          effect: 'read',
          capturesLiveState: true,
          inputSchema: { type: 'object', properties: {}, additionalProperties: false },
        },
        read: (_input, request) => snapshotFor(request),
      },
      {
        definition: {
          name: 'read_range',
          description:
            'Read current raw values, formulas, display text, calculation status, protection, merged cells and row visibility. Zero-based bounds have exclusive ends and are bound to structureRevision.',
          effect: 'read',
          capturesLiveState: true,
          inputSchema: z.toJSONSchema(range) as Record<string, unknown>,
        },
        validate: (input) => {
          validate(range, input)
        },
        read: async (input) => {
          const parsed = validate(range, input)
          checkStructure(parsed)
          const revision = deps.currentRevision()
          const result = await deps.readRange(parsed)
          checkStructure(parsed)
          checkRevision(revision)
          return { ...result as object, revision }
        },
      },
      {
        definition: {
          name: 'sheets_check_data_quality',
          description: 'Inspect explicit columns in the current worksheet range for exact text IDs, repeats or ID variants, numeric types, dates and units. Columns are absolute zero-based indexes. Returns workbook revision, affected addresses and examples, plus an optional version-bound number conversion patch for user review. Give the user before and after values and ask which edits to apply with patch_cells.',
          effect: 'read', capturesLiveState: true,
          inputSchema: z.toJSONSchema(dataQualitySchema) as Record<string, unknown>,
        },
        async read(input, request) {
          const parsed = validate(dataQualitySchema, input)
          checkStructure(parsed.range)
          deps.focus?.assertWrite(parsed.range, request)
          const revision = deps.currentRevision()
          const result = inspectAnalysisQuality(parsed.range, await analysisCells(parsed.range), parsed.fields, parsed.hasHeader !== false)
          checkRevision(revision)
          return { ...result, revision, range: parsed.range, ...(result.corrections.length ? { patch: {
            range: parsed.range, expectedRevision: revision,
            cells: result.corrections.map(({ row, column, after }) => ({ mode: 'literal', row, column, value: after })),
          } } : {}) }
        },
      },
      {
        definition: {
          name: 'sheets_plan_grouped_totals',
          description: 'Preview exact text-ID grouping and numeric SUM formulas in a separate empty two-column destination on the same sheet. The range includes hidden or filtered rows. Pass the confirmed dateColumn and unit field when applicable. Use absolute zero-based column indexes. Returns formulas, preview totals, source addresses and a revision-bound patch. A changed ID needs a new plan. Review the result before applying the returned patch with patch_cells.',
          effect: 'read', capturesLiveState: true,
          inputSchema: z.toJSONSchema(groupedTotalsSchema) as Record<string, unknown>,
        },
        async read(input, request) {
          const parsed = validate(groupedTotalsSchema, input)
          const { range: source, destination: target } = parsed
          checkStructure(source)
          checkStructure(target)
          deps.focus?.assertWrite(source, request)
          deps.focus?.assertWrite(target, request)
          if (source.sheetId !== target.sheetId || target.columnEnd - target.columnStart !== 2)
            analysisError('Choose a two-column destination on the same worksheet.')
          const disjoint = source.rowEnd <= target.rowStart || target.rowEnd <= source.rowStart ||
            source.columnEnd <= target.columnStart || target.columnEnd <= source.columnStart
          if (!disjoint) analysisError('Choose an output range separate from the source data.')
          const revision = deps.currentRevision()
          const checks = [
            ...(parsed.dateColumn === undefined ? [] : [{ kind: 'date' as const, column: parsed.dateColumn }]),
            ...(parsed.unit ? [{ kind: 'unit' as const, ...parsed.unit }] : []),
          ]
          const plan = planGroupedTotals(source, await analysisCells(source), parsed.idColumn, parsed.amountColumn, parsed.hasHeader !== false, checks)
          checkRevision(revision)
          if (plan.status !== 'planned') return { ...plan, revision, range: source }
          const destination = { ...target, rowEnd: target.rowStart + 1 + plan.groups.length }
          if (destination.rowEnd > target.rowEnd) analysisError('The output needs one header row plus one row per group.')
          assertEmptyAnalysisCells(await analysisCells(destination))
          checkRevision(revision)
          const cells: SheetsLivePatch['cells'] = [
            { mode: 'literal', row: destination.rowStart, column: destination.columnStart, value: plan.headers[0]! },
            { mode: 'literal', row: destination.rowStart, column: destination.columnStart + 1, value: plan.headers[1]! },
          ]
          for (const [index, group] of plan.groups.entries()) {
            const row = destination.rowStart + index + 1
            cells.push({ mode: 'literal', row, column: destination.columnStart, value: group.id },
              { mode: 'formula', row, column: destination.columnStart + 1, formula: group.formula })
          }
          return { ...plan, revision, range: source, destination,
            policy: 'Group exact text IDs in first-seen order. Output the ID and sum only. Source rows and other fields stay in the source range.',
            patch: { range: destination, cells, requireEmpty: true, expectedRevision: revision } }
        },
      },
    ],
    writeTools: [
      ...(deps.writeTools ?? []),
      {
        definition: {
          name: 'patch_cells',
          description:
            'Apply literal values, formulas or content clearing through native workbook commands in one undo batch. Literal strings starting with = remain text. Read the affected range first. Use its revision verbatim as expectedRevision, never structureRevision. Protected, merged, spill and withheld cells are refused. For reviewed analysis patches pass the returned expectedRevision and, for a new output range, requireEmpty: true.',
          effect: 'write',
          inputSchema: z.toJSONSchema(sheetsLivePatchSchema) as Record<string, unknown>,
        },
        validate: (input) => {
          validate(sheetsLivePatchSchema, input)
        },
        prepare: async (input, request) => {
          const parsed = validate(sheetsLivePatchSchema, input)
          checkStructure(parsed.range)
          checkRevision(parsed.expectedRevision)
          deps.focus?.assertWrite(parsed.range, request)
          if (parsed.requireEmpty) assertEmptyAnalysisCells(await analysisCells(parsed.range))
          await deps.preparePatch(parsed)
          checkRevision(parsed.expectedRevision)
          return parsed
        },
        commit: (prepared) => {
          const patch = prepared as SheetsLivePatch
          checkRevision(patch.expectedRevision)
          return { ...deps.commitPatch(patch) as object, structureRevision: deps.structureRevision() }
        },
      },
      ...(deps.prepareFormat && deps.commitFormat
        ? [
            {
              definition: {
                name: 'format_cells',
                description:
                  'Apply formatting (bold, italic, font color, fillColor, numberFormat, alignment, borders, wrapText) to a single {range, format} or batch multiple colored regions {sheetId, structureRevision, patches: [{rowStart, rowEnd, columnStart, columnEnd, format}]} in one undo batch. Zero-based half-open bounds.',
                effect: 'write' as const,
                inputSchema: z.toJSONSchema(sheetsLiveFormatSchema) as Record<string, unknown>,
              },
              validate: (input: unknown) => {
                validate(sheetsLiveFormatSchema, input)
              },
              prepare: async (input: unknown, request: AgentWorkspaceRequest) => {
                const parsed = validate(sheetsLiveFormatSchema, input)
                for (const entry of normalizeSheetsFormatEntries(parsed)) {
                  checkStructure(entry.range)
                  deps.focus?.assertWrite(entry.range, request)
                }
                await deps.prepareFormat!(parsed)
                return parsed
              },
              commit: (prepared: unknown) => ({ ...deps.commitFormat!(prepared as SheetsLiveFormat) as object, structureRevision: deps.structureRevision() }),
            },
          ]
        : []),
      ...(deps.prepareAddSheet && deps.commitAddSheet
        ? [
            {
              definition: {
                name: 'add_sheet',
                description:
                  'Insert a new worksheet with a unique name (1-31 chars) through native workbook commands in one undo batch. Requires the current structureRevision and returns the new sheetId and updated structureRevision.',
                effect: 'write' as const,
                inputSchema: z.toJSONSchema(sheetsLiveAddSheetSchema) as Record<string, unknown>,
              },
              validate: (input: unknown) => {
                validate(sheetsLiveAddSheetSchema, input)
              },
              prepare: async (input: unknown, request: AgentWorkspaceRequest) => {
                assertWholeWorkbookScope(request, 'Adding a worksheet')
                const parsed = validate(sheetsLiveAddSheetSchema, input)
                checkStructure(parsed)
                await deps.prepareAddSheet!(parsed)
                return parsed
              },
              commit: (prepared: unknown) => deps.commitAddSheet!(prepared as SheetsLiveAddSheet),
            },
          ]
        : []),
      ...(deps.prepareRenameSheet && deps.commitRenameSheet
        ? [
            {
              definition: {
                name: 'sheets_rename_sheet',
                description:
                  'Rename an existing worksheet (1-31 chars) through native workbook commands in one undo batch. Requires the current structureRevision.',
                effect: 'write' as const,
                inputSchema: z.toJSONSchema(sheetsLiveRenameSheetSchema) as Record<string, unknown>,
              },
              validate: (input: unknown) => {
                validate(sheetsLiveRenameSheetSchema, input)
              },
              prepare: async (input: unknown, request: AgentWorkspaceRequest) => {
                assertWholeWorkbookScope(request, 'Renaming a worksheet')
                const parsed = validate(sheetsLiveRenameSheetSchema, input)
                checkStructure(parsed)
                await deps.prepareRenameSheet!(parsed)
                return parsed
              },
              commit: (prepared: unknown) => deps.commitRenameSheet!(prepared as SheetsLiveRenameSheet),
            },
          ]
        : []),
      ...(deps.prepareDeleteSheet && deps.commitDeleteSheet
        ? [
            {
              definition: {
                name: 'sheets_delete_sheet',
                description:
                  'Delete a worksheet by sheetId through native workbook commands in one undo batch (at least one worksheet must remain). Requires the current structureRevision.',
                effect: 'write' as const,
                inputSchema: z.toJSONSchema(sheetsLiveDeleteSheetSchema) as Record<string, unknown>,
              },
              validate: (input: unknown) => {
                validate(sheetsLiveDeleteSheetSchema, input)
              },
              prepare: async (input: unknown, request: AgentWorkspaceRequest) => {
                assertWholeWorkbookScope(request, 'Deleting a worksheet')
                const parsed = validate(sheetsLiveDeleteSheetSchema, input)
                checkStructure(parsed)
                await deps.prepareDeleteSheet!(parsed)
                return parsed
              },
              commit: (prepared: unknown) => deps.commitDeleteSheet!(prepared as SheetsLiveDeleteSheet),
            },
          ]
        : []),
      ...(deps.prepareSortRange && deps.commitSortRange
        ? [
            {
              definition: {
                name: 'sheets_sort_range',
                description:
                  'Sort rows in a zero-based cell range by a column (letter or 0-based index) in ascending or descending order. Rejects ranges containing formulas in sorted data rows.',
                effect: 'write' as const,
                inputSchema: z.toJSONSchema(sheetsLiveSortRangeSchema) as Record<string, unknown>,
              },
              validate: (input: unknown) => {
                validate(sheetsLiveSortRangeSchema, input)
              },
              prepare: async (input: unknown, request: AgentWorkspaceRequest) => {
                const parsed = validate(sheetsLiveSortRangeSchema, input)
                checkStructure(parsed.range)
                deps.focus?.assertWrite(parsed.range, request)
                await deps.prepareSortRange!(parsed)
                return parsed
              },
              commit: (prepared: unknown) => deps.commitSortRange!(prepared as SheetsLiveSortRange),
            },
          ]
        : []),
      ...(deps.prepareFreezePanes && deps.commitFreezePanes
        ? [
            {
              definition: {
                name: 'sheets_freeze_panes',
                description:
                  'Freeze the top N rows and left M columns on a worksheet (pass rows: 0, columns: 0 to unfreeze). Requires the current structureRevision.',
                effect: 'write' as const,
                inputSchema: z.toJSONSchema(sheetsLiveFreezePanesSchema) as Record<string, unknown>,
              },
              validate: (input: unknown) => {
                validate(sheetsLiveFreezePanesSchema, input)
              },
              prepare: async (input: unknown, request: AgentWorkspaceRequest) => {
                assertWholeWorkbookScope(request, 'Freezing panes')
                const parsed = validate(sheetsLiveFreezePanesSchema, input)
                checkStructure(parsed)
                await deps.prepareFreezePanes!(parsed)
                return parsed
              },
              commit: (prepared: unknown) => deps.commitFreezePanes!(prepared as SheetsLiveFreezePanes),
            },
          ]
        : []),
      ...(deps.prepareAutofitColumns && deps.commitAutofitColumns
        ? [
            {
              definition: {
                name: 'sheets_autofit_columns',
                description:
                  'Auto-fit column widths across a 0-based half-open column span [columnStart, columnEnd) via the native column auto-width command.',
                effect: 'write' as const,
                inputSchema: z.toJSONSchema(sheetsLiveAutofitColumnsSchema) as Record<
                  string,
                  unknown
                >,
              },
              validate: (input: unknown) => {
                validate(sheetsLiveAutofitColumnsSchema, input)
              },
              prepare: async (input: unknown, request: AgentWorkspaceRequest) => {
                assertWholeWorkbookScope(request, 'Autofitting columns')
                const parsed = validate(sheetsLiveAutofitColumnsSchema, input)
                checkStructure(parsed)
                await deps.prepareAutofitColumns!(parsed)
                return parsed
              },
              commit: (prepared: unknown) => deps.commitAutofitColumns!(prepared as SheetsLiveAutofitColumns),
            },
          ]
        : []),
      ...(deps.prepareInsertChart && deps.commitInsertChart
        ? [
            {
              definition: {
                name: 'sheets_insert_chart',
                description:
                  'Insert a native Excel chart from a worksheet A1 dataRange (column, bar, line, area, pie, doughnut, scatter, radar, combo).',
                effect: 'write' as const,
                inputSchema: z.toJSONSchema(sheetsLiveInsertChartSchema) as Record<string, unknown>,
              },
              validate: (input: unknown) => {
                validate(sheetsLiveInsertChartSchema, input)
              },
              prepare: async (input: unknown, request: AgentWorkspaceRequest) => {
                assertWholeWorkbookScope(request, 'Inserting a chart')
                const parsed = validate(sheetsLiveInsertChartSchema, input)
                checkStructure(parsed)
                const data = await deps.prepareInsertChart!(parsed)
                return { parsed, data }
              },
              commit: (prepared: unknown) => {
                const { parsed, data } = prepared as {
                  parsed: SheetsLiveInsertChart
                  data: unknown
                }
                return deps.commitInsertChart!(data, parsed)
              },
            },
          ]
        : []),
    ],
  })
  const handler = async (request: AgentWorkspaceRequest) => {
    const result = await native(request)
    if (request.method === 'fence') deps.focus?.release(request)
    return result
  }
  return Object.assign(handler, {
    captureFocus: (...args: Parameters<NonNullable<typeof deps.focus>['capture']>) => deps.focus?.capture(...args),
    dispose() {
      deps.focus?.dispose()
      native.dispose()
    },
  })
}
