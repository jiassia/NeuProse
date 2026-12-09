import { z } from 'zod'
import { AI_PROVIDERS, COMPLETION_SERVICES, normalizeCustomProfile } from '@neuprose/ai-provider/browser'

import {
  HEADER_FOOTER_PICTURE_POSITION,
  MAX_CREATE_DOCUMENT_CONTENT_CHARS,
  MAX_CREATE_DOCUMENT_TITLE_CHARS,
  MAX_CSV_EXPORT_CHARS,
  MAX_PDF_TEMPLATE_CHARS,
  MAX_SAVE_EDITS,
  MAX_SAVE_EDITS_TOTAL,
  SAVE_EDITS_CHUNK_JSON_MAX,
  SAVE_EDITS_CHUNK_MAX,
} from './ipc-channels'
import { ADDABLE_SHAPE_TYPES } from '@neuprose/xlsx-gateway/shared/shape-types'
import {
  PIVOT_AGGREGATIONS,
  PIVOT_SHOW_DATA_AS,
} from '@neuprose/xlsx-gateway/domain/pivot-value-modes'
import {
  CHART_CATEGORY_WIRE_MAX,
  CHART_TEXT_WIRE_MAX,
  drawingAnchorSchema,
  hexColorSchema,
  shapePaintSchema,
  richRunSchema,
  workbookChartEditSchema,
  workbookStyleEditSchema,
  workbookVisualEditSchema,
} from '@neuprose/xlsx-gateway/shared/edit-schemas'
import type {
  AiChatRequest,
  AiChatResponse,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
} from '@neuprose/ai-provider'
import type { AiPanelPrefs } from '@neuprose/ui'

export {
  CHART_CATEGORY_WIRE_MAX,
  CHART_TEXT_WIRE_MAX,
  MAX_PATCH_ENTRY_BYTES,
  editableBorderStyleSchema,
  workbookChartEditSchema,
  workbookStyleEditSchema,
  workbookVisualEditSchema,
} from '@neuprose/xlsx-gateway/shared/edit-schemas'
export type {
  WorkbookChartEdit,
  WorkbookRichRun,
  WorkbookStyleEdit,
  WorkbookVisualEdit,
} from '@neuprose/xlsx-gateway/shared/edit-schemas'

const MAX_RANGE_CELLS = 100_000
const cellScalarSchema = z.union([z.string(), z.number().finite(), z.boolean(), z.null()])
const cellAreaSchema = z
  .object({
    startRow: z.number().int().nonnegative(),
    startColumn: z.number().int().nonnegative(),
    endRow: z.number().int().nonnegative(),
    endColumn: z.number().int().nonnegative(),
  })
  .strict()
const sheetThreadReplySchema = z
  .object({
    id: z.string().max(64),
    personId: z.string().max(64),
    author: z.string().max(255),
    dT: z.string().max(40),
    text: z.string().max(32_767),
  })
  .strict()

export const sheetThreadSchema = z
  .object({
    id: z.string().max(64),
    personId: z.string().max(64),
    author: z.string().max(255),
    dT: z.string().max(40),
    done: z.boolean(),
    replies: z.array(sheetThreadReplySchema).max(500),
  })
  .strict()
export type SheetThread = z.infer<typeof sheetThreadSchema>
export type SheetThreadReply = z.infer<typeof sheetThreadReplySchema>

const worksheetMetadataSchema = z
  .object({
    id: z.string().min(1),
    name: z.string().min(1),
    rowCount: z.number().int().positive(),
    columnCount: z.number().int().positive(),

    sourceXmlBytes: z.number().int().nonnegative().optional(),

    storedCellCount: z.number().int().nonnegative().optional(),

    valueCellCount: z.number().int().nonnegative().optional(),
    valueRowCount: z.number().int().nonnegative().optional(),
    valueColumnCount: z.number().int().nonnegative().optional(),
    columnWidths: z.array(
      z
        .object({
          startColumn: z.number().int().nonnegative(),
          endColumn: z.number().int().nonnegative(),
          width: z.number().nonnegative().optional(),
          hidden: z.boolean(),
          outlineLevel: z.number().int().min(1).max(7).optional(),
          collapsed: z.boolean().optional(),
          styleIndex: z.number().int().positive().optional(),
        })
        .strict(),
    ),

    defaultRowHeight: z.number().nonnegative().nullable(),

    defaultRowHeightFixed: z.boolean().optional(),
    defaultColumnWidth: z.number().nonnegative().nullable(),

    baseColumnWidth: z.number().nonnegative().nullable().optional(),
    freeze: z
      .object({
        frozenColumns: z.number().int().nonnegative(),
        frozenRows: z.number().int().nonnegative(),
      })
      .strict()
      .nullable(),
    hidden: z.boolean(),

    veryHidden: z.boolean().optional(),
    tabColor: z.string().nullable(),
    showGridLines: z.boolean(),

    showFormulas: z.boolean().optional(),

    showRowColHeaders: z.boolean().optional(),

    rightToLeft: z.boolean().optional(),

    zoomScale: z.number().int().min(10).max(400).optional(),

    outlineLevelRow: z.number().int().min(1).max(7).optional(),
    outlineLevelCol: z.number().int().min(1).max(7).optional(),

    outlineSummaryBelow: z.literal(false).optional(),
    outlineSummaryRight: z.literal(false).optional(),
    tables: z.array(
      z
        .object({
          range: cellAreaSchema,
          headerRowCount: z.number().int().nonnegative(),
          showRowStripes: z.boolean(),
          showColumnStripes: z.boolean(),

          filterActive: z.boolean().optional(),

          name: z.string().optional(),

          columns: z.array(z.string()).optional(),
          styleName: z.string().optional(),
          headerFill: z.string().optional(),
          headerFontColor: z.string().optional(),
          stripeFill: z.string().optional(),
          secondRowStripeFill: z.string().optional(),
          columnStripeFill: z.string().optional(),
          secondColumnStripeFill: z.string().optional(),
          wholeTableFill: z.string().optional(),
          firstColumnFill: z.string().optional(),
          lastColumnFill: z.string().optional(),
          totalRowFill: z.string().optional(),
          totalRowFontColor: z.string().optional(),

          totalRowBorderColor: z.string().optional(),
          totalRowBorderStyle: z.string().optional(),

          bodyFontColor: z.string().optional(),
          firstHeaderCellFontColor: z.string().optional(),

          totalsRowCount: z.number().int().nonnegative().optional(),

          borderColor: z.string().optional(),

          wholeTableBorderColor: z.string().optional(),
          wholeTableBorderStyle: z.string().optional(),
          innerHorizontalBorderColor: z.string().optional(),
          innerHorizontalBorderStyle: z.string().optional(),
          innerVerticalBorderColor: z.string().optional(),
          innerVerticalBorderStyle: z.string().optional(),
          headerBottomBorderColor: z.string().optional(),
          headerBottomBorderStyle: z.string().optional(),
        })
        .strict(),
    ),
    comments: z.array(
      z
        .object({
          row: z.number().int().nonnegative(),
          column: z.number().int().nonnegative(),
          author: z.string(),
          text: z.string(),
          thread: sheetThreadSchema.extend({ text: z.string() }).optional(),

          image: z.object({ id: z.string() }).strict().optional(),
        })
        .strict(),
    ),

    pivotRanges: z.array(cellAreaSchema).max(1_000),

    pivotTables: z
      .array(
        z
          .object({
            path: z.string().min(1),
            cachePath: z.string().min(1).nullable(),
            outputRef: z.string().min(1),

            headerFill: z.string().optional(),
            headerFontColor: z.string().optional(),
            headerBold: z.boolean().optional(),

            firstHeaderCellFontColor: z.string().optional(),
            firstHeaderCellBold: z.boolean().optional(),
            wholeTableFill: z.string().optional(),
            wholeTableFontColor: z.string().optional(),

            stripeFill: z.string().optional(),
            secondRowStripeFill: z.string().optional(),

            columnStripeFill: z.string().optional(),
            secondColumnStripeFill: z.string().optional(),

            firstColumnFill: z.string().optional(),
            firstColumnBold: z.boolean().optional(),

            subheadingFill: z.string().optional(),
            subheadingFontColor: z.string().optional(),
            subheadingBold: z.boolean().optional(),

            subheading2Fill: z.string().optional(),
            subheading2FontColor: z.string().optional(),
            subheading2Bold: z.boolean().optional(),

            subtotalFill: z.string().optional(),
            subtotalFontColor: z.string().optional(),
            subtotalBold: z.boolean().optional(),

            totalRowFill: z.string().optional(),
            totalRowFontColor: z.string().optional(),
            totalRowBold: z.boolean().optional(),

            styled: z.boolean().optional(),
            firstDataRow: z.number().int().nonnegative().optional(),
            firstDataCol: z.number().int().nonnegative().optional(),
            rowGrandTotals: z.boolean().optional(),

            rowKinds: z
              .string()
              .regex(/^[dsStgb]*$/)
              .max(1_048_576)
              .optional(),
          })
          .strict(),
      )
      .max(100)
      .default([]),

    sparklines: z
      .array(
        z
          .object({
            type: z.enum(['line', 'column', 'stacked']),
            color: z.string().optional(),
            negativeColor: z.string().optional(),
            cells: z
              .array(
                z
                  .object({

                    cell: z.string().min(2),

                    sourceRef: z.string().min(1),
                  })
                  .strict(),
              )
              .max(500),
          })
          .strict(),
      )
      .max(100)
      .default([]),

    printArea: z.string().min(1).max(2_000).optional(),
    printTitles: z.string().min(1).max(2_000).optional(),

    hasScopedDefinedNames: z.boolean().optional(),

    cellImages: z
      .array(
        z
          .object({
            id: z.string().min(1),
            row: z.number().int().nonnegative(),
            column: z.number().int().nonnegative(),
          })
          .strict(),
      )
      .max(500)
      .default([]),
  })
  .strict()
const conditionalRuleSchema = z
  .object({
    ranges: z.array(cellAreaSchema),
    ruleType: z.string(),
    operator: z.string().optional(),
    formulas: z.array(z.string()),
    text: z.string().optional(),
    dxfIndex: z.number().int().nonnegative().optional(),
    priority: z.number().int(),

    stopIfTrue: z.boolean().optional(),
    rank: z.number().int().nonnegative().optional(),
    percent: z.boolean(),
    bottom: z.boolean(),
    cfvos: z.array(
      z
        .object({
          kind: z.string(),
          value: z.string().optional(),
          gte: z.boolean().optional(),
        })
        .strict(),
    ),
    colors: z.array(z.string()),
    iconSetName: z.string().optional(),
    iconReverse: z.boolean(),
    showValue: z.boolean(),

    negativeColor: z.string().optional(),

    negativeSameAsPositive: z.boolean().optional(),

    gradient: z.boolean().optional(),

    axisPosition: z.enum(['automatic', 'middle', 'none']).optional(),

    axisColor: z.string().optional(),

    minLength: z.number().int().min(0).max(100).optional(),
    maxLength: z.number().int().min(0).max(100).optional(),
  })
  .strict()
const borderEdgeSchema = z
  .object({
    style: z.string().min(1),
    color: z.string().optional(),
  })
  .strict()
const cellStyleSchema = z
  .object({
    fontFamily: z.string().optional(),
    fontSize: z.number().positive().optional(),
    bold: z.boolean(),
    italic: z.boolean(),
    underline: z.boolean(),
    strikethrough: z.boolean(),

    vertAlign: z.enum(['superscript', 'subscript']).optional(),
    wrapText: z.boolean(),

    shrinkToFit: z.boolean().optional(),
    fontColor: z.string().optional(),
    fillColor: z.string().optional(),

    fontColorTheme: z.number().int().nonnegative().optional(),
    fontColorTint: z.number().min(-1).max(1).optional(),
    fillColorTheme: z.number().int().nonnegative().optional(),
    fillColorTint: z.number().min(-1).max(1).optional(),

    fontScheme: z.enum(['major', 'minor']).optional(),
    horizontalAlignment: z.string().optional(),
    verticalAlignment: z.string().optional(),

    indent: z.number().int().nonnegative().optional(),

    textRotation: z.number().int().min(1).max(255).optional(),
    numberFormat: z.string().optional(),
    borderTop: borderEdgeSchema.optional(),
    borderBottom: borderEdgeSchema.optional(),
    borderLeft: borderEdgeSchema.optional(),
    borderRight: borderEdgeSchema.optional(),
    borderDiagonal: borderEdgeSchema.optional(),
    diagonalUp: z.boolean(),
    diagonalDown: z.boolean(),

    locked: z.boolean().optional(),

    hidden: z.boolean().optional(),
  })
  .strict()
const sheetProtectionAllowSchema = z
  .object({
    selectLockedCells: z.boolean(),
    selectUnlockedCells: z.boolean(),
    formatCells: z.boolean(),
    formatColumns: z.boolean(),
    formatRows: z.boolean(),
    insertColumns: z.boolean(),
    insertRows: z.boolean(),
    insertHyperlinks: z.boolean(),
    deleteColumns: z.boolean(),
    deleteRows: z.boolean(),
    sort: z.boolean(),
    autoFilter: z.boolean(),
    pivotTables: z.boolean(),
    objects: z.boolean(),
    scenarios: z.boolean(),
  })
  .strict()
const sheetPasswordHashSchema = z.union([
  z.object({ legacy: z.string().min(1).max(8) }).strict(),
  z
    .object({
      algorithmName: z.string().min(1).max(32),
      hashValue: z.string().max(1024),
      saltValue: z.string().max(1024),
      spinCount: z.number().int().nonnegative(),
    })
    .strict(),
])

const chartTextStyleSchema = z
  .object({
    size: z.number().finite().optional(),
    bold: z.boolean().optional(),
    color: z.string().optional(),
  })
  .strict()
const chartAxisInfoSchema = z
  .object({
    title: z.string().optional(),
    min: z.number().finite().optional(),
    max: z.number().finite().optional(),
    majorUnit: z.number().finite().optional(),
    numFmt: z.string().optional(),
    majorGridlines: z.boolean(),

    hidden: z.boolean().default(false),

    reversed: z.boolean().default(false),

    position: z.enum(['l', 'r', 't', 'b']).optional(),

    labelSize: z.number().finite().positive().optional(),
    labelColor: z.string().optional(),
    titleSize: z.number().finite().positive().optional(),
    titleColor: z.string().optional(),

    displayUnit: z.number().finite().positive().optional(),

    displayUnitLabel: z.string().optional(),
  })
  .strict()

const pictureCropSchema = z
  .object({
    left: z.number().min(-1).max(1),
    top: z.number().min(-1).max(1),
    right: z.number().min(-1).max(1),
    bottom: z.number().min(-1).max(1),
  })
  .strict()

const visualObjectSchema = z
  .object({
    id: z.string().min(1),
    sheetId: z.string().min(1),

    kind: z.enum(['chart', 'image', 'shape', 'ole', 'slicer']),
    anchor: drawingAnchorSchema,
    chart: z
      .object({
        chartTypes: z.array(z.string()),
        barDirection: z.string().optional(),
        title: z.string(),
        series: z.array(
          z
            .object({
              name: z.string(),

              nameRef: z.string().optional(),
              categories: z.array(z.string()),
              values: z.array(z.number().finite()),

              blanks: z.array(z.number().int().nonnegative()).optional(),
              numberFormat: z.string().optional(),

              categoryFormat: z.string().optional(),
              color: z.string().optional(),
              trendline: z.string().optional(),

              valuesRef: z.string().optional(),
              categoriesRef: z.string().optional(),

              pointColors: z
                .array(
                  z
                    .object({
                      index: z.number().int().nonnegative(),
                      color: z.string(),
                    })
                    .strict(),
                )
                .optional(),

              explosionPct: z.number().optional(),
              pointExplosions: z
                .array(
                  z
                    .object({
                      index: z.number().int().nonnegative(),
                      pct: z.number(),
                    })
                    .strict(),
                )
                .optional(),

              lineColor: z.string().optional(),

              lineWidth: z.number().finite().optional(),
              smooth: z.boolean().optional(),

              marker: z.string().optional(),

              plot: z.string().optional(),

              secondaryAxis: z.boolean().optional(),

              dataLabels: z
                .enum(['none', 'value', 'percent', 'category-percent', 'category-value-percent'])
                .optional(),

              pointLabels: z
                .array(
                  z
                    .object({
                      index: z.number().int().nonnegative(),

                      showVal: z.boolean().optional(),
                      offsetX: z.number().finite().optional(),
                      offsetY: z.number().finite().optional(),
                    })
                    .strict(),
                )
                .optional(),

              categoryGroups: z
                .array(
                  z
                    .object({
                      label: z.string(),
                      start: z.number().int().nonnegative(),
                      end: z.number().int().nonnegative(),
                    })
                    .strict(),
                )
                .optional(),
            })
            .strict(),
        ),

        legend: z.enum(['none', 'right', 'bottom', 'top', 'left']).optional(),
        axisTitles: z
          .object({
            category: z.string().nullable().optional(),
            value: z.string().nullable().optional(),
          })
          .strict()
          .optional(),

        dataLabels: z
          .enum(['none', 'value', 'percent', 'category-percent', 'category-value-percent'])
          .optional(),

        dataLabelPosition: z.enum(['center', 'inside-end', 'outside-end']).optional(),
        dataLabelFormat: z.string().optional(),

        grouping: z.enum(['clustered', 'stacked', 'percentStacked', 'standard']).optional(),

        gridlines: z.boolean().optional(),

        valueAxis: z
          .object({
            min: z.number().finite().optional(),
            max: z.number().finite().optional(),
          })
          .strict()
          .optional(),

        categoryAxisFormat: z.string().optional(),
        gapWidthPct: z.number().optional(),
        holeSizePct: z.number().optional(),

        xAxis: chartAxisInfoSchema.optional(),
        yAxis: chartAxisInfoSchema.optional(),

        secondaryYAxis: chartAxisInfoSchema.optional(),

        scatterStyle: z.string().optional(),

        lineMarkers: z.boolean().optional(),

        dispBlanksAs: z.enum(['gap', 'zero', 'span']).optional(),
        titleStyle: chartTextStyleSchema.optional(),

        dataLabelStyle: chartTextStyleSchema.optional(),

        chartAreaFill: z.string().optional(),
        plotAreaFill: z.string().optional(),

        pivotTablePath: z.string().min(1).max(255).optional(),
      })
      .strict()
      .optional(),
    chartPath: z.string().optional(),
    mediaPath: z.string().optional(),
    mediaType: z.string().optional(),

    opacity: z.number().min(0).max(1).optional(),

    crop: pictureCropSchema.optional(),

    fillMediaPath: z.string().optional(),
    fillMediaType: z.string().optional(),

    mediaDataUrl: z.string().optional(),
    name: z.string().optional(),
    shapeType: z.string().optional(),

    customPath: z
      .object({
        width: z.number().finite().positive(),
        height: z.number().finite().positive(),
        d: z.string(),

        strokeOnly: z.boolean().optional(),

        fillD: z.string().optional(),
      })
      .strict()
      .optional(),
    fillColor: z.string().optional(),

    fillGradient: z
      .object({

        angle: z.number().finite(),
        stops: z
          .array(
            z
              .object({

                position: z.number().min(0).max(1),
                color: z.string(),
              })
              .strict(),
          )
          .min(2),
      })
      .strict()
      .optional(),

    lineColor: z.string().optional(),

    lineWidth: z.number().finite().optional(),

    lineDash: z.string().optional(),

    lineCap: z.string().optional(),

    flipH: z.boolean().optional(),
    flipV: z.boolean().optional(),

    textColor: z.string().optional(),

    textAnchor: z.string().optional(),

    textVertOverflow: z.string().optional(),
    textHorzOverflow: z.string().optional(),

    paragraphs: z
      .array(
        z
          .object({
            align: z.string().optional(),

            marginLeft: z.number().finite().optional(),
            indent: z.number().finite().optional(),

            bulletScheme: z.string().optional(),
            bulletStartAt: z.number().int().nonnegative().optional(),
            bulletChar: z.string().optional(),
            runs: z.array(
              z
                .object({
                  text: z.string(),
                  color: z.string().optional(),
                  bold: z.boolean().optional(),
                  italic: z.boolean().optional(),
                  underline: z.boolean().optional(),
                  size: z.number().finite().optional(),

                  caps: z.enum(['all', 'small']).optional(),
                })
                .strict(),
            ),
          })
          .strict(),
      )
      .max(200)
      .optional(),
    text: z.string().optional(),

    progId: z.string().optional(),
    rotation: z.number().finite().optional(),

    frameWidth: z.number().finite().positive().optional(),
    frameHeight: z.number().finite().positive().optional(),

    drawingPath: z
      .string()
      .regex(/^xl\/drawings\/[A-Za-z0-9._/-]+\.xml$/)
      .optional(),
    drawingIndex: z.number().int().nonnegative().max(10_000).optional(),

    altText: z.string().optional(),
    editAs: z.enum(['twoCell', 'oneCell', 'absolute']).optional(),
    hyperlink: z.string().optional(),
  })
  .strict()

export const workbookFileSchema = z
  .object({
    sessionId: z.string().uuid(),
    name: z.string().min(1),

    path: z.string().min(1).optional(),
    sha256: z.string().length(64),

    nativeSourceBytes: z.instanceof(Uint8Array).optional(),

    fileBytes: z.number().int().nonnegative().optional(),
    entryCount: z.number().int().nonnegative(),
    sheets: z.array(worksheetMetadataSchema).min(1),

    activeTab: z.number().int().nonnegative().default(0),
    styles: z.array(cellStyleSchema),
    dxfStyles: z.array(cellStyleSchema),
    visuals: z.array(visualObjectSchema),
    definedNames: z.array(
      z
        .object({
          name: z.string().min(1),
          formula: z.string().min(1),

          sheetIndex: z.number().int().nonnegative().optional(),
        })
        .strict(),
    ),
    readOnly: z.boolean(),

    needsSaveAs: z.boolean().optional(),

    unsavedNew: z.boolean().optional(),

    csvPath: z.string().min(1).optional(),

    emptyCsv: z.boolean().optional(),

    restoredFromRecovery: z.boolean().optional(),

    automaticRecoveryDisabled: z.boolean().optional(),

    passwordProtected: z.boolean().optional(),

    themeColors: z.array(z.string()).length(12).optional(),
    themeFonts: z
      .object({
        major: z.string(),
        minor: z.string(),

        minorEa: z.string().optional(),
      })
      .strict()
      .optional(),

    normalFontName: z.string().optional(),

    workbookProtection: z
      .object({ lockStructure: z.boolean(), hasPassword: z.boolean() })
      .strict()
      .optional(),

    date1904: z.boolean().optional(),

    shortDateFormat: z.string().optional(),
  })
  .strict()

export const workbookRangeRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    sheetId: z.string().min(1),
    range: z
      .object({
        startRow: z.number().int().nonnegative(),
        endRow: z.number().int().nonnegative(),
        startColumn: z.number().int().nonnegative(),
        endColumn: z.number().int().nonnegative(),
      })
      .strict(),
  })
  .strict()
  .superRefine((request, context) => {
    const { range } = request
    if (range.startRow > range.endRow || range.startColumn > range.endColumn) {
      context.addIssue({ code: 'custom', message: 'Range boundaries are reversed.' })
      return
    }
    const rows = range.endRow - range.startRow + 1
    const columns = range.endColumn - range.startColumn + 1
    if (rows * columns > MAX_RANGE_CELLS) {
      context.addIssue({ code: 'custom', message: `Range exceeds ${MAX_RANGE_CELLS} cells.` })
    }
  })

const workbookCellRecordSchema = z
  .object({
    row: z.number().int().nonnegative(),
    column: z.number().int().nonnegative(),
    value: cellScalarSchema,
    formula: z.string().optional(),

    arrayRef: z.string().max(64).optional(),
    styleIndex: z.number().int().nonnegative().optional(),
    rich: z.array(richRunSchema).optional(),
  })
  .strict()

const customFilterOperatorSchema = z.enum([
  'equal',
  'notEqual',
  'greaterThan',
  'greaterThanOrEqual',
  'lessThan',
  'lessThanOrEqual',
])

const filterColumnStateSchema = z
  .object({

    colId: z.number().int().nonnegative().max(16_383),

    values: z.array(z.string().max(32_767)).max(10_000).optional(),
    blank: z.boolean().optional(),
    customs: z
      .object({
        and: z.boolean().optional(),
        filters: z
          .array(
            z
              .object({
                val: z.union([z.string().max(32_767), z.number().finite()]),
                operator: customFilterOperatorSchema.optional(),
              })
              .strict(),
          )
          .min(1)
          .max(2),
      })
      .strict()
      .optional(),
  })
  .strict()
  .refine(
    (column) =>
      column.values !== undefined || column.blank !== undefined || column.customs !== undefined,
    { message: 'A filter column needs values, a blank flag, or custom criteria.' },
  )

export const workbookRangeResultSchema = z
  .object({
    cells: z.array(workbookCellRecordSchema).max(MAX_RANGE_CELLS),
    rows: z
      .array(
        z
          .object({
            row: z.number().int().nonnegative(),
            height: z.number().nonnegative().optional(),

            customHeight: z.boolean().optional(),
            hidden: z.boolean(),
            outlineLevel: z.number().int().min(1).max(7).optional(),
            collapsed: z.boolean().optional(),
            styleIndex: z.number().int().positive().optional(),
          })
          .strict(),
      )
      .max(MAX_RANGE_CELLS),
    merges: z.array(cellAreaSchema).max(MAX_RANGE_CELLS),
    hyperlinks: z
      .array(
        z
          .object({
            row: z.number().int().nonnegative(),
            column: z.number().int().nonnegative(),
            target: z.string(),
          })
          .strict(),
      )
      .max(MAX_RANGE_CELLS),
    conditionalRules: z.array(conditionalRuleSchema).max(MAX_RANGE_CELLS),
    autoFilter: cellAreaSchema.nullable(),

    autoFilterColumns: z.array(filterColumnStateSchema).max(1_000),
    dataValidations: z
      .array(
        z
          .object({
            ranges: z.array(cellAreaSchema),
            ruleType: z.string(),
            operator: z.string().optional(),
            formulas: z.array(z.string()),
            allowBlank: z.boolean(),

            suppressDropdown: z.boolean(),
            showInputMessage: z.boolean(),
            showErrorMessage: z.boolean(),
            errorStyle: z.string().optional(),
            errorTitle: z.string().optional(),
            error: z.string().optional(),
            promptTitle: z.string().optional(),
            prompt: z.string().optional(),
          })
          .strict(),
      )
      .max(MAX_RANGE_CELLS),

    sheetProtection: z
      .object({
        protected: z.boolean(),
        hasPassword: z.boolean(),

        allow: sheetProtectionAllowSchema.optional(),
        password: sheetPasswordHashSchema.optional(),
      })
      .strict()
      .nullable(),

    rowBreaks: z.array(z.number().int().nonnegative()).max(1_024),
    colBreaks: z.array(z.number().int().nonnegative()).max(1_024),

    pageSetup: z
      .object({
        orientation: z.enum(['portrait', 'landscape']).optional(),
        paperSize: z.number().int().min(1).max(256).optional(),
        scale: z.number().int().min(10).max(400).optional(),
        fitToWidth: z.number().int().min(0).max(32_767).optional(),
        fitToHeight: z.number().int().min(0).max(32_767).optional(),
        fitToPage: z.boolean().optional(),

        margins: z
          .object({
            left: z.number().min(0).max(10),
            right: z.number().min(0).max(10),
            top: z.number().min(0).max(10),
            bottom: z.number().min(0).max(10),
            header: z.number().min(0).max(10),
            footer: z.number().min(0).max(10),
          })
          .strict()
          .optional(),
        printGridlines: z.boolean().optional(),
        printHeadings: z.boolean().optional(),

        oddHeader: z.string().min(1).max(500).optional(),
        oddFooter: z.string().min(1).max(500).optional(),

        differentOddEven: z.boolean().optional(),
        differentFirst: z.boolean().optional(),

        headerFooterFixedSize: z.boolean().optional(),
        evenHeader: z.string().min(1).max(500).optional(),
        evenFooter: z.string().min(1).max(500).optional(),
        firstHeader: z.string().min(1).max(500).optional(),
        firstFooter: z.string().min(1).max(500).optional(),

        headerFooterPictures: z
          .array(
            z
              .object({
                id: z.string().min(1).max(64),
                position: z.string().regex(HEADER_FOOTER_PICTURE_POSITION),
                widthPt: z.number().positive().max(2_000),
                heightPt: z.number().positive().max(2_000),
                mediaType: z.string().regex(/^image\//),
              })
              .strict(),
          )
          .max(18)
          .optional(),
      })
      .strict()
      .nullish()
      .default(null),

    protectedRanges: z
      .array(
        z
          .object({
            name: z.string().min(1),
            sqref: z.string().min(1),
            hasPassword: z.boolean(),
          })
          .strict(),
      )
      .max(1_024),
    indexedThroughRow: z.number().int().nonnegative().nullable(),
    indexingComplete: z.boolean(),
  })
  .strict()

export const workbookFormulaCellsRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    sheetId: z.string().min(1),
  })
  .strict()

export const workbookRowOutlineResultSchema = z
  .object({
    rows: z
      .array(
        z
          .object({
            row: z.number().int().nonnegative(),
            level: z.number().int().min(0).max(7),
            collapsed: z.boolean().optional(),
            hidden: z.boolean().optional(),
          })
          .strict(),
      )
      .max(1_048_576),
    indexingComplete: z.boolean(),
  })
  .strict()

export const workbookSharedFormulaGroupSchema = z
  .object({
    si: z.number().int().nonnegative(),
    row: z.number().int().nonnegative(),
    column: z.number().int().nonnegative(),
    formula: z.string(),
    range: cellAreaSchema.optional(),
    cells: z
      .array(z.tuple([z.number().int().nonnegative(), z.number().int().nonnegative()]))
      .optional(),
  })
  .strict()

export const workbookFormulaCellsResultSchema = z
  .object({
    cells: z.array(workbookCellRecordSchema).max(100_000),
    sharedGroups: z.array(workbookSharedFormulaGroupSchema).max(100_000),
    indexingComplete: z.boolean(),
    truncated: z.boolean(),
  })
  .strict()

export const MAX_FIND_CELLS_PAGE = 100_000

const findCellsCursorSchema = z
  .object({
    sheetId: z.string().min(1),
    row: z.number().int().nonnegative(),
    column: z.number().int().nonnegative(),
  })
  .strict()

export const workbookFindCellsRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    sheetId: z.string().min(1).optional(),
    query: z.string().min(1).max(10_000),
    matchCase: z.boolean(),
    matchEntireCell: z.boolean(),
    lookIn: z.enum(['values', 'formulas', 'formulas_only', 'both']),
    wildcards: z.boolean(),
    resumeAt: findCellsCursorSchema.optional(),
    limit: z.number().int().min(1).max(MAX_FIND_CELLS_PAGE),
  })
  .strict()

export const workbookFindCellsResultSchema = z
  .object({
    matches: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            row: z.number().int().nonnegative(),
            column: z.number().int().nonnegative(),
            value: cellScalarSchema,
            valueText: z.string().nullable(),
            formulaText: z.string().optional(),
          })
          .strict(),
      )
      .max(MAX_FIND_CELLS_PAGE),
    complete: z.boolean(),
    nextCursor: findCellsCursorSchema.optional(),
    indexingComplete: z.boolean(),
  })
  .strict()

export const workbookRecalcRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    edits: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            row: z.number().int().nonnegative().max(1_048_575),
            column: z.number().int().nonnegative().max(16_383),
            input: z.string().max(32_767),
          })
          .strict(),
      )
      .max(10_000),
    reads: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            range: z
              .object({

                startRow: z.number().int().nonnegative().max(1_048_575),
                endRow: z.number().int().nonnegative().max(1_048_575),
                startColumn: z.number().int().nonnegative().max(16_383),
                endColumn: z.number().int().nonnegative().max(16_383),
              })
              .strict(),
          })
          .strict(),
      )
      .max(200),
  })
  .strict()
  .superRefine((request, context) => {
    let total = 0
    for (const read of request.reads) {
      const { range } = read
      if (range.startRow > range.endRow || range.startColumn > range.endColumn) {
        context.addIssue({ code: 'custom', message: 'Range boundaries are reversed.' })
        return
      }
      total += (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1)
    }
    if (total > MAX_RANGE_CELLS) {
      context.addIssue({ code: 'custom', message: `Recalc read exceeds ${MAX_RANGE_CELLS} cells.` })
    }
  })

export const workbookRecalcResultSchema = z
  .object({
    cells: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            row: z.number().int().nonnegative(),
            column: z.number().int().nonnegative(),
            formatted: z.string(),
            number: z.number().optional(),
            isError: z.boolean().optional(),
            isFormula: z.boolean(),
          })
          .strict(),
      )
      .max(MAX_RANGE_CELLS),
  })
  .strict()

export const workbookCellEditSchema = z
  .object({
    sheetId: z.string().min(1),
    row: z.number().int().nonnegative().max(1_048_575),
    column: z.number().int().nonnegative().max(16_383),

    writeValue: z.boolean(),
    value: cellScalarSchema,
    formula: z.string().min(1).max(8_192).optional(),
    style: workbookStyleEditSchema.optional(),

    rich: z.array(richRunSchema).max(1_000).optional(),

    styleReset: z.boolean().optional(),
  })
  .strict()
  .refine((edit) => edit.writeValue || edit.style !== undefined || edit.styleReset === true, {
    message: 'A style-only edit needs a style delta or a reset.',
  })

export const workbookBulkConstantFillSchema = z
  .object({
    sheetId: z.string().min(1),
    startRow: z.number().int().nonnegative().max(1_048_575),
    endRow: z.number().int().nonnegative().max(1_048_575),
    startColumn: z.number().int().nonnegative().max(16_383),
    endColumn: z.number().int().nonnegative().max(16_383),
    value: cellScalarSchema,
  })
  .strict()
  .refine((fill) => fill.endRow >= fill.startRow && fill.endColumn >= fill.startColumn, {
    message: 'Invalid bulk constant-fill range.',
  })

export const workbookStructuralOpSchema = z.union([
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.enum(['insert-rows', 'remove-rows', 'insert-cols', 'remove-cols']),
      index: z.number().int().nonnegative().max(1_048_575),
      count: z.number().int().positive().max(10_000),
    })
    .strict(),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.literal('move-rows'),
      index: z.number().int().nonnegative().max(1_048_575),
      count: z.number().int().positive().max(10_000),

      before: z.number().int().nonnegative().max(1_048_576),
    })
    .strict()
    .refine((op) => op.before < op.index || op.before > op.index + op.count, {
      message: 'A row move target must lie outside the moved block.',
    }),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.enum(['merge-cells', 'unmerge-cells']),
      range: cellAreaSchema,
    })
    .strict(),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.enum(['set-row-size', 'set-col-size']),
      start: z.number().int().nonnegative().max(1_048_575),
      end: z.number().int().nonnegative().max(1_048_575),

      size: z.union([z.number().positive().max(500), z.null()]),
    })
    .strict()
    .refine((op) => op.end >= op.start && op.end - op.start < 100_000, {
      message: 'Invalid axis span.',
    }),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.literal('set-col-style'),
      start: z.number().int().nonnegative().max(1_048_575),
      end: z.number().int().nonnegative().max(1_048_575),

      style: workbookStyleEditSchema,
    })
    .strict()
    .refine((op) => op.end >= op.start && op.end - op.start < 100_000, {
      message: 'Invalid axis span.',
    }),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.enum(['set-rows-hidden', 'set-cols-hidden']),
      start: z.number().int().nonnegative().max(1_048_575),
      end: z.number().int().nonnegative().max(1_048_575),
      hidden: z.boolean(),
    })
    .strict()
    .refine((op) => op.end >= op.start && op.end - op.start < 100_000, {
      message: 'Invalid axis span.',
    }),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.enum(['set-rows-outline', 'set-cols-outline']),
      start: z.number().int().nonnegative().max(1_048_575),
      end: z.number().int().nonnegative().max(1_048_575),

      level: z.number().int().min(0).max(7),
      collapsed: z.boolean().optional(),
    })
    .strict()
    .refine((op) => op.end >= op.start && op.end - op.start < 100_000, {
      message: 'Invalid axis span.',
    }),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.literal('set-outline-pr'),
      summaryBelow: z.boolean(),
      summaryRight: z.boolean(),
    })
    .strict(),
])

export const workbookCfStateSchema = z
  .object({
    sheetId: z.string().min(1),
    rules: z
      .array(
        z
          .object({
            ranges: z.array(cellAreaSchema).min(1).max(100),
            stopIfTrue: z.boolean(),
            rule: z.record(z.string(), z.unknown()),
          })
          .strict(),
      )
      .max(500),
  })
  .strict()

export const workbookDvStateSchema = z
  .object({
    sheetId: z.string().min(1),
    rules: z
      .array(
        z
          .object({
            ranges: z.array(cellAreaSchema).min(1).max(100),
            rule: z.record(z.string(), z.unknown()),
          })
          .strict(),
      )
      .max(500),
  })
  .strict()

const headerFooterPartsSchema = z
  .object({
    left: z.string().max(255).optional(),
    center: z.string().max(255).optional(),
    right: z.string().max(255).optional(),
  })
  .strict()

export const workbookPageSetupStateSchema = z
  .object({
    sheetId: z.string().min(1),
    orientation: z.enum(['portrait', 'landscape']).optional(),

    paperSize: z.number().int().min(1).max(118).optional(),
    scale: z.number().int().min(10).max(400).optional(),
    fitToWidth: z.number().int().min(0).max(1_000).optional(),
    fitToHeight: z.number().int().min(0).max(1_000).optional(),
    fitToPage: z.boolean().optional(),
    margins: z.enum(['normal', 'wide', 'narrow']).optional(),
    printGridlines: z.boolean().optional(),
    printHeadings: z.boolean().optional(),
    showGridlines: z.boolean().optional(),

    zoomScale: z.number().int().min(10).max(400).optional(),
    showFormulas: z.boolean().optional(),
    showHeadings: z.boolean().optional(),

    rightToLeft: z.boolean().optional(),
    printArea: z.union([z.string().min(1).max(255), z.null()]).optional(),
    printTitles: z.union([z.string().regex(/^\d{1,7}:\d{1,7}$/), z.null()]).optional(),

    frozenRows: z.number().int().min(0).max(1_048_575).optional(),
    frozenColumns: z.number().int().min(0).max(16_383).optional(),

    header: z.union([headerFooterPartsSchema, z.null()]).optional(),
    footer: z.union([headerFooterPartsSchema, z.null()]).optional(),

    rowBreaks: z.array(z.number().int().min(1).max(1_048_575)).max(1_023).optional(),
    colBreaks: z.array(z.number().int().min(1).max(16_383)).max(1_023).optional(),
  })
  .strict()
  .refine((state) => Object.keys(state).length > 1, {
    message: 'A page-setup state needs at least one setting.',
  })

export const workbookHyperlinkEditSchema = z
  .object({
    sheetId: z.string().min(1),
    row: z.number().int().nonnegative().max(1_048_575),
    column: z.number().int().nonnegative().max(16_383),
    target: z.union([z.string().min(1).max(2083), z.null()]),
  })
  .strict()

export const workbookFilterStateSchema = z
  .object({
    sheetId: z.string().min(1),
    filter: z
      .object({
        range: cellAreaSchema,
        columns: z.array(filterColumnStateSchema).max(1_000),
      })
      .strict()
      .nullable(),
    hiddenRows: z.array(z.number().int().nonnegative().max(1_048_575)).max(100_000),
    visibilityRange: cellAreaSchema,
  })
  .strict()

const sheetNameSchema = z
  .string()
  .min(1)
  .max(31)
  .regex(/^[^\\/?*[\]:]+$/)
  .refine((name) => !name.startsWith("'") && !name.endsWith("'"))

export const workbookSheetOpSchema = z.union([
  z
    .object({
      kind: z.literal('rename-sheet'),
      sheetId: z.string().min(1),
      newName: sheetNameSchema,
    })
    .strict(),
  z
    .object({
      kind: z.literal('add-sheet'),
      sheetId: z.string().min(1),
      name: sheetNameSchema,
    })
    .strict(),

  z
    .object({
      kind: z.literal('duplicate-sheet'),
      sheetId: z.string().min(1),
      name: sheetNameSchema,
      sourceSheetId: z.string().min(1),
    })
    .strict(),
  z
    .object({
      kind: z.literal('remove-sheet'),
      sheetId: z.string().min(1),
    })
    .strict(),
  z
    .object({
      kind: z.literal('set-sheet-hidden'),
      sheetId: z.string().min(1),
      hidden: z.boolean(),
    })
    .strict(),
  z
    .object({
      kind: z.literal('set-sheet-tab-color'),
      sheetId: z.string().min(1),
      color: z
        .string()
        .regex(/^#[0-9A-F]{6}$/)
        .nullable(),
    })
    .strict(),

  z.object({ kind: z.literal('reorder-sheets') }).strict(),
])

const visualAddPropertiesShape = {
  rotation: z.number().finite().min(-360).max(360).optional(),
  flipH: z.boolean().optional(),
  flipV: z.boolean().optional(),
  frameSize: z
    .object({ width: z.number().int().positive(), height: z.number().int().positive() })
    .strict()
    .optional(),
  altText: z.string().max(2_000).optional(),
  hyperlink: z.string().max(2_048).optional(),
  editAs: z.enum(['twoCell', 'oneCell', 'absolute']).optional(),
}

export const workbookVisualAddSchema = z
  .object({
    sheetId: z.string().min(1),
    anchor: drawingAnchorSchema,
    chart: z
      .object({
        chartType: z.enum([
          'column',
          'bar',
          'line',
          'area',
          'pie',
          'scatter',
          'radar',
          'doughnut',
          'combo',
        ]),
        title: z.string().max(CHART_TEXT_WIRE_MAX),
        series: z
          .array(
            z
              .object({
                name: z.string().max(CHART_TEXT_WIRE_MAX),
                categories: z.array(z.string().max(CHART_CATEGORY_WIRE_MAX)).max(1_000),
                values: z.array(z.number().finite()).max(1_000),
                valuesRef: z.string().max(512).optional(),
                categoriesRef: z.string().max(512).optional(),
                color: hexColorSchema.optional(),

                plot: z.enum(['barChart', 'lineChart']).optional(),

                secondaryAxis: z.boolean().optional(),

                pointColors: z.record(z.string().regex(/^[0-9]{1,3}$/), hexColorSchema).optional(),
                explosionPct: z.number().int().min(0).max(400).optional(),
                pointExplosions: z
                  .record(z.string().regex(/^[0-9]{1,3}$/), z.number().int().min(0).max(400))
                  .optional(),
              })
              .strict(),
          )
          .min(1)
          .max(24),
        legend: z.enum(['none', 'right', 'bottom', 'top', 'left']).optional(),
        dataLabels: z.enum(['none', 'value', 'percent', 'category-percent']).optional(),
        dataLabelPosition: z.enum(['center', 'inside-end', 'outside-end']).optional(),
        dataLabelFormat: z.string().max(64).optional(),
        axisTitles: z
          .object({
            category: z.string().max(CHART_TEXT_WIRE_MAX).optional(),
            value: z.string().max(CHART_TEXT_WIRE_MAX).optional(),
          })
          .strict()
          .optional(),
        grouping: z.enum(['clustered', 'stacked', 'percentStacked', 'standard']).optional(),
        gridlines: z.boolean().optional(),
        valueAxis: z
          .object({
            min: z.number().finite().optional(),
            max: z.number().finite().optional(),
          })
          .strict()
          .optional(),
        gapWidthPct: z.number().int().min(0).max(500).optional(),
        holeSizePct: z.number().int().min(10).max(90).optional(),

        pivotTablePath: z.string().min(1).max(255).optional(),
        altText: visualAddPropertiesShape.altText,
        editAs: visualAddPropertiesShape.editAs,
      })
      .strict()
      .optional(),
    shape: z
      .object({
        shapeType: z.enum(ADDABLE_SHAPE_TYPES),
        fillColor: z
          .string()
          .regex(/^#[0-9a-fA-F]{6}$/)
          .optional(),
        lineColor: shapePaintSchema.optional(),
        text: z.string().max(1_000).optional(),
        isTextBox: z.boolean().optional(),
        ...visualAddPropertiesShape,
      })
      .strict()
      .optional(),
    image: z
      .object({
        mediaType: z.enum(['image/png', 'image/jpeg', 'image/gif']),

        base64: z.string().min(1).max(28_000_000),

        opacity: z.number().min(0).max(1).optional(),
        crop: pictureCropSchema.optional(),
        ...visualAddPropertiesShape,
      })
      .strict()
      .optional(),
  })
  .strict()
  .refine(
    (visual) =>
      [visual.chart, visual.shape, visual.image].filter((kind) => kind !== undefined).length === 1,
    { message: 'A visual addition carries exactly one of chart, shape, or image.' },
  )

export const workbookCellImageAddSchema = z
  .object({
    sheetId: z.string().min(1),
    row: z.number().int().nonnegative().max(1_048_575),
    column: z.number().int().nonnegative().max(16_383),
    mediaType: z.enum(['image/png', 'image/jpeg', 'image/gif']),

    base64: z.string().min(1).max(28_000_000),
  })
  .strict()

export const workbookNoteStateSchema = z
  .object({
    sheetId: z.string().min(1),
    notes: z
      .array(
        z
          .object({
            row: z.number().int().nonnegative().max(1_048_575),
            column: z.number().int().nonnegative().max(16_383),
            author: z.string().max(255),
            text: z.string().max(32_767),
            thread: sheetThreadSchema.nullable().optional(),

            picture: z
              .object({
                mediaType: z.enum(['image/png', 'image/jpeg', 'image/gif']),

                base64: z.string().min(1).max(28_000_000),

                widthPx: z.number().int().positive().max(200_000),
                heightPx: z.number().int().positive().max(200_000),

                name: z.string().max(255).optional(),
              })
              .strict()
              .nullable()
              .optional(),
          })
          .strict(),
      )
      .max(1_000),
  })
  .strict()

export const workbookTableAddSchema = z
  .object({
    sheetId: z.string().min(1),

    area: cellAreaSchema,

    name: z.string().min(1).max(255),

    columnNames: z.array(z.string().max(255)).min(1).max(1_000),

    style: z
      .string()
      .regex(/^TableStyle(?:Light|Medium|Dark)[1-9][0-9]?$/)
      .optional(),
    bandedRows: z.boolean(),

    headerRow: z.boolean().optional(),
    totalsRow: z.boolean().optional(),
    firstColumn: z.boolean().optional(),
    lastColumn: z.boolean().optional(),
    bandedColumns: z.boolean().optional(),
    filterButton: z.boolean().optional(),
  })
  .strict()

export const workbookTableEditSchema = z
  .object({
    sheetId: z.string().min(1),
    tableName: z.string().min(1).max(255),
    name: z.string().min(1).max(255).optional(),

    area: cellAreaSchema.optional(),

    columnNames: z.array(z.string().max(255)).min(1).max(1_000).optional(),
    style: z
      .string()
      .regex(/^TableStyle(?:Light|Medium|Dark)[1-9][0-9]?$/)
      .optional(),
    headerRow: z.boolean().optional(),
    totalsRow: z.boolean().optional(),
    bandedRows: z.boolean().optional(),
    bandedColumns: z.boolean().optional(),
    firstColumn: z.boolean().optional(),
    lastColumn: z.boolean().optional(),
    filterButton: z.boolean().optional(),
    remove: z.literal(true).optional(),
  })
  .strict()

export const workbookPivotAddSchema = z
  .object({

    sheetId: z.string().min(1),
    sourceSheetId: z.string().min(1),

    sourceArea: cellAreaSchema,

    location: cellAreaSchema,
    name: z.string().min(1).max(255),

    fieldNames: z.array(z.string().min(1).max(255)).min(1).max(200),

    rowFieldIndices: z.array(z.number().int().nonnegative()).min(1).max(8),
    columnFieldIndex: z.number().int().nonnegative().optional(),

    pageFieldIndices: z.array(z.number().int().nonnegative()).max(4).optional(),
    pageLevelItems: z
      .array(z.array(z.string().max(255)).max(10_000))
      .max(4)
      .optional(),
    pageItems: z.array(z.number().int().nonnegative().nullable()).max(4).optional(),

    rowItems: z.array(z.string().max(255)).min(1).max(10_000),

    rowLevelItems: z
      .array(z.array(z.string().max(255)).max(10_000))
      .max(8)
      .optional(),

    rowLines: z
      .array(
        z
          .object({
            t: z.enum(['data', 'default']),
            members: z.array(z.number().int().nonnegative()).min(1).max(8),
          })
          .strict(),
      )
      .max(20_000)
      .optional(),
    columnItems: z.array(z.string().max(255)).max(1_000).optional(),

    columnFieldIndices: z.array(z.number().int().nonnegative()).min(1).max(8).optional(),

    colLevelItems: z
      .array(z.array(z.string().max(255)).max(1_000))
      .max(8)
      .optional(),

    colLines: z
      .array(
        z
          .object({
            t: z.enum(['data', 'default']),
            members: z.array(z.number().int().nonnegative()).min(1).max(8),
          })
          .strict(),
      )
      .max(1_000)
      .optional(),

    filters: z
      .array(
        z.discriminatedUnion('kind', [
          z
            .object({
              kind: z.literal('label'),
              field: z.number().int().nonnegative(),
              op: z.enum(['equal', 'contains', 'beginsWith']),
              value: z.string().max(255),
            })
            .strict(),
          z
            .object({
              kind: z.literal('value'),
              field: z.number().int().nonnegative(),

              dataField: z.number().int().nonnegative(),
              op: z.enum(['top', 'greaterThan', 'between']),
              count: z.number().int().min(1).max(10_000).optional(),
              from: z.number().finite().optional(),
              to: z.number().finite().optional(),
            })
            .strict(),
        ]),
      )
      .max(16)
      .optional(),

    rowHiddenItems: z.array(z.array(z.number().int().nonnegative()).max(10_000)).max(8).optional(),
    colHiddenItems: z.array(z.array(z.number().int().nonnegative()).max(1_000)).max(8).optional(),

    groupings: z
      .array(
        z.discriminatedUnion('kind', [
          z
            .object({
              kind: z.literal('date'),
              fieldIndex: z.number().int().nonnegative(),
              dateUnit: z.enum(['year', 'quarter', 'month']),
            })
            .strict(),
          z
            .object({
              kind: z.literal('range'),
              fieldIndex: z.number().int().nonnegative(),
              rangeStep: z.number().positive().finite(),
              rangeStart: z.number().finite().optional(),
            })
            .strict(),
        ]),
      )
      .max(8)
      .optional(),
    values: z
      .array(
        z
          .object({

            fieldIndex: z.number().int().min(-1),
            agg: z.enum(PIVOT_AGGREGATIONS),

            numFmt: z.string().min(1).max(255).optional(),

            showDataAs: z.enum(PIVOT_SHOW_DATA_AS).optional(),

            baseFieldIndex: z.number().int().nonnegative().max(199).optional(),

            baseItemIndex: z.number().int().nonnegative().max(9_999).optional(),

            name: z.string().min(1).max(255).optional(),

            formula: z.string().min(1).max(1_024).optional(),
            calcName: z.string().min(1).max(255).optional(),
          })
          .strict(),
      )
      .min(1)
      .max(8),
  })
  .strict()

export const workbookSaveEditsBeginSchema = z
  .object({
    sessionId: z.string().uuid(),
    transferId: z.string().uuid(),
    total: z.number().int().positive().max(MAX_SAVE_EDITS_TOTAL),
  })
  .strict()

export const workbookSaveEditsChunkSchema = z
  .object({
    sessionId: z.string().uuid(),
    transferId: z.string().uuid(),

    seq: z.number().int().nonnegative(),

    editsJson: z.string().min(2).max(SAVE_EDITS_CHUNK_JSON_MAX),
  })
  .strict()

export const saveEditsChunkArraySchema = z
  .array(workbookCellEditSchema)
  .min(1)
  .max(SAVE_EDITS_CHUNK_MAX)

export const workbookSaveEditsAbortSchema = z
  .object({
    sessionId: z.string().uuid(),
    transferId: z.string().uuid(),
  })
  .strict()

const redactionMarkSchema = z
  .object({
    startRow: z.number().int().nonnegative(),
    endRow: z.number().int().nonnegative(),
    startColumn: z.number().int().nonnegative(),
    endColumn: z.number().int().nonnegative(),
    label: z.string().min(1).max(255),

    previousFill: z
      .string()
      .regex(/^#[0-9A-Fa-f]{6}$/)
      .nullish(),
  })
  .strict()

const MAX_REDACTION_MARKS = 100_000

export const redactionStatesSchema = z
  .array(
    z
      .object({
        sheetName: z.string().min(1).max(255),
        marks: z.array(redactionMarkSchema).max(MAX_REDACTION_MARKS),
      })
      .strict(),
  )
  .max(1_000)

export const externalLinkOpsSchema = z
  .object({
    broken: z.array(z.number().int().positive()).max(64),
    retargets: z
      .array(
        z
          .object({
            index: z.number().int().positive(),
            target: z.string().min(1).max(2_048),
          })
          .strict(),
      )
      .max(64),
  })
  .strict()
export type ExternalLinkOps = z.infer<typeof externalLinkOpsSchema>

export const workbookSaveRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    mode: z.enum(['save', 'save-as']),

    targetPath: z.string().min(1).max(1024).optional(),
    overwrite: z.boolean().optional(),

    restoreWriteBack: z.boolean().optional(),

    quiet: z.boolean().optional(),

    defaultName: z.string().min(1).max(1024).optional(),

    csvSheetId: z.string().min(1).max(512).optional(),
    csvContent: z.string().max(MAX_CSV_EXPORT_CHARS).optional(),
    edits: z.array(workbookCellEditSchema).max(MAX_SAVE_EDITS),

    editsTransferId: z.string().uuid().optional(),
    bulkConstantFills: z.array(workbookBulkConstantFillSchema).max(1_000).optional(),
    structuralOps: z.array(workbookStructuralOpSchema).max(1_000),
    chartEdits: z.array(workbookChartEditSchema).max(100),
    visualEdits: z.array(workbookVisualEditSchema).max(100),
    visualAdditions: z.array(workbookVisualAddSchema).max(50),
    cellImageAdditions: z.array(workbookCellImageAddSchema).max(50).optional(),
    tableAdditions: z.array(workbookTableAddSchema).max(50),
    tableEdits: z.array(workbookTableEditSchema).max(100).optional(),
    pivotAdditions: z.array(workbookPivotAddSchema).max(20),
    sheetOps: z.array(workbookSheetOpSchema).max(100),

    sheetOrder: z.array(z.string().min(1)).max(1_000),
    filterStates: z.array(workbookFilterStateSchema).max(1_000),
    hyperlinkEdits: z.array(workbookHyperlinkEditSchema).max(1_000),
    cfStates: z.array(workbookCfStateSchema).max(1_000),
    dvStates: z.array(workbookDvStateSchema).max(1_000),
    pageSetupStates: z.array(workbookPageSetupStateSchema).max(1_000),
    noteStates: z.array(workbookNoteStateSchema).max(1_000),

    formulaValues: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            row: z.number().int().min(0),
            column: z.number().int().min(0),
            value: z.union([
              z.string().max(10_000),
              z.number(),
              z.boolean(),
              z.null(),
              z.object({ error: z.string().max(32) }).strict(),
            ]),
          })
          .strict(),
      )
      .max(MAX_SAVE_EDITS),

    pivotCacheRefreshPaths: z.array(z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/)).max(100),

    pivotRefreshUpdates: z
      .array(
        z
          .object({
            cachePath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
            sheetId: z.string().min(1),
            newOutputRef: z.string().min(3).max(64),
            relayout: workbookPivotAddSchema.optional(),
          })
          .strict(),
      )
      .max(100),

    sheetProtections: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            protected: z.boolean(),
            allow: sheetProtectionAllowSchema.optional(),
            password: sheetPasswordHashSchema.nullable().optional(),
            verified: z.boolean().optional(),
          })
          .strict(),
      )
      .max(1_000),

    sparklineAdditions: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            type: z.enum(['line', 'column', 'stacked']),
            color: hexColorSchema.optional(),
            cells: z
              .array(
                z
                  .object({
                    cell: z.string().regex(/^[A-Z]{1,3}[1-9][0-9]{0,6}$/),

                    sourceRef: z.string().min(1).max(512),
                  })
                  .strict(),
              )
              .min(1)
              .max(500),
          })
          .strict(),
      )
      .max(50)
      .default([]),

    slicerState: z
      .object({
        slicers: z
          .array(
            z
              .object({
                sheetId: z.string().min(1),

                pivotPath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),

                sourceName: z.string().min(1).max(255),
                caption: z.string().max(255),

                name: z.string().min(1).max(255).optional(),
                partPath: z
                  .string()
                  .regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/)
                  .optional(),
                cachePath: z
                  .string()
                  .regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/)
                  .optional(),
                cacheName: z.string().min(1).max(255).optional(),

                items: z
                  .array(
                    z
                      .object({
                        x: z.number().int().nonnegative(),
                        selected: z.boolean(),
                      })
                      .strict(),
                  )
                  .min(1)
                  .max(100_000),
              })
              .strict(),
          )
          .max(100),

        removals: z
          .array(
            z
              .object({
                partPath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
                cachePath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
              })
              .strict(),
          )
          .max(200),
      })
      .strict()
      .nullable()
      .default(null),

    definedNamesState: z
      .object({
        names: z
          .array(
            z
              .object({
                name: z.string().min(1).max(255),
                formula: z.string().min(1).max(8_192),
                sheetIndex: z.number().int().nonnegative().optional(),
              })
              .strict(),
          )
          .max(2_000),
        preserveNames: z.array(z.string().min(1).max(255)).max(2_000),
      })
      .strict()
      .nullable(),

    themeState: z
      .object({
        colors: z
          .object({
            name: z.string().min(1).max(64),
            values: z.array(hexColorSchema).length(12),
          })
          .strict()
          .optional(),
        fonts: z
          .object({
            name: z.string().min(1).max(64),
            major: z.string().min(1).max(128),
            minor: z.string().min(1).max(128),
          })
          .strict()
          .optional(),
      })
      .strict()
      .nullable()
      .default(null),

    workbookProtectionState: z
      .object({ lockStructure: z.boolean() })
      .strict()
      .nullable()
      .default(null),

    protectedRangeStates: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            ranges: z
              .array(
                z
                  .object({
                    name: z.string().min(1).max(255),
                    sqref: z.string().min(1).max(1_024),
                    password: sheetPasswordHashSchema.optional(),
                  })
                  .strict(),
              )
              .max(1_000),
          })
          .strict(),
      )
      .max(1_000)
      .default([]),

    redactionStates: redactionStatesSchema.nullable().default(null),
    externalLinkOps: externalLinkOpsSchema.nullable().default(null),
  })
  .strict()
  .refine(
    (request) =>

      request.mode === 'save-as' ||
      request.restoreWriteBack === true ||
      request.editsTransferId !== undefined ||
      request.edits.length > 0 ||
      (request.bulkConstantFills?.length ?? 0) > 0 ||
      request.structuralOps.length > 0 ||
      request.chartEdits.length > 0 ||
      request.visualEdits.length > 0 ||
      request.sheetOps.length > 0 ||
      request.filterStates.length > 0 ||
      request.hyperlinkEdits.length > 0 ||
      request.cfStates.length > 0 ||
      request.dvStates.length > 0 ||
      request.pageSetupStates.length > 0 ||
      request.noteStates.length > 0 ||
      request.pivotCacheRefreshPaths.length > 0 ||
      request.pivotRefreshUpdates.length > 0 ||
      request.sheetProtections.length > 0 ||
      request.definedNamesState !== null ||
      request.themeState !== null ||
      request.workbookProtectionState !== null ||
      request.protectedRangeStates.length > 0 ||
      request.visualAdditions.length > 0 ||
      (request.cellImageAdditions?.length ?? 0) > 0 ||
      request.tableAdditions.length > 0 ||
      (request.tableEdits?.length ?? 0) > 0 ||
      request.pivotAdditions.length > 0 ||
      request.sparklineAdditions.length > 0 ||
      request.slicerState !== null ||
      (request.redactionStates?.length ?? 0) > 0 ||
      request.externalLinkOps !== null,
    { message: 'A save needs at least one edit.' },
  )
  .refine((request) => request.sheetOps.length === 0 || request.sheetOrder.length > 0, {
    message: 'Sheet operations need the final sheet order.',
  })

export const workbookSaveResultSchema = z.union([
  z
    .object({
      canceled: z.literal(true),

      csvSaveAsPath: z.string().min(1).optional(),
    })
    .strict(),
  z
    .object({
      canceled: z.literal(false),
      file: workbookFileSchema,
      touchedEntries: z.array(z.string()).max(MAX_SAVE_EDITS),
    })
    .strict(),
])

export const workbookMediaRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    visualId: z.string().min(1),
  })
  .strict()

export const localImageRequestSchema = z
  .object({
    path: z.string().min(1).max(1024),
  })
  .strict()

export const localImageResultSchema = z
  .object({
    mediaType: z.enum(['image/png', 'image/jpeg', 'image/gif']),

    base64: z.string().min(1).max(28_000_000),
  })
  .strict()

export const screenSourcesResultSchema = z
  .object({
    status: z.enum(['ok', 'denied']),
    sources: z.array(
      z
        .object({
          id: z.string().min(1),
          name: z.string(),
          kind: z.enum(['screen', 'window']),

          thumbnail: z.string(),
        })
        .strict(),
    ),
  })
  .strict()

export const screenCaptureRequestSchema = z
  .object({
    id: z.string().min(1).max(256),
  })
  .strict()

export const screenCaptureResultSchema = z
  .object({
    mediaType: z.literal('image/png'),
    base64: z.string().min(1).max(28_000_000),
    width: z.number().int().positive(),
    height: z.number().int().positive(),
  })
  .strict()

export const workbookPivotRequestSchema = z
  .object({
    sessionId: z.string().uuid(),

    path: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
    cachePath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
  })
  .strict()

export const workbookSlicerStateRequestSchema = z.object({ sessionId: z.string().uuid() }).strict()

export const workbookSlicerPartSchema = z
  .object({

    sheetId: z.string().min(1),
    worksheetPath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
    partPath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
    cachePath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
    name: z.string().min(1).max(255),
    cacheName: z.string().min(1).max(255),
    sourceName: z.string().max(255),
    caption: z.string().max(255),
    pivotCacheDefinitionPath: z
      .string()
      .regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/)
      .nullable(),

    selectedItems: z.array(z.number().int().nonnegative()).max(100_000).nullable(),
  })
  .strict()

export const workbookSlicerStateResultSchema = z.array(workbookSlicerPartSchema).max(1_000)
export const workbookQueriesRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
  })
  .strict()

export const workbookQueriesResultSchema = z
  .array(
    z
      .object({
        name: z.string().max(1_000),
        kind: z.enum(['powerQuery', 'web', 'text', 'database', 'other']),
        source: z.string().max(4_000).optional(),
        description: z.string().max(4_000).optional(),
        destination: z
          .object({
            sheet: z.string().max(1_000),
            table: z.string().max(1_000).optional(),
            hasTable: z.boolean(),
            range: z.string().max(100),
            headerRows: z.number().int().min(0),
            totalsRows: z.number().int().min(0),
            rows: z.number().int().min(0),
          })
          .strict()
          .optional(),
      })
      .strict(),
  )
  .max(1_000)

export const workbookRedactionsRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
  })
  .strict()

export const workbookRedactionsResultSchema = z.discriminatedUnion('status', [
  z.object({ status: z.literal('absent') }).strict(),
  z
    .object({
      status: z.literal('ok'),
      states: redactionStatesSchema,

      source: z.enum(['part', 'mirror']),
    })
    .strict(),
  z.object({ status: z.literal('unreadable'), error: z.string().min(1).max(4_000) }).strict(),
])

const pivotLayoutLineSchema = z
  .object({
    t: z.string().max(32),
    members: z.array(z.number().int().nullable()).max(64),
    depth: z.number().int().nonnegative().max(64),
    dataField: z.number().int().nonnegative().max(255),
  })
  .strict()

export const workbookPivotDefinitionSchema = z
  .object({
    outputRef: z.string().min(1).max(64),
    firstDataRow: z.number().int().nonnegative().max(1_048_575),
    firstDataCol: z.number().int().nonnegative().max(16_383),
    fields: z
      .array(
        z
          .object({
            name: z.string().max(255),
            sharedItems: z
              .array(z.union([z.string().max(32_767), z.number(), z.boolean(), z.null()]))
              .max(100_000),

            grouping: z
              .discriminatedUnion('kind', [
                z
                  .object({
                    kind: z.literal('date'),
                    dateUnit: z.enum(['year', 'quarter', 'month']),
                  })
                  .strict(),
                z
                  .object({
                    kind: z.literal('range'),
                    rangeStep: z.number().positive().finite(),
                    rangeStart: z.number().finite().optional(),
                  })
                  .strict(),
              ])
              .optional(),

            formula: z.string().max(2_048).optional(),
          })
          .strict(),
      )
      .max(1_000),
    fieldItems: z
      .array(
        z
          .array(
            z
              .object({
                x: z.number().int().nullable(),
                hidden: z.boolean(),
              })
              .strict(),
          )
          .max(100_000),
      )
      .max(1_000),
    rowFields: z.array(z.number().int()).max(64),
    colFields: z.array(z.number().int()).max(64),
    rowLines: z.array(pivotLayoutLineSchema).max(100_000),
    colLines: z.array(pivotLayoutLineSchema).max(10_000),
    dataFields: z
      .array(
        z
          .object({
            name: z.string().max(255),
            field: z.number().int().nonnegative().max(1_000),
            subtotal: z.string().max(32),

            showDataAs: z.enum(PIVOT_SHOW_DATA_AS).optional(),

            baseField: z.number().int().nonnegative().max(1_000).optional(),
            baseItem: z.number().int().nonnegative().max(100_000).optional(),

            formula: z.string().max(2_048).optional(),
          })
          .strict(),
      )
      .max(256),
    pageFields: z
      .array(
        z
          .object({
            field: z.number().int().nonnegative().max(1_000),
            item: z.number().int().nullable(),
          })
          .strict(),
      )
      .max(256),

    filters: z
      .array(
        z.discriminatedUnion('kind', [
          z
            .object({
              kind: z.literal('label'),
              field: z.number().int().nonnegative().max(1_000),
              op: z.enum(['equal', 'contains', 'beginsWith']),
              value: z.string().max(255),
            })
            .strict(),
          z
            .object({
              kind: z.literal('value'),
              field: z.number().int().nonnegative().max(1_000),
              dataField: z.number().int().nonnegative().max(255),
              op: z.enum(['top', 'greaterThan', 'between']),
              count: z.number().int().min(1).optional(),
              from: z.number().optional(),
              to: z.number().optional(),
            })
            .strict(),
        ]),
      )
      .max(64),
    sourceSheet: z.string().max(255),
    sourceRef: z.string().max(64),
    unsupported: z.array(z.string().max(255)).max(100),
  })
  .strict()

export const workbookMediaResultSchema = z
  .object({
    mediaType: z.string().regex(/^image\//),
    base64: z.string().min(1),
  })
  .strict()

export type WorkbookFile = z.infer<typeof workbookFileSchema>
export type WorkbookCellEdit = z.infer<typeof workbookCellEditSchema>
export type WorkbookBulkConstantFill = z.infer<typeof workbookBulkConstantFillSchema>
export type WorkbookStructuralOp = z.infer<typeof workbookStructuralOpSchema>
export type WorkbookHyperlinkEdit = z.infer<typeof workbookHyperlinkEditSchema>
export type WorkbookCfState = z.infer<typeof workbookCfStateSchema>
export type WorkbookDvState = z.infer<typeof workbookDvStateSchema>
export type WorkbookPageSetupState = z.infer<typeof workbookPageSetupStateSchema>
export type WorkbookNoteState = z.infer<typeof workbookNoteStateSchema>
export type WorkbookSheetOp = z.infer<typeof workbookSheetOpSchema>
export type WorkbookFilterState = z.infer<typeof workbookFilterStateSchema>
export type WorkbookSaveRequest = z.infer<typeof workbookSaveRequestSchema>
export type WorkbookSaveEditsBegin = z.infer<typeof workbookSaveEditsBeginSchema>
export type WorkbookSaveEditsChunk = z.infer<typeof workbookSaveEditsChunkSchema>
export type WorkbookSaveEditsAbort = z.infer<typeof workbookSaveEditsAbortSchema>
export type WorkbookSaveResult = z.infer<typeof workbookSaveResultSchema>
export type WorkbookRangeRequest = z.infer<typeof workbookRangeRequestSchema>
export type WorkbookFormulaCellsRequest = z.infer<typeof workbookFormulaCellsRequestSchema>
export type WorkbookFormulaCellsResult = z.infer<typeof workbookFormulaCellsResultSchema>
export type WorkbookFindCellsRequest = z.infer<typeof workbookFindCellsRequestSchema>
export type WorkbookFindCellsResult = z.infer<typeof workbookFindCellsResultSchema>
export type WorkbookFindCellsMatch = WorkbookFindCellsResult['matches'][number]
export type WorkbookSharedFormulaGroup = z.infer<typeof workbookSharedFormulaGroupSchema>
export type WorkbookRowOutlineResult = z.infer<typeof workbookRowOutlineResultSchema>
export type WorkbookRangeResult = z.infer<typeof workbookRangeResultSchema>

export type WorkbookPagePrintSettings = NonNullable<WorkbookRangeResult['pageSetup']>
export type WorkbookRecalcRequest = z.infer<typeof workbookRecalcRequestSchema>

export const externalLinksRequestSchema = z.object({ sessionId: z.string().uuid() }).strict()
export type ExternalLinksRequest = z.infer<typeof externalLinksRequestSchema>

export const externalLinkRevealRequestSchema = z
  .object({ sessionId: z.string().uuid(), index: z.number().int().positive() })
  .strict()
export type ExternalLinkRevealRequest = z.infer<typeof externalLinkRevealRequestSchema>

export const externalLinkListStatusSchema = z
  .object({
    index: z.number().int().positive(),
    rawTarget: z.string(),
    source: z.string().nullable(),
    sheetNames: z.array(z.string()),
  })
  .strict()
export type ExternalLinkListStatus = z.infer<typeof externalLinkListStatusSchema>

export type ExternalLinkRow = ExternalLinkListStatus & { readonly reachable?: boolean }

export const externalLinkStatusSchema = z
  .object({
    index: z.number().int().positive(),
    rawTarget: z.string(),
    source: z.string().nullable(),
    reachable: z.boolean(),
    sheetNames: z.array(z.string()),
  })
  .strict()
export type ExternalLinkStatus = z.infer<typeof externalLinkStatusSchema>

export const externalLinksResultSchema = z
  .object({ links: z.array(externalLinkListStatusSchema) })
  .strict()
export type ExternalLinksResult = z.infer<typeof externalLinksResultSchema>

export const externalLinkCellKindSchema = z.enum(['number', 'text', 'boolean', 'error'])
export type ExternalLinkCellKind = z.infer<typeof externalLinkCellKindSchema>

export const externalLinkCellSchema = z
  .object({
    sheet: z.string(),
    row: z.number().int().nonnegative(),
    column: z.number().int().nonnegative(),
    formatted: z.string(),
    number: z.number().nullable().optional(),
    kind: externalLinkCellKindSchema.nullish(),
    formula: z.string(),
  })
  .strict()
export type ExternalLinkCell = z.infer<typeof externalLinkCellSchema>

export const externalLinksUpdateResultSchema = z
  .object({
    links: z.array(externalLinkStatusSchema),
    cells: z.array(externalLinkCellSchema),
  })
  .strict()
export type ExternalLinksUpdateResult = z.infer<typeof externalLinksUpdateResultSchema>

export const externalLinkUsageCellSchema = z
  .object({
    sheet: z.string(),
    row: z.number().int().nonnegative(),
    column: z.number().int().nonnegative(),
    value: z.union([
      z.object({ kind: z.literal('number'), value: z.number() }).strict(),
      z.object({ kind: z.literal('text'), value: z.string() }).strict(),
      z.object({ kind: z.literal('bool'), value: z.boolean() }).strict(),
      z.object({ kind: z.literal('error'), value: z.string() }).strict(),
      z.object({ kind: z.literal('missing') }).strict(),
    ]),
  })
  .strict()
export type ExternalLinkUsageCell = z.infer<typeof externalLinkUsageCellSchema>

export const externalLinkUsageSchema = z
  .object({
    index: z.number().int().positive(),
    cells: z.array(externalLinkUsageCellSchema),
  })
  .strict()
export type ExternalLinkUsage = z.infer<typeof externalLinkUsageSchema>

export const externalLinkUsageResultSchema = z
  .object({ links: z.array(externalLinkUsageSchema) })
  .strict()
export type ExternalLinkUsageResult = z.infer<typeof externalLinkUsageResultSchema>

export const workbookTabSchema = z
  .object({
    wcId: z.number().int().positive(),
    name: z.string().min(1),
    path: z.string().min(1),
  })
  .strict()
export type WorkbookTab = z.infer<typeof workbookTabSchema>

export const workbookTabsResultSchema = z.object({ tabs: z.array(workbookTabSchema) }).strict()
export type WorkbookTabsResult = z.infer<typeof workbookTabsResultSchema>

export const pickIdPayloadSchema = z.object({ pickId: z.string().min(1) }).strict()
export type PickIdPayload = z.infer<typeof pickIdPayloadSchema>

export const workbookPickSelectionSchema = z
  .object({
    pickId: z.string().min(1),
    sheetName: z.string().min(1),
    startRow: z.number().int().nonnegative(),
    endRow: z.number().int().nonnegative(),
    startColumn: z.number().int().nonnegative(),
    endColumn: z.number().int().nonnegative(),
    rangeType: z.number().int().optional(),
  })
  .strict()
export type WorkbookPickSelection = z.infer<typeof workbookPickSelectionSchema>
export type WorkbookRecalcResult = z.infer<typeof workbookRecalcResultSchema>
export type WorkbookMediaRequest = z.infer<typeof workbookMediaRequestSchema>
export type WorkbookMediaResult = z.infer<typeof workbookMediaResultSchema>
export type WorkbookPivotRequest = z.infer<typeof workbookPivotRequestSchema>
export type WorkbookPivotDefinition = z.infer<typeof workbookPivotDefinitionSchema>
export type WorkbookSlicerStateRequest = z.infer<typeof workbookSlicerStateRequestSchema>
export type WorkbookSlicerPart = z.infer<typeof workbookSlicerPartSchema>
export type WorkbookSlicerState = z.infer<typeof workbookSlicerStateResultSchema>
export type WorkbookQueriesRequest = z.infer<typeof workbookQueriesRequestSchema>
export type WorkbookQueriesResult = z.infer<typeof workbookQueriesResultSchema>
export type WorkbookRedactionsRequest = z.infer<typeof workbookRedactionsRequestSchema>
export type WorkbookRedactionsResult = z.infer<typeof workbookRedactionsResultSchema>
export type LocalImageRequest = z.infer<typeof localImageRequestSchema>
export type LocalImageResult = z.infer<typeof localImageResultSchema>
export type ScreenSourcesResult = z.infer<typeof screenSourcesResultSchema>
export type ScreenCaptureRequest = z.infer<typeof screenCaptureRequestSchema>
export type ScreenCaptureResult = z.infer<typeof screenCaptureResultSchema>
export type WorkbookVisualObject = z.infer<typeof visualObjectSchema>
export type WorkbookVisualAdd = z.infer<typeof workbookVisualAddSchema>
export type WorkbookCellImageAdd = z.infer<typeof workbookCellImageAddSchema>
export type WorkbookTableAdd = z.infer<typeof workbookTableAddSchema>
export type WorkbookTableEdit = z.infer<typeof workbookTableEditSchema>
export type WorkbookPivotAdd = z.infer<typeof workbookPivotAddSchema>
export type WorkbookCellStyle = z.infer<typeof cellStyleSchema>
export type WorkbookConditionalRule = z.infer<typeof conditionalRuleSchema>

const aiCustomCompatSchema = z
  .object({
    omitTemperature: z.boolean().optional(),
    echoReasoning: z.boolean().optional(),
    vision: z.boolean().optional(),
    useMaxCompletionTokens: z.boolean().optional(),
  })
  .strict()

const aiCustomModelProfileSchema = z
  .object({
    id: z.string().trim().min(1),
    alias: z.string().optional(),
    name: z.string().optional(),
    ...aiCustomCompatSchema.shape,
    maxTokens: z.number().int().positive().optional(),
    contextWindow: z.number().int().positive().optional(),
  })
  .strict()

const aiCustomProfileSchema = z
  .object({
    api: z.enum(['openai-compatible', 'anthropic', 'gemini']).optional(),
    apiKeyEnv: z.string().optional(),
    headers: z.record(z.string(), z.string()).optional(),
    idleTimeoutMs: z.number().int().positive().optional(),
    compat: aiCustomCompatSchema.optional(),
    bodyExtras: z.record(z.string(), z.unknown()).optional(),
    modelProfiles: z.array(aiCustomModelProfileSchema).optional(),
    probedProfiles: z.array(aiCustomModelProfileSchema).optional(),
  })
  .strict()

const aiProviderConfigSchema = z
  .object({
    apiKey: z.string(),
    model: z.string(),
    baseUrl: z.string().optional(),
    cliPath: z.string().optional(),
    deepseekAuth: z.enum(['account', 'api-key']).optional(),
    thinking: z.record(z.string(), z.string()).optional(),
    profile: aiCustomProfileSchema.transform(normalizeCustomProfile).optional(),
  })
  .strict()
  .transform(({ deepseekAuth, ...config }) => deepseekAuth ? { ...config, deepseekAuth } : config)

const aiMediaProviderConfigSchema = z
  .object({
    apiKey: z.string(),
    baseUrl: z.string().optional(),
    imageModel: z.string(),
    analysisModel: z.string(),
    analysisThinking: z.string().optional(),
  })
  .strict()

const aiCustomEndpointSchema = z
  .object({
    id: z.string().min(1),
    name: z.string(),
    baseUrl: z.string(),
    apiKey: z.string(),
    model: z.string(),
    models: z.array(z.string()).optional(),
    thinking: z.record(z.string(), z.string()).optional(),
    ...aiCustomProfileSchema.shape,
  })
  .strict()
  .transform(({ id, name, baseUrl, apiKey, model, models, thinking, ...profile }) => ({
    id,
    name,
    baseUrl,
    apiKey,
    model,
    ...(models !== undefined ? { models } : {}),
    ...(thinking !== undefined ? { thinking } : {}),
    ...normalizeCustomProfile(profile),
  }))

export const aiSettingsInputSchema = z
  .object({
    provider: z.string().min(1),
    providers: z.record(z.string(), aiProviderConfigSchema),
    completion: z.object({
      enabled: z.boolean(),
      provider: z.string().refine(id => AI_PROVIDERS.some(item => item.id === id) || COMPLETION_SERVICES.some(item => item.id === id)).optional(),
      apiKeys: z.object({ sapling: z.string().optional(), 'deepseek-fim': z.string().optional(), codestral: z.string().optional() }).strict().optional(),
      customEndpointId: z.string().max(256).optional(),
      model: z.string(),
      thinking: z.enum(['auto', 'minimal', 'low', 'medium', 'high', 'xhigh', 'max']),
    }).strict().optional(),
    inlineCompletion: z.object({ acceptKey: z.enum(['Tab', 'Alt+Enter']) }).strict().optional(),
    customEndpoints: z.array(aiCustomEndpointSchema).optional(),
    customEndpoint: z.string().optional(),
    media: z
      .object({
        imageProvider: z.string().min(1).optional(),
        analysisProvider: z.string().min(1).optional(),
        reuseAiModelForImage: z.boolean().optional(),
        reuseAiModelForAnalysis: z.boolean().optional(),

        provider: z.string().min(1).optional(),
        providers: z.record(z.string(), aiMediaProviderConfigSchema),
      })
      .strict()
      .optional(),
    search: z
      .object({
        provider: z.string().min(1),
        reuseAiModel: z.boolean().optional(),
        providers: z.record(z.string(), z.object({ apiKey: z.string() }).strict()),
      })
      .strict()
      .optional(),
    modelLimits: z
      .array(
        z
          .object({
            provider: z.string().min(1),
            model: z.string().trim().min(1).max(256),
            customEndpointId: z.string().min(1).max(64).optional(),
            contextWindow: z.number().int().min(1).max(100_000_000).optional(),
            maxOutputTokens: z.number().int().min(1).max(100_000_000).optional(),
            turnMaxOutputTokens: z.number().int().min(1).max(100_000_000).optional(),
          })
          .strict(),
      )
      .max(2048)
      .optional(),

    maxOutputTokens: z.number().int().positive().optional(),
  })
  .strict()

const agentToolResultSchema = z
  .object({
    id: z.string(),
    name: z.string(),
    output: z.string(),
    isError: z.boolean().optional(),
  })
  .strict()

const agentToolCallSchema = z
  .object({
    id: z.string(),
    name: z.string(),
    input: z.record(z.string(), z.unknown()),
    signature: z.string().optional(),
  })
  .strict()

const agentImageSchema = z
  .object({
    base64: z.string().min(1),
    mime: z.string().min(1).max(64),
  })
  .strict()

const agentMessageSchema = z.union([
  z
    .object({
      role: z.literal('user'),
      text: z.string(),
      images: z.array(agentImageSchema).max(20).optional(),
    })
    .strict(),
  z
    .object({
      role: z.literal('assistant'),
      text: z.string(),
      toolCalls: z.array(agentToolCallSchema).optional(),

      reasoning: z.string().optional(),
    })
    .strict(),
  z.object({ role: z.literal('tool'), results: z.array(agentToolResultSchema) }).strict(),
])

const agentToolDefSchema = z
  .object({
    name: z.string(),
    description: z.string(),
    inputSchema: z.record(z.string(), z.unknown()),
  })
  .strict()

const MAX_AI_MESSAGES = 500
const MAX_AI_TOOLS = 50

export const aiChatRequestSchema = z
  .object({
    settings: aiSettingsInputSchema,
    system: z.string(),
    user: z.string(),
  })
  .strict()

export const aiStreamRequestSchema = z
  .object({
    requestId: z.string().min(1),
    sessionId: z.string().uuid().optional(),
    settings: aiSettingsInputSchema,
    system: z.string(),
    messages: z.array(agentMessageSchema).max(MAX_AI_MESSAGES),
    tools: z.array(agentToolDefSchema).max(MAX_AI_TOOLS).optional(),
    maxTokens: z.number().int().positive().optional(),
  })
  .strict()

export type AiSettingsInput = z.infer<typeof aiSettingsInputSchema>
export type AiChatRequestInput = z.infer<typeof aiChatRequestSchema>
export type AiStreamRequestInput = z.infer<typeof aiStreamRequestSchema>

const pdfPageVariantSchema = z
  .object({
    headerTemplate: z.string().min(1).max(MAX_PDF_TEMPLATE_CHARS).optional(),
    footerTemplate: z.string().min(1).max(MAX_PDF_TEMPLATE_CHARS).optional(),
  })
  .strict()

export const workbookExportPdfRequestSchema = z
  .object({
    fileName: z.string().min(1).max(255),
    html: z.string().min(1).max(20_000_000),
    landscape: z.boolean(),
    pageSize: z.union([
      z.enum(['A3', 'A4', 'A5', 'Legal', 'Letter', 'Tabloid']),

      z
        .object({
          width: z.number().positive().max(100),
          height: z.number().positive().max(100),
        })
        .strict(),
    ]),

    margins: z
      .object({
        top: z.number().min(0).max(3),
        bottom: z.number().min(0).max(3),
        left: z.number().min(0).max(3),
        right: z.number().min(0).max(3),
      })
      .strict(),
    scale: z.number().min(0.1).max(2),

    headerTemplate: z.string().min(1).max(MAX_PDF_TEMPLATE_CHARS).optional(),
    footerTemplate: z.string().min(1).max(MAX_PDF_TEMPLATE_CHARS).optional(),

    firstPage: pdfPageVariantSchema.optional(),
    evenPages: pdfPageVariantSchema.optional(),

    outPath: z.string().min(1).max(4096).optional(),

    deviceName: z.string().max(255).optional(),
    copies: z.number().int().min(1).max(999).optional(),
    collate: z.boolean().optional(),
  })
  .strict()

export const printerInfoSchema = z
  .object({
    name: z.string().max(255),
    displayName: z.string().max(255),
  })
  .strict()
export type PrinterInfo = z.infer<typeof printerInfoSchema>

export const workbookExportPdfResultSchema = z.union([
  z.object({ canceled: z.literal(true) }).strict(),
  z.object({ canceled: z.literal(false), path: z.string().min(1) }).strict(),
])

export type WorkbookExportPdfRequest = z.infer<typeof workbookExportPdfRequestSchema>
export type WorkbookExportPdfResult = z.infer<typeof workbookExportPdfResultSchema>

export const workbookPrintResultSchema = z.union([
  z.object({ ok: z.literal(true) }).strict(),
  z.object({ ok: z.literal(false), error: z.string().optional() }).strict(),
])
export type WorkbookPrintResult = z.infer<typeof workbookPrintResultSchema>

export const workbookExportCsvRequestSchema = z
  .object({
    fileName: z.string().min(1).max(255),
    content: z.string().max(MAX_CSV_EXPORT_CHARS),

    hasFormulas: z.boolean(),

    activeSheetName: z.string().max(255).optional(),

    targetPath: z.string().min(1).optional(),
  })
  .strict()

export const workbookExportCsvResultSchema = z.union([
  z
    .object({
      canceled: z.literal(true),

      saveAsXlsxInstead: z.boolean().optional(),
    })
    .strict(),
  z.object({ canceled: z.literal(false), path: z.string().min(1) }).strict(),
])

export type WorkbookExportCsvRequest = z.infer<typeof workbookExportCsvRequestSchema>
export type WorkbookExportCsvResult = z.infer<typeof workbookExportCsvResultSchema>

export const workbookCreateDocumentRequestSchema = z
  .object({
    type: z.enum(['xlsx', 'csv', 'docx', 'pdf', 'md', 'html']),
    title: z.string().min(1).max(MAX_CREATE_DOCUMENT_TITLE_CHARS),
    content: z.string().min(1).max(MAX_CSV_EXPORT_CHARS),

    sheetName: z.string().min(1).max(31).optional(),
  })
  .strict()
  .superRefine((request, ctx) => {
    if (
      request.type !== 'xlsx' &&
      request.type !== 'csv' &&
      request.content.length > MAX_CREATE_DOCUMENT_CONTENT_CHARS
    ) {
      ctx.addIssue({
        code: z.ZodIssueCode.custom,
        path: ['content'],
        message: `content must not exceed ${MAX_CREATE_DOCUMENT_CONTENT_CHARS} characters for docx/pdf/md`,
      })
    }
  })

export const workbookCreateDocumentResultSchema = z
  .object({
    ok: z.boolean(),
    path: z.string().min(1).optional(),
    error: z.string().optional(),
  })
  .strict()

export type WorkbookCreateDocumentRequest = z.infer<typeof workbookCreateDocumentRequestSchema>
export type WorkbookCreateDocumentResult = z.infer<typeof workbookCreateDocumentResultSchema>

export const ATTACHMENT_IMAGE_EXTS = new Set(['png', 'jpg', 'jpeg', 'gif', 'webp'])

export interface AttachmentMeta {

  path: string
  name: string

  ext: string
  sizeBytes: number
}

export interface AttachmentAddResult {
  accepted: AttachmentMeta[]

  rejected: string[]
}

export interface AttachmentReadResult {
  ok: boolean
  error?: string
  name?: string

  totalChars?: number

  text?: string
  offset?: number
}

export interface AttachmentImageResult {
  ok: boolean

  base64?: string
  mime?: string
  error?: string
}

export type UiTheme = 'light' | 'dark' | 'system'

export type DocTheme = 'follow' | 'light' | 'dark'

export interface AutoSaveDefault {
  on: boolean
  updatedAt: number
}

export interface RecoveryPromptPayload {
  title: string
  body: string
  restoreLabel: string
  discardLabel: string

  fileName: string

  savedAtMs: number
}

export interface McpCommandMessage {
  requestId: string
  command: 'apply_ops' | 'read_sheet' | 'save_sheet'
  payload: unknown
}

export interface McpCommandResult {
  requestId: string
  ok: boolean
  result?: unknown
  error?: string
}

export interface DesktopApi {

  openSourcePath(path: string): Promise<void>

  getLanguage(): Promise<'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar'>

  onLanguageChanged(
    handler: (
      lang: 'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar',
    ) => void,
  ): () => void

  getTheme(): Promise<UiTheme>

  onThemeChanged(handler: (theme: UiTheme) => void): () => void

  getDocumentTheme(): Promise<DocTheme>

  onDocumentThemeChanged(handler: (theme: DocTheme) => void): () => void

  getAutoSaveDefault(): Promise<AutoSaveDefault>

  getCsvImportLimit(): Promise<number>
  onAutoSaveDefaultChanged(handler: (value: AutoSaveDefault) => void): () => void

  getAiPanelPrefs(): Promise<AiPanelPrefs>
  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>
  onAiPanelPrefsChanged(handler: (prefs: AiPanelPrefs) => void): () => void

  onChromePressed(handler: () => void): () => void
  selectWorkbook(): Promise<WorkbookFile | { passwordRequired: true; path: string } | null>

  onImportProgress?: (
    listener: (
      progress: { readonly phase: 'read' | 'write'; readonly fraction: number } | null,
    ) => void,
  ) => (() => void) | undefined

  cancelImport?: () => Promise<void>
  openEncryptedWorkbook(path: string, password: string): Promise<WorkbookFile | null>
  updateWorkbookPassword(
    sessionId: string,
    newPassword: string,
  ): Promise<{ sha256: string; fileBytes: number; passwordProtected: true }>

  selectWorkbooksForMerge(): Promise<WorkbookFile[] | null>

  openWorkbooksForMerge(paths: string[]): Promise<WorkbookFile[] | null>

  reopenWorkbook(path: string): Promise<WorkbookFile | null>

  onSidecarCrashed(callback: () => void): () => void
  readWorkbookRange(request: WorkbookRangeRequest): Promise<WorkbookRangeResult>
  readWorkbookFormulas(request: WorkbookFormulaCellsRequest): Promise<WorkbookFormulaCellsResult>
  findWorkbookCells(request: WorkbookFindCellsRequest): Promise<WorkbookFindCellsResult>

  listWorkbookConnections(request: WorkbookConnectionsRequest): Promise<WorkbookConnectionsResult>

  refreshWorkbookConnection(request: WorkbookRefreshRequest): Promise<WorkbookRefreshResult>
  readWorkbookRowOutline(request: WorkbookFormulaCellsRequest): Promise<WorkbookRowOutlineResult>
  recalcWorkbook(request: WorkbookRecalcRequest): Promise<WorkbookRecalcResult>
  listExternalLinks(request: ExternalLinksRequest): Promise<ExternalLinksResult>
  updateExternalLinks(request: ExternalLinksRequest): Promise<ExternalLinksUpdateResult>

  readExternalLinkUsage(request: ExternalLinksRequest): Promise<ExternalLinkUsageResult>

  selectExternalLinkSource(): Promise<string | null>

  listWorkbookTabs(): Promise<{ tabs: WorkbookTab[] }>

  armWorkbookPick(wcId: number): Promise<{ pickId: string }>
  sendWorkbookPickSelection(selection: WorkbookPickSelection): Promise<void>
  cancelWorkbookPick(pickId: string): Promise<void>
  onWorkbookPickArmed(listener: (payload: { pickId: string }) => void): () => void
  onWorkbookPickSelected(listener: (selection: WorkbookPickSelection) => void): () => void
  onWorkbookPickCancelled(listener: (payload: { pickId: string }) => void): () => void
  revealLinkSource(request: ExternalLinkRevealRequest): void
  readWorkbookMedia(request: WorkbookMediaRequest): Promise<WorkbookMediaResult>
  readPivotDefinition(request: WorkbookPivotRequest): Promise<WorkbookPivotDefinition>

  readSlicerState(request: WorkbookSlicerStateRequest): Promise<WorkbookSlicerState>

  readWorkbookRedactions(request: WorkbookRedactionsRequest): Promise<WorkbookRedactionsResult>

  readWorkbookQueries(request: WorkbookQueriesRequest): Promise<WorkbookQueriesResult>
  readLocalImage(request: LocalImageRequest): Promise<LocalImageResult>
  captureScreenSources(): Promise<ScreenSourcesResult>

  captureScreenSource(request: ScreenCaptureRequest): Promise<ScreenCaptureResult | null>
  saveWorkbookEdits(request: WorkbookSaveRequest): Promise<WorkbookSaveResult>

  beginSaveEditsTransfer(request: WorkbookSaveEditsBegin): Promise<void>
  sendSaveEditsChunk(request: WorkbookSaveEditsChunk): Promise<void>

  abortSaveEditsTransfer(request: WorkbookSaveEditsAbort): Promise<void>

  writeWorkbookRecovery(request: WorkbookSaveRequest): Promise<{ ok: boolean }>

  autoRenameWorkbook(
    sessionId: string,
    baseName: string,
  ): Promise<{ renamed: boolean; name?: string }>
  renderAgentPdf(request: WorkbookExportPdfRequest): Promise<Uint8Array>
  exportPdf(request: WorkbookExportPdfRequest): Promise<WorkbookExportPdfResult>
  printWorkbook(request: WorkbookExportPdfRequest): Promise<WorkbookPrintResult>
  listPrinters(): Promise<PrinterInfo[]>
  exportCsv(request: WorkbookExportCsvRequest): Promise<WorkbookExportCsvResult>

  confirmCsvSave(): Promise<'csv' | 'xlsx' | 'cancel'>

  createDocument(request: WorkbookCreateDocumentRequest): Promise<WorkbookCreateDocumentResult>
  closeWorkbook(sessionId: string): Promise<void>
  openExternal(url: string): Promise<void>

  onMenuAction(callback: (action: MenuAction) => void): () => void

  onWorkbookRenamed(callback: (newName: string) => void): () => void

  notifyPendingEdits(count: number): void

  onCloseSaveRequest(callback: () => void): () => void
  reportCloseSaveResult(ok: boolean): void

  onRecoveryPrompt(callback: (prompt: RecoveryPromptPayload) => void): () => void
  replyRecoveryPrompt(restore: boolean): void

  consumeNewBlankWorkbook(): Promise<boolean>

  onMcpCommand(callback: (message: McpCommandMessage) => void): () => void
  reportMcpResult(result: McpCommandResult): void
  signalMcpReady(): void

  hasQueuedWorkbook(): Promise<boolean>

  consumeHeadlessExport(): Promise<string | null>

  headlessExportDone(result: { ok: boolean; error?: string }): void

  getUserDisplayName(): Promise<string>
  onUserDisplayNameChanged(handler: (name: string) => void): () => void
  getAiSettings(): Promise<AiSettings>
  setAiSettings(settings: AiSettings): Promise<void>

  onAiSettingsChanged(handler: () => void): () => void

  openAiModelSettings(): Promise<void>

  openSkillsSettings(): Promise<void>

  skillsList(): Promise<UserSkillEntry[]>

  skillText(name: string): Promise<string>
  aiChat(request: AiChatRequest): Promise<AiChatResponse>

  aiStream(request: AiStreamRequest): Promise<void>
  aiStreamCancel(requestId: string): Promise<void>

  webSearch(query: string, maxResults?: number): Promise<WebSearchResult>

  imageSearch(query: string, maxResults?: number): Promise<ImageSearchResponse>

  generateImage(op: { prompt: string; aspectRatio?: string }): Promise<GenerateImageResult>

  fetchImage(url: string): Promise<{ base64: string; mime: string } | null>
  onAiStream(handler: (chunk: AiStreamChunk) => void): () => void

  pickAttachments(): Promise<AttachmentAddResult | null>

  addAttachmentPaths(paths: string[]): Promise<AttachmentAddResult>

  addPastedImage(data: ArrayBuffer, ext: string): Promise<AttachmentAddResult>

  readAttachment(path: string, offset: number, maxChars: number): Promise<AttachmentReadResult>

  readAttachmentImage(path: string): Promise<AttachmentImageResult>

  getPathForFile(file: File): string
}

export type MenuAction =
  'open' | 'save' | 'save-as' | 'print' | 'export-pdf' | 'export-csv' | 'undo' | 'redo'

export interface WebSearchResult {
  results: Array<{ title: string; url: string; snippet: string }>
  answer?: string
  method: string

  error?: string
}

export interface ImageSearchResponse {
  images: Array<{
    title: string
    imageUrl: string
    sourceUrl: string
    source: string
    width?: number
    height?: number
  }>
  method: string

  error?: string
}

export interface GenerateImageResult {
  url?: string
  error?: string
}

export const workbookConnectionSchema = z
  .object({
    id: z.string(),
    name: z.string(),

    kind: z.literal('web'),

    source: z.string(),

    sheetName: z.string(),

    range: z.string(),

    headerRows: z.number().int().min(0),

    totalsRows: z.number().int().min(0),

    hasTable: z.boolean(),
  })
  .strict()

export const workbookConnectionsRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
  })
  .strict()

export const workbookConnectionsResultSchema = z
  .object({
    connections: z.array(workbookConnectionSchema),
  })
  .strict()

export const workbookRefreshRequestSchema = z
  .object({
    sessionId: z.string().uuid(),

    connectionId: z.string().min(1).max(200),
  })
  .strict()

export const workbookRefreshResultSchema = z
  .object({
    headers: z.array(z.string()),
    rows: z.array(z.array(z.string())),
  })
  .strict()

export type WorkbookConnection = z.infer<typeof workbookConnectionSchema>
export type WorkbookConnectionsRequest = z.infer<typeof workbookConnectionsRequestSchema>
export type WorkbookConnectionsResult = z.infer<typeof workbookConnectionsResultSchema>
export type WorkbookRefreshRequest = z.infer<typeof workbookRefreshRequestSchema>
export type WorkbookRefreshResult = z.infer<typeof workbookRefreshResultSchema>

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}
