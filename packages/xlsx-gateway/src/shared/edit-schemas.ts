import { z } from 'zod'

import { PATTERN_TYPES } from '../domain/style-color'

export const richRunSchema = z
  .object({
    text: z.string(),
    bold: z.boolean(),
    italic: z.boolean(),
    underline: z.boolean(),
    strikethrough: z.boolean(),
    color: z.string().optional(),
    size: z.number().positive().optional(),
    family: z.string().optional(),
    vertAlign: z.enum(['subscript', 'superscript']).optional(),
  })
  .strict()

export const drawingAnchorSchema = z
  .object({
    fromRow: z.number().int().nonnegative(),
    fromColumn: z.number().int().nonnegative(),
    fromRowOffset: z.number().int(),
    fromColumnOffset: z.number().int(),
    toRow: z.number().int().nonnegative(),
    toColumn: z.number().int().nonnegative(),
    toRowOffset: z.number().int(),
    toColumnOffset: z.number().int(),

    explicitTo: z.boolean().optional(),
  })
  .strict()

export const MAX_PATCH_ENTRY_BYTES = 500 * 1024 * 1024

export const hexColorSchema = z.string().regex(/^#[0-9A-Fa-f]{6}$/)

export const themeColorSchema = z
  .object({
    theme: z.number().int().min(0).max(11),
    tint: z.number().min(-1).max(1).optional(),
  })
  .strict()
export const styleColorSchema = z.union([hexColorSchema, themeColorSchema])

export const patternFillSchema = z
  .object({
    pattern: z.enum(PATTERN_TYPES),
    fg: styleColorSchema,
    bg: styleColorSchema.optional(),
  })
  .strict()
export const gradientFillSchema = z
  .object({
    gradient: z
      .object({
        type: z.enum(['linear', 'path']).optional(),
        angle: z.number().min(0).max(360).optional(),
        left: z.number().min(0).max(1).optional(),
        right: z.number().min(0).max(1).optional(),
        top: z.number().min(0).max(1).optional(),
        bottom: z.number().min(0).max(1).optional(),
        stops: z
          .array(z.object({ position: z.number().min(0).max(1), color: styleColorSchema }).strict())
          .min(2)
          .max(10),
      })
      .strict(),
  })
  .strict()
export const fillSpecSchema = z.union([patternFillSchema, gradientFillSchema])

export const editableBorderStyleSchema = z.enum([
  'thin',
  'medium',
  'thick',
  'dashed',
  'dotted',
  'double',
  'hair',
  'dashDot',
  'dashDotDot',
  'mediumDashed',
  'mediumDashDot',
  'mediumDashDotDot',
  'slantDashDot',
])

export const styleEditBorderSchema = z.union([
  z
    .object({
      style: editableBorderStyleSchema,
      color: styleColorSchema.optional(),
    })
    .strict(),
  z.null(),
])

export const workbookStyleEditSchema = z
  .object({
    bold: z.boolean().optional(),
    italic: z.boolean().optional(),
    underline: z.boolean().optional(),
    underlineStyle: z.enum(['single', 'double']).optional(),
    strikethrough: z.boolean().optional(),

    vertAlign: z.union([z.enum(['superscript', 'subscript']), z.null()]).optional(),
    fontFamily: z.string().min(1).max(128).optional(),
    fontSize: z.number().positive().max(409).optional(),

    fontColor: z.union([styleColorSchema, z.null()]).optional(),

    fillColor: z.union([styleColorSchema, z.null()]).optional(),

    fill: z.union([fillSpecSchema, z.null()]).optional(),
    horizontalAlignment: z.enum(['left', 'center', 'right', 'justify', 'distributed']).optional(),
    verticalAlignment: z.enum(['top', 'center', 'bottom']).optional(),
    wrapText: z.boolean().optional(),

    textRotation: z.union([z.number().int().min(0).max(180), z.literal(255)]).optional(),

    indent: z.number().int().min(0).max(250).optional(),

    protectionLocked: z.boolean().optional(),
    protectionHidden: z.boolean().optional(),
    numberFormat: z.string().min(1).max(255).optional(),
    borderTop: styleEditBorderSchema.optional(),
    borderBottom: styleEditBorderSchema.optional(),
    borderLeft: styleEditBorderSchema.optional(),
    borderRight: styleEditBorderSchema.optional(),
  })
  .strict()

export const CHART_TEXT_WIRE_MAX = 255

export const CHART_CATEGORY_WIRE_MAX = 1_024

export const workbookChartEditSchema = z
  .object({

    chartPath: z.string().regex(/^xl\/charts\/[A-Za-z0-9._-]+\.xml$/),
    title: z.string().max(CHART_TEXT_WIRE_MAX).optional(),
    chartType: z.enum(['column', 'bar', 'line', 'area', 'pie', 'doughnut']).optional(),
    seriesColors: z.record(z.string().regex(/^[0-9]{1,3}$/), hexColorSchema).optional(),

    legend: z.enum(['none', 'right', 'bottom', 'top', 'left']).optional(),

    dataLabels: z.enum(['none', 'value', 'percent', 'category-percent']).optional(),

    dataLabelPosition: z.enum(['center', 'inside-end', 'outside-end']).optional(),
    dataLabelFormat: z.string().max(64).optional(),

    axisTitles: z
      .object({
        category: z.string().max(CHART_TEXT_WIRE_MAX).nullable().optional(),
        value: z.string().max(CHART_TEXT_WIRE_MAX).nullable().optional(),
      })
      .strict()
      .optional(),

    pointColors: z
      .record(
        z.string().regex(/^[0-9]{1,3}$/),
        z.record(z.string().regex(/^[0-9]{1,3}$/), hexColorSchema),
      )
      .optional(),

    grouping: z.enum(['clustered', 'stacked', 'percentStacked']).optional(),

    gridlines: z.boolean().optional(),

    valueAxis: z
      .object({
        min: z.number().finite().nullable().optional(),
        max: z.number().finite().nullable().optional(),
      })
      .strict()
      .refine((axis) => axis.min !== undefined || axis.max !== undefined, {
        message: 'A value-axis edit needs min or max.',
      })
      .optional(),

    gapWidthPct: z.number().int().min(0).max(500).optional(),

    holeSizePct: z.number().int().min(10).max(90).optional(),

    explosionPct: z.number().int().min(0).max(400).optional(),

    pointExplosions: z
      .record(z.string().regex(/^[0-9]{1,3}$/), z.number().int().min(0).max(400))
      .optional(),

    seriesSet: z
      .array(
        z
          .object({
            name: z.string().max(CHART_TEXT_WIRE_MAX),
            values: z.array(z.number().finite()).max(1_000),
            valuesRef: z.string().max(512).optional(),
            categories: z.array(z.string().max(CHART_CATEGORY_WIRE_MAX)).max(1_000).optional(),
            categoriesRef: z.string().max(512).optional(),
            color: hexColorSchema.optional(),

            plot: z.enum(['barChart', 'lineChart']).optional(),

            secondaryAxis: z.boolean().optional(),
          })
          .strict(),
      )
      .min(1)
      .max(24)
      .optional(),

    series: z
      .array(
        z
          .object({
            index: z.number().int().min(0).max(255),
            name: z.string().max(CHART_TEXT_WIRE_MAX).optional(),
            valuesRef: z.string().max(512).optional(),
            values: z.array(z.number().finite()).max(1_000).optional(),
            categoriesRef: z.string().max(512).optional(),
            categories: z.array(z.string().max(CHART_CATEGORY_WIRE_MAX)).max(1_000).optional(),
          })
          .strict()
          .refine(
            (entry) =>
              entry.name !== undefined ||
              entry.values !== undefined ||
              entry.categories !== undefined,
            { message: 'A series edit needs a name or data.' },
          ),
      )
      .max(24)
      .optional(),
  })
  .strict()
  .refine(
    (edit) =>
      edit.title !== undefined ||
      edit.chartType !== undefined ||
      (edit.seriesColors && Object.keys(edit.seriesColors).length > 0) ||
      (edit.pointColors && Object.keys(edit.pointColors).length > 0) ||
      edit.legend !== undefined ||
      edit.axisTitles !== undefined ||
      edit.dataLabels !== undefined ||
      edit.dataLabelPosition !== undefined ||
      edit.dataLabelFormat !== undefined ||
      edit.grouping !== undefined ||
      edit.gridlines !== undefined ||
      edit.valueAxis !== undefined ||
      edit.gapWidthPct !== undefined ||
      edit.holeSizePct !== undefined ||
      edit.explosionPct !== undefined ||
      (edit.pointExplosions && Object.keys(edit.pointExplosions).length > 0) ||
      (edit.seriesSet && edit.seriesSet.length > 0) ||
      (edit.series && edit.series.length > 0),
    { message: 'A chart edit needs at least one property.' },
  )

export const shapePaintSchema = z.union([hexColorSchema, z.literal('none')])

export const workbookVisualEditSchema = z
  .object({
    drawingPath: z.string().regex(/^xl\/drawings\/[A-Za-z0-9._/-]+\.xml$/),
    drawingIndex: z.number().int().nonnegative().max(10_000),
    remove: z.literal(true).optional(),
    anchor: drawingAnchorSchema.optional(),

    frameSize: z
      .object({
        width: z.number().int().positive(),
        height: z.number().int().positive(),
      })
      .strict()
      .optional(),

    fillColor: shapePaintSchema.optional(),
    lineColor: shapePaintSchema.optional(),

    zIndex: z.number().int().nonnegative().max(10_000).optional(),

    rotation: z.number().finite().min(-360).max(360).optional(),
    flipH: z.boolean().optional(),
    flipV: z.boolean().optional(),

    altText: z.string().max(2_000).optional(),
    editAs: z.enum(['twoCell', 'oneCell', 'absolute']).optional(),

    hyperlink: z.string().max(2_048).optional(),
  })
  .strict()
  .refine(
    (edit) =>
      edit.remove === true ||
      edit.anchor !== undefined ||
      edit.fillColor !== undefined ||
      edit.lineColor !== undefined ||
      edit.zIndex !== undefined ||
      edit.rotation !== undefined ||
      edit.flipH !== undefined ||
      edit.flipV !== undefined ||
      edit.altText !== undefined ||
      edit.editAs !== undefined ||
      edit.hyperlink !== undefined,
    { message: 'A visual edit needs a removal or at least one property.' },
  )

export type WorkbookStyleEdit = z.infer<typeof workbookStyleEditSchema>
export type WorkbookChartEdit = z.infer<typeof workbookChartEditSchema>
export type WorkbookVisualEdit = z.infer<typeof workbookVisualEditSchema>
export type WorkbookRichRun = z.infer<typeof richRunSchema>
