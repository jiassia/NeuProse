import { AgentWorkspaceAuthorityError } from '@neuprose/electron-utils/agent-workspace-wire'
import { isMetafileMime, metafileToDataUrl } from '@neuprose/docx-engine/metafile'
import type { PrinterInfo, WorkbookExportPdfRequest } from '../shared/desktop-api'
import type { FWorksheet } from '@univerjs/sheets/facade'
import type { WorkbookOperation } from '@neuprose/xlsx-gateway/domain/workbook-dsl'
import type { ApplyOutcome } from '@neuprose/xlsx-gateway/domain/workbook.types'

import { columnLabel } from '@neuprose/xlsx-gateway/domain/cell-address'
import {
  isSheetRemoved,
  journalSize,
  recordPageSetup,
  recordThemeColors,
  recordThemeFonts,
  type PageSetupJournalState,
} from './edit-journal'
import type { HeaderFooterResult } from './HeaderFooterDialog'
import { t } from './i18n/locale'
import { effectivePageBreaks } from './page-break-preview'
import { COLOR_SCHEMES, FONT_SCHEMES, rethemeStyles, THEME_PRESETS } from './themes'
import { settleFormulas } from './formula-settle'
import { startFullLoad } from './full-load'
import { fitsFullLoad, workbookCellCounts } from './load-budget'
import { ensureSheetFileState, loadVisibleRange } from './univer-sync'
import {
  layoutSheetPrint,
  PrintError,
  printRequest,
  type HeaderFooterPictureImage,
  type PrintWorksheet,
  type SheetPrintDocument,
} from './print-html'
import {
  clampTitleRows,
  resolveEffectivePageSetup,
  type EffectivePageSetup,
  type HeaderFooterPictureSlot,
} from './print-settings'
import { settleVisualNodes, snapshotPrintVisuals } from './print-visuals'
import { installedVisualFrames, type InstalledVisualFrame } from './WorkbookVisuals'
import type { LazyWorkbookState, UniverRuntime } from './univer-state'

const PAPER_NAMES: Record<string, string> = {
  1: 'Letter',
  3: 'Tabloid',
  5: 'Legal',
  7: 'Executive',
  8: 'A3',
  9: 'A4',
  11: 'A5',
}

export interface PageLayoutContext {
  univerRef: { readonly current: UniverRuntime | null }

  lazyWorkbookRef: { current: LazyWorkbookState | null }
  setMessage: (message: string) => void
  setPendingEdits: (count: number) => void

  refreshPageBreakPreview?: () => void

  requestVisualInstall?: () => void

  runOps: (
    ops: readonly WorkbookOperation[],
    successMessage?: string | null,
  ) => Promise<ApplyOutcome>
}

const PAGE_SETUP_OP_FIELDS = new Set([
  'orientation',
  'paperSize',
  'scale',
  'fitToWidth',
  'fitToHeight',
  'fitToPage',
  'margins',
  'printGridlines',
  'printHeadings',
  'printArea',
])

export function handlePageLayoutCommand(ctx: PageLayoutContext, rest: string): void {
  const runtime = ctx.univerRef.current
  const state = ctx.lazyWorkbookRef.current
  if (!runtime) return
  if (!state) {
    ctx.setMessage(t('appPageSetupNeedsFile'))
    return
  }
  const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
  const sheetId = worksheet?.getSheetId()
  if (!sheetId || isSheetRemoved(state.editJournal, sheetId)) return
  const recordDirect = (patch: PageSetupJournalState, note: string): void => {
    recordPageSetup(state.editJournal, sheetId, patch)
    ctx.setPendingEdits(journalSize(state.editJournal))
    ctx.setMessage(t('appPageSetupRecorded', { note }))
    ctx.refreshPageBreakPreview?.()
  }

  const record = (patch: PageSetupJournalState, note: string): void => {
    if (!Object.keys(patch).every((key) => PAGE_SETUP_OP_FIELDS.has(key))) {
      recordDirect(patch, note)
      return
    }
    const op: WorkbookOperation = {
      op: 'set_page_setup',
      sheetId,
      ...(patch.orientation !== undefined ? { orientation: patch.orientation } : {}),
      ...(patch.paperSize !== undefined ? { paperSize: patch.paperSize } : {}),
      ...(patch.scale !== undefined ? { scale: patch.scale } : {}),
      ...(patch.fitToWidth !== undefined ? { fitToWidth: patch.fitToWidth } : {}),
      ...(patch.fitToHeight !== undefined ? { fitToHeight: patch.fitToHeight } : {}),
      ...(patch.margins !== undefined ? { margins: patch.margins } : {}),
      ...(patch.printGridlines !== undefined ? { printGridlines: patch.printGridlines } : {}),
      ...(patch.printHeadings !== undefined ? { printHeadings: patch.printHeadings } : {}),
      ...(patch.printArea !== undefined ? { printArea: patch.printArea } : {}),
    }
    void ctx
      .runOps([op], t('appPageSetupRecorded', { note }))
      .then((outcome) => outcome.ok && ctx.refreshPageBreakPreview?.())
  }
  const separator = rest.indexOf(':')
  const key = separator === -1 ? rest : rest.slice(0, separator)
  const value = separator === -1 ? '' : rest.slice(separator + 1)
  const prior = state.editJournal.pageSetup.get(sheetId) ?? {}
  switch (key) {
    case 'orientation':
      if (value !== 'portrait' && value !== 'landscape') return
      record(
        { orientation: value },
        value === 'portrait' ? t('appOrientationPortrait') : t('appOrientationLandscape'),
      )
      return
    case 'margins':
      if (value !== 'normal' && value !== 'wide' && value !== 'narrow') return
      record(
        { margins: value },
        t(
          value === 'normal'
            ? 'appMarginsNormal'
            : value === 'wide'
              ? 'appMarginsWide'
              : 'appMarginsNarrow',
        ),
      )
      return
    case 'paper': {
      const code = Number(value)
      if (!Number.isInteger(code) || code < 1 || code > 118) return
      record({ paperSize: code }, t('appPaperSizeNote', { name: PAPER_NAMES[value] ?? value }))
      return
    }
    case 'scale': {
      const scale = Number(value)
      if (!Number.isInteger(scale) || scale < 10 || scale > 400) return
      record({ scale, fitToPage: false }, t('appPrintScaleNote', { scale }))
      return
    }
    case 'fit-width':
    case 'fit-height': {
      const pages = Number(value)
      if (!Number.isInteger(pages) || pages < 0 || pages > 1_000) return

      const fitToWidth = key === 'fit-width' ? pages : (prior.fitToWidth ?? 0)
      const fitToHeight = key === 'fit-height' ? pages : (prior.fitToHeight ?? 0)
      const fitValue = pages === 0 ? t('appFitAutomatic') : t('appFitPages', { count: pages })
      record(
        { fitToWidth, fitToHeight, fitToPage: fitToWidth > 0 || fitToHeight > 0 },
        key === 'fit-width'
          ? t('appFitWidthNote', { value: fitValue })
          : t('appFitHeightNote', { value: fitValue }),
      )
      return
    }
    case 'fit': {
      const [width, height] = value.split(',').map(Number)
      if (!Number.isInteger(width) || !Number.isInteger(height)) return
      if (width === undefined || height === undefined || width < 0 || height < 0) return
      record(
        { fitToWidth: width, fitToHeight: height, fitToPage: width > 0 || height > 0 },
        t('appFitWidthNote', {
          value: width === 0 ? t('appFitAutomatic') : t('appFitPages', { count: width }),
        }),
      )
      return
    }
    case 'print-gridlines':
      record(
        { printGridlines: value === '1' },
        value === '1' ? t('appGridlinesWillPrint') : t('appGridlinesWontPrint'),
      )
      return
    case 'print-headings':
      record(
        { printHeadings: value === '1' },
        value === '1' ? t('appHeadingsWillPrint') : t('appHeadingsWontPrint'),
      )
      return
    case 'print-area': {
      if (value === 'clear') {
        record({ printArea: null }, t('appPrintAreaCleared'))
        return
      }
      const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!range) {
        ctx.setMessage(t('appSelectPrintRange'))
        return
      }
      const startColumn = range.getColumn()
      const startRow = range.getRow()
      const area =
        `${columnLabel(startColumn)}${startRow + 1}` +
        `:${columnLabel(startColumn + range.getWidth() - 1)}${startRow + range.getHeight()}`
      record({ printArea: area }, t('appPrintAreaNote', { area }))
      return
    }
    case 'theme':
    case 'theme-colors':
    case 'theme-fonts': {
      if (!state.file.themeColors || (key === 'theme-fonts' && !state.file.themeFonts)) {
        ctx.setMessage(t('appThemeNeedsThemePart'))
        return
      }
      const colors =
        key === 'theme-fonts' ? undefined : COLOR_SCHEMES.find((entry) => entry.id === value)

      const fonts =
        key === 'theme-colors' || !state.file.themeFonts
          ? undefined
          : key === 'theme'
            ? THEME_PRESETS.find((entry) => entry.id === value)?.fonts
            : FONT_SCHEMES.find((entry) => entry.id === value)
      if (colors === undefined && fonts === undefined) return
      if (colors !== undefined) {
        recordThemeColors(state.editJournal, colors.name, colors.values)
        state.file.themeColors = [...colors.values]
      }
      if (fonts !== undefined) {
        recordThemeFonts(state.editJournal, fonts.name, fonts.major, fonts.minor)
        state.file.themeFonts = { major: fonts.major, minor: fonts.minor }
      }

      state.file.styles = rethemeStyles(
        state.file.styles,
        state.file.themeColors,
        state.file.themeFonts ?? null,
      )
      for (const loadedSheetId of [...state.loadedRanges.keys()]) {
        state.loadedRanges.delete(loadedSheetId)
        state.appliedRowKeys.delete(loadedSheetId)
      }
      ctx.setPendingEdits(journalSize(state.editJournal))
      const active = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
      if (active) {

        void loadVisibleRange(runtime, ctx.lazyWorkbookRef, active, () => undefined)
      }
      ctx.setMessage(t('appThemeApplied', { name: (colors ?? fonts)?.name ?? value }))
      return
    }
    case 'breaks': {
      if (value !== 'insert' && value !== 'remove' && value !== 'reset') return
      const current = effectivePageBreaks(state, sheetId)
      if (current === null) {
        ctx.setMessage(t('appBreaksNeedIndexed'))
        return
      }
      if (value === 'reset') {
        record({ rowBreaks: [], colBreaks: [] }, t('appBreaksReset'))
        return
      }
      const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!range || !worksheet) {
        ctx.setMessage(t('appBreaksNeedCell'))
        return
      }
      const row = range.getRow()
      const column = range.getColumn()

      const fullRow = range.getWidth() >= worksheet.getMaxColumns()
      const fullColumn = range.getHeight() >= worksheet.getMaxRows()
      const wantRow = !fullColumn && row > 0
      const wantColumn = !fullRow && column > 0
      if (value === 'insert') {
        if (!wantRow && !wantColumn) {
          ctx.setMessage(t('appBreaksNeedCell'))
          return
        }
        const rowBreaks = wantRow
          ? [...new Set([...current.rowBreaks, row])].sort((a, b) => a - b)
          : current.rowBreaks
        const colBreaks = wantColumn
          ? [...new Set([...current.colBreaks, column])].sort((a, b) => a - b)
          : current.colBreaks
        record({ rowBreaks, colBreaks }, t('appBreakInserted'))
        return
      }
      const rowBreaks = current.rowBreaks.filter((id) => !(wantRow && id === row))
      const colBreaks = current.colBreaks.filter((id) => !(wantColumn && id === column))
      if (
        rowBreaks.length === current.rowBreaks.length &&
        colBreaks.length === current.colBreaks.length
      ) {
        ctx.setMessage(t('appBreakNoneHere'))
        return
      }
      record({ rowBreaks, colBreaks }, t('appBreakRemoved'))
      return
    }
    case 'print-titles': {
      if (value === 'clear') {
        record({ printTitles: null }, t('appPrintTitlesCleared'))
        return
      }
      if (value === 'first-row') {
        record({ printTitles: '1:1' }, t('appRow1Repeats'))
        return
      }
      const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!range) {
        ctx.setMessage(t('appSelectRepeatRows'))
        return
      }
      const start = range.getRow() + 1

      const rows = clampTitleRows(start, range.getRow() + range.getHeight())
      record({ printTitles: rows }, t('appRowsRepeat', { rows }))
      return
    }
    default:
      return
  }
}

export function handleApplyHeaderFooter(
  ctx: PageLayoutContext,
  result: HeaderFooterResult,
): string | null {
  const state = ctx.lazyWorkbookRef.current
  if (!state) return t('appHfNeedsFile')
  const sheetId = ctx.univerRef.current?.univerAPI
    .getActiveWorkbook()
    ?.getActiveSheet()
    ?.getSheetId()
  if (!sheetId || isSheetRemoved(state.editJournal, sheetId)) {
    return t('appActiveSheetUnavailable')
  }
  recordPageSetup(state.editJournal, sheetId, { header: result.header, footer: result.footer })
  ctx.setPendingEdits(journalSize(state.editJournal))
  ctx.setMessage(t('appHfUpdated'))
  return null
}

async function sheetPrintDocument(
  ctx: PageLayoutContext,
  state: LazyWorkbookState | null,
  worksheet: FWorksheet,
  overrides: PageSetupJournalState,
  selection: string | null,
  now: Date,

  withVisuals: boolean,
  requireCompleteVisuals = false,
): Promise<SheetPrintDocument> {
  const sheetId = worksheet.getSheetId()

  if (state) await ensureSheetFileState(state, sheetId, ctx.lazyWorkbookRef)
  const journal = { ...(state?.editJournal.pageSetup.get(sheetId) ?? {}), ...overrides }
  const fileSetup = state?.sheetFilePageSetups.get(sheetId) ?? null
  const fileSheet = state?.file.sheets.find((sheet) => sheet.id === sheetId)
  const setup = resolveEffectivePageSetup(
    journal,
    fileSetup,
    {
      ...(fileSheet?.printArea === undefined ? {} : { printArea: fileSheet.printArea }),
      ...(fileSheet?.printTitles === undefined ? {} : { printTitles: fileSheet.printTitles }),
    },
    state?.editJournal.structuralOps.get(sheetId) ?? [],
  )
  const baseName = (state?.file.name ?? 'Book1').replace(/\.[^.]+$/, '')
  const pictures = state
    ? await loadHeaderFooterPictures(state.file.sessionId, setup.headerFooterPictures)
    : new Map<string, HeaderFooterPictureImage>()
  const frames = withVisuals ? await settledVisualFrames(ctx, state, sheetId, requireCompleteVisuals) : []
  const visuals = snapshotPrintVisuals(document, frames)
  if (requireCompleteVisuals && visuals.visuals.length !== frames.length)
    throw new AgentWorkspaceAuthorityError('DOCUMENT_NOT_READY', 'A worksheet visual has not finished rendering', 'none')
  return layoutSheetPrint(
    worksheet as unknown as PrintWorksheet,
    setup,
    baseName,
    worksheet.getSheetName(),
    pictures,
    visuals,
    { breaks: state ? effectivePageBreaks(state, sheetId) : null, selection, now },
  )
}

export type PrintRange = 'active' | 'workbook' | 'selection'

export interface PrintJob {
  readonly documents: readonly SheetPrintDocument[]
  readonly fileName: string
  readonly pageCount: number
}

export interface PrintOutputSettings {
  readonly deviceName: string | null
  readonly copies: number
  readonly collate: boolean

  readonly pages: { readonly from: number; readonly to: number } | null
}

export interface PrintPreviewHost {
  readonly setup: EffectivePageSetup
  readonly marginsPreset: 'normal' | 'wide' | 'narrow' | 'custom'
  readonly hasSelection: boolean
  readonly sheetCount: number
  buildJob(range: PrintRange, overrides: PageSetupJournalState): Promise<PrintJob>
  listPrinters(): Promise<PrinterInfo[]>

  print(job: PrintJob, output: PrintOutputSettings): Promise<string>
  exportPdf(job: PrintJob, pages: PrintOutputSettings['pages']): Promise<string>

  applySetting(rest: string): void
  setMessage(message: string): void
}

export function createPrintPreviewHost(ctx: PageLayoutContext): PrintPreviewHost | null {
  const runtime = ctx.univerRef.current
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  if (!runtime || !workbook || !worksheet) {
    ctx.setMessage(t('appActiveSheetUnavailable'))
    return null
  }
  const state = ctx.lazyWorkbookRef.current
  if (state && !state.flags.preloadComplete) {
    ctx.setMessage(t('appPrintNeedsFullLoad'))
    return null
  }
  const sheetId = worksheet.getSheetId()
  const journal = state?.editJournal.pageSetup.get(sheetId) ?? {}
  const fileSetup = state?.sheetFilePageSetups.get(sheetId) ?? null
  const fileSheet = state?.file.sheets.find((sheet) => sheet.id === sheetId)
  const setup = resolveEffectivePageSetup(
    journal,
    fileSetup,
    {
      ...(fileSheet?.printArea === undefined ? {} : { printArea: fileSheet.printArea }),
      ...(fileSheet?.printTitles === undefined ? {} : { printTitles: fileSheet.printTitles }),
    },
    state?.editJournal.structuralOps.get(sheetId) ?? [],
  )
  const activeRange = workbook.getActiveRange()
  const hasSelection =
    activeRange !== null && (activeRange.getWidth() > 1 || activeRange.getHeight() > 1)
  const selectionA1 = (): string | null => {
    const range = workbook.getActiveRange()
    if (!range) return null
    const startColumn = range.getColumn()
    const startRow = range.getRow()
    return (
      `${columnLabel(startColumn)}${startRow + 1}` +
      `:${columnLabel(startColumn + range.getWidth() - 1)}${startRow + range.getHeight()}`
    )
  }
  const printableSheets = () =>
    workbook
      .getSheets()
      .filter(
        (sheet) =>
          !sheet.isSheetHidden() &&
          !(state && isSheetRemoved(state.editJournal, sheet.getSheetId())),
      )
  const baseName = (state?.file.name ?? 'Book1').replace(/\.[^.]+$/, '')
  const include = (pages: PrintOutputSettings['pages']) =>
    pages === null ? undefined : (page: number) => page >= pages.from && page <= pages.to
  return {
    setup,
    marginsPreset: journal.margins ?? (fileSetup?.margins === undefined ? 'normal' : 'custom'),
    hasSelection,
    sheetCount: printableSheets().length,
    async buildJob(range, overrides) {
      const now = new Date()
      const sheets = range === 'workbook' ? printableSheets() : [worksheet]
      const documents: SheetPrintDocument[] = []
      for (const sheet of sheets) {
        const isActive = sheet.getSheetId() === sheetId
        documents.push(
          await sheetPrintDocument(
            ctx,
            state,
            sheet,
            isActive ? overrides : {},
            range === 'selection' ? selectionA1() : null,
            now,
            isActive,
          ),
        )
      }
      const pageCount = documents.reduce((sum, document) => sum + document.pages.length, 0)
      if (pageCount === 0) throw new PrintError(t('appPrintNothing'))
      return { documents, fileName: `${baseName}.pdf`, pageCount }
    },
    listPrinters: () => window.desktopApi.listPrinters(),
    async print(job, output) {
      const request = printRequest(job.documents, job.fileName, include(output.pages))
      const result = await window.desktopApi.printWorkbook({
        ...request,
        ...(output.deviceName === null ? {} : { deviceName: output.deviceName }),
        copies: output.copies,
        collate: output.collate,
      })
      if (result.ok) return t('appPrintSent')
      return result.error === undefined ? t('appPrintCanceled') : t('appPrintFailed')
    },
    async exportPdf(job, pages) {
      const result = await window.desktopApi.exportPdf(
        printRequest(job.documents, job.fileName, include(pages)),
      )
      return result.canceled ? t('appPdfCanceled') : t('appPdfExported', { path: result.path })
    },
    applySetting: (rest) => handlePageLayoutCommand(ctx, rest),
    setMessage: ctx.setMessage,
  }
}

const FULL_LOAD_TIMEOUT_MS = 180_000

async function loadWorkbookForPrint(
  ctx: PageLayoutContext,
  state: LazyWorkbookState,
  messages: { readonly notLoaded: string; readonly failed: string },
): Promise<boolean> {
  if (state.flags.preloadComplete) return true
  if (!fitsFullLoad(workbookCellCounts(state.file.sheets))) {
    ctx.setMessage(t('appPrintWorkbookTooLarge'))
    return false
  }
  const runtime = ctx.univerRef.current
  if (!runtime) {
    ctx.setMessage(messages.failed)
    return false
  }
  ctx.setMessage(messages.notLoaded)
  let timer: ReturnType<typeof setTimeout> | undefined
  const timeout = new Promise<'timeout'>((resolve) => {
    timer = setTimeout(() => resolve('timeout'), FULL_LOAD_TIMEOUT_MS)
  })
  const settled = startFullLoad(runtime, ctx.lazyWorkbookRef, ctx.setMessage).then(
    () => 'settled' as const,
    () => 'failed' as const,
  )
  const outcome = await Promise.race([settled, timeout]).finally(() => clearTimeout(timer))

  if (ctx.lazyWorkbookRef.current !== state) return false
  if (outcome !== 'settled' || !state.flags.preloadComplete) {
    ctx.setMessage(messages.failed)
    return false
  }
  return true
}

export async function openPrintPreviewHost(
  ctx: PageLayoutContext,
): Promise<PrintPreviewHost | null> {
  const state = ctx.lazyWorkbookRef.current
  if (state && !state.flags.preloadComplete) {
    if (!ctx.univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()) {
      ctx.setMessage(t('appActiveSheetUnavailable'))
      return null
    }
    const loaded = await loadWorkbookForPrint(ctx, state, {
      notLoaded: t('appPrintNeedsFullLoad'),
      failed: t('appPrintFailed'),
    })
    if (!loaded) return null
  }
  await settleFormulas(ctx.univerRef.current)
  if (ctx.lazyWorkbookRef.current !== state) return null
  return createPrintPreviewHost(ctx)
}

async function activeSheetPrintPayload(
  ctx: PageLayoutContext,
  messages: { readonly notLoaded: string; readonly preparing: string; readonly failed: string },
): Promise<WorkbookExportPdfRequest | null> {
  const activeSheet = () => ctx.univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
  if (!activeSheet()) {
    ctx.setMessage(t('appActiveSheetUnavailable'))
    return null
  }
  const state = ctx.lazyWorkbookRef.current
  if (state && !(await loadWorkbookForPrint(ctx, state, messages))) return null
  await settleFormulas(ctx.univerRef.current)

  const worksheet = activeSheet()
  if (!worksheet) {
    ctx.setMessage(t('appActiveSheetUnavailable'))
    return null
  }
  if (ctx.lazyWorkbookRef.current !== state) return null

  ctx.setMessage(messages.preparing)
  const sheetId = worksheet.getSheetId()
  const document = await sheetPrintDocument(ctx, state, worksheet, {}, null, new Date(), true)
  if (ctx.lazyWorkbookRef.current !== state || activeSheet()?.getSheetId() !== sheetId) return null
  return printRequest([document], `${document.fileName}.pdf`)
}

export async function workbookPrintPayload(
  ctx: PageLayoutContext,
  messages: { readonly notLoaded: string; readonly preparing: string; readonly failed: string },
  requireCompleteVisuals = false,
): Promise<WorkbookExportPdfRequest | null> {
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  if (!workbook?.getActiveSheet()) {
    ctx.setMessage(t('appActiveSheetUnavailable'))
    return null
  }
  const state = ctx.lazyWorkbookRef.current
  if (state && !(await loadWorkbookForPrint(ctx, state, messages))) return null

  const current = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  if (!current?.getActiveSheet()) {
    ctx.setMessage(t('appActiveSheetUnavailable'))
    return null
  }
  if (ctx.lazyWorkbookRef.current !== state) return null

  ctx.setMessage(messages.preparing)
  await settleFormulas(ctx.univerRef.current)

  const activeId = current.getActiveSheet()?.getSheetId()
  const sheets = current
    .getSheets()
    .filter(
      (sheet) =>
        !sheet.isSheetHidden() && !(state && isSheetRemoved(state.editJournal, sheet.getSheetId())),
    )
  const now = new Date()
  const documents: SheetPrintDocument[] = []
  try {
    for (const sheet of sheets) {
      if (current.getActiveSheet()?.getSheetId() !== sheet.getSheetId()) sheet.activate()
      if (ctx.lazyWorkbookRef.current !== state) return null
      documents.push(await sheetPrintDocument(ctx, state, sheet, {}, null, now, true, requireCompleteVisuals))
    }
  } finally {
    if (activeId !== undefined && ctx.lazyWorkbookRef.current === state) current.getSheetBySheetId(activeId)?.activate()
  }
  const baseName = (state?.file.name ?? 'Book1').replace(/\.[^.]+$/, '')
  return printRequest(documents, `${baseName}.pdf`)
}

export async function handleExportPdf(ctx: PageLayoutContext, outPath?: string): Promise<boolean> {
  try {
    const messages = {
      notLoaded: t('appPdfNeedsFullLoad'),
      preparing: t('appPdfRendering'),
      failed: t('appPdfExportFailed'),
    }
    const payload = outPath
      ? await workbookPrintPayload(ctx, messages)
      : await activeSheetPrintPayload(ctx, messages)
    if (!payload) return false
    const result = await window.desktopApi.exportPdf({
      ...payload,
      ...(outPath ? { outPath } : {}),
    })
    ctx.setMessage(
      result.canceled ? t('appPdfCanceled') : t('appPdfExported', { path: result.path }),
    )
    return !result.canceled
  } catch (error: unknown) {
    ctx.setMessage(error instanceof Error ? error.message : t('appPdfExportFailed'))
    return false
  }
}

async function settledVisualFrames(
  ctx: PageLayoutContext,
  state: LazyWorkbookState | null,
  sheetId: string,
  requireCompleteVisuals = false,
): Promise<readonly InstalledVisualFrame[]> {
  const expected = state
    ? [...state.file.visuals, ...state.editJournal.visualAdds].filter(
        (visual) =>
          visual.sheetId === sheetId && !state.editJournal.visualEdits.get(visual.id)?.remove,
      ).length
    : 0
  if (expected === 0 && (state || !requireCompleteVisuals)) return []
  if (installedVisualFrames(sheetId).length < expected) {
    ctx.requestVisualInstall?.()
    const deadline = Date.now() + 3000
    while (Date.now() < deadline && installedVisualFrames(sheetId).length < expected) {
      await new Promise((resolve) => setTimeout(resolve, 60))
    }
  }
  const frames = installedVisualFrames(sheetId)
  if (requireCompleteVisuals && state) {
    const ids = new Set(frames.map(f => f.visual.id))
    if ([...state.file.visuals, ...state.editJournal.visualAdds].some(v => v.sheetId === sheetId && !state.editJournal.visualEdits.get(v.id)?.remove && !ids.has(v.id)))
      throw new AgentWorkspaceAuthorityError('DOCUMENT_NOT_READY', 'Some worksheet charts or pictures are not installed yet', 'none')
  }
  await settleVisualNodes(document, frames)
  return frames
}

async function loadHeaderFooterPictures(
  sessionId: string,
  slots: readonly HeaderFooterPictureSlot[],
): Promise<Map<string, HeaderFooterPictureImage>> {
  const pictures = new Map<string, HeaderFooterPictureImage>()
  await Promise.all(
    slots.map(async (slot) => {
      try {
        const media = await window.desktopApi.readWorkbookMedia({ sessionId, visualId: slot.id })
        const dataUrl = isMetafileMime(media.mediaType)
          ? await metafileToDataUrl(base64ToBytes(media.base64), media.mediaType)
          : `data:${media.mediaType};base64,${media.base64}`
        if (dataUrl) {
          pictures.set(slot.position, { dataUrl, widthPt: slot.widthPt, heightPt: slot.heightPt })
        }
      } catch (reason: unknown) {
        console.warn(`header/footer picture unavailable (${slot.position})`, reason)
      }
    }),
  )
  return pictures
}

function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64)
  const bytes = new Uint8Array(binary.length)
  for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index)
  return bytes
}
