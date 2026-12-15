import { stripRedactExt, syncRedactExt } from './redaction-xml'
import JSZip from 'jszip'
import { PackageArchive, relsPathFor, resolveTarget, type Relationship } from './zip'
import { parseClrMap, parseTheme, type Theme } from './theme'
import {
  parseSlide,
  parseDecorations,
  parseBackground,
  sliceGroupChildXmls,
  type ParseContext,
} from './parse'
import {
  parsePlaceholderMap,
  parseMasterTextStyles,
  parseDefaultTextStyle,
  type TextStyleLevels,
} from './placeholder'
import { isPresetShapeType } from './preset-shape-types'
import { custGeomXml, parseCustGeom, validCustGeomPath, type CustGeomPath } from './custgeom'
import { nextSlideId } from './slide-ids'
import {
  alternateContentBranches,
  generateParagraphXml,
  patchElementFill,
  patchElementPPr,
  patchElementStroke,
  patchElementXfrm,
  patchPictureSrcRect,
  patchSlideAdvanceTimeXml,
  patchSlideBackgroundXml,
  patchSlideHiddenXml,
  patchSlideShowMasterSpXml,
  patchSlideTransitionXml,
  patchTextElementXml,
  rebuildTxBody,
  readSlideAdvanceTimeXml,
  readSlideHiddenXml,
  readSlideTransitionXml,
  removeSlideBackgroundXml,
  topLevelChildren,
  type FillPatch,
  type GradientFillPatch,
  type SlideTransitionKind,
  type StrokePatch,
} from './generate'
import {
  buildTableXml,
  nextCNvPrId,
  buildGrpSpXml,
  calcBoundingBox,
  addImageMediaAndRel,
  type NewTableOptions,
} from './insert'
import { BLANK_SLIDE_XML } from './blank'
import { escapeXmlAttr, hasContentTypeOverride, maxRelationshipIdNumber } from './xml-utils'
import { elementSpid } from './animation'
import { stripStaleEmbeddedFonts } from './embedded-fonts'
import { ensureCreationId, matchesElementRef } from './identity'
import { listMasterParts, parseMasterPart } from './master-edit'
import type {
  Paragraph,
  TextRun,
  PPrDirty,
  SlideDeck,
  Slide,
  SlideElement,
  TableElement,
  TextElement,
  ChartElement,
  GroupElement,
  Stroke,
  ShadowEffect,
  GlowEffect,
  ReflectionEffect,
} from './types'
import { patchTableStyleXml, ensureTableStyleXml, type TableStyleEdit } from './table-edit'
import {
  buildChartSpaceXml,
  validateChartAxisBounds,
  validateChartAxisDirection,
  validateChartTextColor,
  validateChartTextFont,
  writeChartWorkbook,
  type NewChartKind,
  type NewChartOptions,
} from './chart-insert'
import { parseLayoutPlaceholders, placeholderSpXml, prepareInsertSlideWithLayout } from './layout'
import {
  chooseLayout,
  collectPart,
  collectSlideBundle,
  importClipboardParts,
  importSourceLayout,
  materializeSlideBundle,
  type SlideBundle,
} from './slide-transfer'
import { getSections, moveSlide, setSections } from './sections'
import { MODEL3D_REL_TYPE, syncModel3dFrame } from './model3d'
import { cleanupSupersededSlideResources, removePartWithOwnedResources } from './resource-cleanup'
import { templateSlideFrame } from './template'

export * from './types'
export {
  standaloneWordEquation,
  equationSourceComment,
  equationSourceFromRawXml,
  type NativeEquationSource,
} from './equation-source'
export {
  REDACT_EXT_URI,
  hasRedactExtIn,
  readRedactLabel,
  redactExtXml,
  setRedactExt,
  stripRedactExt,
  syncRedactExt,
} from './redaction-xml'
export { cleanupSupersededSlideResources }
export type { ResourceCleanupStats } from './resource-cleanup'
export {
  animClassOf,
  isMediaEffect,
  buildTimingXml,
  DEFAULT_MOTION_PATH,
  elementSpid,
  getSlideAnimations,
  patchSlideTimingIncrementalXml,
  patchSlideTimingXml,
  readSlideTimingXml,
  setSlideAnimations,
  pruneTimingForSpids,
  cNvPrIdsInXml,
  ANIM_EFFECTS,
  ANIM_TRIGGERS,
  ANIM_DIRECTIONS,
  type AnimDirection,
  type AnimClass,
  type AnimEffectKind,
  type AnimTrigger,
  type SlideAnimation,
} from './animation'
export { PackageArchive, PPTX_ZIP_LIMITS, assertZipWithinLimits } from './zip'
export {
  listEmbeddedFonts,
  eotToSfnt,
  type EmbeddedFontFace,
  type EmbeddedFontStyle,
} from './embedded-fonts'
export { scanSlide, type SlideScan, type SpElement } from './scan'
export {
  parseSlide,
  parseDecorations,
  DEFAULT_BODY_INSETS,
  EMU_PER_PT,
  type ParseContext,
  type DecorationOptions,
} from './parse'
export { tableRowGridCols } from './table-grid'
export { parseTheme, parseClrMap, resolveSchemeColor, type Theme } from './theme'
export {
  patchTextElementXml,
  patchElementXfrm,
  patchElementFill,
  patchElementPPr,
  patchParagraphPPrXml,
  patchElementStroke,
  patchBodyPrAutofit,
  patchPictureSrcRect,
  patchSlideAdvanceTimeXml,
  patchSlideBackgroundXml,
  patchSlideHiddenXml,
  patchSlideShowMasterSpXml,
  patchSlideTransitionXml,
  readSlideAdvanceTimeXml,
  readSlideHiddenXml,
  readSlideTransitionXml,
  removeSlideBackgroundXml,
  generateParagraphXml,
  generateXfrmXml,
  isConnectorXml,
  TRANSITION_KINDS,
  type GradientFillPatch,
  type BackgroundImagePatch,
  type SlideTransitionKind,
  type StrokePatch,
} from './generate'
export {
  addElement,
  addPicture,
  addImageMediaAndRel,
  deleteElement,
  buildSpXml,
  buildTableXml,
  buildTableGridXml,
  MAX_INSERT_TABLE_DIM,
  buildGrpSpXml,
  calcBoundingBox,
  type NewElementOptions,
  type NewElementBodyPr,
  type NewPictureOptions,
  type NewShapeKind,
  type NewTableOptions,
  type NewTableCellSpec,
  type NewTableGridOptions,
} from './insert'
export {
  alignRects,
  distributeRects,
  type AlignKind,
  type DistributeKind,
  type AlignRect,
} from './align'
export { createBlankPptx } from './blank'
export {
  BUILTIN_TABLE_STYLES,
  builtinTableStyleName,
  resolveBuiltinTableStyleId,
  type BuiltinTableStyle,
} from './table-style'
export {
  elementCNvPrId,
  elementDurableId,
  ensureCreationId,
  groupChildDurableId,
  matchesElementRef,
  slideDurableId,
} from './identity'
export { promoteSlideBackground, isBackgroundLikeElement } from './background-promote'
export {
  applyThemeToArchive,
  buildColorMap,
  collectExplicitColors,
  patchThemeXml,
  recolorXml,
  remapDeckColors,
  type ThemeSpec,
} from './theme-apply'
export { escapeXmlText, escapeXmlAttr } from './xml-utils'
export {
  custGeomXml,
  parseCustGeom,
  validCustGeomPath,
  CUST_GEOM_PT_COUNT,
  type CustGeomPath,
  type CustGeomPathCmd,
} from './custgeom'
export {
  extractFormat,
  applyFormat,
  type CopiedFormat,
  type ShapeFormat,
  type TextRunFormat,
  type ParagraphFormat,
  type FormatPatchResult,
} from './format-brush'
export { listSlideLayouts, type SlideLayoutInfo, type LayoutPlaceholder } from './layout'
export {
  readTemplateGeometry,
  templateElementBounds,
  templateSlideElementXml,
  type TemplateBox,
  type TemplateGeometry,
  type TemplatePageGeometry,
} from './template'
export {
  BUILTIN_LAYOUTS,
  BUILTIN_LAYOUT_PREFIX,
  builtinLayoutInfos,
  ensureBuiltinLayout,
  shouldOfferBuiltinLayouts,
  type BuiltinLayoutDef,
} from './builtin-layouts'
export {
  parsePlaceholderMap,
  resolvePlaceholderTransform,
  parseMasterTextStyles,
  parseLstStyleLevels,
  placeholderStyleChain,
  mergeTextStyleChain,
  type PlaceholderMap,
  type PlaceholderGeom,
  type LevelTextStyle,
  type TextStyleLevels,
  type MasterTextStyles,
} from './placeholder'
export { resolveFontRef } from './theme'
export { resolveColorNode, applyColorMods } from './color'
export {
  parseChartXml,
  type ChartModel,
  type ChartSeries,
  type ChartKind,
  type ChartAxisStyle,
  type ChartDataTable,
} from './chart'
export { parseChartExXml } from './chartex'
export { getSlideNotes, setSlideNotes, notesPathForSlide, unescapeXml } from './notes'
export {
  getSlideComments,
  addSlideComment,
  deleteSlideComment,
  type SlideComment,
} from './comments'
export {
  setElementLink,
  getElementLink,
  getSlideLinks,
  getRunLinks,
  ensureRunLinkRels,
  encodeRunLink,
  decodeRunLink,
  type LinkTarget,
} from './hyperlink'
export { NAMED_ACTIONS, namedActionOf, type NamedAction } from './named-action'
export {
  addChart,
  buildChartSpaceXml,
  writeChartWorkbook,
  type NewChartKind,
  type NewChartOptions,
} from './chart-insert'
export {
  CHART_WORKBOOK_REL_TYPE,
  chartWorkbookParts,
  chartWorkbookXlsx,
  type ChartWorkbookData,
} from './chart-workbook'
export {
  addSmartArt,
  buildSmartArtXml,
  type SmartArtLayout,
  type NewSmartArtOptions,
} from './smartart'
export {
  AM3D_NS,
  MODEL3D_REL_TYPE,
  NO_ROTATION,
  readModel3dRotation,
  type Model3dRotation,
} from './model3d'
export { glbBounds, type GlbBounds } from './glb-bounds'
export {
  addMedia,
  addModel3d,
  setModel3dView,
  model3dPartOf,
  solidPng,
  type NewMediaOptions,
  type NewModel3dOptions,
} from './media-insert'
export {
  addNarration,
  clearNarration,
  narrationSpids,
  setShowNarration,
  NARRATION_NAME,
  type NarrationAudio,
} from './narration'
export { applyHeaderFooter, readHeaderFooter, type HeaderFooterOptions } from './headerfooter'
export {
  getSections,
  setSections,
  addSection,
  renameSection,
  removeSection,
  moveSection,
  moveSlide,
  normalizeSections,
  type SectionInfo,
} from './sections'
export {
  collectSlideBundle,
  importSourceLayout,
  materializeSlideBundle,
  chooseLayout,
  listLayouts,
  type SlideBundle,
  type SlideBundleChain,
} from './slide-transfer'
export {
  patchTableStyleXml,
  findTableElementInSlide,
  ensureTableStyleXml,
  TABLE_STYLE_PRESETS,
  type TableStyleEdit,
  type TableStylePreset,
} from './table-edit'
export { listMasterParts, parseMasterPart, type MasterPartInfo } from './master-edit'

export interface OpenedPptx {
  deck: SlideDeck
  archive: PackageArchive
}

function parseSlideFromArchive(archive: PackageArchive, slidePath: string): Slide | null {
  const slideXml = archive.readText(slidePath)
  if (slideXml == null) return null

  const chain = archive.resolveSlideChain(slidePath)
  const ctx: ParseContext = {}

  const layoutXml = (chain.layoutPath ? archive.readText(chain.layoutPath) : undefined) ?? undefined
  const masterXml = (chain.masterPath ? archive.readText(chain.masterPath) : undefined) ?? undefined
  if (chain.themePath) {
    const themeXml = archive.readText(chain.themePath)
    if (themeXml) {
      ctx.theme = parseTheme(themeXml)

      ctx.theme.clrMap = parseClrMap(masterXml, layoutXml, slideXml)
      ctx.themeMediaRels = partMediaRels(archive, chain.themePath)
    }
  }
  if (layoutXml) {
    if (chain.layoutPath) ctx.layoutMediaRels = partMediaRels(archive, chain.layoutPath)
    ctx.layoutPlaceholders = parsePlaceholderMap(layoutXml, ctx.theme, ctx.layoutMediaRels)
    ctx.layoutBg = layoutXml
  }
  if (masterXml) {
    if (chain.masterPath) ctx.masterMediaRels = partMediaRels(archive, chain.masterPath)
    ctx.masterPlaceholders = parsePlaceholderMap(masterXml, ctx.theme, ctx.masterMediaRels)
    ctx.masterTextStyles = parseMasterTextStyles(masterXml, ctx.theme, ctx.masterMediaRels)
    ctx.masterBg = masterXml
  }

  const presXml = archive.readText('ppt/presentation.xml')
  if (presXml) ctx.defaultTextStyle = parseDefaultTextStyle(presXml, ctx.theme)

  const rels = archive.readRels(slidePath)
  const mediaRels = new Map<string, string>()
  const chartXmls = new Map<string, string>()
  const chartMediaRels = new Map<string, Map<string, string>>()
  const chartUserShapes = new Map<string, string>()
  const chartStyleRels = new Set<string>()
  const chartThemeOverrides = new Map<string, string>()
  const avRels = new Map<string, { target: string; external?: boolean }>()
  const diagramDrawings = new Map<string, string>()
  const diagramDatas = new Map<string, string>()
  const diagramMediaRels = new Map<string, Map<string, string>>()
  const diagramLayouts = new Map<string, string>()
  const diagramColors = new Map<string, string>()
  const vmlPreviews = new Map<string, string>()
  const hlinkRels = new Map<string, string>()
  const model3dRels = new Map<string, string>()
  let slideOrder: string[] | undefined
  for (const rel of rels.values()) {
    if (rel.type.endsWith('/hyperlink')) {
      hlinkRels.set(rel.id, rel.target)
    } else if (rel.type.endsWith('/slide')) {

      slideOrder ??= archive.readPresentation().slidePaths
      const idx = slideOrder.indexOf(resolveTarget(slidePath, rel.target))
      if (idx >= 0) hlinkRels.set(rel.id, `slide:${idx}`)
    } else if (rel.type.endsWith('/image')) {
      mediaRels.set(rel.id, resolveTarget(slidePath, rel.target))
    } else if (rel.type.endsWith('/chart') || rel.type.endsWith('/chartEx')) {
      const target = resolveTarget(slidePath, rel.target)
      const xml = archive.readText(target)
      if (xml) {
        chartXmls.set(rel.id, xml)
        chartMediaRels.set(rel.id, partMediaRels(archive, target))

        for (const sub of archive.readRels(target).values()) {
          if (sub.type.endsWith('/chartUserShapes')) {
            const usXml = archive.readText(resolveTarget(target, sub.target))
            if (usXml) chartUserShapes.set(rel.id, usXml)
          }
          if (sub.type.endsWith('/chartStyle')) chartStyleRels.add(rel.id)

          if (sub.type.endsWith('/themeOverride')) {
            const ovXml = archive.readText(resolveTarget(target, sub.target))
            if (ovXml) chartThemeOverrides.set(rel.id, ovXml)
          }
        }
      }
    } else if (/\/(?:video|audio|media)$/.test(rel.type)) {

      const external = rel.targetMode === 'External'
      avRels.set(rel.id, {
        target: external ? rel.target : resolveTarget(slidePath, rel.target),
        ...(external ? { external: true } : {}),
      })
    } else if (rel.type === MODEL3D_REL_TYPE) {
      model3dRels.set(rel.id, resolveTarget(slidePath, rel.target))
    } else if (rel.type.endsWith('/vmlDrawing')) {

      const vmlPath = resolveTarget(slidePath, rel.target)
      const vml = archive.readText(vmlPath)
      if (vml) {
        const vmlRels = archive.readRels(vmlPath)
        for (const m of vml.matchAll(/<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/g)) {
          const relid = /<v:imagedata\b[^>]*\bo:relid="([^"]+)"/.exec(m[2]!)?.[1]
          const imgRel = relid ? vmlRels.get(relid) : undefined
          if (!imgRel) continue
          const target = resolveTarget(vmlPath, imgRel.target)
          for (const key of ['id', 'o:spid']) {
            const v = new RegExp(`\\b${key}="([^"]+)"`).exec(m[1]!)?.[1]
            if (v) vmlPreviews.set(v, target)
          }
        }
      }
    } else if (rel.type.endsWith('/diagramData')) {

      const dataPath = resolveTarget(slidePath, rel.target)
      const dataXml = archive.readText(dataPath)
      if (dataXml) diagramDatas.set(rel.id, dataXml)
      const relId = dataXml
        ? /<dsp:dataModelExt\b[^>]*\brelId="([^"]+)"/.exec(dataXml)?.[1]
        : undefined
      if (relId) {
        const drawRel = rels.get(relId) ?? archive.readRels(dataPath).get(relId)
        const basePath = rels.get(relId) ? slidePath : dataPath
        const drawingPath = drawRel ? resolveTarget(basePath, drawRel.target) : undefined
        const drawingXml = drawingPath ? archive.readText(drawingPath) : undefined
        if (drawingXml && drawingPath) {
          diagramDrawings.set(rel.id, drawingXml)
          diagramMediaRels.set(rel.id, partMediaRels(archive, drawingPath))
        }
      }
    } else if (rel.type.endsWith('/diagramLayout')) {
      const xml = archive.readText(resolveTarget(slidePath, rel.target))
      if (xml) diagramLayouts.set(rel.id, xml)
    } else if (rel.type.endsWith('/diagramColors')) {
      const xml = archive.readText(resolveTarget(slidePath, rel.target))
      if (xml) diagramColors.set(rel.id, xml)
    }
  }
  ctx.mediaRels = mediaRels
  ctx.chartXmls = chartXmls
  if (chartMediaRels.size) ctx.chartMediaRels = chartMediaRels
  if (chartUserShapes.size) ctx.chartUserShapes = chartUserShapes
  if (chartStyleRels.size) ctx.chartStyleRels = chartStyleRels
  ctx.chartThemeOverrides = chartThemeOverrides
  if (hlinkRels.size) ctx.hlinkRels = hlinkRels
  if (avRels.size) ctx.avRels = avRels
  if (model3dRels.size) ctx.model3dRels = model3dRels
  if (diagramDrawings.size) ctx.diagramDrawings = diagramDrawings
  if (diagramDatas.size) ctx.diagramDatas = diagramDatas
  if (diagramMediaRels.size) ctx.diagramMediaRels = diagramMediaRels
  if (diagramLayouts.size) ctx.diagramLayouts = diagramLayouts
  if (diagramColors.size) ctx.diagramColors = diagramColors
  if (vmlPreviews.size) ctx.vmlPreviews = vmlPreviews

  ctx.tableStyles = archive.readText('ppt/tableStyles.xml') ?? undefined

  const slide = parseSlide({
    path: slidePath,
    slideXml,
    layoutPath: chain.layoutPath,
    masterPath: chain.masterPath,
    ctx,
  })

  const decorations = buildDecorations(archive, slidePath, slideXml, slide, layoutXml, masterXml, {
    layoutPath: chain.layoutPath,
    masterPath: chain.masterPath,
    theme: ctx.theme,
    masterPlaceholders: ctx.masterPlaceholders,
    masterTextStyles: ctx.masterTextStyles,
    defaultTextStyle: ctx.defaultTextStyle,
  })
  if (decorations.length) slide.decorations = decorations

  return slide
}

function partMediaRels(archive: PackageArchive, partPath: string): Map<string, string> {
  const media = new Map<string, string>()
  for (const rel of archive.readRels(partPath).values()) {
    if (rel.type.endsWith('/image')) media.set(rel.id, resolveTarget(partPath, rel.target))
  }
  return media
}

function hfState(xml: string | undefined, attr: 'ftr' | 'sldNum' | 'dt'): 'on' | 'off' | 'unset' {
  if (!xml) return 'unset'
  const hf = /<p:hf\b[^>]*\/?>/.exec(xml)?.[0]
  if (!hf) return 'unset'
  if (new RegExp(`\\b${attr}="(?:1|true)"`).test(hf)) return 'on'
  if (new RegExp(`\\b${attr}="(?:0|false)"`).test(hf)) return 'off'
  return 'unset'
}

function buildDecorations(
  archive: PackageArchive,
  slidePath: string,
  slideXml: string,
  slide: Slide,
  layoutXml: string | undefined,
  masterXml: string | undefined,
  parts: {
    layoutPath?: string
    masterPath?: string
    theme?: Theme
    masterPlaceholders?: ReturnType<typeof parsePlaceholderMap>
    masterTextStyles?: ReturnType<typeof parseMasterTextStyles>
    defaultTextStyle?: TextStyleLevels
  },
): SlideElement[] {
  const out: SlideElement[] = []

  let slideNum: number | undefined
  try {
    const idx = archive.readPresentation().slidePaths.indexOf(slidePath)
    if (idx >= 0) slideNum = idx + 1
  } catch {

  }

  const HF_ALL = ['ftr', 'sldNum', 'dt'] as const
  const enabled = new Set(
    HF_ALL.filter((k) => {
      const l = hfState(layoutXml, k)
      const m = hfState(masterXml, k)
      if (l === 'off' || m === 'off') return false
      return l === 'on' || m === 'on'
    }),
  )

  const slidePh = new Set(
    slide.elements.map((e) => (e as { placeholder?: string }).placeholder).filter(Boolean),
  )
  const hasPh = (xml: string | undefined, type: string) =>
    !!xml && new RegExp(`<p:ph\\b[^>]*type="${type}"`).test(xml)

  const slideHidesInherited = /<p:sld\b[^>]*showMasterSp=(?:"(?:0|false)"|'(?:0|false)')/.test(
    slideXml,
  )
  const masterShown =
    !slideHidesInherited &&
    !(
      layoutXml && /<p:sldLayout\b[^>]*showMasterSp=(?:"(?:0|false)"|'(?:0|false)')/.test(layoutXml)
    )

  if (masterXml && parts.masterPath) {
    const hfTypes = new Set([...enabled].filter((k) => !slidePh.has(k) && !hasPh(layoutXml, k)))
    if (masterShown || hfTypes.size) {
      const ctx: ParseContext = {
        theme: parts.theme,
        mediaRels: partMediaRels(archive, parts.masterPath),
        defaultTextStyle: parts.defaultTextStyle,
      }
      out.push(
        ...parseDecorations(masterXml, ctx, {
          hfTypes,
          hideShapes: !masterShown,
          ...(slideNum != null ? { slideNum } : {}),
        }),
      )
    }
  }
  if (layoutXml && parts.layoutPath) {
    const hfTypes = new Set([...enabled].filter((k) => !slidePh.has(k)))
    if (!slideHidesInherited || hfTypes.size) {

      const ctx: ParseContext = {
        theme: parts.theme,
        mediaRels: partMediaRels(archive, parts.layoutPath),
        masterPlaceholders: parts.masterPlaceholders,
        masterTextStyles: parts.masterTextStyles,
        defaultTextStyle: parts.defaultTextStyle,
      }
      out.push(
        ...parseDecorations(layoutXml, ctx, {
          hfTypes,
          hideShapes: slideHidesInherited,
          ...(slideNum != null ? { slideNum } : {}),
        }),
      )
    }
  }
  return out
}

export async function openPptx(bytes: Uint8Array): Promise<OpenedPptx> {
  const archive = await PackageArchive.open(bytes)
  const { size, slidePaths } = archive.readPresentation()

  const slides: Slide[] = []
  for (const slidePath of slidePaths) {
    const slide = parseSlideFromArchive(archive, slidePath)
    if (slide) slides.push(slide)
  }

  const deck: SlideDeck = { slides, size, originalHash: archive.originalHash }
  return { deck, archive }
}

export function reparseDeck(opened: OpenedPptx): OpenedPptx {
  const { archive } = opened
  const { size, slidePaths } = archive.readPresentation()
  const slides: Slide[] = []
  for (const slidePath of slidePaths) {
    const slide = parseSlideFromArchive(archive, slidePath)
    if (slide) slides.push(slide)
  }
  return { deck: { slides, size, originalHash: archive.originalHash }, archive }
}

export async function savePptx(opened: OpenedPptx): Promise<Uint8Array> {
  try {
    return await buildZip(opened).generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    })
  } catch (err) {

    saveSnapshot.delete(opened)
    throw err
  }
}

export async function savePptxToFile(opened: OpenedPptx, filePath: string): Promise<void> {
  const { createWriteStream } = await import('node:fs')
  const { pipeline } = await import('node:stream/promises')
  const source = buildZip(opened).generateNodeStream({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    streamFiles: true,
  })
  try {
    await pipeline(source, createWriteStream(filePath))
  } catch (err) {
    saveSnapshot.delete(opened)
    throw err
  }
}

const saveSnapshot = new WeakMap<OpenedPptx, Map<string, string>>()

export function commitSaved(opened: OpenedPptx): void {
  const { deck, archive } = opened
  const snapshot = saveSnapshot.get(opened)
  for (const slide of deck.slides) {
    if (!slideIsDirty(slide)) continue
    const xml = patchSlideXml(slide)
    if (snapshot && snapshot.get(slide.path) !== xml) continue
    for (const el of slide.elements) {
      el.anchor.originalXml = patchedElementXml(el)
      delete el.dirty
      delete el.dirtyTransform
      delete el.dirtyFill
      delete el.dirtyStroke
      delete el.dirtySrcRect
      delete el.dirtyPPr
    }
    slide.originalXml = xml
    delete slide.structureDirty
    archive.entries.set(slide.path, Buffer.from(xml, 'utf8'))
  }
  saveSnapshot.delete(opened)
}

const COMPRESSED_EXTENSIONS = new Set(['xml', 'rels'])

function slideIsDirty(s: Slide): boolean {
  return (
    !!s.structureDirty ||
    s.elements.some(
      (e) =>
        e.dirty || e.dirtyTransform || e.dirtyFill || e.dirtyStroke || e.dirtySrcRect || e.dirtyPPr,
    )
  )
}

function buildZip(opened: OpenedPptx): JSZip {
  const { deck, archive } = opened
  stripStaleEmbeddedFonts(deck, archive)
  const patched = new Map<string, string>()
  for (const s of deck.slides) {
    if (slideIsDirty(s)) patched.set(s.path, patchSlideXml(s))
  }
  saveSnapshot.set(opened, patched)

  const zip = new JSZip()
  for (const [path, data] of archive.entries) {
    const xml = patched.get(path)
    if (xml !== undefined) {
      zip.file(path, xml)
      continue
    }
    const ext = path.slice(path.lastIndexOf('.') + 1).toLowerCase()
    zip.file(path, data, COMPRESSED_EXTENSIONS.has(ext) ? {} : { compression: 'STORE' })
  }
  return zip
}

export function patchSlideXml(slide: Slide): string {
  const parts: string[] = [slide.bodyPrefix]
  for (const el of slide.elements) {
    parts.push(patchedElementXml(el))
    if (el.anchor.gapAfter) parts.push(el.anchor.gapAfter)
  }
  parts.push(slide.bodySuffix)
  return parts.join('')
}

function patchAnchorXml(
  el: SlideElement,
  xml: string,
  patch: (xml: string) => string,
  mirror = false,
): string {
  const branches = alternateContentBranches(xml)
  if (!branches) return patch(xml)
  const fromFallback = el.type === 'text' || el.type === 'shape' || el.type === 'picture'
  const selectedBranch = el.anchor.alternateContentBranchIndex
  if (selectedBranch !== undefined && !branches[selectedBranch]) {
    throw new Error('The selected AlternateContent branch no longer exists')
  }
  const own =
    (selectedBranch !== undefined ? branches[selectedBranch] : undefined) ??
    (fromFallback
      ? branches.find((b) => b.fallback)
      : branches.find((b) => !b.fallback && b.tag === 'p:graphicFrame')) ??
    branches[0]!
  let out = ''
  let cursor = 0
  for (const b of branches) {
    if (b !== own && !(mirror && b.tag === own.tag)) continue
    out += xml.slice(cursor, b.start) + patch(xml.slice(b.start, b.end))
    cursor = b.end
  }
  return out + xml.slice(cursor)
}

export function patchedElementXml(el: SlideElement): string {

  if (
    el.dirty ||
    el.dirtyTransform ||
    el.dirtyFill ||
    el.dirtyStroke ||
    el.dirtySrcRect ||
    el.dirtyPPr
  ) {
    ensureCreationId(el)
  }
  let xml = el.anchor.originalXml
  if (el.dirty && (el.type === 'text' || el.type === 'shape')) {
    xml = patchAnchorXml(el, xml, (x) => patchTextElementXml(el as TextElement, x))
  }

  if (el.dirtyPPr && (el.type === 'text' || el.type === 'shape') && (el as TextElement).text) {
    const t = el as TextElement
    const dirty = el.dirtyPPr
    xml = patchAnchorXml(el, xml, (x) => patchElementPPr(t, x, dirty) ?? rebuildTxBody(t, x))
  }

  if (el.dirtyTransform) {
    xml = patchAnchorXml(el, xml, (x) => patchElementXfrm(el, x), true)

    if (el.type === 'picture' && el.model3d) xml = syncModel3dFrame(xml)
  }
  if (el.dirtyFill && (el.type === 'text' || el.type === 'shape')) {
    const fill = (el as TextElement).fill
    const patch: FillPatch | null =
      fill?.type === 'solid'
        ? fill.color
        : fill?.type === 'none'
          ? 'none'
          : fill?.type === 'gradient'
            ? {
                stops: fill.stops,
                ...(fill.angle != null ? { angle: fill.angle } : {}),
                ...(fill.path ? { path: fill.path } : {}),
                ...(fill.path && fill.fillTo ? { fillTo: fill.fillTo } : {}),
              }
            : null
    if (patch !== null) xml = patchAnchorXml(el, xml, (x) => patchElementFill(x, patch), true)
  }
  if (el.dirtyStroke && (el.type === 'text' || el.type === 'shape' || el.type === 'picture')) {
    const stroke = (el as TextElement).stroke
    const patch = stroke ? modelStrokeToPatch(stroke) : null
    xml = patchAnchorXml(el, xml, (x) => patchElementStroke(x, patch), true)
  }
  if (el.dirtySrcRect && el.type === 'picture') {
    const pic = el as import('./types').PictureElement
    xml = patchAnchorXml(el, xml, (x) => patchPictureSrcRect(x, pic.srcRect ?? null), true)
  }
  if (
    el.dirty &&
    el.anchor.alternateContentBranchIndex !== undefined &&
    (el.type === 'text' || el.type === 'shape') &&
    el.text?.paragraphs.some((paragraph) => paragraph.runs.some((run) => run.equation))
  ) {

    const open = /^<mc:AlternateContent\b(?:"[^"]*"|'[^']*'|[^"'>])*>/.exec(xml)
    const end = xml.lastIndexOf('</mc:AlternateContent>')
    if (open && end >= 0) {
      const fallbacks = topLevelChildren(xml, open[0].length, end).filter(
        (child) => child.name === 'mc:Fallback',
      )
      for (const child of fallbacks.reverse()) {
        xml = xml.slice(0, child.start) + xml.slice(child.end)
      }
    }
  }
  return xml
}

export function setSlideBackground(
  opened: OpenedPptx,
  slide: Slide,
  fill: string | GradientFillPatch,
): void {
  const previousXml = patchSlideXml(slide)
  slide.bodyPrefix = patchSlideBackgroundXml(slide.bodyPrefix, fill)
  slide.background =
    typeof fill === 'string'
      ? { type: 'solid', color: fill }
      : {
          type: 'gradient',
          stops: fill.stops.map((s) => ({ pos: s.pos, color: s.color })),
          ...(fill.radial ? { path: 'circle' as const } : { angle: Math.round(fill.angle ?? 0) }),
        }
  slide.bgOwn = true
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
}

export function setSlideBackgroundImage(
  opened: OpenedPptx,
  slide: Slide,
  source: { bytes: Uint8Array; ext: string } | { mediaPath: string },
  tile?: boolean,
): string | null {
  let rid: string | undefined
  let mediaPath: string
  if ('bytes' in source) {
    const added = addImageMediaAndRel(opened, slide, source.bytes, source.ext)
    if (!added) return null
    rid = added.rid
    mediaPath = added.mediaPath
  } else {
    mediaPath = source.mediaPath
    if (!opened.archive.entries.has(mediaPath)) return null
    rid = imageRelFor(opened.archive, slide, mediaPath)
    if (!rid) return null
  }
  const previousXml = patchSlideXml(slide)
  slide.bodyPrefix = patchSlideBackgroundXml(slide.bodyPrefix, {
    imageRid: rid,
    ...(tile ? { tile: true } : {}),
  })
  slide.background = { type: 'image', mediaRef: mediaPath, mode: tile ? 'tile' : 'stretch' }
  slide.bgOwn = true
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return mediaPath
}

function imageRelFor(archive: PackageArchive, slide: Slide, mediaPath: string): string | undefined {
  for (const rel of archive.readRels(slide.path).values()) {
    if (rel.type.endsWith('/image') && resolveTarget(slide.path, rel.target) === mediaPath)
      return rel.id
  }
  const relsPath = relsPathFor(slide.path)
  const rels =
    archive.readText(relsPath) ??
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const maxRid = maxRelationshipIdNumber(rels)
  const rid = `rId${maxRid + 1}`

  const target = mediaPath.replace(/^ppt\//, '../')
  const relXml = `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}"/>`
  archive.entries.set(
    relsPath,
    Buffer.from(
      rels.replace('</Relationships>', () => `${relXml}</Relationships>`),
      'utf8',
    ),
  )
  return rid
}

export function resetSlideBackground(opened: OpenedPptx, slide: Slide): void {
  const previousXml = patchSlideXml(slide)
  slide.bodyPrefix = removeSlideBackgroundXml(slide.bodyPrefix)
  delete slide.bgOwn
  slide.structureDirty = true
  const inherit = slideInheritanceCtx(opened.archive, slide.path)
  const inherited =
    (inherit.layoutXml
      ? parseBackground(inherit.layoutXml, {
          theme: inherit.theme,
          mediaRels: inherit.layoutMediaRels,
          themeMediaRels: inherit.themeMediaRels,
        })
      : undefined) ??
    (inherit.masterXml
      ? parseBackground(inherit.masterXml, {
          theme: inherit.theme,
          mediaRels: inherit.masterMediaRels,
          themeMediaRels: inherit.themeMediaRels,
        })
      : undefined)
  if (inherited) slide.background = inherited
  else delete slide.background
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
}

export function setSlideBgGraphicsHidden(opened: OpenedPptx, slide: Slide, hidden: boolean): void {
  slide.bodyPrefix = patchSlideShowMasterSpXml(slide.bodyPrefix, hidden)
  if (hidden) slide.masterSpHidden = true
  else delete slide.masterSpHidden
  slide.structureDirty = true
  const inherit = slideInheritanceCtx(opened.archive, slide.path)
  const decorations = buildDecorations(
    opened.archive,
    slide.path,
    slide.bodyPrefix,
    slide,
    inherit.layoutXml,
    inherit.masterXml,
    {
      layoutPath: inherit.layoutPath,
      masterPath: inherit.masterPath,
      theme: inherit.theme,
      masterPlaceholders: inherit.masterPlaceholders,
      masterTextStyles: inherit.masterTextStyles,
      defaultTextStyle: inherit.defaultTextStyle,
    },
  )
  if (decorations.length) slide.decorations = decorations
  else delete slide.decorations
}

function slideInheritanceCtx(archive: PackageArchive, slidePath: string) {
  const chain = archive.resolveSlideChain(slidePath)
  const layoutXml = (chain.layoutPath ? archive.readText(chain.layoutPath) : undefined) ?? undefined
  const masterXml = (chain.masterPath ? archive.readText(chain.masterPath) : undefined) ?? undefined
  let theme: Theme | undefined
  if (chain.themePath) {
    const themeXml = archive.readText(chain.themePath)
    if (themeXml) {
      theme = parseTheme(themeXml)
      theme.clrMap = parseClrMap(masterXml, layoutXml, archive.readText(slidePath) ?? undefined)
    }
  }
  const presXml = archive.readText('ppt/presentation.xml')
  const masterMediaRels = chain.masterPath ? partMediaRels(archive, chain.masterPath) : undefined
  return {
    layoutPath: chain.layoutPath,
    masterPath: chain.masterPath,
    layoutXml,
    masterXml,
    theme,
    masterPlaceholders: masterXml
      ? parsePlaceholderMap(masterXml, theme, masterMediaRels)
      : undefined,
    masterTextStyles: masterXml
      ? parseMasterTextStyles(masterXml, theme, masterMediaRels)
      : undefined,
    defaultTextStyle: presXml ? parseDefaultTextStyle(presXml, theme) : undefined,
    layoutMediaRels: chain.layoutPath ? partMediaRels(archive, chain.layoutPath) : undefined,
    masterMediaRels,
    themeMediaRels: chain.themePath ? partMediaRels(archive, chain.themePath) : undefined,
  }
}

export function editPictureSrcRect(
  slide: Slide,
  sourceId: string,
  srcRect: { l: number; t: number; r: number; b: number } | null,
): boolean {
  const el = slide.elements.find((e) => e.id === sourceId && e.type === 'picture')
  if (!el) return false
  const pic = el as import('./types').PictureElement
  if (srcRect && !srcRect.l && !srcRect.t && !srcRect.r && !srcRect.b) {
    pic.srcRect = undefined
  } else {
    pic.srcRect = srcRect ?? undefined
  }
  pic.dirtySrcRect = true
  return true
}

export function setShapePresetGeometry(slide: Slide, elementId: string, prst: string): boolean {
  if (!isPresetShapeType(prst)) return false
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape')) return false
  const xml = swapGeometryXml(patchedElementXml(el), presetGeomXml(prst))
  if (xml == null) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  const shape = el as TextElement
  shape.presetGeometry = prst
  delete shape.adjust
  delete shape.customGeometry
  slide.structureDirty = true
  return true
}

export function setShapeCustomGeometry(
  slide: Slide,
  elementId: string,
  geom: CustGeomPath,
): boolean {
  if (!validCustGeomPath(geom)) return false
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape')) return false
  const xml = swapGeometryXml(patchedElementXml(el), custGeomXml(geom))
  if (xml == null) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  applyCustomGeometryModel(el as TextElement, xml)
  slide.structureDirty = true
  return true
}

function applyCustomGeometryModel(shape: TextElement, xml: string): void {
  const { cx, cy } = shape.transform.offset
  delete shape.presetGeometry
  delete shape.adjust
  delete shape.noGeometry
  shape.customGeometry = parseCustGeom(xml, cx, cy)
}

function avLstXml(adjust: Record<string, number>): string {
  const gds = Object.entries(adjust)
    .map(([n, v]) => `<a:gd name="${n}" fmla="val ${Math.round(v)}"/>`)
    .join('')
  return `<a:avLst>${gds}</a:avLst>`
}

function validAdjust(adjust: Record<string, number>): boolean {
  const entries = Object.entries(adjust)
  return (
    entries.length > 0 && entries.every(([n, v]) => /^[A-Za-z0-9]+$/.test(n) && Number.isFinite(v))
  )
}

function swapAvLstXml(xml: string, adjust: Record<string, number>): string | null {
  const open = /<a:prstGeom\b[^>]*?(\/?)>/.exec(xml)
  if (!open) return null
  const av = avLstXml(adjust)
  if (open[1] === '/') {
    const tag = open[0].slice(0, -2) + '>'
    return (
      xml.slice(0, open.index) + tag + av + '</a:prstGeom>' + xml.slice(open.index + open[0].length)
    )
  }
  const end = xml.indexOf('</a:prstGeom>', open.index)
  if (end < 0) return null
  const innerStart = open.index + open[0].length
  const inner = xml.slice(innerStart, end)
  const avRe = /<a:avLst\b[^>]*\/>|<a:avLst\b[\s\S]*?<\/a:avLst>/
  const newInner = avRe.test(inner) ? inner.replace(avRe, av) : av + inner
  return xml.slice(0, innerStart) + newInner + xml.slice(end)
}

export function setShapeAdjustValues(
  slide: Slide,
  elementId: string,
  adjust: Record<string, number>,
): boolean {
  if (!validAdjust(adjust)) return false
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape')) return false
  const xml = swapAvLstXml(patchedElementXml(el), adjust)
  if (xml == null) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  ;(el as TextElement).adjust = { ...adjust }
  slide.structureDirty = true
  return true
}

const presetGeomXml = (prst: string) => `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`

function swapGeometryXml(xml: string, geomXml: string): string | null {
  const existing =
    /<a:prstGeom\b[^>]*\/>|<a:prstGeom\b[\s\S]*?<\/a:prstGeom>|<a:custGeom\b[\s\S]*?<\/a:custGeom>/.exec(
      xml,
    )
  if (existing)
    return xml.slice(0, existing.index) + geomXml + xml.slice(existing.index + existing[0].length)

  const xfrmClose = /<\/a:xfrm>/.exec(xml)
  if (!xfrmClose) return null
  const at = xfrmClose.index + xfrmClose[0].length
  return xml.slice(0, at) + geomXml + xml.slice(at)
}

export function setElementTextAnchor(
  slide: Slide,
  elementId: string,
  anchor: 'top' | 'middle' | 'bottom',
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape')) return false
  const t = el as TextElement
  if (!t.text) return false
  let xml = patchedElementXml(el)
  const val = anchor === 'middle' ? 'ctr' : anchor === 'bottom' ? 'b' : 't'
  const m = /<a:bodyPr\b[^>]*?\/?>/.exec(xml)
  if (!m) return false
  let tag = m[0].replace(/\s+anchor="[^"]*"/, '')
  tag = tag.replace(/^<a:bodyPr/, `<a:bodyPr anchor="${val}"`)
  xml = xml.slice(0, m.index) + tag + xml.slice(m.index + m[0].length)
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  t.text.anchor = anchor
  slide.structureDirty = true
  return true
}

export function autofitGeneratedTextBoxes(slide: Slide): number {
  let count = 0
  for (const el of slide.elements) {
    if ((el.type !== 'text' && el.type !== 'shape') || !el.txBox || !el.text) continue
    const body = /<a:bodyPr\b[^>]*?\/>|<a:bodyPr\b[^>]*>[\s\S]*?<\/a:bodyPr>/.exec(
      patchedElementXml(el),
    )
    if (!body || /<a:(?:noAutofit|normAutofit|spAutoFit)\b/.test(body[0])) continue
    if (setElementTextBodyProps(slide, el.id, { autofit: 'resize' })) count++
  }
  return count
}

export interface TextBodyPropsPatch {

  vert?: 'horz' | 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'

  autofit?: 'none' | 'shrink' | 'resize'

  insets?: Partial<{ l: number; t: number; r: number; b: number }>
  wrap?: boolean
}

export function setElementTextBodyProps(
  slide: Slide,
  elementId: string,
  patch: TextBodyPropsPatch,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape')) return false
  const t = el as TextElement
  if (!t.text) return false
  let xml = patchedElementXml(el)
  const whole = /<a:bodyPr\b[^>]*?\/>|<a:bodyPr\b[^>]*>[\s\S]*?<\/a:bodyPr>/.exec(xml)
  if (!whole) return false
  const bodyXml = whole[0]
  const selfClosing = !bodyXml.includes('</a:bodyPr>')
  let openTag = selfClosing
    ? bodyXml.slice(0, -2).trimEnd() + '>'
    : bodyXml.slice(0, bodyXml.indexOf('>') + 1)
  let inner = selfClosing
    ? ''
    : bodyXml.slice(bodyXml.indexOf('>') + 1, bodyXml.lastIndexOf('</a:bodyPr>'))

  const setAttr = (name: string, value: string | null) => {
    openTag = openTag.replace(new RegExp(`\\s+${name}="[^"]*"`), '')
    if (value != null) openTag = openTag.replace(/^<a:bodyPr/, `<a:bodyPr ${name}="${value}"`)
  }

  if (patch.vert !== undefined) setAttr('vert', patch.vert === 'horz' ? null : patch.vert)
  if (patch.wrap !== undefined) setAttr('wrap', patch.wrap ? 'square' : 'none')
  if (patch.insets) {
    for (const side of ['l', 't', 'r', 'b'] as const) {
      const v = patch.insets[side]
      if (v != null) setAttr(`${side}Ins`, String(Math.max(0, Math.round(v))))
    }
  }
  if (patch.autofit) {
    inner = inner.replace(
      /<a:(?:noAutofit|normAutofit|spAutoFit)\b[^>]*?\/>|<a:(?:noAutofit|normAutofit|spAutoFit)\b[^>]*>[\s\S]*?<\/a:(?:noAutofit|normAutofit|spAutoFit)>/,
      '',
    )
    const child =
      patch.autofit === 'none'
        ? '<a:noAutofit/>'
        : patch.autofit === 'shrink'
          ? '<a:normAutofit/>'
          : '<a:spAutoFit/>'

    const warp = /<a:prstTxWarp\b(?:[^>]*?\/>|[\s\S]*?<\/a:prstTxWarp>)/.exec(inner)
    const at = warp ? warp.index + warp[0].length : 0
    inner = inner.slice(0, at) + child + inner.slice(at)
  }

  const rebuilt = inner ? `${openTag}${inner}</a:bodyPr>` : `${openTag.slice(0, -1).trimEnd()}/>`
  xml = xml.slice(0, whole.index) + rebuilt + xml.slice(whole.index + bodyXml.length)
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml

  if (patch.vert !== undefined) {
    if (patch.vert === 'horz') delete t.text.vert
    else t.text.vert = patch.vert
  }
  if (patch.wrap !== undefined) t.text.wrap = patch.wrap
  if (patch.insets) {
    const base = { l: 91440, t: 45720, r: 91440, b: 45720, ...(t.text.insets ?? {}) }
    if (patch.insets.l != null) base.l = Math.max(0, Math.round(patch.insets.l))
    if (patch.insets.t != null) base.t = Math.max(0, Math.round(patch.insets.t))
    if (patch.insets.r != null) base.r = Math.max(0, Math.round(patch.insets.r))
    if (patch.insets.b != null) base.b = Math.max(0, Math.round(patch.insets.b))
    t.text.insets = base
  }
  if (patch.autofit) {
    t.text.autofit = patch.autofit
    if (patch.autofit !== 'shrink') {
      delete t.text.fontScale
      delete t.text.lnSpcReduction
    }
  }
  slide.structureDirty = true
  return true
}

export interface EffectsPatch {

  shadow?: {
    color: string
    blurRad: number
    dist: number
    dirDeg: number
    inner?: boolean
    sx?: number
    sy?: number
    kxDeg?: number
    kyDeg?: number
    algn?: string
  } | null

  glow?: { color: string; radius: number } | null

  reflection?: { blurRad: number; startA: number; endPos: number; dist: number } | null

  softEdge?: number | null
}

function effectColorXml(hex: string): string {
  const m = /^#?([0-9a-fA-F]{6})([0-9a-fA-F]{2})?$/.exec(hex)
  const val = (m?.[1] ?? '000000').toUpperCase()
  const alpha = m?.[2] != null ? Math.round((parseInt(m[2], 16) / 255) * 100000) : 100000
  return alpha < 100000
    ? `<a:srgbClr val="${val}"><a:alpha val="${alpha}"/></a:srgbClr>`
    : `<a:srgbClr val="${val}"/>`
}

const EFFECT_ORDER = [
  'blur',
  'fillOverlay',
  'glow',
  'innerShdw',
  'outerShdw',
  'prstShdw',
  'reflection',
  'softEdge',
]

export function setElementEffects(slide: Slide, elementId: string, patch: EffectsPatch): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape' && el.type !== 'picture')) return false
  let xml = patchedElementXml(el)
  const spPrM = /<p:spPr\b[^>]*>[\s\S]*?<\/p:spPr>/.exec(xml)
  if (!spPrM) return false
  let spPr = spPrM[0]

  const children = new Map<string, string>()

  const spPrInnerStart = spPr.indexOf('>') + 1
  const spPrInnerEnd = spPr.lastIndexOf('</p:spPr>')
  const direct = topLevelChildren(spPr, spPrInnerStart, spPrInnerEnd)
  const lst = direct.find((c) => c.name === 'a:effectLst')
  const lstInner = lst
    ? /^<a:effectLst\b[^>]*>([\s\S]*)<\/a:effectLst>$/.exec(spPr.slice(lst.start, lst.end))?.[1]
    : undefined
  if (lstInner) {
    const childRe = /<a:(\w+)\b(?:[^>]*?\/>|[^>]*>[\s\S]*?<\/a:\1>)/g
    for (let m = childRe.exec(lstInner); m; m = childRe.exec(lstInner)) children.set(m[1]!, m[0])
  }

  if (patch.shadow !== undefined) {
    children.delete('outerShdw')
    children.delete('innerShdw')
    if (patch.shadow !== null) {
      const s = patch.shadow
      const base = [
        s.blurRad ? ` blurRad="${Math.max(0, Math.round(s.blurRad))}"` : '',
        s.dist ? ` dist="${Math.max(0, Math.round(s.dist))}"` : '',
        ` dir="${Math.round((((s.dirDeg % 360) + 360) % 360) * 60000)}"`,
      ].join('')
      if (s.inner) {
        children.set('innerShdw', `<a:innerShdw${base}>${effectColorXml(s.color)}</a:innerShdw>`)
      } else {

        const persp = [
          s.sx != null && s.sx !== 1 ? ` sx="${Math.round(s.sx * 100000)}"` : '',
          s.sy != null && s.sy !== 1 ? ` sy="${Math.round(s.sy * 100000)}"` : '',
          s.kxDeg ? ` kx="${Math.round(s.kxDeg * 60000)}"` : '',
          s.kyDeg ? ` ky="${Math.round(s.kyDeg * 60000)}"` : '',
          s.algn ? ` algn="${s.algn}"` : '',
        ].join('')
        children.set(
          'outerShdw',
          `<a:outerShdw${base}${persp} rotWithShape="0">${effectColorXml(s.color)}</a:outerShdw>`,
        )
      }
    }
  }
  if (patch.glow !== undefined) {
    if (patch.glow === null) children.delete('glow')
    else {
      const rad = Math.max(0, Math.round(patch.glow.radius))
      children.set('glow', `<a:glow rad="${rad}">${effectColorXml(patch.glow.color)}</a:glow>`)
    }
  }
  if (patch.reflection !== undefined) {
    if (patch.reflection === null) children.delete('reflection')
    else {
      const r = patch.reflection

      const attrs = [
        r.blurRad ? ` blurRad="${Math.max(0, Math.round(r.blurRad))}"` : '',
        ` stA="${Math.max(0, Math.min(100000, Math.round(r.startA * 100000)))}"`,
        ' endA="300"',
        ` endPos="${Math.max(0, Math.min(100000, Math.round(r.endPos * 100000)))}"`,
        r.dist ? ` dist="${Math.max(0, Math.round(r.dist))}"` : '',
        ' dir="5400000" sy="-100000" algn="bl" rotWithShape="0"',
      ].join('')
      children.set('reflection', `<a:reflection${attrs}/>`)
    }
  }
  if (patch.softEdge !== undefined) {
    if (patch.softEdge === null) children.delete('softEdge')
    else children.set('softEdge', `<a:softEdge rad="${Math.max(0, Math.round(patch.softEdge))}"/>`)
  }

  const inner = [...children.entries()]
    .sort(
      (a, b) =>
        (EFFECT_ORDER.indexOf(a[0]) + 1 || EFFECT_ORDER.length + 1) -
        (EFFECT_ORDER.indexOf(b[0]) + 1 || EFFECT_ORDER.length + 1),
    )
    .map(([, frag]) => frag)
    .join('')
  const rebuilt = inner ? `<a:effectLst>${inner}</a:effectLst>` : ''
  if (lst) {
    spPr = spPr.slice(0, lst.start) + rebuilt + spPr.slice(lst.end)
  } else if (rebuilt) {

    const anchor = direct.find(
      (c) => c.name === 'a:scene3d' || c.name === 'a:sp3d' || c.name === 'a:extLst',
    )
    const at = anchor ? anchor.start : spPrInnerEnd
    spPr = spPr.slice(0, at) + rebuilt + spPr.slice(at)
  }
  xml = xml.slice(0, spPrM.index) + spPr + xml.slice(spPrM.index + spPrM[0].length)
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml

  const eff = el as {
    shadow?: ShadowEffect
    glow?: GlowEffect
    reflection?: ReflectionEffect
    softEdge?: number
  }
  if (patch.shadow !== undefined) {
    if (patch.shadow === null) delete eff.shadow
    else {
      const s = patch.shadow
      eff.shadow = {
        color: s.color,
        blurRad: Math.max(0, Math.round(s.blurRad)),
        dist: Math.max(0, Math.round(s.dist)),
        dirDeg: ((s.dirDeg % 360) + 360) % 360,
        ...(s.inner ? { inner: true } : {}),
        ...(s.sx != null && s.sx !== 1 && !s.inner ? { sx: s.sx } : {}),
        ...(s.sy != null && s.sy !== 1 && !s.inner ? { sy: s.sy } : {}),
        ...(s.kxDeg && !s.inner ? { kxDeg: s.kxDeg } : {}),
        ...(s.kyDeg && !s.inner ? { kyDeg: s.kyDeg } : {}),
        ...(s.algn && !s.inner ? { algn: s.algn } : {}),
      }
    }
  }
  if (patch.glow !== undefined) {
    if (patch.glow === null) delete eff.glow
    else eff.glow = { color: patch.glow.color, radius: Math.max(0, Math.round(patch.glow.radius)) }
  }
  if (patch.reflection !== undefined) {
    if (patch.reflection === null) delete eff.reflection
    else {
      eff.reflection = {
        blurRad: Math.max(0, Math.round(patch.reflection.blurRad)),
        startA: Math.max(0, Math.min(1, patch.reflection.startA)),
        endPos: Math.max(0, Math.min(1, patch.reflection.endPos)),
        dist: Math.max(0, Math.round(patch.reflection.dist)),
      }
    }
  }
  if (patch.softEdge !== undefined) {
    if (patch.softEdge === null) delete eff.softEdge
    else eff.softEdge = Math.max(0, Math.round(patch.softEdge))
  }
  slide.structureDirty = true
  return true
}

export function setElementFill(
  opened: OpenedPptx,
  slide: Slide,
  elementId: string,
  fill: string | GradientFillPatch,
  opts: { groupId?: string } = {},
): boolean {
  let grp: GroupElement | undefined
  let child: SlideElement | undefined
  let el: SlideElement | undefined
  if (opts.groupId) {
    const found = findGroupChild(slide, opts.groupId, elementId)
    if (
      !found ||
      (found.child.type !== 'text' && found.child.type !== 'shape') ||
      !found.child.nvId
    )
      return false
    ;({ grp, child } = found)
  } else {
    el = slide.elements.find((candidate) => candidate.id === elementId)
    if (!el || (el.type !== 'text' && el.type !== 'shape')) return false
  }

  const model =
    typeof fill === 'string'
      ? fill === 'none'
        ? { type: 'none' as const }
        : { type: 'solid' as const, color: fill }
      : (() => {
          const path = fill.path ?? (fill.radial ? ('circle' as const) : undefined)
          return {
            type: 'gradient' as const,
            stops: fill.stops,
            ...(fill.angle != null ? { angle: fill.angle } : {}),
            ...(path ? { path } : {}),
            ...(path && fill.fillTo ? { fillTo: fill.fillTo } : {}),
          }
        })()
  const previousXml = patchSlideXml(slide)
  if (grp && child) {
    if (!patchGroupChildXml(grp, child, (xml) => patchElementFill(xml, fill))) return false
    ;(child as TextElement).fill = model
  } else if (el) {
    el.anchor.originalXml = patchAnchorXml(
      el,
      patchedElementXml(el),
      (x) => patchElementFill(x, fill),
      true,
    )
    ;(el as TextElement).fill = model
    el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
    el.dirtyPPr = undefined
  }
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return true
}

export function setElementImageFill(
  opened: OpenedPptx,
  slide: Slide,
  elementId: string,
  source: { bytes: Uint8Array; ext: string } | { mediaPath: string },
  opts: { tile?: boolean; groupId?: string } = {},
): string | null {

  let grp: GroupElement | undefined
  let child: SlideElement | undefined
  let el: SlideElement | undefined
  if (opts.groupId) {
    const found = findGroupChild(slide, opts.groupId, elementId)
    if (
      !found ||
      (found.child.type !== 'text' && found.child.type !== 'shape') ||
      !found.child.nvId
    )
      return null
    ;({ grp, child } = found)
  } else {
    el = slide.elements.find((e) => e.id === elementId)
    if (!el || (el.type !== 'text' && el.type !== 'shape')) return null
  }
  const previousXml = patchSlideXml(slide)
  let rid: string
  let mediaPath: string
  if ('bytes' in source) {
    const added = addImageMediaAndRel(opened, slide, source.bytes, source.ext)
    if (!added) return null
    ;({ rid, mediaPath } = added)
  } else {
    mediaPath = source.mediaPath
    if (!opened.archive.entries.has(mediaPath)) return null
    const existing = imageRelFor(opened.archive, slide, mediaPath)
    if (!existing) return null
    rid = existing
  }
  const rawFillXml =
    `<a:blipFill rotWithShape="1"><a:blip r:embed="${rid}"/>` +
    (opts.tile
      ? '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>'
      : '<a:stretch><a:fillRect/></a:stretch>') +
    '</a:blipFill>'
  const model = {
    type: 'image' as const,
    mediaRef: mediaPath,
    mode: opts.tile ? ('tile' as const) : ('stretch' as const),

    ...(opts.tile ? { tile: { tx: 0, ty: 0, sx: 1, sy: 1, algn: 'tl' } } : {}),
  }
  if (grp && child) {
    if (!patchGroupChildXml(grp, child, (xml) => patchElementFill(xml, { rawFillXml }))) return null
    ;(child as TextElement).fill = model
  } else if (el) {
    const xml = patchAnchorXml(
      el,
      patchedElementXml(el),
      (x) => patchElementFill(x, { rawFillXml }),
      true,
    )
    el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
    el.dirtyPPr = undefined
    el.anchor.originalXml = xml
    ;(el as TextElement).fill = model
  }
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return mediaPath
}

export function setElementRedaction(slide: Slide, sourceId: string, label: string | null): boolean {
  const el = slide.elements.find((e) => e.id === sourceId && e.type === 'picture')
  if (!el) return false
  const pic = el as import('./types').PictureElement
  const clean = (label ?? '').trim()
  const next = clean
    ? syncRedactExt(patchedElementXml(el), 'p:spPr', clean)
    : stripRedactExt(patchedElementXml(el))
  if (next === patchedElementXml(el)) return false
  if (clean) pic.redact = clean
  else delete pic.redact
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtySrcRect = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = next
  slide.structureDirty = true
  return true
}

export function setPictureOpacity(slide: Slide, sourceId: string, opacity: number): boolean {
  const el = slide.elements.find((e) => e.id === sourceId && e.type === 'picture')
  if (!el) return false
  const pic = el as import('./types').PictureElement
  let xml = patchedElementXml(el)
  xml = xml.replace(/<a:alphaModFix\b[^>]*\/>|<a:alphaModFix\b[^>]*>[\s\S]*?<\/a:alphaModFix>/, '')
  const v = Math.max(0, Math.min(1, opacity))
  if (v < 0.999) {
    const amt = `<a:alphaModFix amt="${Math.round(v * 100000)}"/>`
    if (/<a:blip\b[^>]*\/>/.test(xml)) {
      xml = xml.replace(/<a:blip\b([^>]*)\/>/, `<a:blip$1>${amt}</a:blip>`)
    } else if (/<a:blip\b[^>]*>/.test(xml)) {
      xml = xml.replace(/(<a:blip\b[^>]*>)/, `$1${amt}`)
    } else {
      return false
    }
    pic.opacity = v
  } else {
    delete pic.opacity
  }
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtySrcRect = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  slide.structureDirty = true
  return true
}

export function replacePictureBytes(
  opened: OpenedPptx,
  slide: Slide,
  sourceId: string,
  bytes: Uint8Array,
  ext: string,
  opts?: { keepSrcRect?: boolean },
): boolean {
  const el = slide.elements.find((e) => e.id === sourceId && e.type === 'picture')
  if (!el) return false
  const pic = el as import('./types').PictureElement
  let xml = patchedElementXml(el)
  const blip = /<a:blip\b[^>]*\/?>/.exec(xml)
  if (!blip) return false
  const previousXml = patchSlideXml(slide)
  const added = addImageMediaAndRel(opened, slide, bytes, ext)
  if (!added) return false
  let tag = blip[0]
  const previousRId = /r:embed="([^"]*)"/.exec(tag)?.[1]

  if (/r:embed="/.test(tag))
    tag = tag.replace(/r:embed="[^"]*"/, `r:embed="${added.rid}"`).replace(/\s+r:link="[^"]*"/, '')
  else if (/r:link="/.test(tag)) tag = tag.replace(/r:link="[^"]*"/, `r:embed="${added.rid}"`)
  else tag = tag.replace(/<a:blip\b/, `<a:blip r:embed="${added.rid}"`)
  xml = xml.slice(0, blip.index) + tag + xml.slice(blip.index + blip[0].length)

  if (pic.model3d && previousRId) {
    xml = xml.replace(
      new RegExp(`(<am3d:blip\\b[^>]*\\br:embed=")${previousRId}"`),
      `$1${added.rid}"`,
    )
  }

  xml = xml
    .replace(/<a:ext\b[^>]*>\s*<\w+:svgBlip\b[\s\S]*?<\/a:ext>/, '')
    .replace(/<a:extLst>\s*<\/a:extLst>/, '')
  if (!opts?.keepSrcRect) {
    xml = xml.replace(/<a:srcRect\b[^>]*\/>|<a:srcRect\b[^>]*>[\s\S]*?<\/a:srcRect>/, '')
    delete pic.srcRect
  }
  pic.mediaRef = added.mediaPath
  delete pic.dataUrl
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtySrcRect = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return true
}

const SLIDE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'
const SLIDE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'

function nextSlidePath(archive: PackageArchive): string {
  let maxNum = 0
  for (const path of archive.entries.keys()) {
    const m = /^ppt\/slides\/slide(\d+)\.xml$/.exec(path)
    if (m) maxNum = Math.max(maxNum, Number(m[1]))
  }
  return `ppt/slides/slide${maxNum + 1}.xml`
}

function registerNewSlide(opened: OpenedPptx, sourceIndex: number, newPath: string): Slide | null {
  const { deck, archive } = opened
  const src = deck.slides[sourceIndex]
  if (!src) return null

  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (ct) {
    const override = `<Override PartName="/${newPath}" ContentType="${SLIDE_CONTENT_TYPE}"/>`
    archive.entries.set(
      ctPath,
      Buffer.from(
        ct.replace('</Types>', () => `${override}</Types>`),
        'utf8',
      ),
    )
  }

  const presRelsPath = 'ppt/_rels/presentation.xml.rels'
  const presRels = archive.readText(presRelsPath)
  const presPath = 'ppt/presentation.xml'
  const pres = archive.readText(presPath)
  if (!presRels || !pres) return null
  const maxRid = maxRelationshipIdNumber(presRels)
  const newRid = `rId${maxRid + 1}`
  const relXml = `<Relationship Id="${newRid}" Type="${SLIDE_REL_TYPE}" Target="${newPath.slice('ppt/'.length)}"/>`
  archive.entries.set(
    presRelsPath,
    Buffer.from(
      presRels.replace('</Relationships>', () => `${relXml}</Relationships>`),
      'utf8',
    ),
  )

  const newSldId = `<p:sldId id="${nextSlideId(pres)}" r:id="${newRid}"/>`

  const srcRid = [...archive.readRels(presPath).values()].find(
    (r) => resolveTarget(presPath, r.target) === src.path,
  )?.id
  const srcTag = srcRid
    ? new RegExp(`<p:sldId\\s[^>]*r:id="${srcRid}"[^>]*/>`).exec(pres)?.[0]
    : undefined
  const nextPres = srcTag
    ? pres.replace(srcTag, () => `${srcTag}${newSldId}`)
    : pres.replace('</p:sldIdLst>', () => `${newSldId}</p:sldIdLst>`)
  archive.entries.set(presPath, Buffer.from(nextPres, 'utf8'))

  const slide = parseSlideFromArchive(archive, newPath)
  if (!slide) return null
  deck.slides.splice(sourceIndex + 1, 0, slide)
  return slide
}

export function duplicateSlide(
  opened: OpenedPptx,
  sourceIndex: number,
  opts?: { clearText?: boolean },
): Slide | null {
  const { deck, archive } = opened
  const src = deck.slides[sourceIndex]
  if (!src) return null

  const newPath = nextSlidePath(archive)
  archive.entries.set(newPath, Buffer.from(patchSlideXml(src), 'utf8'))

  const srcRels = archive.readText(relsPathFor(src.path))
  if (srcRels) {
    const cleaned = srcRels.replace(/<Relationship\s[^>]*\/notesSlide"[^>]*\/>/g, '')
    archive.entries.set(relsPathFor(newPath), Buffer.from(cleaned, 'utf8'))
  }

  const slide = registerNewSlide(opened, sourceIndex, newPath)
  if (!slide) return null
  if (opts?.clearText) {
    for (const el of slide.elements) {
      if ((el.type === 'text' || el.type === 'shape') && (el as TextElement).text) {
        ;(el as TextElement).text!.paragraphs = [{ runs: [{ text: '' }] }]
        el.dirty = true
      }
    }
  }
  return slide
}

export function copySlide(opened: OpenedPptx, sourceIndex: number): SlideBundle | null {
  const slide = opened.deck.slides[sourceIndex]
  if (!slide) return null
  return collectSlideBundle(opened.archive, slide.path, patchSlideXml(slide))
}

export function pasteSlide(
  opened: OpenedPptx,
  afterIndex: number,
  bundle: SlideBundle,
  opts?: { keepSourceFormatting?: boolean },
): Slide | null {
  const { deck, archive } = opened
  if (deck.slides.length === 0) return null
  const anchorIndex = Math.min(Math.max(afterIndex, -1), deck.slides.length - 1)
  const neighbour = deck.slides[anchorIndex] ?? deck.slides[0]
  const layoutPath =
    (opts?.keepSourceFormatting ? importSourceLayout(archive, bundle) : null) ??
    chooseLayout(archive, bundle, neighbour?.path)
  if (!layoutPath) return null

  const newPath = nextSlidePath(archive)
  const relsXml = materializeSlideBundle(archive, bundle, newPath, layoutPath)
  archive.entries.set(newPath, Buffer.from(bundle.slideXml, 'utf8'))
  archive.entries.set(relsPathFor(newPath), Buffer.from(relsXml, 'utf8'))

  if (anchorIndex < 0) {

    const slide = registerNewSlide(opened, 0, newPath)
    if (slide) moveSlide(opened, deck.slides.indexOf(slide), 0)
    return slide
  }
  return registerNewSlide(opened, anchorIndex, newPath)
}

export function insertBlankSlide(opened: OpenedPptx, sourceIndex: number): Slide | null {
  const { deck, archive } = opened
  const src = deck.slides[sourceIndex]
  if (!src) return null

  const newPath = nextSlidePath(archive)
  archive.entries.set(newPath, Buffer.from(BLANK_SLIDE_XML, 'utf8'))

  const layout = [...archive.readRels(src.path).values()].find((r) =>
    r.type.endsWith('/slideLayout'),
  )
  const rels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    (layout
      ? `<Relationship Id="rId1" Type="${layout.type}" Target="${escapeXmlAttr(layout.target)}"/>`
      : '') +
    '</Relationships>'
  archive.entries.set(relsPathFor(newPath), Buffer.from(rels, 'utf8'))

  return registerNewSlide(opened, sourceIndex, newPath)
}

/** Replaces the examples with the template appearance of a range of planned pages. */
export function reserveTemplateSlides(
  opened: OpenedPptx,
  pageCount: number,
  firstPageIndex = 0,
): boolean {
  const { deck, archive } = opened
  const examples = [...deck.slides]
  if (
    !examples.length || !Number.isSafeInteger(pageCount) || pageCount < 1 ||
    !Number.isSafeInteger(firstPageIndex) || firstPageIndex < 0
  ) return false
  const frames = Array.from({ length: pageCount }, (_, index) => {
    const pageIndex = firstPageIndex + index
    return templateSlideFrame(opened, examples[Math.min(pageIndex, examples.length - 1)]!, pageIndex + 1)
  })
  if (frames.some((frame) => !frame)) return false
  for (const frame of frames) {
    const newPath = nextSlidePath(archive)
    archive.entries.set(newPath, Buffer.from(frame!.xml, 'utf8'))
    archive.entries.set(relsPathFor(newPath), Buffer.from(frame!.relsXml, 'utf8'))
    if (!registerNewSlide(opened, deck.slides.length - 1, newPath)) return false
  }
  for (let index = examples.length - 1; index >= 0; index--) {
    if (!deleteSlide(opened, index)) return false
  }
  if (getSections(opened).length) setSections(opened, [])
  const presentationPath = 'ppt/presentation.xml'
  const presentation = archive.readText(presentationPath)
  const withoutExampleShows = presentation?.replace(/<p:custShowLst\b[^>]*>[\s\S]*?<\/p:custShowLst>/, '')
  if (withoutExampleShows && withoutExampleShows !== presentation)
    archive.entries.set(presentationPath, Buffer.from(withoutExampleShows, 'utf8'))
  return true
}

const IMAGE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const LAYOUT_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'
const MEDIA_REL_SUFFIXES = ['/image', '/video', '/audio', '/media']

function nextMediaPath(archive: PackageArchive, ext: string): string {
  let maxNum = 0
  for (const path of archive.entries.keys()) {
    const m = /^ppt\/media\/merged(\d+)\./.exec(path)
    if (m) maxNum = Math.max(maxNum, Number(m[1]))
  }
  return `ppt/media/merged${maxNum + 1}.${ext}`
}

function ensureDefaultContentType(archive: PackageArchive, ext: string, contentType: string): void {
  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (!ct) return
  if (new RegExp(`<Default\\s[^>]*Extension="${ext}"`, 'i').test(ct)) return

  const def = `<Default Extension="${ext}" ContentType="${contentType}"/>`
  archive.entries.set(
    ctPath,
    Buffer.from(
      ct.replace('</Types>', () => `${def}</Types>`),
      'utf8',
    ),
  )
}

const MIME_BY_EXT: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
}

export async function mergeSlideFromPptx(
  target: OpenedPptx,
  sourceBytes: Uint8Array,
  opts: MergeSlideOptions = {},
): Promise<Slide | null> {
  const source = await extractMergeSlideSource(sourceBytes)
  return source ? mergeSlideFromSource(target, source, opts) : null
}

export interface MergeSlideOptions {

  layoutFrom?: Slide
}

export interface MergeSlideSource {
  srcSlidePath: string
  slideXml: string
  rels: Relationship[]

  media: Array<{ path: string; bytes: Uint8Array }>

  layoutChain: Array<{ path: string; bytes: Uint8Array; rels?: Uint8Array }>
}

export async function extractMergeSlideSource(
  sourceBytes: Uint8Array,
): Promise<MergeSlideSource | null> {
  const src = await PackageArchive.open(sourceBytes)
  const { slidePaths } = src.readPresentation()
  const srcSlidePath = slidePaths[0]
  if (!srcSlidePath) return null
  const slideXml = src.readText(srcSlidePath)
  if (slideXml == null) return null
  const rels = [...src.readRels(srcSlidePath).values()]
  const media: MergeSlideSource['media'] = []
  for (const rel of rels) {
    if (!MEDIA_REL_SUFFIXES.some((s) => rel.type.endsWith(s))) continue
    const path = resolveTarget(srcSlidePath, rel.target)
    const bytes = src.readBytes(path)
    if (bytes) media.push({ path, bytes })
  }
  const layoutChain: MergeSlideSource['layoutChain'] = []
  const chain = src.resolveSlideChain(srcSlidePath)
  for (const p of [chain.layoutPath, chain.masterPath, chain.themePath]) {
    if (!p) continue
    const bytes = src.readBytes(p)
    if (!bytes) continue
    const relsBytes = src.readBytes(relsPathFor(p))
    layoutChain.push({ path: p, bytes, ...(relsBytes ? { rels: relsBytes } : {}) })
  }
  return { srcSlidePath, slideXml, rels, media, layoutChain }
}

export function mergeSlideFromSource(
  target: OpenedPptx,
  source: MergeSlideSource,
  opts: MergeSlideOptions = {},
): Slide | null {
  const { deck, archive } = target
  let slideXml = source.slideXml
  const mediaByPath = new Map(source.media.map((m) => [m.path, m.bytes]))

  const anchorSlide = opts.layoutFrom ?? deck.slides[deck.slides.length - 1]
  const layoutTarget = anchorSlide
    ? [...archive.readRels(anchorSlide.path).values()].find((r) => r.type.endsWith('/slideLayout'))
        ?.target
    : undefined

  const newPath = nextSlidePath(archive)
  const newRelsLines: string[] = []
  let ridSeq = 0
  const nextRid = () => `rId${++ridSeq}`

  for (const rel of source.rels) {
    if (MEDIA_REL_SUFFIXES.some((s) => rel.type.endsWith(s))) {

      const srcMediaPath = resolveTarget(source.srcSlidePath, rel.target)
      const bytes = mediaByPath.get(srcMediaPath)
      if (!bytes) continue
      const ext = (srcMediaPath.split('.').pop() || 'png').toLowerCase()
      const destPath = nextMediaPath(archive, ext)
      archive.entries.set(destPath, bytes)
      ensureDefaultContentType(archive, ext, MIME_BY_EXT[ext] ?? 'application/octet-stream')
      const oldRid = rel.id
      const newRid = nextRid()

      slideXml = slideXml.replace(
        new RegExp(`(r:(?:embed|link)=")${oldRid}(")`, 'g'),
        `$1${newRid}$2`,
      )
      const relTarget = '../media/' + destPath.slice('ppt/media/'.length)
      newRelsLines.push(
        `<Relationship Id="${newRid}" Type="${IMAGE_REL_TYPE}" Target="${escapeXmlAttr(relTarget)}"/>`,
      )
    } else if (rel.type.endsWith('/slideLayout')) {

      const t = layoutTarget ?? rel.target
      newRelsLines.push(
        `<Relationship Id="${nextRid()}" Type="${LAYOUT_REL_TYPE}" Target="${escapeXmlAttr(t)}"/>`,
      )

      if (!layoutTarget) importLayoutChain(archive, source)
    }

  }

  archive.entries.set(newPath, Buffer.from(slideXml, 'utf8'))
  const relsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    newRelsLines.join('') +
    '</Relationships>'
  archive.entries.set(relsPathFor(newPath), Buffer.from(relsXml, 'utf8'))

  return registerNewSlide(target, deck.slides.length - 1, newPath)
}

function importLayoutChain(archive: PackageArchive, source: MergeSlideSource): void {
  for (const part of source.layoutChain) {
    if (!archive.has(part.path)) archive.entries.set(part.path, part.bytes)
    const rp = relsPathFor(part.path)
    if (part.rels && !archive.has(rp)) archive.entries.set(rp, part.rels)
  }
}

export function insertSlideWithLayout(
  opened: OpenedPptx,
  sourceIndex: number,
  layoutPath: string,
): Slide | null {
  const newPath = prepareInsertSlideWithLayout(opened.archive, opened.deck, sourceIndex, layoutPath)
  if (!newPath) return null
  const slide = parseSlideFromArchive(opened.archive, newPath)
  if (!slide) return null

  opened.deck.slides.splice(sourceIndex + 1, 0, slide)
  return slide
}

export function deleteSlide(opened: OpenedPptx, index: number): boolean {
  const { deck, archive } = opened
  const slide = deck.slides[index]
  if (!slide || deck.slides.length <= 1) return false

  const presPath = 'ppt/presentation.xml'
  const presRelsPath = 'ppt/_rels/presentation.xml.rels'
  const pres = archive.readText(presPath)
  const presRels = archive.readText(presRelsPath)
  if (!pres || !presRels) return false
  const rid = [...archive.readRels(presPath).values()].find(
    (r) => resolveTarget(presPath, r.target) === slide.path,
  )?.id
  if (!rid) return false

  const sldTag = new RegExp(`<p:sldId\\s[^>]*r:id=["']${rid}["'][^>]*/>`).exec(pres)?.[0]
  if (!sldTag) return false
  archive.entries.set(presPath, Buffer.from(pres.replace(sldTag, ''), 'utf8'))
  const relTag = new RegExp(`<Relationship\\s[^>]*Id=["']${rid}["'][^>]*/>`).exec(presRels)?.[0]
  if (relTag) {
    archive.entries.set(presRelsPath, Buffer.from(presRels.replace(relTag, ''), 'utf8'))
  }

  removePartWithOwnedResources(archive, slide.path)
  deck.slides.splice(index, 1)
  return true
}

export type ReorderDirection = 'front' | 'back' | 'forward' | 'backward'

export function reorderElement(slide: Slide, elementId: string, dir: ReorderDirection): boolean {
  const idx = slide.elements.findIndex((e) => e.id === elementId)
  if (idx < 0) return false
  const to =
    dir === 'front'
      ? slide.elements.length - 1
      : dir === 'back'
        ? 0
        : dir === 'forward'
          ? idx + 1
          : idx - 1
  if (to === idx || to < 0 || to >= slide.elements.length) return false
  const [el] = slide.elements.splice(idx, 1)
  slide.elements.splice(to, 0, el!)
  slide.structureDirty = true
  return true
}

export function materializeSlide(opened: OpenedPptx, slideIndex: number): Slide | null {
  const { deck, archive } = opened
  const slide = deck.slides[slideIndex]
  if (!slide) return null
  archive.entries.set(slide.path, Buffer.from(patchSlideXml(slide), 'utf8'))
  const fresh = parseSlideFromArchive(archive, slide.path)
  if (!fresh) return null

  if (slideIsDirty(slide)) fresh.structureDirty = true
  deck.slides[slideIndex] = fresh
  return fresh
}

export type ConnectionSide = 'top' | 'left' | 'bottom' | 'right'

const ELLIPSE_SIDES: Record<ConnectionSide, number> = { top: 0, left: 2, bottom: 4, right: 6 }
const RECT_SIDES: Record<ConnectionSide, number> = { top: 0, left: 1, bottom: 2, right: 3 }

export function connectionSiteForSide(el: SlideElement, side: ConnectionSide): number {
  const prst = el.type === 'shape' || el.type === 'picture' ? el.presetGeometry : undefined
  return (prst === 'ellipse' ? ELLIPSE_SIDES : RECT_SIDES)[side]
}

function connectionSiteLocal(el: SlideElement, idx: number): { u: number; v: number } {
  const prst = el.type === 'shape' || el.type === 'picture' ? el.presetGeometry : undefined
  const sides = prst === 'ellipse' ? ELLIPSE_SIDES : RECT_SIDES
  if (idx === sides.top) return { u: 0.5, v: 0 }
  if (idx === sides.left) return { u: 0, v: 0.5 }
  if (idx === sides.bottom) return { u: 0.5, v: 1 }
  if (idx === sides.right) return { u: 1, v: 0.5 }
  if (prst === 'ellipse' && idx >= 1 && idx <= 7) {

    const k = 0.1464
    const left = idx === 1 || idx === 3
    const top = idx === 1 || idx === 7
    return { u: left ? k : 1 - k, v: top ? k : 1 - k }
  }
  return { u: 0.5, v: 0.5 }
}

function connectionPoint(el: SlideElement, idx: number): { x: number; y: number } {
  const t = el.transform
  const o = t.offset
  const site = connectionSiteLocal(el, idx)
  const dx = ((t.flipH ? 1 - site.u : site.u) - 0.5) * o.cx
  const dy = ((t.flipV ? 1 - site.v : site.v) - 0.5) * o.cy
  const cxx = o.x + o.cx / 2
  const cyy = o.y + o.cy / 2
  const rad = ((t.rot ?? 0) / 60000) * (Math.PI / 180)
  if (rad === 0) return { x: cxx + dx, y: cyy + dy }
  const cos = Math.cos(rad)
  const sin = Math.sin(rad)
  return { x: cxx + dx * cos - dy * sin, y: cyy + dx * sin + dy * cos }
}

export function updateConnectorsForMoved(slide: Slide, movedIds: string[]): number {
  const movedSpids = new Set<number>()
  for (const id of movedIds) {
    const el = slide.elements.find((e) => e.id === id)
    const spid = el ? elementSpid(el) : null
    if (spid != null) movedSpids.add(spid)
  }
  if (!movedSpids.size) return 0
  const bySpid = new Map<number, SlideElement>()
  for (const e of slide.elements) {
    const spid = elementSpid(e)
    if (spid != null) bySpid.set(spid, e)
  }
  let n = 0
  for (const el of slide.elements) {
    const cxn = el.connection
    if (!cxn) continue
    if (!((cxn.start && movedSpids.has(cxn.start.id)) || (cxn.end && movedSpids.has(cxn.end.id))))
      continue
    const t = el.transform
    const o = t.offset
    const curStart = { x: t.flipH ? o.x + o.cx : o.x, y: t.flipV ? o.y + o.cy : o.y }
    const curEnd = { x: t.flipH ? o.x : o.x + o.cx, y: t.flipV ? o.y : o.y + o.cy }
    const stTarget = cxn.start ? bySpid.get(cxn.start.id) : undefined
    const endTarget = cxn.end ? bySpid.get(cxn.end.id) : undefined
    const p1 = stTarget ? connectionPoint(stTarget, cxn.start!.idx) : curStart
    const p2 = endTarget ? connectionPoint(endTarget, cxn.end!.idx) : curEnd
    t.offset = {
      x: Math.round(Math.min(p1.x, p2.x)),
      y: Math.round(Math.min(p1.y, p2.y)),
      cx: Math.round(Math.abs(p2.x - p1.x)),
      cy: Math.round(Math.abs(p2.y - p1.y)),
    }
    t.flipH = p1.x > p2.x
    t.flipV = p1.y > p2.y
    el.dirtyTransform = true
    n++
  }
  return n
}

export function setElementConnection(
  slide: Slide,
  elementId: string,
  patch: {
    start?: { id: number; idx: number } | null
    end?: { id: number; idx: number } | null
  },
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el) return false
  let xml = patchedElementXml(el)

  xml = xml.replace(/<p:cNvCxnSpPr([^>]*)\/>/, '<p:cNvCxnSpPr$1></p:cNvCxnSpPr>')
  const m = /<p:cNvCxnSpPr([^>]*)>([\s\S]*?)<\/p:cNvCxnSpPr>/.exec(xml)
  if (!m) return false
  const curSt = /<a:stCxn\b[^>]*\/>/.exec(m[2]!)?.[0] ?? ''
  const curEnd = /<a:endCxn\b[^>]*\/>/.exec(m[2]!)?.[0] ?? ''
  let rest = m[2]!.replace(/<a:stCxn\b[^>]*\/>|<a:endCxn\b[^>]*\/>/g, '')

  let locks = ''
  const lockM = /<a:cxnSpLocks\b[^>]*(?:\/>|>[\s\S]*?<\/a:cxnSpLocks>)/.exec(rest)
  if (lockM) {
    locks = lockM[0]
    rest = rest.replace(lockM[0], '')
  }
  const tag = (which: 'st' | 'end', v: { id: number; idx: number }) =>
    `<a:${which}Cxn id="${v.id}" idx="${v.idx}"/>`
  const stTag = patch.start === undefined ? curSt : patch.start ? tag('st', patch.start) : ''
  const endTag = patch.end === undefined ? curEnd : patch.end ? tag('end', patch.end) : ''
  xml =
    xml.slice(0, m.index) +
    `<p:cNvCxnSpPr${m[1]}>${locks}${stTag}${endTag}${rest}</p:cNvCxnSpPr>` +
    xml.slice(m.index + m[0].length)
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  const start = patch.start === undefined ? el.connection?.start : (patch.start ?? undefined)
  const end = patch.end === undefined ? el.connection?.end : (patch.end ?? undefined)
  el.connection =
    start || end ? { ...(start ? { start } : {}), ...(end ? { end } : {}) } : undefined
  slide.structureDirty = true
  return true
}

function phSlotKey(type: string, idx: string): string {
  return type === 'title' || type === 'ctrTitle' ? 'title' : `body:${idx}`
}

export function setSlideLayout(
  opened: OpenedPptx,
  slideIndex: number,
  layoutPath: string,
): Slide | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  if (!opened.archive.readText(layoutPath)) return null
  const relsPath = relsPathFor(slide.path)
  const rels = opened.archive.readText(relsPath)
  if (!rels) return null
  const relTarget = `../${layoutPath.slice('ppt/'.length)}`
  const existing = new RegExp(
    `<Relationship\\b[^>]*Type="${LAYOUT_REL_TYPE}"[^>]*/>|<Relationship\\b[^>]*/>`,
    'g',
  )
  let next: string | null = null
  for (const m of rels.matchAll(existing)) {
    if (!m[0].includes('slideLayout')) continue
    next =
      rels.slice(0, m.index) +
      m[0].replace(/\bTarget="[^"]*"/, `Target="${escapeXmlAttr(relTarget)}"`) +
      rels.slice(m.index! + m[0].length)
    break
  }
  if (!next) {
    const maxRid = maxRelationshipIdNumber(rels)
    next = rels.replace(
      '</Relationships>',
      `<Relationship Id="rId${maxRid + 1}" Type="${LAYOUT_REL_TYPE}" Target="${escapeXmlAttr(relTarget)}"/></Relationships>`,
    )
  }
  opened.archive.entries.set(relsPath, Buffer.from(next, 'utf8'))

  const layoutPhs = parseLayoutPlaceholders(opened.archive.readText(layoutPath) ?? '')
  const taken = new Set<string>()
  let maxId = 1
  for (const el of slide.elements) {
    const xml = patchedElementXml(el)
    const m = /<p:ph\b([^>]*?)\/?>/.exec(xml)
    const type = m ? (/\btype="([^"]*)"/.exec(m[1]!)?.[1] ?? '') : ''

    if (m && !['ftr', 'sldNum', 'dt'].includes(type))
      taken.add(phSlotKey(type, /\bidx="([^"]*)"/.exec(m[1]!)?.[1] ?? ''))
    for (const idm of xml.matchAll(/<p:cNvPr\s[^>]*\bid=["'](\d+)["']/g))
      maxId = Math.max(maxId, Number(idm[1]))
  }
  const missing = layoutPhs.filter((ph) => !taken.has(phSlotKey(ph.type, ph.idx)))
  if (missing.length) {
    const r = appendRawElements(
      opened,
      slideIndex,
      missing.map((ph, i) => placeholderSpXml(ph, maxId + 1 + i)),
    )
    if (r) return r.slide
  }
  return materializeSlide(opened, slideIndex)
}

export function resetSlideLayout(opened: OpenedPptx, slideIndex: number): Slide | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  let changed = false
  for (const el of slide.elements) {
    if (!el.placeholder || (el.type !== 'text' && el.type !== 'shape')) continue
    const xml = patchedElementXml(el)

    const stripped = xml.replace(/<a:xfrm\b[^>]*>[\s\S]*?<\/a:xfrm>/, '')
    if (stripped === xml) continue
    el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
    el.dirtyPPr = undefined
    el.anchor.originalXml = stripped
    changed = true
  }
  if (!changed) return slide
  slide.structureDirty = true
  return materializeSlide(opened, slideIndex)
}

export function setSlideSize(opened: OpenedPptx, cx: number, cy: number): boolean {
  const { deck, archive } = opened
  const old = deck.size
  if (old.cx === cx && old.cy === cy) return false
  const presPath = 'ppt/presentation.xml'
  const pres = archive.readText(presPath)
  if (!pres) return false
  const sldSz = /<p:sldSz\b[^>]*?\/?>/.exec(pres)?.[0]
  if (!sldSz) return false

  const hasCx = /\bcx=["']\d+["']/.test(sldSz)
  const hasCy = /\bcy=["']\d+["']/.test(sldSz)
  if (!hasCx && !hasCy) return false
  const next = pres.replace(sldSz, () =>
    sldSz.replace(/\bcx=["']\d+["']/, `cx="${cx}"`).replace(/\bcy=["']\d+["']/, `cy="${cy}"`),
  )
  archive.entries.set(presPath, Buffer.from(next, 'utf8'))
  deck.size = { cx, cy }

  const sx = cx / old.cx
  const sy = cy / old.cy
  const scaleOffset = (o: { x: number; y: number; cx: number; cy: number }) => {
    o.x = Math.round(o.x * sx)
    o.y = Math.round(o.y * sy)
    o.cx = Math.round(o.cx * sx)
    o.cy = Math.round(o.cy * sy)
  }
  for (const slide of deck.slides) {
    for (const el of slide.elements) {
      const o = el.transform.offset
      if (!o.cx && !o.cy) continue
      scaleOffset(o)
      el.dirtyTransform = true
    }
  }

  for (const part of listMasterParts(archive)) {
    const partSlide = parseMasterPart(archive, part.partPath)
    if (!partSlide) continue
    let touched = false
    for (const el of partSlide.elements) {
      const o = el.transform.offset
      if (!o.cx && !o.cy) continue
      scaleOffset(o)
      el.dirtyTransform = true
      touched = true
    }
    if (touched) archive.entries.set(part.partPath, Buffer.from(patchSlideXml(partSlide), 'utf8'))
  }
  deck.slides.forEach((_, i) => materializeSlide(opened, i))
  return true
}

export function appendRawElements(
  opened: OpenedPptx,
  slideIndex: number,
  xmls: string[],
): { slide: Slide; elementIds: string[] } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide || !xmls.length) return null
  const before = slide.elements.length
  for (const xml of xmls) {
    slide.elements.push({
      id: `rawnew_${slide.elements.length}`,
      type: 'passthrough',
      kind: 'unknown',
      anchor: { spIndex: slide.elements.length, originalXml: xml, range: [0, 0] },
      transform: { offset: { x: 0, y: 0, cx: 0, cy: 0 }, rot: 0, flipH: false, flipV: false },
    })
  }
  slide.structureDirty = true
  const fresh = materializeSlide(opened, slideIndex)
  if (!fresh) return null
  return { slide: fresh, elementIds: fresh.elements.slice(before).map((e) => e.id) }
}

export function addTable(
  opened: OpenedPptx,
  slideIndex: number,
  opts: NewTableOptions,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  const r = appendRawElements(opened, slideIndex, [buildTableXml(slide, opts)])
  return r ? { slide: r.slide, elementId: r.elementIds[r.elementIds.length - 1]! } : null
}

function gridColSpans(xml: string): Array<{ start: number; end: number; open: string }> {
  const spans: Array<{ start: number; end: number; open: string }> = []
  const re = /<a:gridCol\b[^>]*?(\/)?>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if (m[1]) {
      spans.push({ start: m.index, end: m.index + m[0].length, open: m[0] })
    } else {
      const close = xml.indexOf('</a:gridCol>', re.lastIndex)
      if (close < 0) break
      const end = close + '</a:gridCol>'.length
      spans.push({ start: m.index, end, open: m[0] })
      re.lastIndex = end
    }
  }
  return spans
}

function nthTagSpan(xml: string, tag: string, n: number): { start: number; end: number } | null {
  const openRe = new RegExp(`<${tag}(?:\\s[^>]*)?>`, 'g')
  let m: RegExpExecArray | null
  let i = 0
  while ((m = openRe.exec(xml)) !== null) {
    const close = xml.indexOf(`</${tag}>`, openRe.lastIndex)
    if (close < 0) return null
    const end = close + `</${tag}>`.length
    if (i === n) return { start: m.index, end }
    i++
    openRe.lastIndex = end
  }
  return null
}

export function editTableCellText(
  slide: Slide,
  elementId: string,
  row: number,
  col: number,
  paragraphs: Paragraph[],
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  const table = el as TableElement
  const cell = table.rows[row]?.[col]
  if (!cell || cell.merged) return false

  const xml = el.anchor.originalXml
  const tr = nthTagSpan(xml, 'a:tr', row)
  if (!tr) return false
  const trXml = xml.slice(tr.start, tr.end)
  const tc = nthTagSpan(trXml, 'a:tc', col)
  if (!tc) return false
  const tcXml = trXml.slice(tc.start, tc.end)

  const txOpen = /<a:txBody(\s[^>]*)?>/.exec(tcXml)
  const txEnd = tcXml.lastIndexOf('</a:txBody>')
  if (!txOpen || txEnd < 0) return false
  const inner = tcXml.slice(txOpen.index + txOpen[0].length, txEnd)
  const bodyPr =
    /<a:bodyPr\b(?:[^>]*?)(?:\/>|>[\s\S]*?<\/a:bodyPr>)/.exec(inner)?.[0] ?? '<a:bodyPr/>'
  const lstStyle = /<a:lstStyle\b(?:[^>]*?)(?:\/>|>[\s\S]*?<\/a:lstStyle>)/.exec(inner)?.[0] ?? ''
  const paras = (paragraphs.length ? paragraphs : [{ runs: [{ text: '' }] }])
    .map((p) => generateParagraphXml(p))
    .join('')

  const newTc =
    tcXml.slice(0, txOpen.index + txOpen[0].length) + bodyPr + lstStyle + paras + tcXml.slice(txEnd)
  const newTr = trXml.slice(0, tc.start) + newTc + trXml.slice(tc.end)
  el.anchor.originalXml = xml.slice(0, tr.start) + newTr + xml.slice(tr.end)

  cell.text = {
    ...(cell.text ?? { insets: { l: 91440, r: 91440, t: 45720, b: 45720 } }),
    paragraphs,
  }
  slide.structureDirty = true
  return true
}

export function editTableStyle(slide: Slide, elementId: string, edit: TableStyleEdit): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  el.anchor.originalXml = patchTableStyleXml(el.anchor.originalXml, edit)
  slide.structureDirty = true
  return true
}

export function ensureTableStylePart(
  opened: OpenedPptx,
  styleId: string,
  styleDefXml: string,
): void {
  const { archive } = opened
  const path = 'ppt/tableStyles.xml'
  const existing = archive.readText(path)
  const next = ensureTableStyleXml(existing, styleId, styleDefXml)
  if (existing === next) return
  archive.entries.set(path, Buffer.from(next, 'utf8'))
  if (existing) return
  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (ct && !hasContentTypeOverride(ct, path)) {
    archive.entries.set(
      ctPath,
      Buffer.from(
        ct.replace(
          '</Types>',
          `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/></Types>`,
        ),
        'utf8',
      ),
    )
  }
  const presRelsPath = 'ppt/_rels/presentation.xml.rels'
  const presRels = archive.readText(presRelsPath)
  if (presRels && !presRels.includes('/relationships/tableStyles"')) {
    const maxRid = maxRelationshipIdNumber(presRels)
    const rel = `<Relationship Id="rId${maxRid + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>`
    archive.entries.set(
      presRelsPath,
      Buffer.from(presRels.replace('</Relationships>', rel + '</Relationships>'), 'utf8'),
    )
  }
}

export function editChartElement(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  patch: {
    kind?: NewChartKind

    barDir?: 'col' | 'bar'
    categories?: string[]
    series?: Array<{ name: string; values: number[] }>
    title?: string

    textColor?: string
    fontSizePt?: number
    fontFamily?: string
    colorScheme?: string[]
    legendPos?: 'b' | 't' | 'r' | 'l' | 'none'
    dataLabels?: boolean
    gridlines?: boolean

    catAxisTitle?: string
    valAxisTitle?: string

    categoryAxisReversed?: boolean
    valueAxisCrosses?: 'autoZero' | 'min' | 'max'

    valueAxisMin?: number
    valueAxisMax?: number
    gapWidthPct?: number

    holeSizePct?: number

    switchRowCol?: boolean

    pointColors?: Record<number, Record<number, string | null>>
  },
): boolean {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return false
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'chart') return false
  const chartEl = el as ChartElement
  if (chartEl.descr !== 'aislides-chart') return false

  const { archive } = opened
  const relsPath = relsPathFor(slide.path)
  const rels = archive.readText(relsPath)
  if (!rels) return false

  const rIdInFrame = /r:id=["']([^"']+)["']/.exec(el.anchor.originalXml)
  if (!rIdInFrame) return false
  const rId = rIdInFrame[1]!

  const relRe = new RegExp(`Id=["']${escapeRegex(rId)}["'][^>]*Target=["']([^"']+)["']`)
  const relMatch = relRe.exec(rels)
  if (!relMatch) return false
  const chartPath = resolveTarget(slide.path, relMatch[1]!)

  const existing = chartEl.chart

  const isCombo = existing.kind === 'bar' && existing.series.some((s) => s.plotKind === 'line')
  const derivedKind: NewChartKind =
    existing.kind === 'unknown'
      ? 'bar'
      : isCombo
        ? 'comboBarLine'
        : existing.kind === 'bar'
          ? existing.grouping === 'percentStacked'
            ? 'barPercentStacked'
            : existing.grouping === 'stacked'
              ? 'barStacked'
              : existing.pseudo3D
                ? 'bar3D'
                : 'bar'
          : existing.kind === 'pie'
            ? (existing.holePct ?? 0) > 0
              ? 'doughnut'
              : existing.pseudo3D
                ? 'pie3D'
                : 'pie'
            : (existing.kind as NewChartKind)
  const kind: NewChartKind = patch.kind ?? derivedKind

  const barDir =
    patch.barDir ??
    (patch.kind == null && existing.kind === 'bar' && existing.barDir === 'bar' && !isCombo
      ? ('bar' as const)
      : undefined)
  let categories = patch.categories ?? existing.categories
  let series =
    patch.series ??
    existing.series.map((s) => ({
      name: s.name ?? '',
      values: s.values.map((v) => v ?? 0),
    }))

  let pointColors: Array<Array<string | undefined> | undefined> = existing.series.map((s) =>
    s.pointColors ? [...s.pointColors] : undefined,
  )
  if (patch.pointColors) {
    for (const [si, pts] of Object.entries(patch.pointColors)) {
      const row = (pointColors[Number(si)] ??= [])
      for (const [pi, c] of Object.entries(pts)) row[Number(pi)] = c ?? undefined
    }
  }
  if (patch.switchRowCol) {
    const cats = categories
    categories = series.map((s) => s.name)
    const transposed: typeof pointColors = cats.map((_, ci) =>
      pointColors.some((row) => row?.[ci] != null)
        ? pointColors.map((row) => row?.[ci])
        : undefined,
    )
    series = cats.map((cat, ci) => ({ name: cat, values: series.map((s) => s.values[ci] ?? 0) }))
    pointColors = transposed
  }
  const title = patch.title ?? existing.title
  const textColor = patch.textColor !== undefined ? patch.textColor : existing.defaultTextColor
  const fontSizePt = patch.fontSizePt !== undefined ? patch.fontSizePt : existing.defaultTextPt
  const fontFamily = patch.fontFamily !== undefined ? patch.fontFamily : existing.fontFamily

  const legendPos =
    patch.legendPos ??
    (existing.legendPos == null ? 'none' : existing.legendPos === 'tr' ? 'r' : existing.legendPos)
  const dataLabels = patch.dataLabels ?? !!existing.dataLabels
  const gridlines = patch.gridlines ?? !!existing.valAxis?.gridColor
  const catAxisTitle = patch.catAxisTitle ?? existing.catAxis?.title
  const valAxisTitle = patch.valAxisTitle ?? existing.valAxis?.title
  const hasValueAxis = !['pie', 'doughnut', 'pie3D'].includes(kind)
  const hasCategoryAxis = hasValueAxis && kind !== 'scatter'
  const categoryAxisReversed =
    patch.categoryAxisReversed !== undefined
      ? patch.categoryAxisReversed
      : hasCategoryAxis
        ? existing.catAxis?.reversed
        : undefined
  const valueAxisCrosses =
    patch.valueAxisCrosses !== undefined
      ? patch.valueAxisCrosses
      : hasValueAxis
        ? existing.valAxis?.crosses
        : undefined
  const valueAxisMin =
    patch.valueAxisMin !== undefined
      ? patch.valueAxisMin
      : hasValueAxis
        ? existing.valAxis?.min
        : undefined
  const valueAxisMax =
    patch.valueAxisMax !== undefined
      ? patch.valueAxisMax
      : hasValueAxis
        ? existing.valAxis?.max
        : undefined
  const gapWidthPct = patch.gapWidthPct ?? existing.gapWidthPct

  const existingColors = existing.series.map((s) => s.color)
  const colorScheme =
    patch.colorScheme ??
    (existingColors.every((c): c is string => !!c) ? existingColors : undefined)

  const holeSizePct = patch.holeSizePct ?? (existing.holePct || undefined)

  const opts: NewChartOptions = {
    kind,
    ...(title !== undefined ? { title } : {}),
    ...(textColor !== undefined ? { textColor } : {}),
    ...(fontSizePt !== undefined ? { fontSizePt } : {}),
    ...(fontFamily !== undefined ? { fontFamily } : {}),
    categories,
    series,
    offset: { x: 0, y: 0, cx: 0, cy: 0 },
    legendPos,
    dataLabels,
    gridlines,
    ...(catAxisTitle ? { catAxisTitle } : {}),
    ...(valAxisTitle ? { valAxisTitle } : {}),
    ...(categoryAxisReversed !== undefined ? { categoryAxisReversed } : {}),
    ...(valueAxisCrosses !== undefined ? { valueAxisCrosses } : {}),
    ...(valueAxisMin !== undefined ? { valueAxisMin } : {}),
    ...(valueAxisMax !== undefined ? { valueAxisMax } : {}),
    ...(gapWidthPct != null ? { gapWidthPct } : {}),
    ...(barDir ? { barDir } : {}),
    ...(pointColors.some((row) => row?.some((c) => c != null)) ? { pointColors } : {}),
    ...(colorScheme ? { colorScheme } : {}),
    ...(holeSizePct != null ? { holeSizePct } : {}),
  }
  validateChartAxisBounds(opts)
  validateChartTextColor(opts)
  validateChartTextFont(opts)
  validateChartAxisDirection(opts)
  const workbookRId = writeChartWorkbook(opened, chartPath, opts)
  archive.entries.set(chartPath, Buffer.from(buildChartSpaceXml(opts, workbookRId), 'utf8'))
  slide.structureDirty = true
  return true
}

export function markChartEditable(slide: Slide, elementId: string): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'chart') return false
  const chartEl = el as ChartElement
  if (chartEl.descr === 'aislides-chart') return true
  const xml = el.anchor.originalXml
  const m = /<p:cNvPr\b[^>]*\/?>/.exec(xml)
  if (!m) return false
  const tag = m[0].includes('descr="')
    ? m[0].replace(/descr="[^"]*"/, 'descr="aislides-chart"')
    : m[0].replace(/(\/?>)$/, ' descr="aislides-chart"$1')
  el.anchor.originalXml = xml.slice(0, m.index) + tag + xml.slice(m.index + m[0].length)
  chartEl.descr = 'aislides-chart'
  slide.structureDirty = true
  return true
}

function escapeRegex(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

export function getChartElementData(
  slide: Slide,
  elementId: string,
): {
  kind: string
  title: string
  categories: string[]
  series: Array<{ name: string; values: number[] }>
  seriesColors: Array<string | undefined>
  pointColors: Array<Array<string | undefined> | undefined>
} | null {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'chart') return null
  const chartEl = el as ChartElement
  return {
    kind: chartEl.chart.kind,
    title: chartEl.chart.title ?? '',
    categories: chartEl.chart.categories,
    series: chartEl.chart.series.map((s) => ({
      name: s.name ?? '',
      values: s.values.map((v) => v ?? 0),
    })),
    seriesColors: chartEl.chart.series.map((s) => s.color),
    pointColors: chartEl.chart.series.map((s) => (s.pointColors ? [...s.pointColors] : undefined)),
  }
}

export interface ElementFontPatch {
  fontFamily?: string
  fontSizePt?: number
  strike?: boolean
  bold?: boolean
  italic?: boolean
  underline?: boolean

  color?: string
}

export type FontSizeMap = (pt: number | undefined) => number

function applyFontPatch(
  paragraphs: Paragraph[],
  patch: ElementFontPatch,
  sizeMap?: FontSizeMap,
): void {
  for (const p of paragraphs) {

    if (!p.runs.length) p.runs.push({ text: '' })
    for (const r of p.runs) {
      if (patch.fontFamily !== undefined) {
        r.fontFamily = patch.fontFamily

        delete r.latinFont
        delete r.eaFont
        delete r.csFont
        delete r.fontImplicit
        delete r.latinFamily
      }
      if (patch.fontSizePt !== undefined || sizeMap) {
        r.fontSize = sizeMap ? sizeMap(r.fontSize) : patch.fontSizePt
        delete r.fontSizeImplicit
      }
      if (patch.strike !== undefined) {
        r.strike = patch.strike

        if (!patch.strike) {
          delete r.strikeStyle
          r.strikeExplicitNone = true
        } else {
          delete r.strikeExplicitNone
        }
      }
      if (patch.bold !== undefined) {
        r.bold = patch.bold
        delete r.boldImplicit
      }
      if (patch.italic !== undefined) {
        r.italic = patch.italic
        delete r.italicImplicit
      }
      if (patch.underline !== undefined) {
        r.underline = patch.underline
        if (!patch.underline) {
          delete r.underlineStyle
          r.underlineExplicitNone = true
        } else {
          delete r.underlineExplicitNone
        }
      }
      if (patch.color !== undefined) {
        r.color = patch.color
        delete r.colorFollowsTheme
        delete r.colorInherited
        delete r.colorNodeXml
      }
    }
  }
}

export function setElementFont(
  slide: Slide,
  elementId: string,
  patch: ElementFontPatch,
  sizeMap?: FontSizeMap,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el) return false
  const apply = (paragraphs: Paragraph[]) => applyFontPatch(paragraphs, patch, sizeMap)
  if (el.type === 'text' || el.type === 'shape') {
    const t = el as TextElement
    if (!t.text?.paragraphs.length) return false
    apply(t.text.paragraphs)
    el.dirty = true
    return true
  }
  if (el.type === 'table') {
    const table = el as TableElement
    let changed = false
    for (let r = 0; r < table.rows.length; r++) {
      const row = table.rows[r]!
      for (let c = 0; c < row.length; c++) {
        const cell = row[c]!
        if (cell.merged || !cell.text?.paragraphs.length) continue
        apply(cell.text.paragraphs)
        if (editTableCellText(slide, elementId, r, c, cell.text.paragraphs)) changed = true
      }
    }
    return changed
  }
  return false
}

export interface ReplaceOptions {
  matchCase?: boolean

  firstOnly?: boolean

  slideIndex?: number
  elementId?: string
}

const escapeRegExp = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')

export function replaceAllInDeck(
  deck: SlideDeck,
  find: string,
  replace: string,
  opts: ReplaceOptions = {},
): { count: number; changedSlides: number[] } {
  if (!find) return { count: 0, changedSlides: [] }
  const re = new RegExp(escapeRegExp(find), opts.matchCase ? 'g' : 'gi')
  let budget = opts.firstOnly ? 1 : Infinity
  let count = 0
  const changed = new Set<number>()

  const isBarrier = (r: TextRun): boolean => !!r.field || r.text === '\n'
  const segmentsOf = (p: Paragraph): TextRun[][] => {
    const segments: TextRun[][] = []
    let current: TextRun[] = []
    for (const r of p.runs) {
      if (isBarrier(r)) {
        if (current.length) segments.push(current)
        current = []
      } else if (r.text) current.push(r)
    }
    if (current.length) segments.push(current)
    return segments
  }

  const replaceInParagraphs = (paragraphs: Paragraph[]): boolean => {
    let hit = false
    for (const p of paragraphs) {
      if (budget <= 0) return hit
      for (const runs of segmentsOf(p)) {
        if (budget <= 0) return hit
        hit = replaceInRuns(runs) || hit
      }
    }
    return hit
  }

  const replaceInRuns = (runs: TextRun[]): boolean => {
    let hit = false
    let full = ''
    const ends: number[] = []
    for (const r of runs) {
      full += r.text
      ends.push(full.length)
    }
    const out = runs.map(() => '')
    const runAt = (offset: number): number => {
      for (let k = 0; k < ends.length; k++) if (offset < ends[k]!) return k
      return ends.length - 1
    }
    const keep = (from: number, to: number): void => {
      let off = from
      for (let k = 0; k < ends.length && off < to; k++) {
        const end = ends[k]!
        if (end <= off) continue
        const take = Math.min(end, to) - off
        out[k] += full.slice(off, off + take)
        off += take
      }
    }
    re.lastIndex = 0
    let cursor = 0
    let n = 0
    let m: RegExpExecArray | null
    while (budget > 0 && (m = re.exec(full)) !== null) {
      n++
      budget--
      keep(cursor, m.index)
      out[runAt(m.index)] += replace
      cursor = m.index + m[0].length
    }
    if (n > 0) {
      keep(cursor, full.length)
      for (let i = 0; i < runs.length; i++) {
        if (runs[i]!.text !== out[i]) runs[i]!.text = out[i]!
      }
      count += n
      hit = true
    }
    return hit
  }

  deck.slides.forEach((slide, si) => {
    if (budget <= 0) return
    if (opts.slideIndex != null && si !== opts.slideIndex) return
    for (const el of slide.elements) {
      if (budget <= 0) break
      if (opts.elementId != null && el.id !== opts.elementId) continue
      if ((el.type === 'text' || el.type === 'shape') && (el as TextElement).text) {
        if (replaceInParagraphs((el as TextElement).text!.paragraphs)) {
          el.dirty = true
          changed.add(si)
        }
      } else if (el.type === 'table') {
        const table = el as TableElement
        for (let ri = 0; ri < table.rows.length; ri++) {
          const row = table.rows[ri]!
          for (let ci = 0; ci < row.length; ci++) {
            const cell = row[ci]!
            if (cell.merged || !cell.text?.paragraphs.length) continue
            if (replaceInParagraphs(cell.text.paragraphs)) {
              editTableCellText(slide, el.id, ri, ci, cell.text.paragraphs)
              changed.add(si)
            }
            if (budget <= 0) break
          }
          if (budget <= 0) break
        }
      } else if (el.type === 'group') {
        for (const child of (el as GroupElement).children) {
          if (budget <= 0) break
          if ((child.type === 'text' || child.type === 'shape') && (child as TextElement).text) {
            if (replaceInParagraphs((child as TextElement).text!.paragraphs)) {
              patchGroupChildText(slide, el.id, child as TextElement)
              changed.add(si)
            }
          }
        }
      }
    }
  })
  return { count, changedSlides: [...changed].sort((a, b) => a - b) }
}

export interface ParagraphFormatPatch {

  bullet?: 'char' | 'number' | 'blip' | 'none'

  numType?: string

  startAt?: number

  bulletBlip?: { mediaRef: string; blipEmbedId: string }

  bulletChar?: string

  bulletFont?: string

  bulletHangEmu?: number

  bulletSizePct?: number

  bulletColor?: string

  lineSpacingPct?: number

  spaceBeforePt?: number
  spaceAfterPt?: number
  align?: Paragraph['align']

  rtl?: boolean

  indentDelta?: 1 | -1
}

const BULLET_HANG_EMU = 285750

export function applyParagraphFormat(
  paragraphs: Paragraph[],
  patch: ParagraphFormatPatch,
): PPrDirty {
  const dirty: PPrDirty = {}
  for (const p of paragraphs) {

    const mark = (k: keyof NonNullable<Paragraph['pPrExplicit']>) => {
      if (p.pPrExplicit) p.pPrExplicit[k] = true
    }
    if (patch.bullet) {
      if (patch.bullet === 'none') {
        p.bullet = { type: 'none' }

        p.marL = 0
        p.indent = 0
        mark('marL')
        mark('indent')
        dirty.indents = true
      } else {

        const prev = p.bullet && p.bullet.type !== 'none' ? p.bullet : undefined
        const kept = {
          ...(prev?.color ? { color: prev.color } : {}),
          ...(prev?.colorNodeXml ? { colorNodeXml: prev.colorNodeXml } : {}),
          ...(prev?.sizePct != null ? { sizePct: prev.sizePct } : {}),
          ...(prev?.sizePt != null ? { sizePt: prev.sizePt } : {}),
        }
        const font = patch.bulletChar ? patch.bulletFont : (patch.bulletFont ?? prev?.font)
        if (patch.bullet === 'number') {
          const prevNum = prev?.type === 'number' ? prev : undefined
          const startAt = patch.startAt ?? prevNum?.startAt
          p.bullet = {
            type: 'number',
            numType: patch.numType ?? prevNum?.numType ?? 'arabicPeriod',
            ...(startAt != null ? { startAt } : {}),
            ...kept,
          }
        } else if (patch.bullet === 'blip' && patch.bulletBlip) {
          p.bullet = { type: 'blip', ...patch.bulletBlip, ...kept }
        } else {
          p.bullet = {
            type: 'char',
            char: patch.bulletChar ?? '•',
            ...kept,
            ...(font ? { font } : {}),
          }
        }

        const hang = patch.bulletHangEmu ?? BULLET_HANG_EMU
        if (patch.bulletHangEmu != null || !(p.indent != null && p.indent < 0)) {
          p.marL = hang * ((p.level ?? 0) + 1)
          p.indent = -hang
          mark('marL')
          mark('indent')
          dirty.indents = true
        }
      }
      mark('bullet')
      dirty.bullet = true
    } else if (patch.bulletHangEmu != null) {

      const hasBullet = p.bullet && p.bullet.type !== 'none'
      if (hasBullet || (p.indent != null && p.indent < 0)) {
        p.marL = patch.bulletHangEmu * ((p.level ?? 0) + 1)
        p.indent = -patch.bulletHangEmu
        mark('marL')
        mark('indent')
        dirty.indents = true
      }
    }
    if (!patch.bullet && (patch.numType != null || patch.startAt != null)) {

      if (p.bullet?.type === 'number') {
        if (patch.numType != null) p.bullet.numType = patch.numType
        if (patch.startAt != null) p.bullet.startAt = patch.startAt
        mark('bullet')
        dirty.bullet = true
      }
    }
    if (patch.bulletSizePct != null || patch.bulletColor) {

      if (p.bullet && p.bullet.type !== 'none') {
        if (patch.bulletSizePct != null) {
          p.bullet.sizePct = patch.bulletSizePct
          delete p.bullet.sizePt
        }
        if (patch.bulletColor) {
          p.bullet.color = patch.bulletColor

          delete p.bullet.colorNodeXml
        }
        mark('bullet')
        dirty.bullet = true
      }
    }
    if (patch.lineSpacingPct != null) {
      p.lineHeight = patch.lineSpacingPct
      delete p.lineExact
      mark('lnSpc')
      dirty.lnSpc = true
    }
    if (patch.spaceBeforePt != null) {
      p.spaceBefore = patch.spaceBeforePt
      delete p.spaceBeforePct
      mark('spcBef')
      dirty.spcBef = true
    }
    if (patch.spaceAfterPt != null) {
      p.spaceAfter = patch.spaceAfterPt
      delete p.spaceAfterPct
      mark('spcAft')
      dirty.spcAft = true
    }
    if (patch.align) {
      p.align = patch.align
      mark('align')
      dirty.align = true
    }
    if (patch.rtl != null) {
      p.rtl = patch.rtl
      dirty.rtl = true
    }
    if (patch.indentDelta) {
      const lvl = Math.max(0, Math.min(8, (p.level ?? 0) + patch.indentDelta))
      if (lvl !== (p.level ?? 0)) {
        p.level = lvl || undefined
        dirty.level = true

        if (p.pPrExplicit?.marL && p.indent != null && p.indent < 0) {
          p.marL = -p.indent * (lvl + 1)
          dirty.indents = true
        }
      }
    }
  }
  return dirty
}

function mergePPrDirty(el: SlideElement, d: PPrDirty): void {
  if (!Object.keys(d).length) return

  const indices =
    el.dirtyPPr == null
      ? d.paraIndices
      : el.dirtyPPr.paraIndices && d.paraIndices
        ? [...new Set([...el.dirtyPPr.paraIndices, ...d.paraIndices])]
        : undefined
  el.dirtyPPr = { ...el.dirtyPPr, ...d }
  if (indices) el.dirtyPPr.paraIndices = indices
  else delete el.dirtyPPr.paraIndices
}

export function setElementParagraphFormat(
  slide: Slide,
  elementId: string,
  patch: ParagraphFormatPatch,
  paraIndices?: number[],
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el) return false
  if (el.type === 'text' || el.type === 'shape') {
    const t = el as TextElement
    if (!t.text?.paragraphs.length) return false
    const target = paraIndices
      ? paraIndices.map((i) => t.text!.paragraphs[i]).filter((p): p is Paragraph => !!p)
      : t.text.paragraphs
    if (!target.length) return false
    const dirty = applyParagraphFormat(target, patch)
    if (paraIndices && Object.keys(dirty).length) dirty.paraIndices = paraIndices
    mergePPrDirty(el, dirty)
    return !!el.dirtyPPr
  }
  if (el.type === 'table') {
    const table = el as TableElement
    let changed = false
    for (let r = 0; r < table.rows.length; r++) {
      const row = table.rows[r]!
      for (let c = 0; c < row.length; c++) {
        const cell = row[c]!
        if (cell.merged || !cell.text?.paragraphs.length) continue
        applyParagraphFormat(cell.text.paragraphs, patch)
        if (editTableCellText(slide, elementId, r, c, cell.text.paragraphs)) changed = true
      }
    }
    return changed
  }
  return false
}

export function setGroupChildParagraphFormat(
  slide: Slide,
  groupId: string,
  childId: string,
  patch: ParagraphFormatPatch,
  paraIndices?: number[],
): boolean {
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  const t = child as TextElement
  if (!t.text?.paragraphs.length) return false
  const target = paraIndices
    ? paraIndices.map((i) => t.text!.paragraphs[i]).filter((p): p is Paragraph => !!p)
    : t.text.paragraphs
  if (!target.length) return false
  const dirty = applyParagraphFormat(target, patch)
  if (!Object.keys(dirty).length) return false
  if (paraIndices) dirty.paraIndices = paraIndices
  if (
    !patchGroupChildXml(
      found!.grp,
      t,
      (xml) => patchElementPPr(t, xml, dirty) ?? rebuildTxBody(t, xml),
    )
  ) {
    return false
  }
  slide.structureDirty = true
  return true
}

export type TableStructureOp =
  | { kind: 'insert-row'; index: number; before?: boolean }
  | { kind: 'delete-row'; index: number }
  | { kind: 'insert-col'; index: number; before?: boolean }
  | { kind: 'delete-col'; index: number }

function tableHasMerges(xml: string): boolean {
  return /\b(?:gridSpan|rowSpan|hMerge|vMerge)="/.test(xml)
}

function clearTcText(xml: string): string {
  return xml.replace(
    /<a:txBody(\s[^>]*)?>[\s\S]*?<\/a:txBody>/g,
    '<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>',
  )
}

function bumpFrameExt(xml: string, attr: 'cx' | 'cy', delta: number): string {
  const m = /<p:xfrm[^>]*>[\s\S]*?<a:ext\s[^>]*\/>/.exec(xml)
  if (!m) return xml
  const patched = m[0].replace(
    new RegExp(`\\b${attr}="(-?\\d+)"`),
    (_a, v: string) => `${attr}="${Math.max(1, Number(v) + delta)}"`,
  )
  return xml.slice(0, m.index) + patched + xml.slice(m.index + m[0].length)
}

export function editTableStructure(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  op: TableStructureOp,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  const elIndex = slide.elements.findIndex((e) => e.id === elementId)
  const el = slide.elements[elIndex]
  if (!el || el.type !== 'table') return null

  let xml = patchedElementXml(el)
  if (tableHasMerges(xml)) return null

  const trSpans: Array<{ start: number; end: number }> = []
  for (let i = 0; ; i++) {
    const span = nthTagSpan(xml, 'a:tr', i)
    if (!span) break
    trSpans.push(span)
  }
  const nRows = trSpans.length
  const gridCols = gridColSpans(xml)
  const nCols = gridCols.length
  if (!nRows || !nCols) return null

  if (op.kind === 'insert-row' || op.kind === 'delete-row') {
    const at = op.index
    const ref = trSpans[at]
    if (!ref) return null
    const refXml = xml.slice(ref.start, ref.end)
    const rowH = Number(/<a:tr\s[^>]*\bh="(\d+)"/.exec(refXml)?.[1] ?? 0)
    if (op.kind === 'insert-row') {
      const clone = clearTcText(refXml)
      const insertAt = op.before ? ref.start : ref.end
      xml = xml.slice(0, insertAt) + clone + xml.slice(insertAt)
      xml = bumpFrameExt(xml, 'cy', rowH)
    } else {
      if (nRows <= 1) return null
      xml = xml.slice(0, ref.start) + xml.slice(ref.end)
      xml = bumpFrameExt(xml, 'cy', -rowH)
    }
  } else {
    const at = op.index
    const refCol = gridCols[at]
    if (!refCol) return null
    const colW = Number(/\bw="(\d+)"/.exec(refCol.open)?.[1] ?? 0)
    if (op.kind === 'delete-col' && nCols <= 1) return null

    for (let r = nRows - 1; r >= 0; r--) {
      const tr = nthTagSpan(xml, 'a:tr', r)
      if (!tr) return null
      const trXml = xml.slice(tr.start, tr.end)
      const tc = nthTagSpan(trXml, 'a:tc', at)
      if (!tc) return null
      let newTr: string
      if (op.kind === 'insert-col') {
        const clone = clearTcText(trXml.slice(tc.start, tc.end))
        const insertAt = op.before ? tc.start : tc.end
        newTr = trXml.slice(0, insertAt) + clone + trXml.slice(insertAt)
      } else {
        newTr = trXml.slice(0, tc.start) + trXml.slice(tc.end)
      }
      xml = xml.slice(0, tr.start) + newTr + xml.slice(tr.end)
    }

    const gc = gridColSpans(xml)[at]!
    if (op.kind === 'insert-col') {

      const insertAt = op.before ? gc.start : gc.end
      xml = xml.slice(0, insertAt) + `<a:gridCol w="${colW}"/>` + xml.slice(insertAt)
      xml = bumpFrameExt(xml, 'cx', colW)
    } else {
      xml = xml.slice(0, gc.start) + xml.slice(gc.end)
      xml = bumpFrameExt(xml, 'cx', -colW)
    }
  }

  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  slide.structureDirty = true
  const fresh = materializeSlide(opened, slideIndex)
  if (!fresh) return null
  const newEl = fresh.elements[elIndex]
  if (!newEl) return null
  return { slide: fresh, elementId: newEl.id }
}

export type TableMergeOp =
  | { kind: 'merge-right'; row: number; col: number }
  | { kind: 'merge-down'; row: number; col: number }
  | { kind: 'split'; row: number; col: number }

const tcAttr = (tcOpen: string, name: string): number => {
  const m = new RegExp(`\\b${name}="(\\d+)"`).exec(tcOpen)
  return m ? Number(m[1]) : 0
}

function setTcAttrXml(tcXml: string, name: string, val: number | null): string {
  return tcXml.replace(/<a:tc(\s[^>]*)?>/, (open) => {
    const cleaned = open.replace(new RegExp(`\\s${name}="[^"]*"`), '')
    if (val == null) return cleaned
    return cleaned.replace(/^<a:tc/, `<a:tc ${name}="${val}"`)
  })
}

function tcParagraphsXml(tcXml: string): string {
  const body = /<a:txBody(?:\s[^>]*)?>([\s\S]*?)<\/a:txBody>/.exec(tcXml)?.[1] ?? ''
  const paras = body.match(/<a:p>[\s\S]*?<\/a:p>|<a:p\/>/g) ?? []
  return paras.filter((p) => /<a:t>(?=[^<]*\S)[^<]*<\/a:t>/.test(p)).join('')
}

export function mergeTableCells(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  op: TableMergeOp,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  const elIndex = slide.elements.findIndex((e) => e.id === elementId)
  const el = slide.elements[elIndex]
  if (!el || el.type !== 'table') return null

  let xml = patchedElementXml(el)
  const tr = nthTagSpan(xml, 'a:tr', op.row)
  if (!tr) return null
  let trXml = xml.slice(tr.start, tr.end)
  const anchorSpan = nthTagSpan(trXml, 'a:tc', op.col)
  if (!anchorSpan) return null
  let anchorXml = trXml.slice(anchorSpan.start, anchorSpan.end)
  const anchorOpen = /<a:tc(\s[^>]*)?>/.exec(anchorXml)![0]
  if (/\b[hv]Merge="/.test(anchorOpen)) return null
  const g = tcAttr(anchorOpen, 'gridSpan') || 1
  const v = tcAttr(anchorOpen, 'rowSpan') || 1

  const isPlainTc = (tcXml: string) =>
    !/\b(?:gridSpan|rowSpan|hMerge|vMerge)="/.test(/<a:tc(\s[^>]*)?>/.exec(tcXml)![0])

  const toCovered = (tcXml: string, mark: 'hMerge' | 'vMerge') =>
    setTcAttrXml(clearTcText(tcXml), mark, 1)
  const appendToAnchor = (parasXml: string) => {
    if (parasXml) anchorXml = anchorXml.replace(/<\/a:txBody>/, `${parasXml}</a:txBody>`)
  }

  if (op.kind === 'merge-right') {
    if (v !== 1) return null
    const target = nthTagSpan(trXml, 'a:tc', op.col + g)
    if (!target) return null
    const targetXml = trXml.slice(target.start, target.end)
    if (!isPlainTc(targetXml)) return null
    appendToAnchor(tcParagraphsXml(targetXml))
    anchorXml = setTcAttrXml(anchorXml, 'gridSpan', g + 1)
    trXml =
      trXml.slice(0, anchorSpan.start) +
      anchorXml +
      trXml.slice(anchorSpan.end, target.start) +
      toCovered(targetXml, 'hMerge') +
      trXml.slice(target.end)
    xml = xml.slice(0, tr.start) + trXml + xml.slice(tr.end)
  } else if (op.kind === 'merge-down') {
    if (g !== 1) return null
    const tr2 = nthTagSpan(xml, 'a:tr', op.row + v)
    if (!tr2) return null
    let tr2Xml = xml.slice(tr2.start, tr2.end)
    const target = nthTagSpan(tr2Xml, 'a:tc', op.col)
    if (!target) return null
    const targetXml = tr2Xml.slice(target.start, target.end)
    if (!isPlainTc(targetXml)) return null
    appendToAnchor(tcParagraphsXml(targetXml))
    anchorXml = setTcAttrXml(anchorXml, 'rowSpan', v + 1)
    trXml = trXml.slice(0, anchorSpan.start) + anchorXml + trXml.slice(anchorSpan.end)
    tr2Xml =
      tr2Xml.slice(0, target.start) + toCovered(targetXml, 'vMerge') + tr2Xml.slice(target.end)

    xml = xml.slice(0, tr2.start) + tr2Xml + xml.slice(tr2.end)
    xml = xml.slice(0, tr.start) + trXml + xml.slice(tr.end)
  } else {
    if (g <= 1 && v <= 1) return null

    for (let r = op.row + v - 1; r >= op.row; r--) {
      const rowSpanRef = nthTagSpan(xml, 'a:tr', r)
      if (!rowSpanRef) return null
      let rowXml = xml.slice(rowSpanRef.start, rowSpanRef.end)
      for (let c = op.col + g - 1; c >= op.col; c--) {
        const span = nthTagSpan(rowXml, 'a:tc', c)
        if (!span) return null
        let tcXml = rowXml.slice(span.start, span.end)
        if (r === op.row && c === op.col) {
          tcXml = setTcAttrXml(setTcAttrXml(tcXml, 'gridSpan', null), 'rowSpan', null)
        } else {
          tcXml = setTcAttrXml(setTcAttrXml(tcXml, 'hMerge', null), 'vMerge', null)
        }
        rowXml = rowXml.slice(0, span.start) + tcXml + rowXml.slice(span.end)
      }
      xml = xml.slice(0, rowSpanRef.start) + rowXml + xml.slice(rowSpanRef.end)
    }
  }

  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  slide.structureDirty = true
  const fresh = materializeSlide(opened, slideIndex)
  if (!fresh) return null
  const newEl = fresh.elements[elIndex]
  if (!newEl) return null
  return { slide: fresh, elementId: newEl.id }
}

export function setTableColWidth(
  slide: Slide,
  elementId: string,
  col: number,
  wEmu: number,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  const table = el as TableElement
  if (col < 0 || col >= table.colWidths.length) return false

  if (!Number.isFinite(wEmu)) return false

  let xml = patchedElementXml(el)
  const gc = gridColSpans(xml)[col]
  if (!gc) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  const w = Math.max(1, Math.round(wEmu))
  const patched = gc.open.replace(/\bw="-?\d+"/, `w="${w}"`)
  xml = xml.slice(0, gc.start) + patched + xml.slice(gc.start + gc.open.length)

  const dxRtl = table.rtl ? w - table.colWidths[col]! : 0
  table.colWidths[col] = w
  const sum = table.colWidths.reduce((a, b) => a + b, 0)
  xml = xml.replace(
    /(<p:xfrm[^>]*>[\s\S]*?<a:ext\s[^>]*\bcx=")-?\d+(")/,
    (_a, pre: string, post: string) => `${pre}${sum}${post}`,
  )

  if (dxRtl) {
    const newX = el.transform.offset.x - dxRtl
    xml = xml.replace(
      /(<p:xfrm[^>]*>[\s\S]*?<a:off\s[^>]*\bx=")-?\d+(")/,
      (_a, pre: string, post: string) => `${pre}${newX}${post}`,
    )
    el.transform.offset.x = newX
  }
  el.anchor.originalXml = xml
  el.transform.offset.cx = sum
  slide.structureDirty = true
  return true
}

export function setTableRowHeight(
  slide: Slide,
  elementId: string,
  row: number,
  hEmu: number,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  const table = el as TableElement
  if (row < 0 || row >= table.rowHeights.length) return false
  if (!Number.isFinite(hEmu)) return false

  let xml = patchedElementXml(el)
  const tr = nthTagSpan(xml, 'a:tr', row)
  if (!tr) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  const h = Math.max(1, Math.round(hEmu))
  const trOpen = /<a:tr(\s[^>]*)?>/.exec(xml.slice(tr.start, tr.end))![0]
  const patchedOpen = /\bh="-?\d+"/.test(trOpen)
    ? trOpen.replace(/\bh="-?\d+"/, `h="${h}"`)
    : trOpen.replace(/^<a:tr/, `<a:tr h="${h}"`)
  xml = xml.slice(0, tr.start) + patchedOpen + xml.slice(tr.start + trOpen.length)

  table.rowHeights[row] = h
  const sum = table.rowHeights.reduce((a, b) => a + b, 0)
  xml = xml.replace(
    /(<p:xfrm[^>]*>[\s\S]*?<a:ext\s[^>]*\bcy=")-?\d+(")/,
    (_a, pre: string, post: string) => `${pre}${sum}${post}`,
  )
  el.anchor.originalXml = xml
  el.transform.offset.cy = sum
  slide.structureDirty = true
  return true
}

function scaleToSum(values: number[], target: number): number[] {
  const sum = values.reduce((a, b) => a + b, 0)
  if (sum <= 0) return values
  const out = values.map((v) => Math.max(1, Math.round((v * target) / sum)))
  const drift = target - out.reduce((a, b) => a + b, 0)
  out[out.length - 1] = Math.max(1, out[out.length - 1]! + drift)
  return out
}

export function resizeTable(slide: Slide, elementId: string, cx: number, cy: number): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  const table = el as TableElement
  if (!table.colWidths.length || !table.rowHeights.length) return false
  const targetCx = Math.max(table.colWidths.length, Math.round(cx))
  const targetCy = Math.max(table.rowHeights.length, Math.round(cy))

  let xml = patchedElementXml(el)
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined

  const widths = scaleToSum(table.colWidths, targetCx)
  let ci = 0

  xml = xml.replace(/<a:gridCol\b[^>]*>/g, (m) =>
    ci < widths.length ? m.replace(/\bw="-?\d+"/, `w="${widths[ci++]}"`) : m,
  )

  const heights = scaleToSum(table.rowHeights, targetCy)
  let ri = 0
  xml = xml.replace(/<a:tr(\s[^>]*)?>/g, (m) => {
    if (ri >= heights.length) return m
    const h = heights[ri++]!
    return /\bh="-?\d+"/.test(m)
      ? m.replace(/\bh="-?\d+"/, `h="${h}"`)
      : m.replace(/^<a:tr/, `<a:tr h="${h}"`)
  })

  const sumW = widths.reduce((a, b) => a + b, 0)
  const sumH = heights.reduce((a, b) => a + b, 0)
  xml = xml.replace(
    /(<p:xfrm[^>]*>[\s\S]*?<a:ext\s[^>]*\bcx=")-?\d+(")/,
    (_a, pre: string, post: string) => `${pre}${sumW}${post}`,
  )
  xml = xml.replace(
    /(<p:xfrm[^>]*>[\s\S]*?<a:ext\s[^>]*\bcy=")-?\d+(")/,
    (_a, pre: string, post: string) => `${pre}${sumH}${post}`,
  )

  table.colWidths = widths
  table.rowHeights = heights
  el.anchor.originalXml = xml
  el.transform.offset.cx = sumW
  el.transform.offset.cy = sumH
  slide.structureDirty = true
  return true
}

export function setTableCellAnchor(
  slide: Slide,
  elementId: string,
  row: number,
  col: number,
  anchor: 'top' | 'middle' | 'bottom',
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  const table = el as TableElement
  const cell = table.rows[row]?.[col]
  if (!cell || cell.merged) return false

  let xml = patchedElementXml(el)
  const tr = nthTagSpan(xml, 'a:tr', row)
  if (!tr) return false
  let trXml = xml.slice(tr.start, tr.end)
  const tc = nthTagSpan(trXml, 'a:tc', col)
  if (!tc) return false
  let tcXml = trXml.slice(tc.start, tc.end)
  const val = anchor === 'middle' ? 'ctr' : anchor === 'bottom' ? 'b' : 't'
  const tcPr = /<a:tcPr(\s[^>]*)?\/?>/.exec(tcXml)
  if (tcPr) {
    let tag = tcPr[0].replace(/\s+anchor="[^"]*"/, '')
    tag = tag.replace(/^<a:tcPr/, `<a:tcPr anchor="${val}"`)
    tcXml = tcXml.slice(0, tcPr.index) + tag + tcXml.slice(tcPr.index + tcPr[0].length)
  } else {
    tcXml = tcXml.replace(/<\/a:tc>$/, `<a:tcPr anchor="${val}"/></a:tc>`)
  }
  trXml = trXml.slice(0, tc.start) + tcXml + trXml.slice(tc.end)
  xml = xml.slice(0, tr.start) + trXml + xml.slice(tr.end)

  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  if (cell.text) cell.text.anchor = anchor
  slide.structureDirty = true
  return true
}

export interface ElementClipboardItem {

  xml: string

  rels: Array<{ rid: string; type: string; target: string; external?: boolean }>

  parts?: Readonly<Record<string, string>>

  contentTypes?: Readonly<Record<string, string>>
}

const RID_ATTR_RE = /\br:(?:embed|link|id)="(rId\d+)"/g

export function copyElementData(
  opened: OpenedPptx,
  slide: Slide,
  el: SlideElement,
): ElementClipboardItem {
  const xml = patchedElementXml(el)
  const slideRels = opened.archive.readRels(slide.path)
  const rels: ElementClipboardItem['rels'] = []
  const parts: Record<string, string> = {}
  const contentTypes: Record<string, string> = {}
  const seen = new Set<string>()
  for (const m of xml.matchAll(RID_ATTR_RE)) {
    const rid = m[1]!
    if (seen.has(rid)) continue
    seen.add(rid)
    const rel = slideRels.get(rid)
    if (!rel) continue
    const external = rel.targetMode === 'External'
    const target = external ? rel.target : resolveTarget(slide.path, rel.target)

    if (!external && !rel.type.endsWith('/slide')) {
      collectPart(opened.archive, target, parts, contentTypes)
    }
    rels.push({
      rid,
      type: rel.type,
      target,
      ...(external ? { external: true } : {}),
    })
  }
  return { xml, rels, ...(Object.keys(parts).length ? { parts, contentTypes } : {}) }
}

function relTargetFromSlide(absTarget: string): string {
  return absTarget.startsWith('ppt/') ? `../${absTarget.slice(4)}` : `/${absTarget}`
}

export function pasteElements(
  opened: OpenedPptx,
  slideIndex: number,
  items: ElementClipboardItem[],
  shiftEmu: { dx: number; dy: number },
): { slide: Slide; elementIds: string[] } | null {
  const { archive, deck } = opened
  const slide = deck.slides[slideIndex]
  if (!slide || !items.length) return null

  const relsPath = relsPathFor(slide.path)
  let relsXml =
    archive.readText(relsPath) ??
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  let relsDirty = false
  let maxRid = maxRelationshipIdNumber(relsXml)

  const byKey = new Map<string, string>()
  for (const rel of archive.readRels(slide.path).values()) {
    const abs = rel.targetMode === 'External' ? rel.target : resolveTarget(slide.path, rel.target)
    byKey.set(`${rel.type} ${abs}`, rel.id)
  }

  const bundledParts: Record<string, string> = {}
  const bundledCT: Record<string, string> = {}
  for (const item of items) {
    Object.assign(bundledParts, item.parts ?? {})
    Object.assign(bundledCT, item.contentTypes ?? {})
  }
  const pathMap = Object.keys(bundledParts).length
    ? importClipboardParts(archive, bundledParts, bundledCT)
    : null

  let nextId = nextCNvPrId(slide)
  const xmls = items.map((item) => {
    let xml = item.xml
    for (const rel of item.rels) {
      const landed = rel.external ? rel.target : (pathMap?.get(rel.target) ?? rel.target)
      const key = `${rel.type} ${landed}`
      let rid = byKey.get(key)
      if (!rid) {
        rid = `rId${++maxRid}`
        const target = rel.external ? rel.target : relTargetFromSlide(landed)
        const mode = rel.external ? ' TargetMode="External"' : ''

        relsXml = relsXml.replace(
          '</Relationships>',
          () =>
            `<Relationship Id="${rid}" Type="${rel.type}" Target="${escapeXmlAttr(target)}"${mode}/></Relationships>`,
        )
        relsDirty = true
        byKey.set(key, rid)
      }
      if (rid !== rel.rid) {
        xml = xml.replace(new RegExp(`\\br:(embed|link|id)="${rel.rid}"`, 'g'), `r:$1="${rid}"`)
      }
    }
    xml = xml.replace(
      /(<p:cNvPr\s[^>]*\bid=["'])\d+(["'])/g,
      (_a, pre: string, post: string) => `${pre}${nextId++}${post}`,
    )

    xml = xml.replace(
      /(<a16:creationId[^>]*\bid=")\{?[0-9A-Fa-f-]{36}\}?(")/g,
      (_a, pre: string, post: string) =>
        `${pre}{${globalThis.crypto.randomUUID().toUpperCase()}}${post}`,
    )

    xml = xml.replace(/<a:off\b[^>]*\/>/, (tag) =>
      tag
        .replace(/\bx="(-?\d+)"/, (_m, v: string) => `x="${Number(v) + shiftEmu.dx}"`)
        .replace(/\by="(-?\d+)"/, (_m, v: string) => `y="${Number(v) + shiftEmu.dy}"`),
    )
    return xml
  })

  if (relsDirty) archive.entries.set(relsPath, Buffer.from(relsXml, 'utf8'))
  return appendRawElements(opened, slideIndex, xmls)
}

export function setSlideTransition(slide: Slide, kind: SlideTransitionKind): void {
  slide.bodySuffix = patchSlideTransitionXml(slide.bodySuffix, kind)
  slide.structureDirty = true
}

export function getSlideTransition(slide: Slide): SlideTransitionKind {
  return readSlideTransitionXml(slide.bodySuffix)
}

export function setSlideAdvanceTime(slide: Slide, ms: number | null): void {
  slide.bodySuffix = patchSlideAdvanceTimeXml(slide.bodySuffix, ms)
  slide.structureDirty = true
}

export function getSlideAdvanceTime(slide: Slide): number | null {
  return readSlideAdvanceTimeXml(slide.bodySuffix)
}

export function setSlideHidden(slide: Slide, hidden: boolean): void {
  slide.bodyPrefix = patchSlideHiddenXml(slide.bodyPrefix, hidden)
  slide.structureDirty = true
}

export function getSlideHidden(slide: Slide): boolean {
  return readSlideHiddenXml(slide.bodyPrefix)
}

export function reassembleSlideXml(slide: Slide): string {
  const parts: string[] = [slide.bodyPrefix]
  for (const el of slide.elements) {
    parts.push(el.anchor.originalXml)
    if (el.anchor.gapAfter) parts.push(el.anchor.gapAfter)
  }
  parts.push(slide.bodySuffix)
  return parts.join('')
}

export function groupElements(
  opened: OpenedPptx,
  slideIndex: number,
  sourceIds: string[],
): { slide: Slide; groupId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide || sourceIds.length < 2) return null

  const GROUPABLE = new Set(['text', 'shape', 'picture'])
  const targets = [
    ...new Set(
      sourceIds
        .map((id) => slide.elements.find((e) => matchesElementRef(e, id)))
        .filter(Boolean) as SlideElement[],
    ),
  ]
  if (targets.length < 2) return null
  if (targets.some((e) => !GROUPABLE.has(e.type))) return null

  const bbox = calcBoundingBox(targets)

  const childrenXml = targets.map((e) => patchedElementXml(e)).join('')

  const grpXml = buildGrpSpXml(slide, bbox, childrenXml)

  const grouped = new Set(targets)
  slide.elements = slide.elements.filter((e) => !grouped.has(e))

  const result = appendRawElements(opened, slideIndex, [grpXml])
  if (!result) return null

  return { slide: result.slide, groupId: result.elementIds[result.elementIds.length - 1]! }
}

export function ungroupElement(
  opened: OpenedPptx,
  slideIndex: number,
  sourceId: string,
): Slide | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null

  const groupEl = slide.elements.find((e) => e.id === sourceId)
  if (!groupEl || groupEl.type !== 'group') return null

  const grp = groupEl as import('./types').GroupElement

  const gOff = grp.transform.offset
  const chOff = grp.childOffset ?? { x: 0, y: 0, cx: gOff.cx, cy: gOff.cy }

  const scaleX = chOff.cx > 0 ? gOff.cx / chOff.cx : 1
  const scaleY = chOff.cy > 0 ? gOff.cy / chOff.cy : 1

  const childXmls = sliceGroupChildXmls(grp.anchor.originalXml)

  const liftedXmls: string[] = []
  for (let i = 0; i < childXmls.length; i++) {
    const childXml = childXmls[i]!
    const child = grp.children[i]
    if (!child) {

      liftedXmls.push(childXml)
      continue
    }
    const co = child.transform.offset
    const slideX = Math.round((co.x - chOff.x) * scaleX + gOff.x)
    const slideY = Math.round((co.y - chOff.y) * scaleY + gOff.y)
    const slideCx = Math.round(co.cx * scaleX)
    const slideCy = Math.round(co.cy * scaleY)
    const newXml = patchElementXfrmDirect(
      childXml,
      slideX,
      slideY,
      slideCx,
      slideCy,
      child.transform.rot,
    )
    liftedXmls.push(newXml)
  }

  slide.elements = slide.elements.filter((e) => e.id !== sourceId)

  if (liftedXmls.length === 0) {

    slide.structureDirty = true
    return materializeSlide(opened, slideIndex)
  }

  const result = appendRawElements(opened, slideIndex, liftedXmls)
  return result?.slide ?? null
}

function patchElementXfrmDirect(
  xml: string,
  x: number,
  y: number,
  cx: number,
  cy: number,
  rot: number,
): string {

  const xfrmRe = /(<(?:a|p):xfrm\b[^>]*>)([\s\S]*?)(<\/(?:a|p):xfrm>)/
  const m = xfrmRe.exec(xml)
  if (!m) return xml

  const openTag = m[1]!
  const closeTag = m[3]!

  const chOff = /<a:chOff\b[^>]*\/>/.exec(m[2]!)?.[0] ?? ''
  const chExt = /<a:chExt\b[^>]*\/>/.exec(m[2]!)?.[0] ?? ''
  const inner = `<a:off x="${x}" y="${y}"/>` + `<a:ext cx="${cx}" cy="${cy}"/>` + chOff + chExt
  const rotAttr = rot ? ` rot="${rot}"` : ''

  const flipH = /flipH="1"/.test(openTag) ? ' flipH="1"' : ''
  const flipV = /flipV="1"/.test(openTag) ? ' flipV="1"' : ''
  const tag = openTag.startsWith('<a:') ? 'a:xfrm' : 'p:xfrm'
  const newOpen = `<${tag}${rotAttr}${flipH}${flipV}>`
  return xml.slice(0, m.index) + newOpen + inner + closeTag + xml.slice(m.index + m[0].length)
}

function elementEnd(xml: string, start: number, tag: string): number {
  const re = new RegExp(`<${tag}(?=[\\s/>])[^>]*>|</${tag}>`, 'g')
  re.lastIndex = start
  let depth = 0
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    if (m[0].startsWith('</')) {
      if (--depth === 0) return m.index + m[0].length
    } else if (m[0].endsWith('/>')) {
      if (depth === 0) return m.index + m[0].length
    } else {
      depth++
    }
  }
  return -1
}

export interface GroupChildSlice {
  start: number
  end: number
  xml: string
  nvId?: string
}

export function groupChildSlices(grpXml: string): GroupChildSlice[] {

  const prM = /<p:grpSpPr\b[^>]*\/>|<\/p:grpSpPr>/.exec(grpXml)
  let pos = prM ? prM.index + prM[0].length : 0
  const openRe = /<(p:(?:sp|pic|grpSp|graphicFrame|cxnSp)|mc:AlternateContent)(?=[\s/>])/g
  const slices: GroupChildSlice[] = []
  for (;;) {
    openRe.lastIndex = pos
    const m = openRe.exec(grpXml)
    if (!m) break
    const end = elementEnd(grpXml, m.index, m[1]!)
    if (end < 0) break

    if (m[1] === 'mc:AlternateContent') {
      pos = end
      continue
    }
    const xml = grpXml.slice(m.index, end)
    const nvId = /<p:cNvPr\b[^>]*\bid="([^"]+)"/.exec(xml)?.[1]
    slices.push({ start: m.index, end, xml, ...(nvId != null ? { nvId } : {}) })
    pos = end
  }
  return slices
}

export function patchGroupChildXml(
  grp: GroupElement,
  child: SlideElement,
  patch: (xml: string) => string,
): boolean {
  if (!child.nvId) return false
  const grpXml = grp.anchor.originalXml
  const slice = groupChildSlices(grpXml).find((s) => s.nvId === child.nvId)
  if (!slice) return false
  grp.anchor.originalXml = grpXml.slice(0, slice.start) + patch(slice.xml) + grpXml.slice(slice.end)
  return true
}

export function findGroupChild(
  slide: Slide,
  groupId: string,
  childId: string,
): { grp: GroupElement; child: SlideElement } | null {
  const grp = slide.elements.find((e) => e.id === groupId && e.type === 'group') as
    GroupElement | undefined
  const child = grp?.children.find((c) => c.id === childId)
  return grp && child ? { grp, child } : null
}

export function editGroupChildTransform(
  slide: Slide,
  groupId: string,
  childId: string,
  offset: { x: number; y: number; cx: number; cy: number },
  rotationDeg: number,
): boolean {
  const found = findGroupChild(slide, groupId, childId)
  if (!found) return false
  const { grp, child } = found
  const prev = child.transform
  child.transform = { ...child.transform, offset, rot: Math.round(rotationDeg * 60000) }

  if (!patchGroupChildXml(grp, child, (xml) => patchElementXfrm(child, xml))) {
    child.transform = prev
    return false
  }
  slide.structureDirty = true
  return true
}

export function patchGroupChildText(slide: Slide, groupId: string, child: TextElement): boolean {
  const grp = slide.elements.find((e) => e.id === groupId && e.type === 'group') as
    GroupElement | undefined
  if (!grp) return false
  if (!patchGroupChildXml(grp, child, (xml) => patchTextElementXml(child, xml))) return false
  slide.structureDirty = true
  return true
}

export function setGroupChildFont(
  slide: Slide,
  groupId: string,
  childId: string,
  patch: ElementFontPatch,
  sizeMap?: FontSizeMap,
): boolean {
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  const t = child as TextElement
  if (!t.text?.paragraphs.length) return false
  applyFontPatch(t.text.paragraphs, patch, sizeMap)
  return patchGroupChildText(slide, groupId, t)
}

export function editGroupChildFill(
  slide: Slide,
  groupId: string,
  childId: string,
  fill: string | GradientFillPatch,
): boolean {
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  ;(child as TextElement).fill =
    typeof fill === 'string'
      ? fill === 'none'
        ? { type: 'none' }
        : { type: 'solid', color: fill }
      : (() => {

          const path = fill.path ?? (fill.radial ? ('circle' as const) : undefined)
          return {
            type: 'gradient' as const,
            stops: fill.stops,
            ...(fill.angle != null ? { angle: fill.angle } : {}),
            ...(path ? { path } : {}),
            ...(path && fill.fillTo ? { fillTo: fill.fillTo } : {}),
          }
        })()
  if (!patchGroupChildXml(found!.grp, child, (xml) => patchElementFill(xml, fill))) return false
  slide.structureDirty = true
  return true
}

function modelStrokeToPatch(stroke: Stroke): StrokePatch | null {
  const capMap = { flat: 'flat', round: 'rnd', square: 'sq' } as const
  const base = {
    widthEmu: stroke.width,

    dash: stroke.dash ?? 'solid',
    ...(stroke.cap ? { cap: capMap[stroke.cap] } : {}),
    ...(stroke.join ? { join: stroke.join } : {}),
    ...(stroke.compound ? { compound: stroke.compound } : {}),
  }
  if (stroke.fill.type === 'solid') return { color: stroke.fill.color, ...base }
  if (stroke.fill.type === 'gradient')
    return {
      color: stroke.fill.stops[0]?.color ?? '#000000',
      ...base,
      gradient: { stops: stroke.fill.stops, angle: stroke.fill.angle ?? 0 },
    }
  return null
}

export function strokePatchToModel(stroke: StrokePatch): Stroke {
  const capMap = { flat: 'flat', rnd: 'round', sq: 'square' } as const
  return {
    fill: stroke.gradient
      ? {
          type: 'gradient',
          stops: stroke.gradient.stops,
          angle: Math.round(stroke.gradient.angle),
        }
      : { type: 'solid', color: stroke.color },
    width: stroke.widthEmu,
    ...(stroke.dash && stroke.dash !== 'solid' ? { dash: stroke.dash } : {}),
    ...(stroke.cap ? { cap: capMap[stroke.cap] } : {}),
    ...(stroke.join ? { join: stroke.join } : {}),
    ...(stroke.compound && stroke.compound !== 'sng' ? { compound: stroke.compound } : {}),
  }
}

export function editGroupChildStroke(
  slide: Slide,
  groupId: string,
  childId: string,
  stroke: StrokePatch | null,
): boolean {
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape' && child.type !== 'picture'))
    return false
  const t = child as TextElement
  t.stroke = stroke ? strokePatchToModel(stroke) : undefined
  if (!patchGroupChildXml(found!.grp, child, (xml) => patchElementStroke(xml, stroke))) return false
  slide.structureDirty = true
  return true
}

export function setGroupChildShapeAdjustValues(
  slide: Slide,
  groupId: string,
  childId: string,
  adjust: Record<string, number>,
): boolean {
  if (!validAdjust(adjust)) return false
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  let swapped = false
  const ok = patchGroupChildXml(found!.grp, child, (xml) => {
    const next = swapAvLstXml(xml, adjust)
    swapped = next != null
    return next ?? xml
  })
  if (!ok || !swapped) return false
  ;(child as TextElement).adjust = { ...adjust }
  slide.structureDirty = true
  return true
}

export function setGroupChildShapePresetGeometry(
  slide: Slide,
  groupId: string,
  childId: string,
  prst: string,
): boolean {
  if (!/^[A-Za-z0-9]+$/.test(prst)) return false
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  let swapped = false
  const ok = patchGroupChildXml(found!.grp, child, (xml) => {
    const next = swapGeometryXml(xml, presetGeomXml(prst))
    swapped = next != null
    return next ?? xml
  })
  if (!ok || !swapped) return false
  const shape = child as TextElement
  shape.presetGeometry = prst
  delete shape.adjust
  delete shape.customGeometry
  slide.structureDirty = true
  return true
}

export function setGroupChildShapeCustomGeometry(
  slide: Slide,
  groupId: string,
  childId: string,
  geom: CustGeomPath,
): boolean {
  if (!validCustGeomPath(geom)) return false
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  let written: string | null = null
  const ok = patchGroupChildXml(found!.grp, child, (xml) => {
    written = swapGeometryXml(xml, custGeomXml(geom))
    return written ?? xml
  })
  if (!ok || written == null) return false
  applyCustomGeometryModel(child as TextElement, written)
  slide.structureDirty = true
  return true
}
