import { ScriptFonts } from './script-fonts'
import {
  asciiFamilyResolver,
  eaFamilyResolver,
  inheritedEaFamily,
  type FaceOf,
} from '../text-layout/run-faces'
import { textParaLineBox } from '../text-layout/para-line-box'
import { inlineSegments, type InlineRun, type InlineSegments } from '../text-layout/inline-segments'
import { MultiSelect } from './multi-select'
import { CrossCellDrag } from './cross-cell-drag'
import { Editor, Extension, Node } from '@tiptap/core'
import { SHAPE_INLINE_WRAP } from './floating-z-order'
import { selectBoxAt, selectedBoxPlugin } from './selected-box'
import { StreamingTailGuardExtension } from './streaming-tail-guard'
import { wrapGroupCss, type WrapPicture } from './wrap-group'
import type { ChainedCommands, RawCommands } from '@tiptap/core'
import { Gapcursor, UndoRedo } from '@tiptap/extensions'
import { DOMSerializer } from '@tiptap/pm/model'
import type { DOMOutputSpec, Node as PmNode } from '@tiptap/pm/model'
import {
  AllSelection,
  NodeSelection,
  Plugin,
  PluginKey,
  Selection,
  TextSelection,
  type EditorState,
  type Transaction,
} from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { appendsAtEnd, touchedTopLevelBlocks } from './touched-blocks'
import { containsNode, localEditBlocks, touchedNeedsRecompute } from './local-edit'
import { BalloonMarkersExtension } from './balloon-markers'
import { installProseMirrorPerf } from './prosemirror-perf'
import type { EditorView } from '@tiptap/pm/view'
import {
  CellSelection,
  addRowAfter,
  columnResizing,
  columnResizingPluginKey,
  deleteTable,
  goToNextCell,
  isInTable,
  tableEditing,
} from '@tiptap/pm/tables'
import {
  autospaceMode,
  cjkDeclaredLineFactor,
  cssAutoLineMult,
  cssFontFamily,
  balancedSpaceWideningOn,
  cssLeadTop,
  cssLineHeight,
  cssExactLineCap,
  isCjkFontName,
  isEaLayoutFace,
  lineHeightFactor,
  symbolBulletLinePt,
  markerFaceLifts,
  oversizedMarkerExtraPt,
  SIMSUN_GAP_CHAR_RE,
  cssSimsunGapLineExpr,
  spaceBeforeProp,
} from '../line-metrics'
import { textAlignDecl } from './text-effects'
import { noteMarkText } from '../note-format'
import { t } from '../i18n/locale'
import {
  ommlToMathML,
  parseLazyMediaUrl,
  patchMathTokens,
  type ChartDisplay,
  type DiagramDisplay,
  type DocDefaults,
  type FieldDisplay,
  type FormulaDisplay,
  type ImageEffects,
  type NewChart,
  type NumberingDef,
  type NumberingLevel,
  type RuleOverlay,
  type Run,
  type StrayIndent,
  type StyleDisplay,
  type StyleInfo,
  type TabStop,
  type TableCell,
  type TableModel,
  type TextboxDisplay,
  type TextboxListMarker,
} from '@neuprose/docx-engine'
import {
  substituteBullet,
  markerFallbackFace,
  SEGOE_UI_SYMBOL_RE,
  computeListMarkerInfos,
  markerTabAdvance,
  type ListItemRef,
} from './numbering'
import { symbolFontCovers } from '../font-check'
import { dropActiveSubEditor, notifySubEditorState, setActiveSubEditor } from './active-editor'
import {
  type BorderLine,
  borderDrawnPx,
  borderTruePx,
  cellDiagonalCss,
  cellPadPx,
} from './border-metrics'
import { borderLineCss } from './hf-dom'
import {
  clipboardParaAttrs,
  fromPmNode,
  isBandOffsetPicture,
  isSpaceOnlyParagraph,
  layoutParaOf,
  markSizeHalfPoints,
  perLineFactors,
  pictureMarkLineFactor,
  toAttrs,
  type ParaLayoutNode,
  type ParaLayoutOptions,
  type RunFactorRange,
} from './para-layout-spec'

installProseMirrorPerf()

export { borderLineCss }
import {
  INLINE_RULE_CLASS,
  inlineRuleDecls,
  parseInlineRuleEl,
  type InlineRule,
} from './inline-rule'
import {
  DK_SIDE,
  darkPageColor,
  dkBackground,
  dkBackgroundImage,
  dkBorder,
  dkColor,
  dkTableBorders,
} from './dark-page'
import { effectivePPrCss } from './effective-css'
import { fillInk } from './shading-ink'
import { FloatTableSpacingExtension } from './float-table-spacing'
import {
  FloatVShiftsExtension,
  GAP_BAND,
  insideFloatTable,
  PaginationGapsExtension,
  RowFillsExtension,
} from './pagination-gaps'
import {
  CaretMarksMemory,
  FORMAT_MARKS,
  firstParaFormatIn,
  firstTextMarksIn,
  paraFormatIsDefault,
  serializeMarks,
} from './caret-marks'
import { insertColumnBreak, insertPageBreak } from './page-break'
import { ColumnLayoutExtension } from './column-layout'
import { WrapObstaclesExtension } from './wrap-obstacles'
import { textboxBandBottom, textboxBandTop } from './obstacle-plan'
export { textboxBandBottom, textboxBandTop } from './obstacle-plan'
import { TableHandle } from './table-handle'
import { TRACK_IGNORE, TrackChangesExtension } from './revisions'
import {
  cellSpacingBorderPx,
  cellSpacingGridSharesTwips,
  inlineToRuns,
  runsToInline,
  textboxParaSignature,
  type PmNode as PmJson,
} from './convert'
import { inlineMathML } from './equation'
import { constrainTableWidthAtCell } from './table-sizing'
import { tableColumnDrag } from './table-column-drag'
import { tableRowDrag } from './table-row-drag'
import { PERSISTABLE_IMAGE_URL } from './persistable-image'

import {
  CHART_MAX_WIDTH_PX,
  chartTitleRowPx,
  cellBoxesSpec,
  drawChartSvg,
  renderChartSpec,
  renderFieldSpec,
  renderFormulaSpec,
  renderTableSpec,
  renderTextboxSpec,
  runSpanSpecs,
  textboxBoxStyle,
  textboxFloatPlacement,
  textboxIsFilled,
  wireChartEditing,
} from './protected-render'
import { isStraightLineKind } from './shape-svg'
import {
  BoldMark,
  CommentMark,
  DelMark,
  InsMark,
  CtrlCheckboxMark,
  FormatOffClearExtension,
  InstrFieldMark,
  SymMark,
  ItalicMark,
  LinkMark,
  RefFieldMark,
  RevisionOriginalExtension,
  RprChangeMark,
  StrikeMark,
  TextStyleMark,
  UnderlineMark,
} from './marks'
import { DocRedaction } from './redaction'
import {
  DropCapExtension,
  MoveRevisionExtension,
  PPrChangeExtension,
  ParaBorderMergeExtension,
  ParaMarkDelExtension,
  PendingCommentHighlightExtension,
  ResolvedCommentsExtension,
  SdtExtension,
  SearchHighlightExtension,
  TabStopExtension,
  WsRunLineHeightExtension,
} from './decoration-extensions'
import { JustifyShrinkExtension } from './justify-shrink'
import { CjkPunctShrinkExtension } from './cjk-punct-shrink'
import { AutoDirectionExtension } from './direction'
import { AutoCorrectExtension } from './autocorrect'
import { InactiveSelectionExtension } from './inactive-selection'
import { FieldCodesExtension } from './field-codes'
import { FormattingMarksExtension } from './formatting-marks'
import { CheckboxToggleExtension } from './checkbox-toggle'
import { DoubleClickWordExtension } from './dblclick-word'
import { OutlineViewExtension } from './outline-view'
import { PageGapNavExtension } from './page-gap-nav'
import { TrailingTableExitExtension } from './trailing-table-exit'
import { moveBlocks } from './move-block'
import { tablePositionCss, tableWidthCss, type TableWidthInput } from './table-geometry'
import {
  foldQuarterTurnMargins,
  pictureLayerDecls,
  pictureTransformFns,
  quarterTurnInsetPx,
  quarterTurnMarginCss,
  type PictureLayer,
} from './image-rotation'
import {
  blockPictureAnchor,
  resolveAnchor,
  runPictureAnchor,
  tableFloatAnchor,
  tableFloatCss,
  tableFloatDistancePx,
  tableFloatFacts,
  pageRelVTarget,
  tableFloatInlineLeftCss,
} from './anchor-geometry'
export * from './marks'
export * from './decoration-extensions'

const RUN_PICTURE_CTX = { kind: 'body', surface: 'editor' } as const

const ANCHOR_IND_SUB = ' - var(--anchor-ind,0px) - var(--anchor-pad,0px)'
const BLOCK_PICTURE_CTX = RUN_PICTURE_CTX
const FLOAT_TABLE_CTX = RUN_PICTURE_CTX

const anchorAttrs = {
  docxIndex: { default: null as number | null },

  tblPara: { default: null as string | null },
  styleId: { default: null as string | null },
  aiChanged: { default: false },

  bookmarks: { default: null as string[] | null },

  hiddenBookmarks: { default: null as string[] | null },

  commentStarts: { default: null as string[] | null },
  commentEnds: { default: null as string[] | null },
  align: { default: null as string | null },
  lineSpacing: { default: null as number | null },

  lineRule: { default: null as string | null },

  lineRawTwips: { default: null as number | null },

  snapToGrid: { default: null as boolean | null },
  indentLeft: { default: null as number | null },
  indentRight: { default: null as number | null },
  indentFirstLine: { default: null as number | null },

  indentFirstLineChars: { default: null as number | null },
  spaceBefore: { default: null as number | null },
  spaceAfter: { default: null as number | null },

  spaceBeforeAuto: { default: null as boolean | null },
  spaceAfterAuto: { default: null as boolean | null },

  contextualSpacing: { default: null as boolean | null },

  ruleOverlays: { default: null as RuleOverlay[] | null, rendered: false, keepOnSplit: false },

  keepNext: { default: null as boolean | null },
  keepLines: { default: null as boolean | null },
  widowControl: { default: null as boolean | null },
  suppressLineNumbers: { default: null as boolean | null },

  pageBreakBefore: { default: false, keepOnSplit: false },

  bidi: { default: false },

  bidiInherited: { default: false },

  bidiInferred: { default: false },

  autoSpace: { default: null as boolean | 'latin' | 'digits' | null },

  wordWrap: { default: null as boolean | null },

  overflowPunct: { default: null as boolean | null },

  eaLang: { default: null as string | null },
  shadingFill: { default: null as string | null },

  shadingDisplay: { default: null as string | null },

  shadingClear: { default: null as boolean | null },

  borderReset: { default: null as string | null },

  frameBox: { default: null as string | null },

  emptyRunSize: { default: null as number | null },

  emptyRunFont: { default: null as string | null },

  markSize: { default: null as number | null },

  borders: { default: null as string | null },

  borderLines: { default: null as string | null },

  borderPad: { default: null as string | null },

  tabStops: { default: null as string | null },

  dropCap: { default: null as string | null },

  frame: { default: null as string | null },

  textDirection: { default: null as string | null },

  sdtShell: { default: null as string | null },

  moveRevision: { default: null as string | null },

  pPrChange: { default: null as string | null },

  numberingChange: { default: null as string | null },

  sectPrChange: { default: null as string | null },

  paraMarkDel: { default: null as string | null },

  paraMarkIns: { default: null as string | null },

  paraMarkRPrChange: { default: null as string | null },

  blockRevision: { default: null as Record<string, string> | null },

  caretMarks: { default: null as string | null },
}

function paraContentSpec(node: PmNode): DOMOutputSpec | 0 {
  if (!(node.attrs.bidi || node.attrs.bidiInferred) || !node.textContent) return 0
  let rtlRun = false
  node.descendants((child) => {
    if (child.isText && child.marks.some((m) => m.attrs.cs === true || m.attrs.rtl === true)) {
      rtlRun = true
    }
    return !rtlRun
  })
  return rtlRun ? 0 : ['span', { class: 'doc-ltr-runs' }, 0]
}

function blockAttrs(node: ParaLayoutNode, opts: ParaLayoutOptions = {}): Record<string, string> {
  return toAttrs(fromPmNode(node, opts))
}

export const DocDocument = Node.create({
  name: 'doc',
  topNode: true,
  content: 'block+',
})

export const DocText = Node.create({
  name: 'text',
  group: 'inline',
})

export const DocNoteRef = Node.create({
  name: 'docNoteRef',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      kind: { default: 'footnote' as 'footnote' | 'endnote' },
      id: { default: '' },
      num: { default: 1 },

      rawRPr: { default: null as string | null, rendered: false },
    }
  },
  parseHTML() {
    return [{ tag: 'sup[data-note-ref]' }]
  },
  renderHTML({ node }) {
    return [
      'sup',
      {
        'data-note-ref': String(node.attrs.id),
        'data-note-kind': String(node.attrs.kind),
        class: 'doc-note-ref',
        title: node.attrs.kind === 'footnote' ? t('editorFootnote') : t('editorEndnote'),
      },

      noteMarkText(node.attrs.kind as 'footnote' | 'endnote', Number(node.attrs.num) || 1),
    ]
  },
})

export const DocXeMark = Node.create({
  name: 'docXeMark',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,
  addAttributes() {
    return { term: { default: '' } }
  },
  parseHTML() {
    return [{ tag: 'span[data-xe-term]' }]
  },
  renderHTML({ node }) {
    return [
      'span',
      {
        'data-xe-term': String(node.attrs.term),
        class: 'doc-xe-mark',
        title: t('editorIndexEntry', { term: String(node.attrs.term) }),
      },
    ]
  },
})

export const DocRuby = Node.create({
  name: 'docRuby',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      base: { default: '' },
      rt: { default: '' },
      xml: { default: '' },
    }
  },
  parseHTML() {
    return [{ tag: 'ruby[data-doc-ruby]' }]
  },
  renderText({ node }) {
    return String(node.attrs.base ?? '')
  },
  renderHTML({ node }) {
    return [
      'ruby',
      { 'data-doc-ruby': 'true', class: 'doc-ruby' },
      String(node.attrs.base),
      ['rt', {}, String(node.attrs.rt)],
    ]
  },
})

export const DocInlineImage = Node.create({
  name: 'docInlineImage',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      dataUrl: { default: '' },
      widthPx: { default: null as number | null },
      heightPx: { default: null as number | null },
      xml: { default: '' },

      wrap: { default: null as string | null },
      offsetXEmu: { default: null as number | null },
      offsetYEmu: { default: null as number | null },
      relV: { default: null as string | null },
      relH: { default: null as string | null },
      posH: { default: null as string | null },
      posV: { default: null as string | null },
      wrapDistTopEmu: { default: null as number | null },
      wrapDistBottomEmu: { default: null as number | null },
      wrapDistLeftEmu: { default: null as number | null },
      wrapDistRightEmu: { default: null as number | null },

      border: { default: null as { color: string; widthPt: number } | null },

      lineCenterV: { default: false },

      rotDeg: { default: null as number | null },
      flipH: { default: false },
      flipV: { default: false },

      layers: { default: null as PictureLayer[] | null },

      rawRPr: { default: null as string | null, rendered: false },

      rule: { default: null as InlineRule | null },

      leadRule: { default: false },

      leadRuleFull: { default: false },
    }
  },
  parseHTML() {
    return [
      { tag: 'img[data-inline-image]' },
      { tag: 'span[data-inline-rule]', getAttrs: (el) => parseInlineRuleEl(el as HTMLElement) },
    ]
  },
  renderHTML({ node }) {
    const rule = node.attrs.rule as InlineRule | null
    if (rule) {
      const ruleAttrs: Record<string, string> = {
        class: INLINE_RULE_CLASS,
        'data-inline-rule': JSON.stringify(rule),
        'data-xml': String(node.attrs.xml ?? ''),
      }
      if (node.attrs.leadRule) ruleAttrs['data-lead-rule'] = '1'
      if (node.attrs.leadRuleFull) ruleAttrs['data-lead-rule-full'] = '1'
      const decls = inlineRuleDecls(rule)
      if (decls.length > 0) ruleAttrs.style = decls.join(';')
      return ['span', ruleAttrs]
    }
    const attrs: Record<string, string> = {
      'data-inline-image': '1',
      class: 'doc-inline-img',
      src: String(node.attrs.dataUrl),
    }
    const w = Number(node.attrs.widthPx)
    const h = Number(node.attrs.heightPx)
    const styles: string[] = []
    if (w > 0) styles.push(`width:${w}px`, h > 0 ? `height:${h}px` : 'height:auto')
    const ib = node.attrs.border as { color: string; widthPt: number } | null
    if (ib) {

      styles.push(
        `border:${((ib.widthPt * 96) / 72).toFixed(1)}px solid #${String(ib.color).replace(/[^0-9A-Fa-f]/g, '')}`,
      )
    }
    styles.push(...pictureLayerDecls(node.attrs.layers as PictureLayer[] | null))
    const xf = pictureTransformFns(node.attrs.rotDeg, node.attrs.flipH, node.attrs.flipV)
    const px = (v: number) => `${v.toFixed(1)}px`
    const wrap = node.attrs.wrap as string | null
    const geom = resolveAnchor(runPictureAnchor(node.attrs), {}, RUN_PICTURE_CTX)
    const pageRelV = geom.pageRelY
    if (wrap === 'front' || wrap === 'behind') {

      const left = geom.x ?? 0
      const top = geom.y ?? 0

      const lx = Math.min(left, 0)
      const ty = Math.min(top, 0)

      const dy =
        geom.yOrigin === 'page'
          ? `calc(${px(top - ty)} - var(--doc-margin-top,0px))`
          : geom.yOrigin === 'paragraph'
            ? `calc(${px(top - ty)} - var(--anchor-before,0px))`
            : px(top - ty)

      const pageRelX = geom.pageRelX && geom.x != null

      const dx = pageRelX
        ? `calc(${px(left - lx)}${geom.xOrigin === 'page' ? ' - var(--doc-margin-left,0px)' : ''} - var(--page-rel-x-undo,0px))`
        : geom.xAlign === 'center'
          ? `calc(50% - ${px(w / 2)})`
          : geom.xAlign === 'right'
            ? `calc(100% - ${px(w)})`
            : `calc(${px(left - lx)} - var(--anchor-ind,0px))`
      styles.push(
        `position:absolute;left:${px(lx)};top:${px(ty)}`,
        `transform:translate(${dx}, ${dy})${xf.length ? ` ${xf.join(' ')}` : ''}`,
        'max-width:none',
      )
      attrs.style = styles.join(';')
      if (wrap === 'behind') attrs.class += ' doc-inline-img--behind'
      if (pageRelV && (geom.y != null || geom.yAlign === 'top')) {
        attrs['data-page-rel-v'] = '1'
        if (geom.yOrigin === 'page') attrs['data-page-rel-from'] = 'page'
      }
      if (pageRelX) {
        attrs['data-page-rel-x'] = '1'
        attrs['data-page-rel-x-px'] = left.toFixed(1)
        if (geom.xOrigin === 'page') attrs['data-page-rel-x-from'] = 'page'
      }
      return [
        'span',
        { class: 'doc-inline-img-anchor', 'data-inline-image-anchor': '1' },
        ['img', attrs],
      ]
    }
    if (xf.length) styles.push(`transform:${xf.join(' ')}`)

    const qt = quarterTurnInsetPx(w, h, node.attrs.rotDeg)

    if (qt) styles.push('max-width:none')

    const bandGap = wrap === 'topBottom' ? 2 : 0
    const margin: Record<'top' | 'right' | 'bottom' | 'left', string | null> = {
      top: qt ? px(qt + bandGap) : null,
      right: qt && !wrap ? px(-qt) : null,
      bottom: qt ? px(qt + bandGap) : null,
      left: qt && !wrap ? px(-qt) : null,
    }

    if (wrap) attrs.class += ` doc-inline-img--wrap-${wrap}`

    const tx = geom.x

    const pageX = geom.xOrigin === 'page' ? ' - var(--doc-margin-left,0px)' : ''
    const colX = pageX ? '' : ANCHOR_IND_SUB

    const colW = (pageX: string, pad = true): string =>
      `100%${pageX ? '' : ` + var(--anchor-ind,0px)${pad ? ' + var(--anchor-pad,0px)' : ''}`} + var(--doc-margin-right,0px)`
    if (tx != null && wrap) {

      if (wrap.endsWith('-right') && w > 0) {
        const inset = pageX
          ? `100% - ${px(tx + w)} + var(--doc-margin-left,0px)`
          : `100% - calc(${px(tx + w)}${ANCHOR_IND_SUB})`
        margin.right = `max(${inset}, -1 * var(--doc-margin-right,0px))`
        styles.push('max-width:none')
      } else if (wrap.endsWith('-left')) {
        margin.left = `calc(clamp(-1 * var(--doc-margin-left,0px), ${px(tx)}${pageX}, ${colW(pageX)} - ${px(w)})${colX})`
        styles.push('max-width:none')
      } else if (wrap === 'topBottom') {

        margin.left = pageX ? `calc(${px(tx)}${pageX})` : px(tx)
        margin.right = 'auto'
        styles.push('max-width:none')
      }
    } else if (geom.xAlign === 'center' && wrap?.endsWith('-left') && w > 0) {

      margin.left = `max(-1 * var(--doc-margin-left,0px), calc(50% - ${px(w / 2)} - var(--anchor-ind,0px) / 2 - var(--anchor-pad,0px) / 2))`
      styles.push('max-width:none')
    }
    let sliverGuard: string | null = null
    if (wrap) {
      const distancePx = (attr: string): number | null =>
        node.attrs[attr] != null ? Number(node.attrs[attr]) / EMU_PER_PX : null
      const top = distancePx('wrapDistTopEmu')
      const bottom = distancePx('wrapDistBottomEmu')
      const left = distancePx('wrapDistLeftEmu')
      const right = distancePx('wrapDistRightEmu')
      if (top != null) margin.top = px(top + qt)
      if (bottom != null) margin.bottom = px(bottom + qt)

      if (wrap.endsWith('-right') && (left != null || qt)) margin.left = px((left ?? 12) - qt)
      if (wrap.endsWith('-left') && (right != null || qt)) margin.right = px((right ?? 12) - qt)
      if (tx != null && wrap !== 'topBottom') {
        sliverGuard = wrapSliverGuardCss(wrap, tx + qt, qt ? h : w, right, qt)
      }

      if (wrap !== 'topBottom') {
        const ghostY = !pageRelV ? (geom.y ?? 0) : 0
        if (tx != null) {

          styles.push(
            `--obs-left:calc(clamp(-1 * var(--doc-margin-left,0px), ${px(tx)}${pageX}, ${colW(pageX, false)} - ${px(w)})${pageX ? '' : ' - var(--anchor-ind,0px)'})`,
          )
          attrs['data-obs-x'] = tx.toFixed(1)
          if (pageX) attrs['data-obs-x-from'] = 'page'
        } else {
          styles.push(wrap.endsWith('-right') ? '--obs-right:0px' : '--obs-left:0px')
        }
        styles.push(`--obs-top:${px(ghostY)}`)
        attrs['data-obs-y'] = ghostY.toFixed(1)
        attrs['data-wrap-dist'] =
          `${(left ?? 12).toFixed(1)} ${(right ?? 12).toFixed(1)} ${(top ?? 0).toFixed(1)} ${(bottom ?? 0).toFixed(1)}`
      }

      const ty = !pageRelV ? (geom.y ?? 0) : 0
      if (isBandOffsetPicture(node.attrs)) {

        attrs.class += ' doc-inline-img--band-offset'
        margin.top = px(ty)
        margin.bottom = px(bottom ?? 0)
        styles.push(`shape-outside:inset(${px(ty)} 0 0 0)`, 'max-width:none')
        const x =
          tx != null
            ? `calc(${px(tx)}${pageX}${colX})`
            : `calc(50% - ${px(w / 2)} - var(--anchor-ind,0px) / 2 - var(--anchor-pad,0px) / 2)`
        margin.left = x
        margin.right = `max(0px, calc(100% - ${px(w)} - ${x}))`
      } else if ((ty !== 0 || qt) && wrap !== 'topBottom') {

        margin.top = px(ty)

        if (ty - qt > 0) styles.push(`shape-outside:inset(${px(ty - qt)} 0 0 0)`)

        if (ty < 0 && !/layoutInCell="(?:0|false)"/.test(String(node.attrs.xml ?? ''))) {
          margin.top = `calc(${px(ty)} + var(--cell-lift,0px))`
          attrs['data-cell-lift'] = '1'
        }
      } else if (wrap === 'topBottom' && ty > 0) {

        margin.top = px(ty + qt + bandGap)
      }
    }

    if (
      wrap &&
      geom.yOrigin === 'page' &&
      (geom.y != null || geom.yAlign === 'top') &&
      wrap !== 'topBottom'
    ) {
      margin.top = `min(0px, calc(${px(geom.y ?? 0)} - var(--doc-margin-top,0px)))`
    }

    if (node.attrs.lineCenterV && h > 0) margin.top = `calc(0.75em - ${px(h / 2)})`

    if (wrap && wrap !== 'topBottom' && w > 0 && !CELL_PIC_RE.test(String(node.attrs.xml ?? ''))) {
      attrs['data-cell-pic'] = '1'
      if (pageRelV && geom.y != null) {
        styles.push(`--cell-y:${px(geom.y)}`)
        margin.top = `calc(${margin.top ?? '0px'} + var(--cell-page-y,0px))`
      }
      const near = wrap.endsWith('-right') ? 'right' : 'left'
      const far = near === 'left' ? 'right' : 'left'
      const nearM = margin[near] ?? '0px'
      const farM = margin[far] ?? '12px'
      const room = `100% - ${px(w)} - ${nearM} + var(--cell-slack,100000px)`
      margin[far] = `min(${farM}, calc(${room}))`
      margin.bottom = `calc(${margin.bottom ?? '0px'} + clamp(0px, (${farM} - (${room})) * 1000, var(--cell-line,0px)))`
    }

    if (!wrap && !qt && !node.attrs.lineCenterV && h > 0) styles.push(`--doc-obj-h:${px(h)}`)
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      if (margin[side] != null) styles.push(`margin-${side}:${margin[side]}`)
    }
    if (sliverGuard) styles.push(sliverGuard)
    if (styles.length) attrs.style = styles.join(';')
    return ['img', attrs]
  },
  addNodeView() {
    return ({ node }) => {
      const render = (n: PmNode) =>
        DOMSerializer.renderSpec(document, n.type.spec.toDOM!(n)).dom as HTMLElement

      if (node.attrs.rule || node.attrs.wrap) return { dom: render(node), update: () => false }
      const img = render(node) as HTMLImageElement
      const dom = document.createElement('span')
      dom.className = INLINE_PIC_CLASS
      dom.appendChild(img)
      for (const spec of imageSelectionControlsSpec())
        dom.appendChild(DOMSerializer.renderSpec(document, spec as never).dom)
      return {
        dom,
        update: (n: PmNode) => {
          if (n.type !== node.type || n.attrs.rule || n.attrs.wrap) return false
          const fresh = render(n) as HTMLImageElement
          if (fresh.tagName !== 'IMG') return false
          img.className = fresh.className
          img.setAttribute('style', fresh.getAttribute('style') ?? '')
          if (img.getAttribute('src') !== fresh.getAttribute('src'))
            img.setAttribute('src', fresh.getAttribute('src') ?? '')
          return true
        },
        ignoreMutation: () => true,
      }
    }
  },
  addProseMirrorPlugins() {
    return [inlinePictureResizePlugin(), floatingRunPicturePlugin()]
  },
})

export const DocInlineMath = Node.create({
  name: 'docInlineMath',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      omml: { default: '' },
      mathml: { default: '' },
      latex: { default: null as string | null },

      text: { default: '' },
      sizeHalfPoints: { default: null as number | null },

      display: { default: false },
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-inline-math]' }]
  },
  renderText({ node }) {
    return String(node.attrs.text ?? '')
  },
  renderHTML({ node }) {
    return ['span', inlineMathDomAttrs(node), String(node.attrs.text ?? '')]
  },
  addNodeView() {
    return ({ node, getPos }) => {
      let currentNode = node
      const dom = document.createElement('span')
      const render = () => {
        for (const [key, value] of Object.entries(inlineMathDomAttrs(currentNode))) {
          dom.setAttribute(key, value)
        }
        const mathml = String(currentNode.attrs.mathml ?? '')
        if (mathml) dom.innerHTML = mathml
        else dom.textContent = String(currentNode.attrs.text ?? '')
      }
      render()
      dom.addEventListener('dblclick', () => {

        const latex = currentNode.attrs.latex
        const pos = (getPos as () => number | undefined)()
        if (latex && typeof pos === 'number') {
          window.dispatchEvent(
            new CustomEvent('ai-docs-edit-inline-math', {
              detail: { pos, latex: String(latex), kind: 'inline' },
            }),
          )
        }
      })
      return {
        dom,
        update: (n: PmNode) => {
          if (n.type.name !== 'docInlineMath') return false
          currentNode = n
          render()
          return true
        },
      }
    }
  },
})

function inlineMathDomAttrs(node: { attrs: Record<string, unknown> }): Record<string, string> {
  const size = node.attrs.sizeHalfPoints as number | null
  return {
    'data-inline-math': '1',
    class: node.attrs.display ? 'doc-inline-math doc-inline-math-display' : 'doc-inline-math',
    ...(size ? { style: `font-size:${size / 2}pt` } : {}),
    title: node.attrs.latex
      ? t('editorEquationEditHint', { latex: String(node.attrs.latex) })
      : t('editorEquation'),
  }
}

export const DocHardBreak = Node.create({
  name: 'hardBreak',
  inline: true,
  group: 'inline',
  selectable: false,
  linebreakReplacement: true,

  marks: '_',
  addAttributes() {
    return {

      pageBreak: { default: false },

      colBreak: { default: false },

      wrapBreak: { default: false },

      mathBreak: { default: false },
    }
  },
  parseHTML() {
    return [
      { tag: 'br.doc-math-br', attrs: { mathBreak: true } },
      { tag: 'br.doc-page-br', attrs: { pageBreak: true } },
      { tag: 'br.doc-col-br', attrs: { colBreak: true } },
      { tag: 'br.doc-wrap-br', attrs: { wrapBreak: true } },
      { tag: 'br' },
    ]
  },
  renderHTML({ node }) {
    return node.attrs.pageBreak
      ? ['br', { class: 'doc-page-br' }]
      : node.attrs.colBreak
        ? ['br', { class: 'doc-col-br' }]
        : node.attrs.wrapBreak
          ? ['br', { class: 'doc-wrap-br' }]
          : node.attrs.mathBreak
            ? ['br', { class: 'doc-math-br' }]
            : ['br']
  },
  addKeyboardShortcuts() {
    return {
      'Shift-Enter': () => this.editor.commands.insertContent({ type: 'hardBreak' }),
    }
  },
})

export const WordSelectAllDelete = Extension.create({
  name: 'wordSelectAllDelete',
  onBeforeCreate() {

    this.editor.on('mount', () => this.editor.unregisterPlugin('clearDocument'))
  },
})

export const HeadingEnterNextStyle = Extension.create({
  name: 'headingEnterNextStyle',
  priority: 1001,
  addKeyboardShortcuts() {
    return {
      Enter: () => {
        const { $from, empty } = this.editor.state.selection
        const parent = $from.parent
        if (
          !empty ||
          parent.type.name !== 'docHeading' ||
          parent.content.size === 0 ||
          $from.parentOffset !== parent.content.size ||
          parent.attrs.styleId == null
        )
          return false
        return this.editor
          .chain()
          .splitBlock()
          .command(({ state, tr, dispatch }) => {
            const $caret = state.selection.$from
            const block = $caret.parent
            if (block.type.name !== 'docParagraph' || block.attrs.styleId == null) return true
            if (dispatch) {

              tr.setNodeMarkup($caret.before($caret.depth), undefined, {
                ...block.attrs,
                styleId: null,
                pageBreakBefore: false,
              })
            }
            return true
          })
          .run()
      },
    }
  },
})

export const EnterReplacesSelection = Extension.create({
  name: 'enterReplacesSelection',
  addKeyboardShortcuts() {
    return {
      Enter: () => {
        const sel = this.editor.state.selection

        const paraFormat = firstParaFormatIn(sel.$from.doc, sel.from, sel.to)
        const carryMarks = () => {

          const marks = firstTextMarksIn(sel.$from.doc, sel.from, sel.to)

          const found = (marks ?? sel.$from.marks()).filter((mark) =>
            FORMAT_MARKS.has(mark.type.name),
          )
          const tr = this.editor.state.tr.setMeta('addToHistory', false)
          let changed = false

          const $head = this.editor.state.selection.$from
          const boundary = $head.before($head.depth)
          const caretBlock = $head.parent
          const prev = this.editor.state.doc.resolve(boundary).nodeBefore
          const restoreOn = (pos: number, node: PmNode, extras: Record<string, unknown>) => {
            const restore =
              paraFormat && node.content.size === 0 && paraFormatIsDefault(node) ? paraFormat : null
            if (!restore && Object.keys(extras).length === 0) return
            tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...restore, ...extras })
            changed = true
          }
          if (prev && prev.isTextblock && prev.content.size === 0 && 'caretMarks' in prev.attrs) {
            restoreOn(
              boundary - prev.nodeSize,
              prev,
              found.length > 0 ? { caretMarks: serializeMarks(found) } : {},
            )
          }
          if (caretBlock.isTextblock && 'caretMarks' in caretBlock.attrs) {
            restoreOn(boundary, caretBlock, {})
          }
          if (found.length > 0) {
            tr.setStoredMarks([...found])
            changed = true
          }
          if (changed) this.editor.view.dispatch(tr)
        }
        if (sel instanceof AllSelection) {

          this.editor.commands.deleteSelection()
          this.editor.chain().setTextSelection(1).splitBlock().run()
          carryMarks()
          return true
        }
        if (sel.empty || !(sel instanceof TextSelection)) return false
        if (sel.$from.sameParent(sel.$to)) return false
        this.editor.commands.deleteSelection()
        this.editor.commands.splitBlock()
        carryMarks()
        return true
      },
    }
  },
})

export const WordEditorShortcuts = Extension.create({
  name: 'wordEditorShortcuts',
  addKeyboardShortcuts() {
    return {

      Enter: () => {
        const { $from, empty } = this.editor.state.selection
        if (!empty) return false
        const parent = $from.parent
        if (!parent.isTextblock || parent.attrs.pageBreakBefore !== true) return false

        if (parent.content.size === 0 || parent.type.name === 'docListItem') return false
        const atStart = $from.parentOffset === 0
        return this.editor
          .chain()
          .splitBlock()
          .command(({ state, tr, dispatch }) => {
            const caret = state.selection.$from
            const secondPos = caret.before(caret.depth)
            const firstHalf = state.doc.resolve(secondPos).nodeBefore
            if (!firstHalf || !('pageBreakBefore' in firstHalf.attrs)) return false
            if (dispatch) {
              if (atStart) {
                tr.setNodeMarkup(secondPos - firstHalf.nodeSize, undefined, {
                  ...firstHalf.attrs,
                  pageBreakBefore: false,
                })
                tr.setNodeMarkup(secondPos, undefined, {
                  ...caret.parent.attrs,
                  pageBreakBefore: true,
                })
              } else if (caret.parent.attrs.pageBreakBefore === true) {
                tr.setNodeMarkup(secondPos, undefined, {
                  ...caret.parent.attrs,
                  pageBreakBefore: false,
                })
              }
              dispatch(tr.scrollIntoView())
            }
            return true
          })
          .run()
      },
      'Mod-Enter': () => insertPageBreak(this.editor),
      'Mod-Shift-Enter': () => insertColumnBreak(this.editor),

      'Mod-Shift-Space': () => this.editor.commands.insertContent('\u00a0'),
      'Mod-Shift--': () => this.editor.commands.insertContent('\u2011'),
      'Alt-Shift-ArrowUp': () => moveBlocks(this.editor, -1),
      'Alt-Shift-ArrowDown': () => moveBlocks(this.editor, 1),
    }
  },
})

export const DocParagraph = Node.create({
  name: 'docParagraph',
  group: 'block',
  content: 'inline*',
  addAttributes() {
    return { ...anchorAttrs }
  },
  parseHTML() {

    return [{ tag: 'p', getAttrs: (el) => clipboardParaAttrs(el as HTMLElement) }]
  },
  renderHTML({ node }) {
    return ['p', blockAttrs(node), paraContentSpec(node)]
  },
  addKeyboardShortcuts() {
    return {

      Backspace: () => {
        const { state } = this.editor
        const { $from, empty } = state.selection
        if (!empty || $from.parentOffset !== 0) return false
        const node = $from.parent
        if (node.type.name !== 'docParagraph' || !(Number(node.attrs.indentLeft) > 0)) return false
        const styleLeft = styleIndentLeftTw(node.attrs.styleId as string | null, this.editor)
        const firstLine = node.attrs.indentFirstLine as number | null
        return this.editor.commands.command(({ tr }) => {
          tr.setNodeMarkup($from.before(), undefined, {
            ...node.attrs,
            indentLeft: styleLeft ? 0 : null,
            indentFirstLine: firstLine != null && firstLine < 0 ? null : firstLine,
          })
          return true
        })
      },
    }
  },
})

function styleIndentLeftTw(styleId: string | null, editor: Editor): number | null {
  if (!styleId) return null
  const storage = editor.storage.listNumbering as ListNumberingStorage | undefined
  return storage?.styles?.get(styleId)?.display?.indentLeftTwips ?? null
}

function listTextIndentTw(node: PmNode, editor: Editor): number {
  if (node.attrs.indentLeft != null) return Number(node.attrs.indentLeft)
  const ilvl = Number(node.attrs.ilvl) || 0
  const storage = editor.storage.listNumbering as ListNumberingStorage | undefined
  const numId = node.attrs.numId as string | null
  const level = numId != null ? storage?.defs.get(numId)?.levels[ilvl] : undefined
  if (level?.indentLeft !== undefined) return level.indentLeft
  return (
    styleIndentLeftTw(node.attrs.styleId as string | null, editor) ?? 792 + 432 * Math.min(ilvl, 4)
  )
}

function paragraphAttrsOfListItem(node: PmNode): Record<string, unknown> {
  const {
    kind: _k,
    numId: _n,
    ilvl: _l,
    indentLeft: _il,
    indentFirstLine: _if,
    ...rest
  } = node.attrs
  return { ...rest, docxIndex: null }
}

export const DocHeading = Node.create({
  name: 'docHeading',
  group: 'block',
  content: 'inline*',
  addAttributes() {
    return {
      ...anchorAttrs,
      level: { default: 1 },

      outlineOnly: { default: null as boolean | null },
    }
  },
  parseHTML() {
    return [1, 2, 3, 4, 5, 6].map((level) => ({
      tag: `h${level}`,
      getAttrs: (el) => ({ level, ...clipboardParaAttrs(el as HTMLElement) }),
    }))
  },
  renderHTML({ node }) {
    const level = Math.min(Math.max(Number(node.attrs.level) || 1, 1), 6)
    const attrs = blockAttrs(node)

    if (node.attrs.outlineOnly) attrs.class = `${attrs.class ?? ''} doc-outline-only`.trim()
    return [`h${level}`, attrs, paraContentSpec(node)]
  },
})

export const DocListItem = Node.create({
  name: 'docListItem',
  group: 'block',
  content: 'inline*',
  addAttributes() {
    return {
      ...anchorAttrs,
      kind: { default: 'bullet' as 'bullet' | 'ordered' },
      numId: { default: null as string | null },
      ilvl: { default: 0 },
    }
  },
  parseHTML() {
    const ilvlOf = (el: HTMLElement): number => {
      let depth = -1
      for (let node = el.parentElement; node; node = node.parentElement) {
        if (node.tagName === 'UL' || node.tagName === 'OL') depth++
      }
      return Math.max(0, Math.min(depth, 8))
    }
    return [
      {
        tag: 'li',
        getAttrs: (el) => ({
          kind: (el as HTMLElement).closest('ol') ? 'ordered' : 'bullet',
          ilvl: ilvlOf(el as HTMLElement),
          ...clipboardParaAttrs(el as HTMLElement),
        }),
      },

      {
        tag: 'div.doc-li',
        getAttrs: (el) => {
          const div = el as HTMLElement
          const attrs = clipboardParaAttrs(div) ?? {}
          if (attrs.kind === undefined) {
            attrs.kind = div.classList.contains('doc-li-ordered') ? 'ordered' : 'bullet'
          }
          if (attrs.ilvl === undefined) {
            const m = /(?:^|\s)ilvl-(\d)(?:\s|$)/.exec(div.className)
            attrs.ilvl = m ? Number(m[1]) : 0
          }
          return attrs
        },
      },
    ]
  },
  renderHTML({ node }) {
    const base = blockAttrs(node, { includeIndent: false, listGeometry: true })
    const cls = [
      'doc-li',
      `doc-li-${node.attrs.kind}`,
      `ilvl-${Math.min(Number(node.attrs.ilvl) || 0, 4)}`,
      base['class'] ?? '',
    ]
      .filter(Boolean)
      .join(' ')

    if (node.attrs.numId != null) base['data-num'] = String(node.attrs.numId)
    return ['div', { ...base, class: cls }, paraContentSpec(node)]
  },
  addCommands() {
    return {

      continueDocList:
        () =>
        ({ state, chain }: { state: EditorState; chain: () => ChainedCommands }) => {
          const { $from, empty } = state.selection
          if (!empty) return false
          const node = $from.parent
          if (node.type.name !== 'docListItem') return false
          if (node.content.size === 0) {

            const ilvl = Number(node.attrs.ilvl) || 0
            if (ilvl > 0)
              return chain()
                .updateAttributes('docListItem', { ilvl: ilvl - 1 })
                .run()
            return chain()
              .command(({ tr }) => {
                tr.setNodeMarkup($from.before(), state.schema.nodes.docParagraph, {
                  ...paragraphAttrsOfListItem(node),
                  styleId: null,
                })
                return true
              })
              .run()
          }
          return chain()
            .splitBlock()
            .command(({ tr, dispatch }) => {
              const pos = tr.selection.$from.before(tr.selection.$from.depth)
              const created = tr.doc.nodeAt(pos)
              if (!created) return false

              if (dispatch) {
                tr.setNodeMarkup(pos, state.schema.nodes.docListItem, {
                  ...created.attrs,
                  docxIndex: null,
                  kind: node.attrs.kind,
                  numId: node.attrs.numId,
                  ilvl: node.attrs.ilvl,
                })
              }
              return true
            })
            .run()
        },
    } as Partial<RawCommands>
  },
  addKeyboardShortcuts() {

    const atLevelPoint = () => {
      const { $from, $to } = this.editor.state.selection
      return $from.parentOffset === 0 || !$from.sameParent($to)
    }
    const changeLevel = (delta: number) => () => {
      if (!this.editor.isActive('docListItem')) return false
      if (!atLevelPoint()) {
        if (delta < 0) return true
        return this.editor.commands.command(({ tr }) => {
          tr.insertText('\t').scrollIntoView()
          return true
        })
      }
      const ilvl = Number(this.editor.getAttributes('docListItem').ilvl) || 0
      const next = Math.min(Math.max(ilvl + delta, 0), 8)
      if (next === ilvl) return true
      return this.editor.commands.updateAttributes('docListItem', { ilvl: next })
    }

    const removeMarker = () => {
      const { state } = this.editor
      const { $from, empty } = state.selection
      if (!empty || $from.parentOffset !== 0) return false
      const node = $from.parent
      if (node.type.name !== 'docListItem') return false
      const left = listTextIndentTw(node, this.editor)

      const keepZero = !!styleIndentLeftTw(node.attrs.styleId as string | null, this.editor)
      return this.editor.commands.command(({ tr }) => {
        tr.setNodeMarkup($from.before(), state.schema.nodes.docParagraph, {
          ...paragraphAttrsOfListItem(node),
          indentLeft: left > 0 || keepZero ? left : null,
        })
        return true
      })
    }
    return {
      Tab: changeLevel(1),
      'Shift-Tab': changeLevel(-1),
      Enter: () => (this.editor.commands as unknown as DocListCommands).continueDocList(),
      Backspace: removeMarker,
    }
  },
})

interface DocListCommands {
  continueDocList: () => boolean
}

export interface ListNumberingStorage {

  defs: Map<string, NumberingDef>

  styles?: Map<string, StyleInfo>
  docDefaults?: DocDefaults

  defaultTabTwips?: number

  indentNotTabStop?: boolean
}

declare module '@tiptap/core' {
  interface Storage {
    listNumbering: ListNumberingStorage
  }
}

const LINE_FACTOR_BLOCKS = new Set(['docParagraph', 'docHeading', 'docListItem'])
const lineFactorCache = new WeakMap<
  PmNode,
  { style: string; cls?: string; runs?: RunFactorRange[] }
>()

const inlineSegmentsCache = new WeakMap<PmNode, { key: string; result: InlineSegments }>()

export function paragraphInlineSegments(
  node: PmNode,
  eaOf: EaFamilyOf,
  asciiOf: AsciiFamilyOf,
): InlineSegments {
  const inheritedAscii = asciiOf(node.attrs.styleId)
  const inheritedEa = eaOf(node.attrs.styleId)
  const balanced = balancedSpaceWideningOn()
  const key = `${inheritedAscii}|${inheritedEa}|${balanced}`
  const cached = inlineSegmentsCache.get(node)
  if (cached && cached.key === key) return cached.result
  const runs: InlineRun[] = []
  let offset = 0
  node.forEach((child) => {
    if (child.isText && child.text) {
      const mark = child.marks.find((m) => m.type.name === 'docTextStyle')
      const a = mark?.attrs
      runs.push({
        text: child.text,
        offset,
        size: child.nodeSize,
        attrs: a
          ? {
              font: a.font as string | null,
              fontAscii: a.fontAscii as string | null,
              eastAsiaFont: a.eastAsiaFont as string | null,
              eaSlotEmpty: a.eaSlotEmpty as boolean | null,
              rawRPr: a.rawRPr as string | null,
            }
          : null,
      })
    } else runs.push({ text: '', offset, size: child.nodeSize, attrs: null })
    offset += child.nodeSize
  })
  const text = node.textContent

  let simsunGapLineHeight: string | null = null
  if (node.attrs.lineRule !== 'exact' && SIMSUN_GAP_CHAR_RE.test(text)) {
    const m =
      Number(node.attrs.lineSpacing) ||
      (node.attrs.lineRule === 'auto' && node.attrs.lineRawTwips
        ? Number(node.attrs.lineRawTwips) / 240
        : node.attrs.lineRule || node.attrs.lineRawTwips
          ? 1
          : 'inherited')
    simsunGapLineHeight = cssSimsunGapLineExpr(m)
  }
  const result = inlineSegments({
    runs,
    autospace: autospaceMode(node.attrs.autoSpace),
    inheritedAscii,
    inheritedEa,
    wordWrap: node.attrs.wordWrap !== false,
    balancedSpaces: balanced,
    justified: node.attrs.align === 'justify' || node.attrs.align === 'distribute',
    simsunGapLineHeight,
  })
  inlineSegmentsCache.set(node, { key, result })
  return result
}

function wordJoinerWidget(): HTMLElement {
  const span = document.createElement('span')
  span.className = 'doc-kr-wj'
  span.textContent = '\u2060'
  return span
}

const SIDE_WRAP_RE = /^(?:square|tight|through)-(left|right)$/
const wrapGroupCache = new WeakMap<PmNode, Array<{ offset: number; style: string }> | null>()

function wrapGroupDecos(node: PmNode): Array<{ offset: number; style: string }> | null {
  let cached = wrapGroupCache.get(node)
  if (cached !== undefined) return cached
  const pics: WrapPicture[] = []
  const offsets: number[] = []
  node.forEach((child, offset) => {
    if (child.type.name !== 'docInlineImage') return
    const a = child.attrs
    const side = SIDE_WRAP_RE.exec(String(a.wrap ?? ''))?.[1] as 'left' | 'right' | undefined
    const w = Number(a.widthPx)
    const h = Number(a.heightPx)
    if (
      !side ||
      a.offsetXEmu == null ||
      a.relH === 'page' ||
      a.relV === 'page' ||
      a.relV === 'margin' ||
      a.lineCenterV ||
      a.rule ||
      !(w > 0) ||
      !(h > 0) ||
      quarterTurnInsetPx(w, h, a.rotDeg)
    ) {
      return
    }
    const d = (k: string, dflt: number): number => (a[k] != null ? Number(a[k]) / EMU_PER_PX : dflt)
    pics.push({
      side,
      x: Number(a.offsetXEmu) / EMU_PER_PX,
      y: a.offsetYEmu != null ? Number(a.offsetYEmu) / EMU_PER_PX : 0,
      w,
      h,
      dist: [
        d('wrapDistLeftEmu', side === 'right' ? 12 : 0),
        d('wrapDistRightEmu', side === 'left' ? 12 : 0),
        d('wrapDistTopEmu', 0),
        d('wrapDistBottomEmu', 0),
      ],
      turned: !!(a.rotDeg || a.flipH || a.flipV),
    })
    offsets.push(offset)
  })
  cached = null
  if (pics.length >= 2) {
    const out: Array<{ offset: number; style: string }> = []
    wrapGroupCss(pics).styles.forEach((style, i) => {
      if (style) out.push({ offset: offsets[i], style })
    })
    if (out.length) cached = out
  }
  wrapGroupCache.set(node, cached)
  return cached
}

const anchorOriginCache = new WeakMap<PmNode, boolean>()
function hostsAnchoredPicture(node: PmNode): boolean {
  let hosts = anchorOriginCache.get(node)
  if (hosts === undefined) {
    hosts = false
    node.descendants((child) => {
      if (
        child.type.name === 'docInlineImage' &&
        (child.attrs.wrap === 'front' || child.attrs.wrap === 'behind')
      ) {
        hosts = true
      }
      return !hosts
    })
    anchorOriginCache.set(node, hosts)
  }
  return hosts
}

type EaFamilyOf = FaceOf

export type AsciiFamilyOf = FaceOf
export { asciiFamilyResolver, inheritedEaFamily }

function lineFactorDecos(doc: PmNode, eaOf: EaFamilyOf, asciiOf: AsciiFamilyOf): DecorationSet {
  const decos: Decoration[] = []
  doc.descendants((node, pos) => pushLineFactorDecos(node, pos, decos, eaOf, asciiOf))
  return DecorationSet.create(doc, decos)
}

function updateLineFactorDecos(
  old: DecorationSet,
  tr: Transaction,
  eaOf: EaFamilyOf,
  asciiOf: AsciiFamilyOf,
): DecorationSet {
  const { doc } = tr
  const touched = touchedTopLevelBlocks(tr)
  if (!touched) return lineFactorDecos(doc, eaOf, asciiOf)

  let set = appendsAtEnd(tr) ? old : old.map(tr.mapping, doc)
  const decos: Decoration[] = []
  for (const offset of touched) {
    const node = doc.nodeAt(offset)
    if (!node) continue
    const end = offset + node.nodeSize

    const stale = set.find(offset, end).filter((d) => d.from >= offset && d.to <= end)
    if (stale.length) set = set.remove(stale)
    if (pushLineFactorDecos(node, offset, decos, eaOf, asciiOf)) {
      node.descendants((child, pos) =>
        pushLineFactorDecos(child, offset + 1 + pos, decos, eaOf, asciiOf),
      )
    }
  }
  return decos.length ? set.add(doc, decos) : set
}

function leadingSizedBreaks(node: PmNode): number[] {
  const offsets: number[] = []
  for (let i = 0, off = 0; i < node.childCount; i++) {
    const child = node.child(i)
    if (child.type.name !== 'hardBreak' || child.attrs.pageBreak || child.attrs.colBreak) break
    if (child.marks.some((m) => m.type.name === 'docTextStyle' && m.attrs.sizeHalfPoints != null))
      offsets.push(off)
    off += child.nodeSize
  }
  return offsets
}

function pushLineFactorDecos(
  node: PmNode,
  pos: number,
  decos: Decoration[],
  eaOf: EaFamilyOf,
  asciiOf: AsciiFamilyOf,
): boolean {
  if (!LINE_FACTOR_BLOCKS.has(node.type.name)) return true

  for (const off of leadingSizedBreaks(node)) {
    decos.push(
      Decoration.inline(pos + 1 + off, pos + 2 + off, { nodeName: 'span', class: 'doc-br-line' }),
    )
  }

  const group = wrapGroupDecos(node)
  if (hostsAnchoredPicture(node) || group) {
    decos.push(Decoration.node(pos, pos + node.nodeSize, { class: 'doc-anchor-origin' }))
  }
  for (const g of group ?? []) {
    decos.push(Decoration.node(pos + 1 + g.offset, pos + 1 + g.offset + 1, { style: g.style }))
  }
  const para = layoutParaOf(node)
  if (node.textContent && !isSpaceOnlyParagraph(para)) {
    let cached = lineFactorCache.get(node)
    if (cached === undefined) {
      const perLine = perLineFactors(node, para)
      const box = textParaLineBox(para, { factor: perLine?.strut })
      const style = box.styles.join(';')
      const cls = box.classes.length ? box.classes.join(' ') : undefined
      cached = { style, ...(cls ? { cls } : {}), ...(perLine ? { runs: perLine.runs } : {}) }
      lineFactorCache.set(node, cached)
    }
    decos.push(
      Decoration.node(pos, pos + node.nodeSize, {
        style: cached.style,
        ...(cached.cls ? { class: cached.cls } : {}),
      }),
    )
    if (cached.runs) {
      for (const r of cached.runs) {
        decos.push(
          Decoration.inline(pos + 1 + r.from, pos + 1 + r.to, {
            class: 'doc-run-lf',
            style: r.style,
          }),
        )
      }
    }
    const inline = paragraphInlineSegments(node, eaOf, asciiOf)
    for (const seg of inline.segments) {
      decos.push(
        Decoration.inline(pos + 1 + seg.from, pos + 1 + seg.to, {

          ...(seg.cls ? { class: seg.cls } : {}),
          ...(seg.style ? { style: seg.style } : {}),
        }),
      )
    }
    for (const at of inline.joiners) {
      decos.push(Decoration.widget(pos + 1 + at, wordJoinerWidget, { side: 0, key: 'kr-wj' }))
    }
  }
  return false
}

export const LineFactorExtension = Extension.create({
  name: 'lineFactorLive',
  addProseMirrorPlugins() {
    const key = new PluginKey<DecorationSet>('lineFactorLive')
    const editor = this.editor

    const getStorage = () => editor?.storage?.listNumbering as ListNumberingStorage | undefined
    const eaOf: EaFamilyOf = eaFamilyResolver(getStorage)
    const asciiOf = asciiFamilyResolver(getStorage)
    return [
      new Plugin<DecorationSet>({
        key,
        state: {
          init: (_config, state) => lineFactorDecos(state.doc, eaOf, asciiOf),
          apply: (tr, old) => {
            if (tr.getMeta(key)) return lineFactorDecos(tr.doc, eaOf, asciiOf)
            if (!tr.docChanged) return old

            if (editor?.view?.composing) return old.map(tr.mapping, tr.doc)
            return updateLineFactorDecos(old, tr, eaOf, asciiOf)
          },
        },
        props: {
          decorations(state) {
            return key.getState(state)
          },
          handleDOMEvents: {
            compositionend: (view) => {
              window.setTimeout(() => {
                if (!view.isDestroyed) view.dispatch(view.state.tr.setMeta(key, true))
              })
              return false
            },
          },
        },
      }),
    ]
  },
})

function firstRunFontAscii(node: PmNode): string | null {
  let font: string | null = null
  node.descendants((child) => {
    if (font !== null) return false
    if (child.isText) {
      const mark = child.marks.find((m) => m.type.name === 'docTextStyle')
      font = ((mark?.attrs.fontAscii ?? mark?.attrs.font) as string | null) ?? null
      return false
    }
    return true
  })
  return font
}

function firstRunSizeHalfPoints(node: PmNode): number | null {
  let sz: number | null = null
  node.descendants((child) => {
    if (sz !== null) return false
    if (child.isText) {
      const mark = child.marks.find((m) => m.type.name === 'docTextStyle')
      sz = markSizeHalfPoints(mark?.attrs)
      return false
    }
    return true
  })
  return sz
}

function defaultParagraphDisplay(storage: ListNumberingStorage): StyleDisplay | undefined {
  for (const info of storage.styles?.values() ?? []) {
    if (info.isDefault && info.type === 'paragraph' && info.display) return info.display
  }
  return undefined
}

function markerParagraphFont(
  styleId: unknown,
  storage: ListNumberingStorage,
): { family: string; sizeHalf: number; bold: boolean } {
  const style = typeof styleId === 'string' ? storage.styles?.get(styleId)?.display : undefined
  const normal = defaultParagraphDisplay(storage)
  const dd = storage.docDefaults
  return {

    family:
      style?.fontAscii ??
      normal?.fontAscii ??
      dd?.asciiFont ??
      style?.font ??
      normal?.font ??
      dd?.eastAsiaFont ??
      'Calibri',
    sizeHalf: style?.sizeHalfPoints ?? normal?.sizeHalfPoints ?? dd?.sizeHalfPoints ?? 20,
    bold: style?.bold ?? normal?.bold ?? dd?.bold ?? false,
  }
}

let markerMeasureCtx: CanvasRenderingContext2D | null | undefined

function measureMarkerTwips(
  text: string,
  family: string,
  sizePt: number,
  bold: boolean,
): number | null {
  if (markerMeasureCtx === undefined) {
    try {
      markerMeasureCtx = document.createElement('canvas').getContext('2d')
    } catch {
      markerMeasureCtx = null
    }
  }
  if (!markerMeasureCtx) return null
  const weight = bold ? '600 ' : ''
  markerMeasureCtx.font = `${weight}${(sizePt * 4) / 3}px "${family.replaceAll('"', '')}", Calibri, sans-serif`
  const w = markerMeasureCtx.measureText(text).width
  return Number.isFinite(w) && w > 0 ? Math.round(w * 15) : null
}

const MARKER_NATURAL_LINE_HEIGHT =
  '--li-marker-lh:calc(var(--doc-line-factor,1.2) * 1em * var(--doc-line-mult,1))'

function substituteMarker(text: string): { text: string; styles: string[] } {
  const sub = substituteBullet(text)
  return sub
    ? { text: sub.glyph, styles: [`--li-marker-font:'${sub.face}'`] }
    : { text, styles: [`--li-marker-font:Arial,'Helvetica Neue',sans-serif`] }
}

function markerClippedByCell(
  doc: PmNode,
  pos: number,
  attrs: Record<string, unknown>,
  level: NumberingLevel,
  szHalfPoints: number,
  storage: ListNumberingStorage,
): boolean {
  const align = attrs.align as string | null | undefined
  const startSide = attrs.bidi || attrs.bidiInferred ? 'right' : 'left'
  if (align && align !== startSide && align !== 'justify' && align !== 'distribute') return false
  const $pos = doc.resolve(pos)
  let inCell = false
  for (let d = $pos.depth; d > 0 && !inCell; d--) {
    const name = $pos.node(d).type.name
    inCell = name === 'docTableCell' || name === 'docTableHeader'
  }
  if (!inCell) return false
  const left =
    attrs.indentLeft != null
      ? Number(attrs.indentLeft)
      : (level.indentLeft ?? 792 + 432 * Number(attrs.ilvl || 0))
  const firstLine = specialIndentTw(attrs, level, storage) ?? -360
  return left + firstLine + szHalfPoints * 5 <= 0
}

function specialIndentTw(
  attrs: Record<string, unknown>,
  level: NumberingLevel,
  storage: ListNumberingStorage,
): number | null {
  const display =
    typeof attrs.styleId === 'string'
      ? storage.styles?.get(attrs.styleId)?.display
      : defaultParagraphDisplay(storage)
  return listFirstLineTw(
    attrs.indentFirstLine != null ? Number(attrs.indentFirstLine) : null,
    level,
    display?.indentFirstLineTwips,
  )
}

export function listFirstLineTw(
  ownFirstLine: number | null,
  level: Pick<NumberingLevel, 'hanging' | 'firstLine' | 'indentLeft'>,
  styleFirstLine: number | undefined,
): number | null {
  if (ownFirstLine != null) return ownFirstLine
  if (level.hanging) return -level.hanging
  if (level.firstLine !== undefined) return level.firstLine
  if (level.indentLeft === undefined) return null
  return styleFirstLine || 0
}

function cssString(text: string): string {
  return `"${text.replace(/["\\]/g, '\\$&')}"`
}

function paragraphTabStops(
  attrs: Record<string, unknown>,
  storage: ListNumberingStorage,
): number[] {
  const styleStops =
    typeof attrs.styleId === 'string'
      ? (storage.styles?.get(attrs.styleId)?.display?.tabStops ?? [])
      : []
  let direct: TabStop[] = []
  if (typeof attrs.tabStops === 'string') {
    try {
      const parsed: unknown = JSON.parse(attrs.tabStops)
      if (Array.isArray(parsed)) direct = parsed as TabStop[]
    } catch {

    }
  }
  const cleared = new Set(direct.filter((t) => t.val === 'clear').map((t) => t.pos))
  return [...styleStops.filter((t) => !cleared.has(t.pos)), ...direct]
    .filter((t) => t.val !== 'clear' && t.val !== 'bar' && !t.rel)
    .map((t) => t.pos)
}

function effectiveLineRule(
  nodeAttrs: Record<string, unknown>,
  storage: ListNumberingStorage,
): string | undefined {
  if (nodeAttrs.lineRule != null || nodeAttrs.lineRawTwips != null) {
    return (nodeAttrs.lineRule as string | null) ?? 'auto'
  }
  return storage.styles?.get(String(nodeAttrs.styleId ?? ''))?.display?.lineRule
}

function strayGeometryAttrs(node: PmNode): Record<string, unknown> {
  const ind = node.attrs.strayIndent as StrayIndent | null
  return {
    indentLeft: ind?.leftTwips ?? null,
    indentRight: ind?.rightTwips ?? null,
    indentFirstLine: ind?.firstLineTwips ?? null,
    styleId: node.attrs.strayStyleId,
    ilvl: (node.attrs.strayList as ListItemRef).ilvl,
  }
}

const STRAY_LINE_PROPS = new Set([
  'margin-top',
  'margin-bottom',
  'line-height',
  '--doc-lh-cap',
  '--doc-line-mult',
  '--doc-line-factor',
  '--doc-grid-pitch',
  'font-size',
])
const STRAY_LINE_CLASSES = new Set(['doc-lh-fixed', 'doc-nosnap', 'sp-auto-b', 'sp-auto-a'])

function strayLineCss(spec: DomSpec, strayAttrs: Record<string, string>): string {
  const attrs = spec[1] as Record<string, string>
  for (const cls of (attrs.class ?? '').split(' ')) {
    if (STRAY_LINE_CLASSES.has(cls)) strayAttrs.class += ` ${cls}`
  }
  return (attrs.style ?? '')
    .split(';')
    .filter((decl) => STRAY_LINE_PROPS.has(decl.slice(0, decl.indexOf(':')).trim()))
    .join(';')
}

function strayRunSpecs(run: Run): DomSpec[] {
  const specs = runSpanSpecs(run)
  const family = run.fontAscii ?? run.font
  if (!family || !run.text || specs[0]?.[0] !== 'span') return specs
  const factor = isEaLayoutFace(family)
    ? (cjkDeclaredLineFactor(family) ?? lineHeightFactor(family))
    : lineHeightFactor(family)
  const [tag, a, ...rest] = specs[0] as [string, Record<string, string>, ...unknown[]]
  const lifted: DomSpec = [
    tag,
    {
      ...a,
      class: a.class ? `${a.class} doc-run-lf` : 'doc-run-lf',
      style: `${a.style ? `${a.style};` : ''}--doc-line-factor:${factor}`,
    },
    ...(rest as DomSpec[]),
  ]
  return [lifted, ...specs.slice(1)]
}

function strayTabCss(line: Record<string, unknown>, ind: StrayIndent | null): string {
  let stops: TabStop[] = []
  if (typeof line.tabStops === 'string') {
    try {
      const parsed: unknown = JSON.parse(line.tabStops)
      if (Array.isArray(parsed)) stops = parsed as TabStop[]
    } catch {

    }
  }
  const left = ind?.leftTwips ?? (typeof line.indentLeft === 'number' ? line.indentLeft : 0)
  const next = stops
    .filter((s) => s.val !== 'clear' && s.val !== 'bar' && !s.rel && s.pos > left)
    .map((s) => s.pos)
    .sort((a, b) => a - b)[0]
  return `white-space:pre-wrap;tab-size:${((next ?? left + 720) - left) / 20}pt`
}

export function anchorLineSpec(line: Record<string, unknown>): DomSpec {
  const attrs = blockAttrs({
    attrs: { ...line, docxIndex: null, pageBreakBefore: false },
    textContent: '',
  })
  delete attrs['data-para']
  attrs.class = `${attrs.class ? `${attrs.class} ` : ''}doc-anchor-line`

  if (line.clear) {
    const clear = line.clear === 'all' ? 'both' : String(line.clear)
    attrs.style = `${attrs.style ? `${attrs.style};` : ''}clear:${clear}`
  }
  return ['p', attrs, ['br']]
}

export const AnchorLineExtension = Extension.create({
  name: 'anchorLine',
  addProseMirrorPlugins() {
    const build = (doc: PmNode): DecorationSet => {
      const decos: Decoration[] = []
      doc.descendants((node, pos) => {
        if (node.type.name !== 'docProtected') return true
        const line = node.attrs.anchorLine as Record<string, unknown> | null
        if (
          line &&
          !node.attrs.invisibleMarker &&
          /-(?:left|right)$/.test(String(node.attrs.imageWrap ?? ''))
        ) {
          decos.push(
            Decoration.widget(
              pos + node.nodeSize,
              () => DOMSerializer.renderSpec(document, anchorLineSpec(line) as never).dom,
              { side: -1, key: `anchor-line-${String(node.attrs.docxIndex)}` },
            ),
          )
        }
        return false
      })
      return DecorationSet.create(doc, decos)
    }
    return [
      new Plugin({
        state: {
          init: (_, state) => build(state.doc),
          apply: (tr, old) => {
            if (!tr.docChanged) return old

            const touched = localEditBlocks(tr)
            if (!touched) return build(tr.doc)
            const mapped = old.map(tr.mapping, tr.doc)

            return touchedNeedsRecompute(tr, touched, mapped, (node) =>
              containsNode(node, (n) => n.type.name === 'docProtected'),
            )
              ? build(tr.doc)
              : mapped
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
        },
      }),
    ]
  },
})

export function ruleOverlaySpec(rule: RuleOverlay): DomSpec {

  const top = rule.yPx - (spaceBeforeProp() === 'margin-top' ? rule.spaceBeforePx : 0)

  let style = `left:${rule.xPx}px;top:${Math.round(top * 100) / 100}px;width:${rule.widthPx}px;`
  if (rule.thicknessPx) style += `height:${rule.thicknessPx}px;`
  if (rule.colorHex) style += `background:#${rule.colorHex};`
  return ['span', { class: 'doc-rule-overlay', style }]
}

export const RuleOverlayExtension = Extension.create({
  name: 'ruleOverlay',
  addProseMirrorPlugins() {
    const hasRules = (n: PmNode) =>
      n.type.name === 'docParagraph' && Array.isArray(n.attrs.ruleOverlays)
    const build = (doc: PmNode): DecorationSet => {
      const decos: Decoration[] = []
      doc.descendants((node, pos) => {
        if (!hasRules(node)) return node.type.name !== 'docParagraph'
        decos.push(Decoration.node(pos, pos + node.nodeSize, { class: 'doc-p-ruled' }))
        ;(node.attrs.ruleOverlays as RuleOverlay[]).forEach((rule, i) => {
          decos.push(
            Decoration.widget(
              pos + 1,
              () => DOMSerializer.renderSpec(document, ruleOverlaySpec(rule) as never).dom,
              { side: -1, key: `rule-overlay-${pos}-${i}` },
            ),
          )
        })
        return false
      })
      return DecorationSet.create(doc, decos)
    }
    return [
      new Plugin({
        state: {
          init: (_, state) => build(state.doc),
          apply: (tr, old) => {
            if (!tr.docChanged) return old
            const touched = localEditBlocks(tr)
            if (!touched) return build(tr.doc)
            const mapped = old.map(tr.mapping, tr.doc)
            return touchedNeedsRecompute(tr, touched, mapped, (node) =>
              containsNode(node, hasRules),
            )
              ? build(tr.doc)
              : mapped
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
        },
      }),
    ]
  },
})

export const ListNumberingExtension = Extension.create<object, ListNumberingStorage>({
  name: 'listNumbering',
  addStorage() {
    return { defs: new Map<string, NumberingDef>() }
  },
  addProseMirrorPlugins() {
    const storage = this.storage
    const compute = (doc: PmNode): DecorationSet | null => {
      if (storage.defs.size === 0) return null
      const refs: ListItemRef[] = []
      const nodes: Array<{ pos: number; node: PmNode }> = []
      doc.descendants((node, pos) => {
        if (node.type.name === 'docListItem') {
          const deleted =
            !!node.attrs.paraMarkDel ||
            (node.attrs.blockRevision as { kind?: string } | null)?.kind === 'del'
          refs.push({
            numId: (node.attrs.numId as string | null) ?? null,
            ilvl: Number(node.attrs.ilvl) || 0,
            ...(deleted ? { deleted: true } : {}),
          })
          nodes.push({ pos, node })
          return false
        }

        const strayList =
          node.type.name === 'docProtected' ? (node.attrs.strayList as ListItemRef | null) : null
        if (strayList) {
          refs.push({ numId: strayList.numId, ilvl: strayList.ilvl })
          nodes.push({ pos, node })
          return false
        }
        return true
      })
      if (refs.length === 0) return null
      const markers = computeListMarkerInfos(refs, storage.defs)
      const decos: Decoration[] = []
      markers.forEach((marker, i) => {
        if (marker === null) return
        const styles: string[] = []
        let text = marker.text

        let shown: string | null = null
        if (marker.symbolFont && marker.symbolChar) {
          if (symbolFontCovers(marker.symbolFont, marker.symbolChar)) {
            text = marker.symbolChar
            styles.push(`--li-marker-font:"${marker.symbolFont}"`)
          } else {
            const sub = substituteMarker(text)
            shown = sub.text
            styles.push(...sub.styles)
          }
        }

        const stray = nodes[i].node.type.name === 'docProtected'
        const attrs: Record<string, string> = stray
          ? { 'data-stray-marker': '' }
          : { 'data-marker': shown ?? text }
        if (stray) styles.push(`--li-marker:${cssString(shown ?? text)}`)
        if (marker.picBulletSrc) {
          attrs['data-marker-pic'] = ''
          styles.push(`--li-marker-pic:url("${marker.picBulletSrc}")`)
        }

        const def = refs[i].numId !== null ? storage.defs.get(refs[i].numId as string) : undefined
        const level = def?.levels[Math.max(0, refs[i].ilvl)]
        if (level) {
          const nodeAttrs = stray ? strayGeometryAttrs(nodes[i].node) : nodes[i].node.attrs

          const leftTw =
            nodeAttrs.indentLeft != null ? Number(nodeAttrs.indentLeft) : (level.indentLeft ?? 0)
          if (nodeAttrs.indentLeft == null && level.indentLeft !== undefined) {
            styles.push(`--li-left:${level.indentLeft / 20}pt`)
          }
          if (nodeAttrs.indentRight == null && level.indentRight !== undefined) {
            styles.push(`margin-inline-end:${level.indentRight / 20}pt`)
          }
          const ownFirst =
            nodeAttrs.indentFirstLine == null ? null : Number(nodeAttrs.indentFirstLine)
          const firstTw = specialIndentTw(nodeAttrs, level, storage)
          const runSizeHalf =
            (stray
              ? (nodes[i].node.attrs.strayRuns as Run[] | null)?.[0]?.sizeHalfPoints
              : firstRunSizeHalfPoints(nodes[i].node)) ?? undefined
          const para = markerParagraphFont(nodeAttrs.styleId, storage)
          const markSizeHalf = stray
            ? runSizeHalf
            : ((nodes[i].node.attrs.markSize as number | null) ?? undefined)
          const szHalf = level.szHalfPoints ?? markSizeHalf ?? para.sizeHalf
          if (szHalf) styles.push(`--li-marker-size:${szHalf / 2}pt`)

          const markerFace = marker.symbolFont ? null : (marker.font ?? para.family)
          const fallbackFace =
            markerFace && !marker.picBulletSrc ? markerFallbackFace(text, markerFace) : null
          const liftFace =
            marker.symbolFont ??
            fallbackFace ??
            (markerFace &&
            (SEGOE_UI_SYMBOL_RE.test(markerFace.trim().toLowerCase()) ||
              (marker.font && markerFaceLifts(marker.font)))
              ? markerFace
              : null)
          const exact = effectiveLineRule(nodeAttrs, storage) === 'exact'
          if (fallbackFace) {
            styles.push(`--li-marker-font:'Segoe UI Symbol GO',${cssFontFamily(markerFace!)}`)
          } else if (marker.font) {

            styles.push(`--li-marker-font:${cssString(marker.font)}`)
            if (!liftFace || exact) styles.push('--li-marker-lh:0')
          }
          const lifted = liftFace && !exact
          const textHalf = runSizeHalf ?? para.sizeHalf
          const extraPt =
            szHalf && !fallbackFace && !exact
              ? oversizedMarkerExtraPt(markerFace ?? para.family, szHalf / 2, textHalf / 2)
              : null
          if (lifted) {

            const textPt = (runSizeHalf ?? para.sizeHalf) / 2
            const linePt = symbolBulletLinePt(
              liftFace,
              (szHalf ?? para.sizeHalf) / 2,
              (stray ? null : firstRunFontAscii(nodes[i].node)) ?? para.family,
              textPt,
            )
            if (linePt) {

              styles.push(
                `--li-marker-lh:calc(${linePt}pt + (var(--doc-line-mult,1) - 1) * var(--doc-line-factor,1.2) * ${textPt}pt)`,
                '--li-marker-va:bottom',
              )
            } else {

              styles.push('--li-marker-lh:0')
            }
          } else if (extraPt) {

            styles.push(
              `--li-marker-lh:calc(var(--doc-line-factor,1.2) * ${textHalf / 2}pt * var(--doc-line-mult,1) + ${extraPt}pt)`,
            )
          }
          if (level.color) {
            styles.push(
              `--li-marker-color:#${level.color}`,
              `--dk-li-mc:${darkPageColor(level.color)}`,
            )
          }
          if (level.bold) styles.push('--li-marker-weight:bold')
          if (level.italic) styles.push('--li-marker-style:italic')
          if (level.suff === 'space' || level.suff === 'nothing') attrs['data-suff'] = level.suff
          if (markerClippedByCell(doc, nodes[i].pos, nodeAttrs, level, szHalf ?? 20, storage))
            attrs['data-marker-clip'] = ''

          const tabSuff = level.suff === undefined || level.suff === 'tab'
          let widthTw: number | null = null
          if (
            text &&
            firstTw != null &&
            (level.lvlJc !== undefined ||
              (tabSuff && (firstTw >= 0 || leftTw > 0 || storage.indentNotTabStop)))
          ) {

            widthTw = measureMarkerTwips(
              text,
              marker.font ?? para.family,
              (szHalf ?? para.sizeHalf) / 2,
              para.bold,
            )
          }

          const shift =
            widthTw === null || !level.lvlJc
              ? 0
              : level.lvlJc === 'right'
                ? widthTw
                : Math.round(widthTw / 2)
          if (firstTw != null && firstTw < 0 && (ownFirst == null || shift > 0)) {
            styles.push(`--li-hang:${(-firstTw + shift) / 20}pt`)
          }

          if (firstTw != null && firstTw >= 0) {
            styles.push(`--li-hang:${shift / 20}pt`)
            if (ownFirst == null && firstTw > 0) styles.push(`text-indent:${firstTw / 20}pt`)
          }
          if (tabSuff && widthTw !== null && firstTw != null) {
            const boxStart = leftTw + firstTw - shift
            const stops = paragraphTabStops(nodeAttrs, storage)
            if (level.tabStop !== undefined) stops.push(level.tabStop)
            const defaultTab = storage.defaultTabTwips ?? 720

            const hangStop = firstTw < 0 && (!storage.indentNotTabStop || stops.length === 0)
            let adv = markerTabAdvance(
              boxStart,
              widthTw,
              hangStop ? leftTw : boxStart,
              defaultTab,
              stops,
            )
            if (adv === null && hangStop && storage.indentNotTabStop && defaultTab > 0) {
              const next = (Math.floor((boxStart + widthTw) / defaultTab) + 1) * defaultTab
              if (next < leftTw) adv = next - boxStart
            }
            if (adv !== null) styles.push(`--li-tab:${adv / 20}pt`)
          }
        }
        if (styles.length > 0) attrs.style = styles.join(';')
        decos.push(Decoration.node(nodes[i].pos, nodes[i].pos + nodes[i].node.nodeSize, attrs))
      })
      return DecorationSet.create(doc, decos)
    }

    interface CachedMarkers {
      defs: Map<string, NumberingDef>
      decos: DecorationSet | null
    }
    const key = new PluginKey<CachedMarkers>('listNumbering')
    return [
      new Plugin<CachedMarkers>({
        key,
        state: {
          init: (_config, state) => ({ defs: storage.defs, decos: compute(state.doc) }),
          apply(tr, old) {

            if (old.defs !== storage.defs) return { defs: storage.defs, decos: compute(tr.doc) }
            if (!tr.docChanged) return old

            const touched = localEditBlocks(tr)
            if (touched && old.decos) {
              const mapped = old.decos.map(tr.mapping, tr.doc)

              const isListNode = (n: PmNode) =>
                n.type.name === 'docListItem' ||
                (n.type.name === 'docProtected' && !!n.attrs.strayList)
              const hasList = (node: PmNode) => containsNode(node, isListNode)
              if (!touchedNeedsRecompute(tr, touched, mapped, hasList))
                return { defs: old.defs, decos: mapped }
            }
            return { defs: storage.defs, decos: compute(tr.doc) }
          },
        },
        props: {
          decorations(state) {
            return key.getState(state)?.decos ?? null
          },
        },
      }),
    ]
  },
})

const tableCellAttrs = {
  vAlign: { default: null as string | null },
  borders: { default: null as Record<string, unknown> | null },
  rawTcPr: { default: null as string | null },

  cellRevision: { default: null as Record<string, string> | null },

  tcPrChange: { default: null as Record<string, string> | null },

  cellMerge: { default: null as Record<string, string> | null },
  cellMar: { default: null as Record<string, number> | null },

  collapsedBw: { default: null as Record<string, number> | null },
  textDirection: { default: null as string | null },

  noWrap: { default: null as boolean | null },

  tcPrEdited: { default: false },

  hideMark: { default: false },

  clipHeightTwips: { default: null as number | null },

  gridGap: { default: false },

  mergeGap: { default: false },
  colspan: { default: 1 },
  rowspan: { default: 1 },
  colwidth: { default: null as number[] | null },
  fill: { default: null as string | null },
  color: { default: null as string | null },
  bold: { default: false },
  align: { default: null as string | null },
}

export function borderWidthPx(b: BorderLine): number {
  return borderDrawnPx(b)
}

export function borderSnapDeltaPx(b: BorderLine): number {
  return borderTruePx(b) - borderDrawnPx(b)
}

export const bdDeltaCss = (side: 'top' | 'bottom', b: BorderLine): string =>
  `--cell-bd-${side === 'top' ? 't' : 'b'}:${borderSnapDeltaPx(b).toFixed(3)}px`

export function tableRowEatCss(borders: TableBordersAttr | null, cellSpacing: boolean): string[] {

  if (cellSpacing) return ['--doc-row-grid:0']
  const insideH = borders?.insideH
  if (!insideH || insideH.style === 'none' || insideH.style === 'nil') return []
  return [`--doc-row-eat:${borderTruePx(insideH).toFixed(2)}px`]
}

export type CellMarTwips = { top?: number; bottom?: number } | null | undefined

function rowPadExpr(cellMars: CellMarTwips[]): string {
  return `${rowPadSideExpr(cellMars, 'top')} + ${rowPadSideExpr(cellMars, 'bottom')}`
}

export function rowPadSideExpr(cellMars: CellMarTwips[], side: 'top' | 'bottom'): string {
  const fallback = `var(--doc-cell-pad-${side === 'top' ? 't' : 'b'},0px)`
  let explicit = -1
  let inherits = cellMars.length === 0
  for (const m of cellMars) {
    const v = m?.[side]
    if (v === undefined) inherits = true
    else explicit = Math.max(explicit, v)
  }
  if (explicit < 0) return fallback
  const px = `${(explicit / 15).toFixed(2)}px`
  return inherits ? `max(${px}, ${fallback})` : px
}

export function rowPadVarsCss(cellMars: CellMarTwips[]): string[] {
  const out: string[] = []
  for (const side of ['top', 'bottom'] as const) {
    if (!cellMars.some((m) => m?.[side] !== undefined)) continue
    out.push(`--doc-row-pad-${side === 'top' ? 't' : 'b'}:${rowPadSideExpr(cellMars, side)}`)
  }
  return out
}

export function rowHeightCss(
  heightTwips: number,
  cellBorders: Array<{ top?: BorderLine; bottom?: BorderLine } | null | undefined>,
  cellMars: CellMarTwips[] = [],
  heightRule: 'atLeast' | 'exact' | null = null,
): string {

  if (heightRule === 'exact') {
    return `height:calc(${cellPadPx(heightTwips)} + ${rowPadSideExpr(cellMars, 'bottom')})`
  }
  let explicit = 0
  let inherits = false
  for (const b of cellBorders) {
    if (!b?.top || !b?.bottom) inherits = true
    explicit = Math.max(explicit, borderTruePx(b?.top), borderTruePx(b?.bottom))
  }
  const fixed = `${((heightTwips / 1440) * 96).toFixed(1)}px + ${rowPadExpr(cellMars)}`
  if (explicit > 0) {
    const line = inherits
      ? `max(${explicit.toFixed(2)}px, var(--doc-row-eat,0px))`
      : `${explicit.toFixed(2)}px`
    return `height:calc(${fixed} + ${line} * var(--doc-row-grid,1))`
  }
  if (inherits) return `height:calc(${fixed} + var(--doc-row-eat,0px))`
  return `height:calc(${fixed})`
}

function tableCellHtml(node: PmNode): Record<string, string> {
  const attrs: Record<string, string> = {}

  if (node.attrs.gridGap) {
    attrs.contenteditable = 'false'
    attrs['data-grid-gap'] = '1'
  }
  if (node.attrs.colspan > 1) attrs.colspan = String(node.attrs.colspan)
  if (node.attrs.rowspan > 1) attrs.rowspan = String(node.attrs.rowspan)
  if (node.attrs.colwidth) attrs['data-colwidth'] = (node.attrs.colwidth as number[]).join(',')
  const cellBorders = node.attrs.borders as Record<
    string,
    { style: string; szEighths?: number; color?: string }
  > | null

  const collapsedBw = node.attrs.collapsedBw as { l?: number; r?: number } | null
  const collapsedOf = (side: 'left' | 'right') => collapsedBw?.[side === 'left' ? 'l' : 'r']
  const bwCss = (side: 'left' | 'right'): string => {
    const w = collapsedOf(side) ?? borderWidthPx(cellBorders?.[side])
    return `--cell-bw-${DK_SIDE[side]}:${w}px`
  }
  const borderCss = (side: 'top' | 'right' | 'bottom' | 'left'): string => {
    const v = borderLineCss(cellBorders?.[side])
    if (!v) {
      return (side === 'left' || side === 'right') && collapsedOf(side) !== undefined
        ? bwCss(side)
        : ''
    }
    const css = `border-${side}:${v};${dkBorder(DK_SIDE[side], v)}`

    return side === 'left' || side === 'right'
      ? `${css};${bwCss(side)}`
      : `${css};${bdDeltaCss(side, cellBorders?.[side])}`
  }
  const mar = node.attrs.cellMar as Record<string, number> | null

  const diagonalLayers = (['tl2br', 'tr2bl'] as const)
    .map((side) => cellDiagonalCss(cellBorders?.[side], side))
    .filter((v): v is string => v !== null)
  const styles = [

    node.attrs.gridGap ? 'border:none;background:none' : '',

    node.attrs.textDirection ? 'position:relative' : '',

    node.attrs.bold ? 'font-weight:600' : '',

    node.attrs.color ? `color:#${node.attrs.color};${dkColor(String(node.attrs.color))}` : '',
    node.attrs.fill
      ? `background-color:#${node.attrs.fill};${dkBackground(`#${node.attrs.fill}`)}`
      : '',
    node.attrs.align ? `text-align:${node.attrs.align}` : '',

    node.attrs.noWrap ? 'white-space:var(--doc-cell-nowrap,nowrap)' : '',
    node.attrs.vAlign && node.attrs.vAlign !== 'top'
      ? `vertical-align:${node.attrs.vAlign === 'center' ? 'middle' : 'bottom'}`
      : '',
    borderCss('top'),
    borderCss('left'),
    borderCss('bottom'),
    borderCss('right'),
    diagonalLayers.length
      ? `background-image:${diagonalLayers.join(',')};${dkBackgroundImage(diagonalLayers.join(','))}`
      : '',

    ...(['left', 'right'] as const).map((side) =>
      mar?.[side] !== undefined ? `--doc-cell-pad-${DK_SIDE[side]}:${cellPadPx(mar[side])}` : '',
    ),
    Array.isArray(node.attrs.colwidth)
      ? `width:${(node.attrs.colwidth as number[]).reduce((sum, width) => sum + width, 0)}px`
      : '',
  ].filter(Boolean)
  if (styles.length > 0) attrs.style = styles.join(';')
  {
    const ink = fillInk(node.attrs.fill)
    if (ink) attrs['data-ink'] = ink
  }
  if (node.attrs.hideMark) attrs['data-hide-mark'] = '1'
  const cellRev = node.attrs.cellRevision as { kind?: string; author?: string } | null
  if (cellRev?.kind) {
    attrs.class = `cell-rev-${cellRev.kind}`
    if (cellRev.author) attrs.title = cellRev.author
  }
  if (propChangePending(node.attrs.tcPrChange) || propChangePending(node.attrs.cellMerge))
    attrs['data-rev-fmt'] = '1'
  if (propChangePending(node.attrs.cellMerge)) attrs['data-rev-merge'] = '1'
  return attrs
}

export function propChangePending(record: unknown): boolean {
  return !!record && typeof record === 'object' && !(record as { resolved?: string }).resolved
}

export function cellClipStyle(vAlign: string | null, clipTwips: number): string {
  return [
    `height:${(clipTwips / 15).toFixed(1)}px`,

    ...(vAlign === 'center'
      ? ['display:grid', 'align-content:safe center']
      : vAlign === 'bottom'
        ? ['display:grid', 'align-content:safe end']
        : []),
  ].join(';')
}

export function cellWritingMode(textDirection: string | null): string | null {
  if (textDirection === 'tbRl') return 'writing-mode:vertical-rl'
  if (textDirection === 'btLr') return 'writing-mode:sideways-lr'
  return null
}

export function cellVAlignGridCss(vAlign: string | null): string | null {
  if (vAlign === 'center') return 'display:grid;align-content:safe center'
  if (vAlign === 'bottom') return 'display:grid;align-content:safe end'
  return null
}

const CELL_PIC_RE = /layoutInCell="(?:0|false)"/

function hostsCellPicture(node: PmNode): boolean {
  let found = false
  node.descendants((child) => {
    if (
      child.type.name === 'docInlineImage' &&
      child.attrs.wrap &&
      child.attrs.wrap !== 'topBottom' &&
      !CELL_PIC_RE.test(String(child.attrs.xml ?? ''))
    )
      found = true
    return !found
  })
  return found
}

function tableCellSpec(tag: 'td' | 'th', node: PmNode): DOMOutputSpec {
  const attrs = tableCellHtml(node)
  if (hostsCellPicture(node)) attrs['data-cell-clip'] = '1'
  const clip = node.attrs.clipHeightTwips as number | null
  const wm = cellWritingMode(node.attrs.textDirection as string | null)

  if (clip == null) {
    if (!wm) return [tag, attrs, 0]

    attrs.class = attrs.class ? `${attrs.class} cell-vert-host` : 'cell-vert-host'
    const av = cellVAlignGridCss(node.attrs.vAlign as string | null)
    return [tag, attrs, ['div', { class: 'cell-vert', style: av ? `${wm};${av}` : wm }, 0]]
  }
  const clipStyle = cellClipStyle(node.attrs.vAlign, clip)
  return [
    tag,
    attrs,
    ['div', { class: 'cell-clip', style: wm ? `${clipStyle};${wm}` : clipStyle }, 0],
  ]
}

export type TableBordersAttr = Partial<
  Record<
    'top' | 'left' | 'bottom' | 'right' | 'insideH' | 'insideV',
    { style: string; szEighths?: number; color?: string }
  >
>

export function tableBordersCss(b: TableBordersAttr | null): string[] {
  if (!b) return []
  const styles: string[] = []
  const edge = { top: 't', right: 'r', bottom: 'b', left: 'l' } as const
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    styles.push(`--doc-b-${edge[side]}:${borderLineCss(b[side]) ?? 'none'}`)
  }
  styles.push(`--doc-b-h:${borderLineCss(b.insideH) ?? 'none'}`)
  styles.push(`--doc-b-v:${borderLineCss(b.insideV) ?? 'none'}`)

  styles.push(
    `--doc-bw-l:${borderWidthPx(b.left)}px`,
    `--doc-bw-r:${borderWidthPx(b.right)}px`,
    `--doc-bw-v:${borderWidthPx(b.insideV)}px`,
  )

  styles.push(
    `--doc-bd-t:${borderSnapDeltaPx(b.top).toFixed(3)}px`,
    `--doc-bd-b:${borderSnapDeltaPx(b.bottom).toFixed(3)}px`,
    `--doc-bd-h:${borderSnapDeltaPx(b.insideH).toFixed(3)}px`,
  )

  return styles.concat(dkTableBorders(styles))
}

export function outerBorderPx(
  b: TableBordersAttr | null,
  edges?: { left: BorderLine[]; right: BorderLine[] },
): number {
  const side = (line: BorderLine, cells: BorderLine[] = []) =>
    Math.max(borderWidthPx(line), ...cells.map((c) => borderWidthPx(c)))
  return (side(b?.left, edges?.left) + side(b?.right, edges?.right)) / 2
}

type GridCell = {
  start: number
  end: number
  borders?: { left?: BorderLine; right?: BorderLine } | null
}

function edgeBorders(rows: GridCell[][]): { left: BorderLine[]; right: BorderLine[] } {
  const cols = Math.max(0, ...rows.flatMap((r) => r.map((c) => c.end)))
  return {
    left: rows.flatMap((r) => r.filter((c) => c.start === 0).map((c) => c.borders?.left)),
    right: rows.flatMap((r) => r.filter((c) => c.end === cols).map((c) => c.borders?.right)),
  }
}

export const suppressedFloatLeftCss = tableFloatInlineLeftCss

function tableColCount(node: PmNode): number {
  let cols = 0
  node.firstChild?.forEach((cell) => {
    cols += Number(cell.attrs.colspan) || 1
  })
  return Math.max(1, cols)
}

function spacingBorderPx(node: PmNode, cols: number): number[] {
  return cellSpacingBorderPx(cols, (node.attrs.borders as TableBordersAttr | null) ?? undefined)
}

export function tableEdgeBorders(node: PmNode): { left: BorderLine[]; right: BorderLine[] } {
  const rows: GridCell[][] = []
  const busyUntil: number[] = []
  node.forEach((row, _offset, r) => {
    const cells: GridCell[] = []
    let col = 0
    row.forEach((cell) => {
      while ((busyUntil[col] ?? 0) > r) col++
      const span = Number(cell.attrs.colspan) || 1
      const rowspan = Number(cell.attrs.rowspan) || 1
      for (let c = col; c < col + span; c++) busyUntil[c] = r + rowspan
      cells.push({
        start: col,
        end: col + span,
        borders: cell.attrs.borders as GridCell['borders'],
      })
      col += span
    })
    rows.push(cells)
  })
  return edgeBorders(rows)
}

export function modelEdgeBorders(model: TableModel): { left: BorderLine[]; right: BorderLine[] } {
  return edgeBorders(
    model.rows.map((row) => {
      let col = 0
      return row.flatMap((cell) => {
        const start = col
        col += cell.colSpan ?? 1
        return cell.vMerge === 'continue' ? [] : [{ start, end: col, borders: cell.borders }]
      })
    }),
  )
}

export function cellPadCss(
  mar: { top?: number; right?: number; bottom?: number; left?: number } | null,
): string[] {
  if (!mar) return []
  const px = (v: number | undefined, dflt: number) => cellPadPx(v ?? dflt)
  return [
    `--doc-cell-pad-t:${px(mar.top, 0)}`,
    `--doc-cell-pad-r:${px(mar.right, 108)}`,
    `--doc-cell-pad-b:${px(mar.bottom, 0)}`,
    `--doc-cell-pad-l:${px(mar.left, 108)}`,
  ]
}

export { rtlStartMarginCss } from './table-geometry'

export function shouldBlockCellSelection(
  activeCell: Element | null,
  startCell: Element | null,
  endCell: Element | null,
  hasDomSelection: boolean,
): boolean {
  if (!activeCell || !hasDomSelection) return false
  if (startCell !== activeCell) return false

  if (endCell && endCell !== activeCell) return false
  return true
}

export function tableTextDragPlugin(): Plugin {
  let activeCell: Element | null = null

  const cellOf = (node: EventTarget | null): Element | null => {
    const el = node instanceof HTMLElement ? node : node instanceof Text ? node.parentElement : null
    return el?.closest?.('td, th') ?? null
  }
  return new Plugin({
    view() {
      const clear = () => {
        activeCell = null
      }
      document.addEventListener('mouseup', clear, true)
      document.addEventListener('dragstart', clear, true)
      return {
        destroy() {
          document.removeEventListener('mouseup', clear, true)
          document.removeEventListener('dragstart', clear, true)
        },
      }
    },
    props: {
      handleDOMEvents: {
        mousedown: (_view, event) => {
          const target = event.target as HTMLElement | null
          activeCell = event.button === 0 ? cellOf(target) : null
          return false
        },
      },
    },
    filterTransaction: (tr) => {
      if (tr.docChanged || !(tr.selection instanceof CellSelection)) return true
      const sel = typeof window === 'undefined' ? null : window.getSelection()
      const has = !!sel && sel.rangeCount > 0 && !sel.isCollapsed
      const range = has ? sel!.getRangeAt(0) : null
      const block = shouldBlockCellSelection(
        activeCell,
        range ? cellOf(range.startContainer) : null,
        range ? cellOf(range.endContainer) : null,
        has,
      )
      return !block
    },
  })
}

export const DocTable = Node.create({
  name: 'docTable',
  group: 'block',
  content: 'docTableRow+',
  isolating: true,
  selectable: true,
  draggable: true,
  addAttributes() {
    return {
      docxIndex: { default: null as number | null },
      colWidthsPct: { default: null as number[] | null },
      widthPx: { default: null as number | null },
      widthPct: { default: null as number | null },
      cellMar: { default: null as Record<string, number> | null },

      cellSpacingTwips: { default: null as number | null },

      tblFill: { default: null as string | null },
      cellMarEdited: { default: false },
      borders: { default: null as Record<string, unknown> | null },
      tblAlign: { default: null as string | null },
      tblFloat: { default: null as string | null },
      tblFloatSource: { default: null as string | null },
      tblFloatSuppressed: { default: false },
      tblFloatXTwips: { default: null as number | null },
      tblFloatYTwips: { default: null as number | null },
      tblFloatHorzAnchor: { default: null as string | null },
      tblFloatVertAnchor: { default: null as string | null },
      tblFloatXSpec: { default: null as string | null },
      tblFloatYSpec: { default: null as string | null },
      tblFloatDistance: { default: null as Record<string, number> | null },

      tblFloatWidthPx: { default: null as number | null },
      tblFloatEdited: { default: false },
      tblAutoFit: { default: 'fixed' as 'contents' | 'window' | 'fixed' },
      tblAutoFitEdited: { default: false },

      tblFixedLayout: { default: false },

      tblDxaWidth: { default: false },

      tblOverWide: { default: false },
      indentTwips: { default: null as number | null },
      tblStyleId: { default: null as string | null },
      tblLook: { default: null as Record<string, boolean> | null },
      tblLookEdited: { default: false },

      sdtShell: { default: null as string | null },

      bidiVisual: { default: false },

      tblCaption: { default: null as string | null },
      tblDescription: { default: null as string | null },
      tblAltEdited: { default: false },

      tblPrChange: { default: null as Record<string, string> | null },
      tblGridChange: { default: null as Record<string, string> | null },
      originalStructure: { default: null as string | null },
      originalFormatting: { default: null as string | null },

      continuationCells: { default: null as string | null },
      blockRevision: { default: null as Record<string, string> | null },
    }
  },
  parseHTML() {
    return [{ tag: 'table.doc-table' }, { tag: 'table' }]
  },
  renderHTML({ node }) {
    const attrs: Record<string, string> = { class: 'doc-table' }
    if (node.attrs.docxIndex !== null) attrs['data-idx'] = String(node.attrs.docxIndex)
    if (propChangePending(node.attrs.tblPrChange) || propChangePending(node.attrs.tblGridChange))
      attrs['data-rev-fmt'] = '1'
    if (node.attrs.tblStyleId) attrs['data-tbl-style'] = String(node.attrs.tblStyleId)
    const look = node.attrs.tblLook as Record<string, boolean> | null
    if (look?.bandedRows === false) attrs['data-tbl-nohband'] = '1'
    if (look?.firstRow === false) attrs['data-tbl-nofirstrow'] = '1'
    const autoFit = node.attrs.tblAutoFit as 'contents' | 'window' | 'fixed'

    const displayAutoFit = autoFit === 'contents' && node.attrs.widthPx ? 'fixed' : autoFit
    attrs.class += ` doc-table-autofit-${displayAutoFit}`
    const tblFloated =
      !node.attrs.tblFloatSuppressed &&
      (node.attrs.tblFloat === 'left' || node.attrs.tblFloat === 'right')
    if (tblFloated) attrs.class += ` doc-table-float-${node.attrs.tblFloat}`
    if (node.attrs.bidiVisual) attrs.dir = 'rtl'
    const styles: string[] = []

    if (node.attrs.tblFixedLayout === true || node.attrs.tblOverWide === true)
      styles.push('--doc-cell-nowrap:normal')

    const tblpCentered =
      !!node.attrs.tblFloatSource &&
      node.attrs.tblFloatXSpec === 'center' &&
      node.attrs.tblFloatHorzAnchor !== 'page'

    const suppressedFloatX = suppressedFloatLeftCss(node.attrs)

    const widthPx = node.attrs.widthPx
      ? Number(node.attrs.widthPx) +
        (node.attrs.cellSpacingTwips
          ? spacingBorderPx(node, tableColCount(node)).reduce((sum, w) => sum + w, 0)
          : outerBorderPx(node.attrs.borders as TableBordersAttr | null, tableEdgeBorders(node)))
      : null
    const widthInput: TableWidthInput = {
      widthPx,
      widthPct: node.attrs.widthPct ? Number(node.attrs.widthPct) : null,
      autoFit: displayAutoFit,
      autoFitDeclared: autoFit,
      fixedLayout: node.attrs.tblFixedLayout === true,
      dxaWidth: node.attrs.tblDxaWidth === true,
      align: (node.attrs.tblAlign as TableWidthInput['align']) ?? null,
      indentTwips: Number(node.attrs.indentTwips) || 0,
      floatSource: !!node.attrs.tblFloatSource,
      floated: tblFloated,
      tblpCentered,
      bidiVisual: node.attrs.bidiVisual === true,
    }
    const widthCss = tableWidthCss(widthInput, { kind: 'body', surface: 'editor' })
    styles.push(...widthCss.styles)
    const { centerMargin } = widthCss
    styles.push(...cellPadCss(node.attrs.cellMar as Record<string, number> | null))

    if (node.attrs.cellSpacingTwips) {
      const gapPx = ((Number(node.attrs.cellSpacingTwips) * 2) / 15).toFixed(1)

      styles.push(
        'border-collapse:separate',
        `border-spacing:${gapPx}px`,
        '--doc-bw-share:0',
        '--doc-bd-share:1',
      )
    }
    if (node.attrs.tblFill) {
      styles.push(`background-color:#${node.attrs.tblFill}`, dkBackground(`#${node.attrs.tblFill}`))
      {
        const ink = fillInk(node.attrs.tblFill)
        if (ink) attrs['data-ink'] = ink
      }
    }
    styles.push(...tableBordersCss(node.attrs.borders as TableBordersAttr | null))
    styles.push(
      ...tableRowEatCss(
        node.attrs.borders as TableBordersAttr | null,
        Boolean(node.attrs.cellSpacingTwips),
      ),
    )

    if (tblFloated) {
      const tblWidth = Number(node.attrs.widthPx) || Number(node.attrs.tblFloatWidthPx) || 0
      const placed = tableFloatCss(
        {
          anchor: tableFloatAnchor(node.attrs, node.attrs.tblFloat as 'left' | 'right', tblWidth),
          side: node.attrs.tblFloat as 'left' | 'right',
          widthPx: tblWidth,
          distance: tableFloatDistancePx(
            node.attrs.tblFloatDistance as Record<string, number> | null,
          ),
          hasX: node.attrs.tblFloatXTwips != null,
          xPx: (Number(node.attrs.tblFloatXTwips) || 0) / 15,
          pctWidth: !!node.attrs.widthPct,
          centerMargin,
          indentTwips: Number(node.attrs.indentTwips) || 0,
        },
        FLOAT_TABLE_CTX,
      )
      Object.assign(attrs, placed.data)
      styles.push(...placed.styles)
    } else if (suppressedFloatX !== null) {
      styles.push(`margin-left:${suppressedFloatX}`)
    } else styles.push(...tablePositionCss(widthInput, widthCss))

    const suppressedTextY =
      node.attrs.tblFloatSuppressed && (node.attrs.tblFloatVertAnchor ?? 'text') === 'text'
        ? Number(node.attrs.tblFloatYTwips) || 0
        : 0
    const floatFacts = tableFloatFacts(node.attrs, FLOAT_TABLE_CTX)
    if (floatFacts.liftPx > 0) {
      const lift = floatFacts.liftPx.toFixed(1)
      styles.push(`margin-top:-${lift}px`)
      attrs['data-tblp-lift'] = lift
    } else if (suppressedTextY > 0) {

      styles.push(`margin-top:${(suppressedTextY / 15).toFixed(1)}px`)
    }

    if (floatFacts.pushWhole) attrs['data-tblp-push'] = '1'
    if (styles.length > 0) attrs.style = styles.join(';')

    let firstRowCols = 0
    node.firstChild?.forEach((cell) => {
      firstRowCols += Number(cell.attrs.colspan) || 1
    })
    const rawPct = node.attrs.colWidthsPct as number[] | null
    if (displayAutoFit !== 'contents' && rawPct?.length) {

      let pct = rawPct.map((w) => (w > 0 ? w : 0.5))
      const avg = pct.reduce((sum, w) => sum + w, 0) / pct.length
      while (pct.length < firstRowCols) pct.push(avg)
      let total = pct.reduce((sum, w) => sum + w, 0) || 100

      const spacing = Number(node.attrs.cellSpacingTwips)
      const widthTwips = Number(node.attrs.widthPx) * 15
      if (spacing > 0 && widthTwips > 0) {
        const shares = cellSpacingGridSharesTwips(pct.length, spacing)
        const borders = spacingBorderPx(node, pct.length)
        pct = pct.map((w, i) => Math.max(1, (w / total) * widthTwips - shares[i] + borders[i] * 15))
        total = pct.reduce((sum, w) => sum + w, 0)
      }
      return [
        'table',
        attrs,
        [
          'colgroup',
          {},
          ...pct.map(
            (w) => ['col', { style: `width:${((w / total) * 100).toFixed(2)}%` }] as const,
          ),
        ],
        ['tbody', 0],
      ]
    }

    return ['table', attrs, ['colgroup', {}], ['tbody', 0]]
  },
  addNodeView() {
    return ({ node }) => {
      let current = node
      const { dom, contentDOM } = DOMSerializer.renderSpec(document, node.type.spec.toDOM!(node))
      const table = dom as HTMLElement
      return {
        dom,
        contentDOM,
        update: (next) => {
          if (!next.sameMarkup(current)) return false
          current = next
          return true
        },

        ignoreMutation: (mutation) => {
          if (mutation.type === 'selection') return false
          const { target } = mutation
          if (target === table) return mutation.type === 'attributes'
          const colgroup = table.firstElementChild
          return colgroup?.tagName === 'COLGROUP' && colgroup.contains(target)
        },
      }
    }
  },
})

export const DocTableRow = Node.create({
  name: 'docTableRow',
  content: '(docTableCell | docTableHeader)+',
  addAttributes() {
    return {
      heightTwips: { default: null as number | null },
      heightRule: { default: null as 'atLeast' | 'exact' | null },
      repeatHeader: { default: false },
      repeatHeaderEdited: { default: false },

      cantSplit: { default: false },
      cantSplitEdited: { default: false },
      rawTrPr: { default: null as string | null },

      rowRevision: { default: null as Record<string, string> | null },

      trPrChange: { default: null as Record<string, string> | null },

      rawTblPrEx: { default: null as string | null },

      tblPrExChange: { default: null as Record<string, string> | null },
    }
  },
  parseHTML() {
    return [{ tag: 'tr' }]
  },
  renderHTML({ node }) {
    const h = node.attrs.heightTwips as number | null
    const rev = node.attrs.rowRevision as { kind?: string; author?: string } | null
    const attrs: Record<string, string> = {}
    const classes: string[] = []
    const cellBorders: Array<Record<string, BorderLine> | null> = []
    const cellMars: CellMarTwips[] = []
    node.forEach((cell) => {
      if (cell.attrs.gridGap) return
      cellBorders.push(cell.attrs.borders as Record<string, BorderLine> | null)
      cellMars.push(cell.attrs.cellMar as CellMarTwips)
    })
    const styles = rowPadVarsCss(cellMars)
    if (h) {
      styles.push(
        rowHeightCss(h, cellBorders, cellMars, node.attrs.heightRule as 'atLeast' | 'exact' | null),
      )
      if (node.attrs.heightRule === 'exact') classes.push('row-h-exact')
    }
    if (styles.length > 0) attrs.style = styles.join(';')
    attrs['data-repeat-header'] = node.attrs.repeatHeader ? '1' : '0'
    attrs['data-cant-split'] = node.attrs.cantSplit ? '1' : '0'
    if (rev?.kind) {
      classes.push(`row-rev-${rev.kind}`)
      if (rev.author) attrs.title = rev.author
    }
    if (propChangePending(node.attrs.trPrChange) || propChangePending(node.attrs.tblPrExChange))
      attrs['data-rev-fmt'] = '1'
    if (classes.length > 0) attrs.class = classes.join(' ')
    return ['tr', attrs, 0]
  },
})

export const DocTableCell = Node.create({
  name: 'docTableCell',
  content: '(docParagraph | docListItem | docNestedTable | docCellBoxes)+',
  isolating: true,
  addAttributes() {
    return tableCellAttrs
  },
  parseHTML() {
    return [{ tag: 'td' }]
  },
  renderHTML({ node }) {
    return tableCellSpec('td', node)
  },
})

export const DocTableHeader = Node.create({
  name: 'docTableHeader',
  content: '(docParagraph | docListItem | docNestedTable | docCellBoxes)+',
  isolating: true,
  addAttributes() {
    return tableCellAttrs
  },
  parseHTML() {
    return [{ tag: 'th' }]
  },
  renderHTML({ node }) {
    return tableCellSpec('th', node)
  },
})

export const DocCellBoxes = Node.create({
  name: 'docCellBoxes',
  atom: true,
  selectable: false,
  addAttributes() {
    return { boxes: { default: null as TextboxDisplay[] | null } }
  },
  parseHTML() {
    return []
  },
  renderHTML({ node }) {
    return cellBoxesSpec((node.attrs.boxes as TextboxDisplay[] | null) ?? [])
  },
})

export const DocNestedTable = Node.create({
  name: 'docNestedTable',
  atom: true,
  selectable: false,
  addAttributes() {
    return { model: { default: null as TableModel | null } }
  },
  parseHTML() {
    return []
  },
  renderHTML({ node }) {
    const model = node.attrs.model as TableModel | null
    if (!model?.rows?.length) return ['div', { class: 'doc-nested-table' }]
    return [
      'div',
      { class: 'doc-nested-table', contenteditable: 'false' },
      renderTableSpec(model, true),
    ]
  },

  addNodeView() {
    return ({ node, editor, getPos }) => {
      let currentNode = node
      const dom = document.createElement('div')
      dom.className = 'doc-nested-table'
      dom.setAttribute('contenteditable', 'false')

      const dirty = new Set<HTMLElement>()
      dom.addEventListener('input', (e) => {
        const td = (e.target as HTMLElement | null)?.closest?.('td')
        if (td) dirty.add(td)
      })

      const ownTds = (): HTMLElement[] => {
        const root = dom.querySelector('table')
        if (!root) return []
        return Array.from(dom.querySelectorAll('td')).filter((td) => td.closest('table') === root)
      }

      const flatCells = (): TableCell[] => {
        const model = currentNode.attrs.model as TableModel | null
        const flat: TableCell[] = []
        model?.rows.forEach((row) =>
          row.forEach((cell) => {
            if (cell.vMerge !== 'continue') flat.push(cell)
          }),
        )
        return flat
      }

      const applyEditable = () => {
        const cells = flatCells()
        ownTds().forEach((td, i) => {
          const editable = editor.isEditable && cells[i] && !cells[i].nestedTables?.length
          td.setAttribute('contenteditable', editable ? 'true' : 'false')
        })
      }

      const render = () => {
        dom.innerHTML = ''
        dirty.clear()
        const model = currentNode.attrs.model as TableModel | null
        if (model?.rows?.length) {
          const rendered = DOMSerializer.renderSpec(document, renderTableSpec(model, true) as never)
          dom.appendChild(rendered.dom)
        }
        applyEditable()
      }
      render()

      const commit = () => {
        const model = currentNode.attrs.model as TableModel | null
        if (!model) return
        const tds = ownTds()
        let k = 0
        let changed = false
        const rows = model.rows.map((row) =>
          row.map((cell) => {
            if (cell.vMerge === 'continue') return cell
            const td = tds[k++]
            if (!td || cell.nestedTables?.length || !dirty.has(td)) return cell
            const paras = tdParas(td)
            if (paras.join('\n') === cell.paras.join('\n')) return cell
            changed = true
            const next = { ...cell, paras }
            delete next.richParas
            return next
          }),
        )
        dirty.clear()
        if (!changed) return
        const pos = getPos()
        if (typeof pos !== 'number') return
        editor.view.dispatch(
          editor.view.state.tr.setNodeMarkup(pos, undefined, { model: { ...model, rows } }),
        )
      }

      const onFocusOut = (e: Event) => {
        const next = (e as FocusEvent).relatedTarget as HTMLElement | null
        if (next && dom.contains(next)) return
        commit()
      }
      dom.addEventListener('focusout', onFocusOut)
      window.addEventListener('ai-docs-commit-tables', commit)
      editor.on('update', applyEditable)

      return {
        dom,
        update: (n: PmNode) => {
          if (n.type.name !== 'docNestedTable') return false
          if (!n.eq(currentNode)) {
            currentNode = n
            render()
          } else {
            currentNode = n
          }
          return true
        },

        ignoreMutation: () => true,
        stopEvent: (event: Event) => {
          const target = event.target as HTMLElement | null
          return !!target?.closest?.('td[contenteditable="true"]')
        },
        destroy: () => {
          window.removeEventListener('ai-docs-commit-tables', commit)
          editor.off('update', applyEditable)
        },
      }
    }
  },
})

export function deleteSelectedWholeTable(
  state: EditorState,
  dispatch?: (transaction: Transaction) => void,
): boolean {
  const { selection } = state
  if (selection instanceof NodeSelection) {
    if (selection.node.type.spec.tableRole !== 'table') return false
    dispatch?.(state.tr.delete(selection.from, selection.to).scrollIntoView())
    return true
  }
  if (
    selection instanceof CellSelection &&
    selection.isRowSelection() &&
    selection.isColSelection()
  ) {
    return deleteTable(state, dispatch)
  }
  return false
}

export const TABLE_TRAILING_SKIP = 'tableTrailingSkip'

export const NativeTableSupport = Extension.create({
  name: 'nativeTableSupport',
  extendNodeSchema(extension) {
    if (extension.name === 'docTable') return { tableRole: 'table' }
    if (extension.name === 'docTableRow') return { tableRole: 'row' }
    if (extension.name === 'docTableCell') return { tableRole: 'cell' }
    if (extension.name === 'docTableHeader') return { tableRole: 'header_cell' }
    return {}
  },
  addKeyboardShortcuts() {
    const deleteWholeTable = () =>
      deleteSelectedWholeTable(this.editor.state, this.editor.view.dispatch)
    return {
      Tab: () => {
        const { view } = this.editor
        if (goToNextCell(1)(this.editor.state, view.dispatch)) return true

        if (!isInTable(this.editor.state)) return false
        if (!addRowAfter(this.editor.state, view.dispatch)) return false
        return goToNextCell(1)(this.editor.state, view.dispatch)
      },
      'Shift-Tab': () => goToNextCell(-1)(this.editor.state, this.editor.view.dispatch),
      Backspace: deleteWholeTable,
      Delete: deleteWholeTable,
    }
  },
  addProseMirrorPlugins() {
    return [
      new Plugin({
        props: {
          handleDOMEvents: {
            mouseup: (view) => {
              const resizeState = columnResizingPluginKey.getState(view.state) as
                { dragging?: unknown; activeHandle?: number } | undefined
              if (resizeState?.dragging == null) return false
              const handle = resizeState.activeHandle ?? -1
              if (handle < 0) return false

              window.setTimeout(() => {
                const raw = getComputedStyle(view.dom).getPropertyValue('--section-content-w')
                const maxWidth = Number.parseFloat(raw)
                if (Number.isFinite(maxWidth) && maxWidth > 0) {
                  constrainTableWidthAtCell(handle, maxWidth)(view.state, view.dispatch)
                }
              }, 0)
              return false
            },
          },
        },
      }),
      tableColumnDrag(),
      tableRowDrag(),
      columnResizing({ View: null, cellMinWidth: 40, lastColumnResizable: true }),
      tableEditing({ allowTableNodeSelection: true }),
      tableTextDragPlugin(),

      new Plugin({
        appendTransaction(transactions, oldState, newState) {
          if (!transactions.some((tr) => tr.docChanged)) return null

          if (transactions.some((tr) => tr.getMeta(TABLE_TRAILING_SKIP) || tr.getMeta('history$')))
            return null
          if (newState.doc.lastChild?.type.name !== 'docTable') return null

          if (oldState.doc.lastChild?.type.name === 'docTable') return null
          return newState.tr
            .insert(newState.doc.content.size, newState.schema.nodes.docParagraph.create())
            .setMeta(TRACK_IGNORE, true)
        },
      }),
    ]
  },
})

let lazyMediaHashes = new Set<string>()

export function setLazyMediaHashes(hashes: Iterable<string>): void {
  lazyMediaHashes = new Set(hashes)
}
const isLazyImage = (src: string): boolean => {
  const hash = parseLazyMediaUrl(src)?.hash
  return hash !== undefined && lazyMediaHashes.has(hash)
}
const persistableImage = (src: string): boolean =>
  PERSISTABLE_IMAGE_URL.test(src) || isLazyImage(src)

function affineFilterCss(slope: number, offset: number): string[] {
  if (offset >= 0) {
    const m = 1 + 2 * slope * offset
    return [`contrast(${(slope / m).toFixed(4)})`, `brightness(${m.toFixed(4)})`]
  }
  const k = slope * (1 - 2 * offset)
  return [`brightness(${(1 / (1 - 2 * offset)).toFixed(4)})`, `contrast(${k.toFixed(4)})`]
}

export function pictureFilterCss(fx: ImageEffects | null | undefined): string {
  if (!fx) return ''
  const fns: string[] = []
  if (fx.grayscale || fx.biLevelThresh !== undefined) fns.push('grayscale(1)')
  if (fx.bright || fx.contrast) {

    const slope = Math.max(0.01, 1 + Math.max(-1, Math.min(1, fx.contrast ?? 0)))
    const bright = Math.max(-1, Math.min(1, fx.bright ?? 0))
    fns.push(...affineFilterCss(slope, bright / slope))
  }
  if (fx.biLevelThresh !== undefined) {
    fns.push(...affineFilterCss(1000, 0.5 - Math.max(0, Math.min(1, fx.biLevelThresh))))
  }
  return fns.length ? `filter:${fns.join(' ')}` : ''
}

const imageMetaJson = (attrs: Record<string, unknown>): string =>
  JSON.stringify({
    imageWidthPx: attrs.imageWidthPx ?? null,
    imageHeightPx: attrs.imageHeightPx ?? null,
    imageAlign: attrs.imageAlign ?? null,
    imageWrap: attrs.imageWrap ?? null,
  })

export const ImageCopyExtension = Extension.create({
  name: 'imageClipboardCopy',
  addProseMirrorPlugins() {
    const copyImage = (view: EditorView, event: ClipboardEvent, cut: boolean): boolean => {
      const sel = view.state.selection
      if (!(sel instanceof NodeSelection)) return false
      const node = sel.node
      if (node.type.name !== 'docProtected' || node.attrs.blockType !== 'image') return false
      let dataUrl = node.attrs.imageDataUrl
      if (typeof dataUrl !== 'string') return false
      if (!dataUrl.startsWith('data:image/') && !isLazyImage(dataUrl)) return false
      const lazyPart = parseLazyMediaUrl(dataUrl)?.partPath
      const directlyCopyable = lazyPart
        ? /\.(?:png|jpe?g|gif)$/i.test(lazyPart)
        : PERSISTABLE_IMAGE_URL.test(dataUrl)

      if (!directlyCopyable) {
        const dom = view.nodeDOM(sel.from) as HTMLElement | null
        const img = dom?.querySelector?.('img.doc-protected-img') as HTMLImageElement | null
        if (!img || !img.naturalWidth || !img.naturalHeight) return false
        const canvas = document.createElement('canvas')
        canvas.width = img.naturalWidth
        canvas.height = img.naturalHeight
        const ctx = canvas.getContext('2d')
        if (!ctx) return false
        ctx.drawImage(img, 0, 0)
        try {
          dataUrl = canvas.toDataURL('image/png')
        } catch {
          return false
        }
      }
      const write = window.desktop?.copyImageToClipboard?.(dataUrl, imageMetaJson(node.attrs))

      if (!write) return false
      event.preventDefault()

      void write.then((ok) => {
        if (!ok || !cut || !view.editable) return
        const cur = view.state.selection
        if (cur instanceof NodeSelection && cur.from === sel.from && cur.node === node) {
          view.dispatch(view.state.tr.deleteSelection().scrollIntoView())
        }
      })
      return true
    }
    return [
      new Plugin({
        key: new PluginKey('imageClipboardCopy'),
        props: {
          handleDOMEvents: {
            copy: (view, event) => copyImage(view, event as ClipboardEvent, false),
            cut: (view, event) => copyImage(view, event as ClipboardEvent, true),
          },
        },
      }),
    ]
  },
})

export const DocProtected = Node.create({
  name: 'docProtected',
  group: 'block',
  atom: true,

  draggable: true,
  selectable: true,
  addAttributes() {
    return {
      docxIndex: { default: null as number | null },
      blockRevision: { default: null as Record<string, string> | null },

      sectPrChange: { default: null as string | null },
      blockType: { default: 'passthrough' },

      redact: { default: null as string | null, rendered: false },

      styleId: { default: null as string | null },
      formatInlinePicture: { default: false, rendered: false },
      keepNext: { default: null as boolean | null, rendered: false },

      pageBreakBefore: { default: false },
      label: { default: '' },
      previewText: { default: '' },
      imageDataUrl: { default: null as string | null },
      oleProgId: { default: null as string | null },

      imageWidthPx: { default: null as number | null },
      imageHeightPx: { default: null as number | null },

      imageCrop: { default: null as { l: number; t: number; r: number; b: number } | null },

      imageEffects: { default: null as ImageEffects | null },

      imageFillRect: { default: null as { l: number; t: number; r: number; b: number } | null },
      imageLeadingText: { default: null as string | null },
      imageLeadingFont: { default: null as string | null },
      imageLeadingExplicitSpaceWidthPx: { default: null as number | null },
      imageLeadingImplicitSpaceCount: { default: null as number | null },
      imageParagraphIndentLeft: { default: null as number | null },
      imageParagraphIndentRight: { default: null as number | null },
      imageParagraphIndentFirstLine: { default: null as number | null },
      imageParagraphSpaceBefore: { default: null as number | null },
      imageParagraphSpaceAfter: { default: null as number | null },
      imageParagraphSpaceBeforeAuto: { default: null as boolean | null },
      imageParagraphSpaceAfterAuto: { default: null as boolean | null },
      imageParagraphAdditiveSpacing: { default: null as boolean | null },
      imageParagraphLineTwips: { default: null as number | null },
      imageParagraphLineRule: { default: null as 'auto' | 'atLeast' | 'exact' | null },
      imageMarkFont: { default: null as string | null },
      imageMarkFontEastAsia: { default: null as string | null },
      imageMarkSizeHalfPoints: { default: null as number | null },
      imageEffectExtentTopPx: { default: null as number | null },
      imageEffectExtentBottomPx: { default: null as number | null },

      imageAlign: { default: null as string | null },
      imageIndentLeftTwips: { default: null as number | null },
      imageWrap: { default: null as string | null },

      imageBand: { default: false },
      imageWrapDistTopEmu: { default: null as number | null },
      imageWrapDistBottomEmu: { default: null as number | null },
      imageWrapDistLeftEmu: { default: null as number | null },
      imageWrapDistRightEmu: { default: null as number | null },

      imageZOrder: { default: null as number | null },

      imageOffsetXEmu: { default: null as number | null },

      imageAnchorLocked: { default: false },

      imagePosH: { default: null as string | null },
      imagePosV: { default: null as string | null },
      imageOffsetYEmu: { default: null as number | null },
      imageRelV: { default: null as string | null },
      imageRelH: { default: null as string | null },

      table: { default: null as TableModel | null },

      fieldDisplay: { default: null as FieldDisplay | null },

      decorative: { default: false },

      ruleColorHex: { default: null as string | null },
      ruleThicknessPx: { default: null as number | null },
      ruleWidthPx: { default: null as number | null },

      brokenImage: { default: false },

      invisibleMarker: { default: false },

      anchorLine: { default: null as Record<string, unknown> | null },

      textboxes: { default: null as TextboxDisplay[] | null },
      anchorSnapToGrid: { default: null as false | null },

      strayRuns: { default: null as Run[] | null },
      strayStyleId: { default: null as string | null },
      strayIndent: { default: null as StrayIndent | null },
      strayAlign: { default: null as string | null },

      strayList: { default: null as ListItemRef | null },

      formulaDisplay: { default: null as FormulaDisplay | null },

      chartDisplay: { default: null as ChartDisplay | null },

      diagramDisplay: { default: null as DiagramDisplay | null },

      genXml: { default: null as string | null },

      genImage: {
        default: null as { base64: string; mime: string; widthPx: number; heightPx: number } | null,
      },

      imageRotDeg: { default: null as number | null },
      imageFlipH: { default: false },
      imageFlipV: { default: false },

      imageBorder: { default: null as { color: string; widthPt: number } | null },

      imageReplace: { default: null as { base64: string; mime: string } | null },

      genChart: { default: null as NewChart | null },
    }
  },
  parseHTML() {

    const imageAttrsFrom = (el: HTMLElement): Record<string, unknown> | null => {
      const img = el.querySelector?.('img.doc-protected-img') as HTMLImageElement | null
      const src = img?.getAttribute('src') ?? ''

      if (!persistableImage(src)) return null
      let meta: Record<string, unknown> = {}
      try {
        meta = JSON.parse(el.getAttribute('data-image-meta') ?? '{}') as Record<string, unknown>
      } catch {

      }
      const num = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) ? v : null)
      const str = (v: unknown) => (typeof v === 'string' && v ? v : null)
      return {
        blockType: 'image',
        label: 'Image',
        imageDataUrl: src,
        imageWidthPx: num(meta.imageWidthPx) ?? num(img?.width) ?? null,
        imageHeightPx: num(meta.imageHeightPx) ?? num(img?.height) ?? null,
        imageAlign: str(meta.imageAlign),
        imageWrap: str(meta.imageWrap),
      }
    }
    return [
      {
        tag: 'div[data-doc-protected]',
        getAttrs: (el) => imageAttrsFrom(el as HTMLElement),
      },

      {
        tag: 'img[src]',
        getAttrs: (el) => {
          const img = el as HTMLImageElement
          const src = img.getAttribute('src') ?? ''
          if (!persistableImage(src)) return false
          let meta: Record<string, unknown> = {}
          try {
            meta = JSON.parse(img.getAttribute('data-image-meta') ?? '{}') as Record<
              string,
              unknown
            >
          } catch {

          }
          const num = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) ? v : null)
          const str = (v: unknown) => (typeof v === 'string' && v ? v : null)
          return {
            blockType: 'image',
            label: 'Image',
            imageDataUrl: src,
            imageWidthPx: num(meta.imageWidthPx) ?? (img.width || null),
            imageHeightPx: num(meta.imageHeightPx) ?? (img.height || null),
            imageAlign: str(meta.imageAlign),
            imageWrap: str(meta.imageWrap),
          }
        },
      },
    ]
  },
  renderHTML({ node }) {
    return protectedDomSpec(node) as never
  },
  addNodeView() {
    return ({ node, editor, getPos }) => {
      let currentNode = node
      const dom = buildProtectedDom(currentNode)
      const getNode = () => currentNode
      const pos = getPos as () => number | undefined
      const textboxes = mountTextboxEditors(dom, getNode, pos, editor.view)
      const table = wireTableEditing(dom, getNode, pos, editor.view)
      const field = wireFieldEditing(dom, getNode, pos, editor.view)
      const formula = wireFormulaEditing(dom, getNode, pos, editor.view)
      const chart = wireChartEditing(dom, getNode, pos, editor.view)
      drawChartSvg(dom, currentNode.attrs.chartDisplay as ChartDisplay | null)
      const cleanups = [
        wireProtectedInteractionMode(
          dom,
          pos,
          editor.view,
          textboxes ?? table ?? field ?? formula ?? chart,
        ),
        wireFormulaLatexEdit(dom, getNode, pos),
        table?.cleanup,
        field?.cleanup,
        formula?.cleanup,
        chart?.cleanup,
        textboxes?.cleanup,
      ]
      return {
        dom,
        update: (n: PmNode) => {
          if (n.type.name !== 'docProtected') return false
          if (n.eq(currentNode)) {
            currentNode = n
            return true
          }

          if (textboxes && attrsEqualExcept(n.attrs, currentNode.attrs, 'textboxes')) {
            currentNode = n
            textboxes.sync(n.attrs.textboxes as TextboxDisplay[] | null)
            return true
          }

          return false
        },

        ignoreMutation: () => true,
        stopEvent: (event: Event) => {
          const target = event.target as HTMLElement | null
          if (target?.closest?.('.doc-formula-edit')) return true

          if (target?.closest?.('.doc-move-handle')) return false

          if (
            event.type === 'mousedown' &&
            (event as MouseEvent).detail < 2 &&
            target?.closest?.('.doc-textbox') &&
            !dom.classList.contains('doc-content-editing') &&
            (currentNode.attrs.textboxes as TextboxDisplay[] | null)?.[0]?.prst
          ) {
            return false
          }
          const contentTarget = target?.closest?.(EDITABLE_PROTECTED_SELECTOR)
          if (
            !!contentTarget &&
            (event.type === 'mousedown' || dom.classList.contains('doc-content-editing'))
          ) {
            return true
          }

          return (
            event.type === 'mousedown' &&
            !!target?.closest?.(TEXT_SELECTABLE_SELECTOR) &&
            !dom.classList.contains('doc-content-editing')
          )
        },
        destroy: () => cleanups.forEach((c) => c?.()),
      }
    }
  },
  addProseMirrorPlugins() {
    return [
      imageResizePlugin(),
      shapeRotatePlugin(),
      floatingObjectDragPlugin(),
      selectedBoxPlugin(),
    ]
  },
})

function diagramSpecOf(diagram: DiagramDisplay): DomSpec {
  const shapeSpecs: DomSpec[] = diagram.shapes.map((s) => {

    if (s.lnHex && (s.wPx <= 0 || s.hPx <= 0)) {
      const w = Math.max(1, s.lnWPx ?? 1)
      const style = (
        s.hPx <= 0
          ? [
              `left:${s.xPx}px`,
              `top:${(s.yPx - w / 2).toFixed(1)}px`,
              `width:${s.wPx}px`,
              `height:${w}px`,
            ]
          : [
              `left:${(s.xPx - w / 2).toFixed(1)}px`,
              `top:${s.yPx}px`,
              `width:${w}px`,
              `height:${s.hPx}px`,
            ]
      )
        .concat(`background:#${s.lnHex}`)
        .join(';')
      return ['span', { class: 'doc-diagram-shape', style }] as DomSpec
    }
    const radius =
      s.prst === 'ellipse' || s.prst === 'circle'
        ? '50%'
        : s.prst === 'roundRect'
          ? `${Math.round(Math.min(s.wPx, s.hPx) * 0.12)}px`
          : '0'
    const style = [
      `left:${s.xPx}px`,
      `top:${s.yPx}px`,
      `width:${s.wPx}px`,
      `height:${s.hPx}px`,
      `border-radius:${radius}`,
      s.fillHex ? `background:#${s.fillHex}` : '',
      s.lnHex
        ? `border:${Math.max(1, s.lnWPx ?? 1)}px solid #${s.lnHex};box-sizing:border-box`
        : '',
      s.rotDeg ? `transform:rotate(${s.rotDeg}deg)` : '',
      s.fontSizePt ? `font-size:${s.fontSizePt}pt` : '',
      s.textColorHex ? `color:#${s.textColorHex}` : '',
    ]
      .filter(Boolean)
      .join(';')
    const kids: DomSpec[] = []
    if (s.imageDataUrl) {
      let imgStyle = 'position:absolute;left:0;top:0;width:100%;height:100%;object-fit:cover'
      if (s.fillRect) {
        const sw = s.wPx * (1 - s.fillRect.l - s.fillRect.r)
        const sh = s.hPx * (1 - s.fillRect.t - s.fillRect.b)
        imgStyle =
          `position:absolute;left:${(s.fillRect.l * s.wPx).toFixed(1)}px;` +
          `top:${(s.fillRect.t * s.hPx).toFixed(1)}px;` +
          `width:${sw.toFixed(1)}px;height:${sh.toFixed(1)}px;max-width:none`
      }
      kids.push(['img', { src: s.imageDataUrl, class: 'doc-diagram-img', style: imgStyle }])
    }
    if (s.texts?.length) {
      kids.push(['span', { class: 'doc-diagram-text' }, s.texts.join('\n')])
    }
    return ['span', { class: 'doc-diagram-shape', style }, ...kids]
  })
  const spanStyle = [
    `width:${diagram.widthPx}px`,
    `height:${diagram.heightPx}px`,
    diagram.floating
      ? `position:absolute;left:${((diagram.offsetXEmu ?? 0) / EMU_PER_PX).toFixed(1)}px;` +
        `top:${((diagram.offsetYEmu ?? 0) / EMU_PER_PX).toFixed(1)}px`
      : '',
  ]
    .filter(Boolean)
    .join(';')
  return [
    'span',
    {
      class: `doc-diagram${diagram.canvas ? ' doc-diagram-canvas' : ''}`,
      style: spanStyle,
    },
    ...shapeSpecs,
  ]
}

function sideWrappedBoxSpec(box: TextboxDisplay, chrome = false): DomSpec {
  const px = (v: number) => `${v.toFixed(1)}px`
  const top = px(Math.max(0, (box.offsetYEmu ?? 0) / EMU_PER_PX))
  const edge = px(box.wrapEdgePx ?? 0)
  const gap = px(box.wrapGapPx ?? 12)
  const margin = box.wrapSide === 'right' ? `${top} ${edge} 0 ${gap}` : `${top} ${gap} 0 ${edge}`

  const shape = top === '0.0px' ? '' : `;shape-outside:inset(${top} 0 0 0)`
  return [
    'div',
    { class: 'doc-textbox-side', style: `float:${box.wrapSide};margin:${margin}${shape}` },
    chrome
      ? shapeRotatorSpec(box, renderTextboxSpec(box, { editorChrome: true }))
      : renderTextboxSpec(box),
  ]
}

function shapeRotatorStyle(box: TextboxDisplay): string {
  const parts: string[] = []
  if (box.floating) {
    parts.push(textboxFloatPlacement(box))

    if (box.behind) parts.push(`z-index:${Math.min(-1, -1000 + (box.z ?? 0))}`)
    else if (box.z !== undefined) parts.push(`z-index:${Math.max(1, 2 + box.z)}`)
  }
  if (box.rotDeg) parts.push(`transform:rotate(${box.rotDeg}deg)`)
  return parts.join(';')
}

function shapeRotatorSpec(box: TextboxDisplay, boxSpec: DomSpec): DomSpec {
  const style = shapeRotatorStyle(box)
  return [
    'div',
    { class: 'box-rotator', ...(style ? { style } : {}) },
    boxSpec,
    ['span', { class: 'box-resize-handle', contenteditable: 'false' }],
    ['span', { class: 'box-rotate-handle', contenteditable: 'false' }],
  ]
}

const MIN_WRAP_SLIVER_PX = 36

function wrapSliverGuardCss(
  wrap: string,
  txPx: number,
  wPx: number,
  distRightPx: number | null,

  quarterTurnInsetPx = 0,
): string | null {
  if (!(wPx > 0)) return null
  if (wrap.endsWith('-right')) {

    return txPx > 0 && txPx < MIN_WRAP_SLIVER_PX
      ? `margin-left:${(txPx - quarterTurnInsetPx).toFixed(1)}px`
      : null
  }
  if (!wrap.endsWith('-left')) return null
  const keep = ((distRightPx && distRightPx > 0 ? distRightPx : 12) - quarterTurnInsetPx).toFixed(1)
  const avail = `100% - ${(txPx + wPx).toFixed(1)}px`
  return (
    `margin-right:clamp(${keep}px, (${MIN_WRAP_SLIVER_PX}px - (${avail})) * 999, ` +
    `max(${keep}px, ${avail}))`
  )
}

function protectedDomSpec(node: PmNode): DomSpec {
  const {
    blockType,
    label,
    previewText,
    imageDataUrl,
    docxIndex,
    table,
    fieldDisplay,
    decorative,
    textboxes,
    formulaDisplay,
    chartDisplay,
  } = node.attrs
  const attrs: Record<string, string> = {
    'data-doc-protected': String(blockType),
    'data-idx': docxIndex === null ? '' : String(docxIndex),
    class: `doc-protected doc-protected-${blockType}`,
  }

  if (node.attrs.styleId) attrs['data-style'] = String(node.attrs.styleId)
  if (node.attrs.pageBreakBefore) {
    attrs.class += ' page-break-before'
    attrs['data-page-break-label'] = t('editorPageBreak')
  }
  if (node.attrs.invisibleMarker) {
    if (node.attrs.anchorLine) {
      attrs.class += ' doc-protected-anchor-line'
      return ['div', attrs, anchorLineSpec(node.attrs.anchorLine as Record<string, unknown>)]
    }
    attrs.class += ' doc-protected-invisible'
    return ['div', attrs]
  }
  if (decorative) {
    attrs.class += ' doc-protected-rule'
    const { ruleColorHex, ruleThicknessPx, ruleWidthPx } = node.attrs

    let style = ''
    if (ruleColorHex) style += `background:#${String(ruleColorHex)};`
    if (ruleThicknessPx) style += `height:${Number(ruleThicknessPx)}px;`
    if (ruleWidthPx) style += `width:${Number(ruleWidthPx)}px;max-width:100%;`
    const lineAttrs: Record<string, string> = { class: 'doc-rule-line' }

    if (node.attrs.anchorLine) {
      attrs.class += ' doc-protected-rule-anchored'
      const offX = Number(node.attrs.imageOffsetXEmu ?? 0)
      const offY = Number(node.attrs.imageOffsetYEmu ?? 0)
      if (offX) style += `left:${Math.round((offX / 12700) * 100) / 100}pt;`
      if (offY) style += `top:${Math.round((offY / 12700) * 100) / 100}pt;`
      if (style) lineAttrs.style = style
      return [
        'div',
        attrs,
        anchorLineSpec(node.attrs.anchorLine as Record<string, unknown>),
        ['span', lineAttrs],
      ]
    }
    if (style) lineAttrs.style = style
    return ['div', attrs, ['span', lineAttrs]]
  }
  if (Array.isArray(textboxes) && textboxes.length > 0) {
    attrs.class += ' doc-protected-textboxes'

    const boxAlign = node.attrs.imageAlign
    if (boxAlign === 'center' || boxAlign === 'right') {
      attrs.class += ` doc-protected-boxes-${boxAlign}`
    }
    const boxes = textboxes as TextboxDisplay[]
    const diagram = node.attrs.diagramDisplay as DiagramDisplay | null

    const floatingBoxes = boxes.filter((b) => b.floating)
    const anyFloating = floatingBoxes.length > 0 && (!diagram || diagram.floating)
    const allFloating = anyFloating && floatingBoxes.length === boxes.length
    const strayRuns = node.attrs.strayRuns as Run[] | null
    let strayStyle = ''
    const sideBox = boxes.length === 1 && !diagram && boxes[0].wrapSide ? boxes[0] : null

    const indentTwips = node.attrs.imageIndentLeftTwips as number | null
    if (!anyFloating && indentTwips && boxAlign !== 'center' && boxAlign !== 'right') {
      attrs.style = `margin-left:${indentTwips / 20}pt`
    }
    if (anyFloating) {
      attrs.class += ' doc-protected-floating'

      if (boxes.every((b) => b.behind)) attrs.class += ' doc-protected-behind'

      if (boxes.every((b) => b.pagePinned)) attrs.class += ' doc-protected-pagepinned'

      const band = Math.max(0, ...boxes.map((b) => textboxBandBottom(b)))
      if (band > 0) {
        attrs.style = `min-height:${band}px`

        attrs['data-band'] = String(Math.round(band))

        if (boxes.some((b) => b.bandOverflow)) attrs['data-band-keep'] = '1'
        if (boxes.some((b) => b.bandBeside)) attrs['data-band-beside'] = '1'
        attrs['data-bands'] = boxes
          .filter((b) => textboxBandBottom(b) > 0)
          .map(
            (b) =>
              `${Math.max(0, Math.round(textboxBandTop(b)))}:${Math.round(textboxBandBottom(b))}`,
          )
          .join(' ')
      } else {
        const inlineH = Math.max(0, ...boxes.map((b) => b.inlineExtentPx ?? 0))
        if (inlineH > 0) attrs.style = `min-height:${inlineH}px`
      }

      if (node.attrs.anchorSnapToGrid === false) {
        attrs.style =
          `${attrs.style ? `${attrs.style};` : ''}` +
          'line-height:calc(var(--doc-line-factor,1.2) * 1em * var(--doc-line-mult,1))'
      }

      if (strayRuns?.length) attrs.class += ' doc-protected-floating-stray'

      else attrs.class += ' doc-protected-floating-stray'
    } else if (sideBox) {

      attrs.class += ' doc-protected-wrapside'
    } else {
      const offsetX = node.attrs.imageOffsetXEmu
      const offsetY = node.attrs.imageOffsetYEmu
      if (offsetX != null || offsetY != null) {
        const dx = Number(offsetX ?? 0) / EMU_PER_PX
        const dy = Number(offsetY ?? 0) / EMU_PER_PX
        attrs.style = `${attrs.style ? `${attrs.style};` : ''}transform:translate(${dx}px,${dy}px)`

        attrs['data-anchor-dy'] = String(dy)

        strayStyle = `transform:translate(${-dx}px,${-dy}px)`
      }
    }

    const singleBox = boxes.length === 1 && !diagram
    const children: DomSpec[] = sideBox
      ? [sideWrappedBoxSpec(sideBox, singleBox)]
      : singleBox
        ? [shapeRotatorSpec(boxes[0], renderTextboxSpec(boxes[0], { editorChrome: true }))]
        : boxes.map((b) => renderTextboxSpec(b))

    if (strayRuns?.length) {
      const strayAttrs: Record<string, string> = { class: 'doc-textbox-stray' }

      const listed = node.attrs.strayList != null
      if (listed) strayAttrs.class += ' doc-li-stray'

      const ind = node.attrs.strayIndent as StrayIndent | null
      const indCss = ind
        ? [
            ind.leftTwips ? `${listed ? '--li-left' : 'margin-left'}:${ind.leftTwips / 20}pt` : '',
            ind.rightTwips ? `margin-right:${ind.rightTwips / 20}pt` : '',
            ind.firstLineTwips && listed && ind.firstLineTwips < 0
              ? `--li-hang:${-ind.firstLineTwips / 20}pt`
              : ind.firstLineTwips
                ? `text-indent:${ind.firstLineTwips / 20}pt`
                : '',
          ]
            .filter(Boolean)
            .join(';')
        : ''
      const align = node.attrs.strayAlign as string | null
      const alignCss = align === 'center' || align === 'right' ? `text-align:${align}` : ''
      const line = node.attrs.anchorLine as Record<string, unknown> | null
      let lineCss = line ? strayLineCss(anchorLineSpec(line), strayAttrs) : ''

      const lineDecls = lineCss.split(';').filter(Boolean)
      const mbAt = lineDecls.findIndex((d) => d.trim().startsWith('margin-bottom:'))
      if (mbAt >= 0) {
        const [mb] = lineDecls.splice(mbAt, 1)
        lineCss = lineDecls.join(';')
        attrs.style = attrs.style ? `${attrs.style};${mb}` : mb
      }
      const tabCss =
        line && strayRuns.some((r) => r.text.includes('\t')) ? strayTabCss(line, ind) : ''
      const strayCss = [lineCss, tabCss, strayStyle, indCss, alignCss].filter(Boolean).join(';')
      if (strayCss) strayAttrs.style = strayCss
      if (node.attrs.strayStyleId) strayAttrs['data-style'] = String(node.attrs.strayStyleId)
      const stray: DomSpec = ['div', strayAttrs, ...strayRuns.flatMap((run) => strayRunSpecs(run))]

      if (sideBox) children.push(stray)
      else children.unshift(stray)
    } else if (
      attrs.class.includes('doc-protected-floating-stray') &&
      allFloating &&
      (fieldDisplay as FieldDisplay | null)?.kind !== 'pageBreak'
    ) {

      const line = node.attrs.anchorLine as Record<string, unknown> | null
      if (line) {
        const spec = anchorLineSpec(line)
        const lineAttrs = spec[1] as Record<string, string>
        lineAttrs.class += ' doc-anchor-strut'
        children.unshift(spec)
      } else children.unshift(['div', { class: 'doc-anchor-strut' }, ['br']])
    }
    if (diagram?.shapes?.length) children.push(diagramSpecOf(diagram))

    if (singleBox && boxes[0].rotDeg) attrs.class += ' has-turned-box'

    if ((fieldDisplay as FieldDisplay | null)?.kind === 'pageBreak') {
      attrs.class += ' doc-protected-floating-stray'
      const spec = renderFieldSpec(fieldDisplay as FieldDisplay)
      if (spec) children.push(spec)
    }
    return ['div', attrs, moveHandleSpec(t('editorMoveTextbox')), ...children]
  }

  if (label === 'Section break paragraph' && !previewText) {
    attrs.class += ' doc-protected-sectbreak'
    return ['div', attrs, ['span', { class: 'doc-sectbreak-label' }, t('editorSectionBreak')]]
  }

  if (
    !previewText &&
    !fieldDisplay &&
    (label === 'Auto TOC (updates when opened in Word)' || label === 'Field end marker')
  ) {
    attrs.class += ' doc-protected-sectbreak'
    return ['div', attrs, ['span', { class: 'doc-sectbreak-label' }, String(label)]]
  }
  if (blockType === 'image' && imageDataUrl) {
    const {
      imageWidthPx,
      imageHeightPx,
      imageAlign,
      imageWrap,
      imageCrop,
      imageFillRect,
      imageRotDeg,
    } = node.attrs

    attrs['data-image-meta'] = imageMetaJson(node.attrs)
    if (imageAlign === 'center' || imageAlign === 'right') {
      attrs['style'] = `text-align:${imageAlign}`
    }

    const captionSpec = fieldDisplay ? renderFieldSpec(fieldDisplay as FieldDisplay) : null
    const pageBreakChip = (fieldDisplay as FieldDisplay | null)?.kind === 'pageBreak'
    const imageCaption: DomSpec[] = captionSpec
      ? pageBreakChip
        ? [captionSpec]
        : [['div', { class: 'doc-img-caption' }, captionSpec]]
      : []

    const banded =
      node.attrs.imageBand === true &&
      /-(?:left|right)$/.test(String(imageWrap ?? '')) &&
      node.attrs.imageOffsetXEmu != null &&
      Number(imageHeightPx) > 0
    if (banded) attrs.class += ' doc-img-float img-wrap-band'
    else if (imageWrap) attrs.class += ` img-wrap-${String(imageWrap)}`

    else attrs.class += ' doc-img-para'
    const imageLeadingText = String(node.attrs.imageLeadingText ?? '')
    const cjkFixedLeadingSpaces =
      !imageWrap &&
      /^[ ]+$/.test(imageLeadingText) &&
      !!node.attrs.imageLeadingFont &&
      isCjkFontName(String(node.attrs.imageLeadingFont))

    if (!imageWrap) {

      const lineRule = node.attrs.imageParagraphLineRule as 'auto' | 'atLeast' | 'exact' | null
      const lineTwips =
        node.attrs.imageParagraphLineTwips != null
          ? Number(node.attrs.imageParagraphLineTwips)
          : null
      const lineMult =
        lineRule === 'exact' || lineRule === 'atLeast'
          ? 1
          : lineTwips
            ? cssAutoLineMult('auto', lineTwips, undefined)
            : undefined
      const markFactor = pictureMarkLineFactor(
        node.attrs.imageMarkFont ? String(node.attrs.imageMarkFont) : null,
        node.attrs.imageMarkFontEastAsia ? String(node.attrs.imageMarkFontEastAsia) : null,
      )
      const paragraphLayout = [

        lineMult ? `--doc-line-mult:${lineMult};--doc-line-fixed:0` : '',
        markFactor ? `--doc-line-factor:${markFactor}` : '',
        node.attrs.imageMarkSizeHalfPoints
          ? `font-size:${Number(node.attrs.imageMarkSizeHalfPoints) / 2}pt`
          : '',
        ...effectivePPrCss({
          spaceBeforeTwips: node.attrs.imageParagraphSpaceBefore as number | null,
          spaceAfterTwips: node.attrs.imageParagraphSpaceAfter as number | null,
          spaceBeforeAuto: node.attrs.imageParagraphSpaceBeforeAuto as boolean | null,
          spaceAfterAuto: node.attrs.imageParagraphSpaceAfterAuto as boolean | null,
          additiveSpacing: node.attrs.imageParagraphAdditiveSpacing as boolean | null,
          indentLeftTwips: (node.attrs.imageParagraphIndentLeft as number | null) || null,
          indentRightTwips: (node.attrs.imageParagraphIndentRight as number | null) || null,
          indentFirstLineTwips: cjkFixedLeadingSpaces
            ? null
            : (node.attrs.imageParagraphIndentFirstLine as number | null) || null,
        }),

        node.attrs.imageEffectExtentTopPx
          ? `--doc-pic-effect-t:${Number(node.attrs.imageEffectExtentTopPx)}px`
          : '',
        node.attrs.imageEffectExtentBottomPx
          ? `--doc-pic-effect-b:${Number(node.attrs.imageEffectExtentBottomPx)}px`
          : '',
      ].filter(Boolean)
      if (paragraphLayout.length) {
        attrs.style = `${attrs.style ? `${attrs.style};` : ''}${paragraphLayout.join(';')}`
      }
    }
    const imageLeadingStyle = [
      node.attrs.imageLeadingFont
        ? `font-family:${cssFontFamily(String(node.attrs.imageLeadingFont))}`
        : '',
    ]
      .filter(Boolean)
      .join(';')
    const imageLeadingSpecs: DomSpec[] =
      imageLeadingText && !cjkFixedLeadingSpaces
        ? [
            [
              'span',
              {
                class: 'doc-image-leading-space',
                ...(imageLeadingStyle ? { style: imageLeadingStyle } : {}),
              },
              imageLeadingText,
            ],
          ]
        : []

    const explicitSpaceWidthPx = Number(node.attrs.imageLeadingExplicitSpaceWidthPx ?? 0)
    const implicitSpaceCount = Number(
      node.attrs.imageLeadingImplicitSpaceCount ??
        (explicitSpaceWidthPx > 0 ? 0 : imageLeadingText.length),
    )
    let imgWrapTransform = cjkFixedLeadingSpaces
      ? `margin-left:calc(${Number(node.attrs.imageParagraphIndentFirstLine ?? 0) / 15 + explicitSpaceWidthPx}px + ${implicitSpaceCount * 0.5}em)`
      : ''
    let imgFloatPos = ''
    const imgWrapData: Record<string, string> = {}
    const geom = resolveAnchor(blockPictureAnchor(node.attrs), {}, BLOCK_PICTURE_CTX)
    const relV = geom.yOrigin
    const pageRelV = geom.pageRelY

    const pageRelH = geom.xOrigin === 'page'
    const fromPageX = (v: string): string =>
      pageRelH ? `calc(${v} - var(--doc-margin-left,0px))` : v

    const qt = quarterTurnInsetPx(Number(imageWidthPx), Number(imageHeightPx), imageRotDeg)

    if (!imageWrap && Number(imageHeightPx) > 0) {
      attrs.style = `${attrs.style ? `${attrs.style};` : ''}--doc-obj-h:${(Number(imageHeightPx) + 2 * qt).toFixed(1)}px`
    }

    let hasOffsetTopMargin = false

    const overlayLine =
      (imageWrap === 'front' || imageWrap === 'behind') && node.attrs.anchorLine
        ? [anchorLineSpec(node.attrs.anchorLine as Record<string, unknown>)]
        : []

    if (overlayLine.length && imageLeadingSpecs.length) {
      overlayLine[0].splice(2, 1, ...imageLeadingSpecs.splice(0), '\u200B')
    }
    if (imageWrap === 'front' || imageWrap === 'behind') {
      attrs.class += overlayLine.length ? ' doc-img-float doc-img-float-line' : ' doc-img-float'

      const z = node.attrs.imageZOrder != null ? Number(node.attrs.imageZOrder) : 0

      const zi = imageWrap === 'behind' ? Math.min(-1, -1000 + z) : Math.max(1, 2 + z)
      const imgZIndexCss = `;z-index:${Math.round(zi)}`
      const posH = geom.xAlign
      const tx = geom.x ?? 0
      const ty = geom.y ?? 0
      const topCss =
        relV === 'page'
          ? `calc(${ty.toFixed(1)}px - var(--doc-margin-top,0px))`
          : `${ty.toFixed(1)}px`
      if (pageRelV && (geom.y != null || geom.yAlign === 'top')) {
        imgWrapData['data-page-rel-v'] = '1'
        if (relV === 'page') imgWrapData['data-page-rel-from'] = 'page'
      }

      if (geom.pageRelX) {
        imgWrapData['data-page-rel-x'] = '1'
        if (pageRelH) imgWrapData['data-page-rel-x-from'] = 'page'
      }
      if (posH === 'center') {
        imgFloatPos = `left:50%;top:${topCss}${imgZIndexCss}`
        imgWrapTransform = 'transform:translateX(-50%)'
      } else if (posH === 'right') {
        imgFloatPos = `right:0;top:${topCss}${imgZIndexCss}`
      } else {
        imgFloatPos = `left:${fromPageX(`${tx.toFixed(1)}px`)};top:${topCss}${imgZIndexCss}`
      }
    } else if (banded) {
      const tx = geom.x ?? 0
      const ty = geom.y ?? 0
      const bottom =
        ty + Number(imageHeightPx) + Number(node.attrs.imageWrapDistBottomEmu ?? 0) / EMU_PER_PX

      const aboveAnchor = (px: number): string =>
        relV === 'page'
          ? `calc(${px.toFixed(1)}px - var(--doc-margin-top,0px))`
          : `${px.toFixed(1)}px`
      imgFloatPos = `left:${tx.toFixed(1)}px;top:${aboveAnchor(ty)}`
      attrs.style = `${attrs.style ? `${attrs.style};` : ''}min-height:${aboveAnchor(Math.max(0, bottom))}`
    } else if (imageWrap) {

      const wrapperCss: string[] = []
      const target = pageRelVTarget(geom)
      if (target) {

        attrs['data-tblp-vy'] = target.yPx.toFixed(1)
        attrs['data-tblp-vanchor'] = target.band
        if (target.spec) attrs['data-tblp-vspec'] = target.spec
        wrapperCss.push('margin-top:var(--tblp-dy,0px)')
        if (imageWrap !== 'topBottom')
          wrapperCss.push('shape-outside:inset(var(--tblp-dy,0px) 0 0 0)')

        if (qt && geom.y != null) imgWrapTransform = `margin-top:${(-qt).toFixed(1)}px`
        hasOffsetTopMargin = true
      } else if (geom.y != null || qt) {

        const ty = (geom.y ?? 0) - qt

        if (ty < 0) imgWrapTransform = `margin-top:${ty.toFixed(1)}px`
        else if (ty > 0) {
          wrapperCss.push(`margin-top:${ty.toFixed(1)}px`)
          if (imageWrap !== 'topBottom') {
            wrapperCss.push(`shape-outside:inset(${ty.toFixed(1)}px 0 0 0)`)

            attrs['data-anchor-dy'] = ty.toFixed(1)
          }
          hasOffsetTopMargin = true
        }
      }
      if (geom.x != null) {
        const tx = geom.x
        const w = Number(imageWidthPx ?? 0)
        if (imageWrap === 'topBottom') {

          wrapperCss.push('text-align:left')
          imgWrapTransform =
            (imgWrapTransform ? `${imgWrapTransform};` : '') +
            `margin-left:${fromPageX(`${(tx + qt).toFixed(1)}px`)}`
        } else if (String(imageWrap).endsWith('-right') && w > 0) {

          wrapperCss.push(
            `margin-right:max(100% - ${(tx + w - qt).toFixed(1)}px${pageRelH ? ' + var(--doc-margin-left,0px)' : ''}, -1 * var(--doc-margin-right,0px))`,
            'max-width:none',
          )
        } else {
          wrapperCss.push(`margin-left:${fromPageX(`${(tx + qt).toFixed(1)}px`)}`, 'max-width:none')
        }
      } else if (geom.xAlign && geom.xAlign !== 'left') {

        const w = Number(imageWidthPx ?? 0) + 2 * qt
        const band = pageRelH
          ? 'calc(100% + var(--doc-margin-left,0px) + var(--doc-margin-right,0px))'
          : '100%'
        const x =
          geom.xAlign === 'center'
            ? `calc((${band} - ${w.toFixed(1)}px) / 2)`
            : `calc(${band} - ${w.toFixed(1)}px)`
        if (imageWrap === 'topBottom') {
          wrapperCss.push('text-align:left')
          imgWrapTransform =
            (imgWrapTransform ? `${imgWrapTransform};` : '') + `margin-left:${fromPageX(x)}`
        } else if (!String(imageWrap).endsWith('-right')) {
          wrapperCss.push(`margin-left:${fromPageX(x)}`, 'max-width:none')
        }
      }
      if (wrapperCss.length) {
        attrs['style'] = `${attrs['style'] ? `${attrs['style']};` : ''}${wrapperCss.join(';')}`
      }
    }

    if (imageWrap && imageWrap !== 'front' && imageWrap !== 'behind' && !banded) {
      const distancePx = (attr: string): number | null =>
        node.attrs[attr] != null ? Number(node.attrs[attr]) / EMU_PER_PX : null
      const top = distancePx('imageWrapDistTopEmu')
      const bottom = distancePx('imageWrapDistBottomEmu')
      const left = distancePx('imageWrapDistLeftEmu')
      const right = distancePx('imageWrapDistRightEmu')
      const distances = [
        !hasOffsetTopMargin && top != null ? `margin-top:${top.toFixed(1)}px` : '',
        bottom != null ? `margin-bottom:${bottom.toFixed(1)}px` : '',
        String(imageWrap).endsWith('-right') && left != null
          ? `margin-left:${left.toFixed(1)}px`
          : '',
        String(imageWrap).endsWith('-left') && right != null
          ? `margin-right:${right.toFixed(1)}px`
          : '',
      ].filter(Boolean)
      if (distances.length) {
        attrs.style = `${attrs.style ? `${attrs.style};` : ''}${distances.join(';')}`
      }
      if (geom.x != null && imageWrap !== 'topBottom') {
        const guard = wrapSliverGuardCss(
          String(imageWrap),
          geom.x + qt,
          qt ? Number(imageHeightPx ?? 0) : Number(imageWidthPx ?? 0),
          node.attrs.imageWrapDistRightEmu != null
            ? Number(node.attrs.imageWrapDistRightEmu) / EMU_PER_PX
            : null,
        )
        if (guard) attrs.style = `${attrs.style ? `${attrs.style};` : ''}${guard}`
      }
    }
    const imgAttrs: Record<string, string> = {
      src: String(imageDataUrl),
      class: 'doc-protected-img',
    }
    const filterCss = pictureFilterCss(node.attrs.imageEffects as ImageEffects | null)

    const sideFloat = !banded && /-(?:left|right)$/.test(String(imageWrap ?? ''))
    if (imageWidthPx) {
      imgAttrs['style'] =
        `width:${Number(imageWidthPx)}px;` +
        (imageHeightPx
          ? sideFloat
            ? `height:auto;aspect-ratio:${Number(imageWidthPx)}/${Number(imageHeightPx)}`
            : `height:${Number(imageHeightPx)}px`
          : 'height:auto') +
        (qt || (pageRelH && imageWrap) ? ';max-width:none' : '')
    }

    const ib = node.attrs.imageBorder as { color: string; widthPt: number } | null
    const borderCss = ib
      ? `border:${((ib.widthPt * 96) / 72).toFixed(1)}px solid #${String(ib.color).replace(/[^0-9A-Fa-f]/g, '')}`
      : ''
    const xf = pictureTransformFns(imageRotDeg, node.attrs.imageFlipH, node.attrs.imageFlipV)

    const qtMargin = imgFloatPos ? '' : quarterTurnMarginCss(qt)

    const rect = (imageCrop ?? imageFillRect) as {
      l: number
      t: number
      r: number
      b: number
    } | null
    if (rect && imageWidthPx && imageHeightPx) {
      const W = Number(imageWidthPx)
      const H = Number(imageHeightPx)
      const span = (a: number, b: number) => Math.max(0.01, 1 - a - b)
      let sw: number, sh: number, dx: number, dy: number
      if (imageCrop) {

        sw = W / span(rect.l, rect.r)
        sh = H / span(rect.t, rect.b)
        dx = -rect.l * sw
        dy = -rect.t * sh
      } else {

        sw = W * (1 - rect.l - rect.r)
        sh = H * (1 - rect.t - rect.b)
        dx = rect.l * W
        dy = rect.t * H
      }
      imgAttrs['style'] =
        `position:absolute;left:${dx.toFixed(1)}px;top:${dy.toFixed(1)}px;` +
        `width:${sw.toFixed(1)}px;height:${sh.toFixed(1)}px;max-width:none${filterCss ? `;${filterCss}` : ''}`

      const cropWrapMargins = foldQuarterTurnMargins(
        imgFloatPos ? 0 : qt,
        imgWrapTransform.startsWith('transform:') ? '' : imgWrapTransform,
      )

      const wrapXf = [
        ...(imgWrapTransform.startsWith('transform:')
          ? [imgWrapTransform.slice('transform:'.length)]
          : []),
        ...xf,
      ]
      return [
        'div',
        attrs,
        moveHandleSpec(t('editorMoveImage')),
        ...(imageWrap ? [imageAnchorMarkerSpec()] : []),
        ...imageLeadingSpecs,
        ...overlayLine,
        [
          'span',
          {
            class: 'doc-img-wrap doc-img-crop',
            style: `position:${imgFloatPos ? `absolute;${imgFloatPos}` : 'relative'};display:inline-block;width:${W}px;height:${H}px${wrapXf.length ? `;transform:${wrapXf.join(' ')}` : ''}${cropWrapMargins ? `;${cropWrapMargins}` : ''}${borderCss ? `;${borderCss}` : ''}`,
          },
          [
            'span',
            {
              class: 'doc-img-crop-viewport',
              style: 'position:absolute;inset:0;overflow:hidden',
            },
            ['img', imgAttrs],
          ],
          ...imageSelectionControlsSpec(),
        ],
        ...imageCaption,
      ]
    }
    if (xf.length) {
      imgAttrs['style'] =
        `${imgAttrs['style'] ? `${imgAttrs['style']};` : ''}transform:${xf.join(' ')}`
    }
    if (filterCss) {
      imgAttrs['style'] = `${imgAttrs['style'] ? `${imgAttrs['style']};` : ''}${filterCss}`
    }
    if (borderCss) {
      imgAttrs['style'] = `${imgAttrs['style'] ? `${imgAttrs['style']};` : ''}${borderCss}`
    }
    if (qtMargin) {
      imgAttrs['style'] = `${imgAttrs['style'] ? `${imgAttrs['style']};` : ''}${qtMargin}`
    }
    return [
      'div',
      attrs,
      moveHandleSpec(t('editorMoveImage')),
      ...(imageWrap ? [imageAnchorMarkerSpec()] : []),
      ...imageLeadingSpecs,
      ...overlayLine,
      [
        'span',
        {
          class: 'doc-img-wrap',
          ...imgWrapData,
          ...(imgFloatPos || imgWrapTransform
            ? {
                style: `${imgFloatPos ? `position:absolute;${imgFloatPos};` : ''}display:inline-block${imgWrapTransform ? `;${imgWrapTransform}` : ''}`,
              }
            : {}),
        },
        ['img', imgAttrs],
        ...imageSelectionControlsSpec(),
      ],
      ...imageCaption,
    ]
  }
  if (blockType === 'table' && table && (table as TableModel).rows?.length) {
    return [
      'div',
      attrs,
      moveHandleSpec(t('editorMoveTable')),
      renderTableSpec(table as TableModel),
    ]
  }
  if ((chartDisplay as ChartDisplay | null)?.series?.length) {
    attrs.class += ' doc-protected-chart'

    const caption = fieldDisplay ? renderFieldSpec(fieldDisplay as FieldDisplay) : null
    const chartH = (chartDisplay as ChartDisplay).heightPx
    if (chartH) attrs.style = `${attrs.style ? `${attrs.style};` : ''}--doc-obj-h:${chartH}px`
    return [
      'div',
      attrs,
      moveHandleSpec(t('editorMoveChart')),
      renderChartSpec(chartDisplay as ChartDisplay),
      ...(caption ? [['div', { class: 'doc-chart-caption' }, caption] as DomSpec] : []),
      ['span', { class: 'box-resize-handle', contenteditable: 'false' }],
    ]
  }
  if (fieldDisplay) {
    const spec = renderFieldSpec(fieldDisplay as FieldDisplay)
    if (spec) {
      attrs.class += ' doc-protected-field'
      const field = fieldDisplay as FieldDisplay
      if (field.deleted && field.markDeleted) attrs.class += ' doc-para-del-collapse'
      if (field.kind === 'text') attrs.class += ' doc-protected-field-text'
      if (field.kind === 'tocLine') attrs.class += ' doc-protected-field-toc'

      const styles = effectivePPrCss(
        field.kind === 'tocLine'
          ? { ...field, indentLeftTwips: null, indentRightTwips: null, indentFirstLineTwips: null }
          : field,
      )
      if (styles.length > 0) attrs.style = styles.join(';')
      return ['div', attrs, spec]
    }
  }
  if ((formulaDisplay as FormulaDisplay | null)?.tokens?.length) {
    attrs.class += ' doc-protected-formula'
    const formula = formulaDisplay as FormulaDisplay
    if (formula.mathml) attrs.class += ' doc-protected-formula-display'
    const styles: string[] = []
    if (formula.align)
      styles.push(`text-align:${formula.align === 'centerGroup' ? 'center' : formula.align}`)
    styles.push(...effectivePPrCss(formula))
    if (styles.length > 0) attrs.style = styles.join(';')
    return [
      'div',
      attrs,
      moveHandleSpec(t('editorMoveEquation')),
      renderFormulaSpec(formulaDisplay as FormulaDisplay),
    ]
  }

  const diagram = node.attrs.diagramDisplay as DiagramDisplay | null
  if (diagram?.shapes?.length) {
    attrs.class += ' doc-protected-diagram'
    if (diagram.floating) {
      attrs.class += ' doc-protected-floating'
    } else if (diagram.offsetXEmu != null || diagram.offsetYEmu != null) {
      attrs.style =
        `transform:translate(${Number(diagram.offsetXEmu ?? 0) / EMU_PER_PX}px,` +
        `${Number(diagram.offsetYEmu ?? 0) / EMU_PER_PX}px)`
    }
    return ['div', attrs, moveHandleSpec(t('editorMoveImage')), diagramSpecOf(diagram)]
  }

  if (node.attrs.brokenImage) {
    attrs.class += ' doc-protected-broken-img'
    const { imageWidthPx, imageHeightPx, imageAlign } = node.attrs
    if (imageAlign === 'center' || imageAlign === 'right') {
      attrs.style = `text-align:${imageAlign}`
    }
    let style = 'border:1px solid #999;color:#888;'
    if (imageWidthPx) style += `width:${Number(imageWidthPx)}px;`
    if (imageHeightPx) style += `height:${Number(imageHeightPx)}px;`
    return [
      'div',
      attrs,
      ['span', { class: 'doc-broken-img-frame', style }, String(previewText || label || '')],
    ]
  }

  const oleCaption = label === 'Embedded object' ? oleTypeLabel(node.attrs.oleProgId) : null
  if (imageDataUrl && blockType === 'passthrough') {
    attrs.class += ' doc-protected-ole'
    attrs.title = oleCaption ?? String(label)
    const { imageWidthPx, imageHeightPx, imageAlign } = node.attrs
    if (imageAlign === 'center' || imageAlign === 'right') {
      attrs.style = `text-align:${imageAlign}`
    }
    let imgStyle = ''
    if (imageWidthPx) imgStyle += `width:${Number(imageWidthPx)}px;`
    if (imageHeightPx) imgStyle += `height:${Number(imageHeightPx)}px;`
    return [
      'div',
      attrs,
      [
        'span',
        { class: 'doc-ole-wrap' },
        ['img', { src: String(imageDataUrl), class: 'doc-ole-img', style: imgStyle }],
      ],
    ]
  }
  const children: unknown[] = [
    [
      'span',
      { class: 'doc-protected-label' },
      oleCaption ?? String(label || t('editorProtectedContent')),
    ],
  ]
  if (previewText) children.push(['span', { class: 'doc-protected-preview' }, String(previewText)])
  return ['div', attrs, ...children]
}

function oleTypeLabel(progId: unknown): string {
  const id = typeof progId === 'string' ? progId : ''
  if (id.startsWith('Excel.')) return t('editorOleExcel')
  if (id.startsWith('Word.')) return t('editorOleWord')
  if (id.startsWith('PowerPoint.')) return t('editorOlePpt')
  if (id.startsWith('AcroExch')) return t('editorOlePdf')
  return id ? `${t('editorOleGeneric')} (${id.split('.')[0]})` : t('editorOleGeneric')
}

function moveHandleSpec(label: string): DomSpec {
  return [
    'span',
    {
      class: 'doc-move-handle',
      title: label,
      'aria-label': label,
      contenteditable: 'false',
    },
    '↕',
  ]
}

type ImageResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w'

const IMAGE_RESIZE_HANDLES: readonly ImageResizeHandle[] = [
  'nw',
  'n',
  'ne',
  'e',
  'se',
  's',
  'sw',
  'w',
]

function imageSelectionControlsSpec(): DomSpec[] {
  return IMAGE_RESIZE_HANDLES.map((direction): DomSpec => [
    'span',
    {
      class: `img-resize-handle img-resize-handle-${direction}`,
      'data-resize-handle': direction,
      contenteditable: 'false',
      draggable: 'false',
      'aria-hidden': 'true',
    },
  ])
}

function imageAnchorMarkerSpec(): DomSpec {
  return [
    'span',
    {
      class: 'doc-image-anchor-marker',
      contenteditable: 'false',
      'aria-hidden': 'true',
    },
    '⚓',
  ]
}

export function buildProtectedDom(node: PmNode): HTMLElement {
  const { dom } = DOMSerializer.renderSpec(document, protectedDomSpec(node) as never)
  const el = dom as HTMLElement
  const mathml = (node.attrs.formulaDisplay as FormulaDisplay | null)?.mathml
  const mathHost = el.querySelector?.('.doc-formula-math')
  if (mathml && mathHost) mathHost.innerHTML = mathml
  el.querySelectorAll?.('.doc-field-math').forEach((host) => {
    host.innerHTML = inlineMathML(host.getAttribute('data-omml') ?? '')
  })
  return el
}

export interface ProtectedContentEditor {
  setEditable(editable: boolean): void
  commit(): void
}

const EDITABLE_PROTECTED_SELECTOR =
  'td, .doc-textbox, .doc-toc-title, .doc-toc-page, .doc-field-text, .doc-formula-token, ' +
  '.doc-formula-math, .doc-chart-title, .doc-chart-cell'

export const TEXT_SELECTABLE_SELECTOR =
  EDITABLE_PROTECTED_SELECTOR + ', .doc-protected-label, .doc-protected-preview'

export function hasTextSelection(): boolean {
  const sel = typeof window === 'undefined' ? null : window.getSelection()
  return !!sel && !sel.isCollapsed && sel.toString().trim().length > 0
}

function wireProtectedInteractionMode(
  dom: HTMLElement,
  getPos: () => number | undefined,
  view: EditorView,
  contentEditor: ProtectedContentEditor | null,
): (() => void) | null {
  const handle = dom.querySelector('.doc-move-handle') as HTMLElement | null

  if (!handle && !contentEditor && !dom.querySelector(TEXT_SELECTABLE_SELECTOR)) return null

  const draggableFor = (editing: boolean) => (contentEditor ? !!handle && !editing : true)
  const selectObject = () => {
    const pos = getPos()
    if (typeof pos !== 'number') return
    view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))
  }
  const restoreDraggable = () => {
    dom.draggable = draggableFor(dom.classList.contains('doc-content-editing'))
  }

  const clearSelectionForTextDrag = () => {

    if (view.state.selection.empty) return
    const pos = getPos()
    if (typeof pos !== 'number') return
    const { state } = view
    const after = Math.min(pos + (state.doc.nodeAt(pos)?.nodeSize ?? 1), state.doc.content.size)

    const $after = state.doc.resolve(after)
    const caret = Selection.findFrom($after, 1, true) ?? Selection.findFrom($after, -1, true)
    if (!caret?.empty) return

    const sel = typeof window === 'undefined' ? null : window.getSelection()
    const range = sel && sel.rangeCount > 0 ? sel.getRangeAt(0).cloneRange() : null
    view.dispatch(state.tr.setSelection(caret))
    if (range && sel) {
      sel.removeAllRanges()
      sel.addRange(range)
    }
  }
  const setEditing = (editing: boolean) => {
    if (!contentEditor) editing = false
    if (editing === dom.classList.contains('doc-content-editing')) {
      contentEditor?.setEditable(editing)
      dom.draggable = draggableFor(editing)
      return
    }
    if (!editing) contentEditor?.commit()
    contentEditor?.setEditable(editing)
    dom.classList.toggle('doc-content-editing', editing)
    dom.draggable = draggableFor(editing)
  }

  let textPress = false

  let textDragActive = false
  const selectionInsideDom = (): boolean => {
    const sel = typeof window === 'undefined' ? null : window.getSelection()
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return false
    const range = sel.getRangeAt(0)
    return dom.contains(range.startContainer) && dom.contains(range.endContainer)
  }
  const onSelectionChange = () => {
    if (textDragActive && !selectionInsideDom()) textDragActive = false
  }
  const onViewKeyDown = (event: KeyboardEvent) => {
    if (!textDragActive || event.isComposing) return
    if (!selectionInsideDom()) {
      textDragActive = false
      return
    }
    const editingKey =
      event.key === 'Backspace' ||
      event.key === 'Delete' ||
      event.key === 'Enter' ||
      (event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey)
    if (!editingKey) return

    event.preventDefault()
    event.stopPropagation()
    event.stopImmediatePropagation()
  }

  let keyGuardRoot: HTMLElement | null = null
  const attachKeyDownGuard = () => {
    if (keyGuardRoot) return
    keyGuardRoot = view.dom
    keyGuardRoot.addEventListener('keydown', onViewKeyDown, true)
  }
  const onMouseDown = (event: MouseEvent) => {
    if (event.button !== 0) return
    const target = event.target as HTMLElement | null
    if (!target) return
    if (target.closest('.doc-move-handle')) {
      textPress = false
      setEditing(false)
      selectObject()
      return
    }
    const content = target.closest(EDITABLE_PROTECTED_SELECTOR)
    if (content && dom.contains(content)) {
      if (dom.classList.contains('doc-content-editing')) {
        dom.draggable = false
        return
      }
      textPress = true
      dom.draggable = false
      return
    }
    if (target.closest(TEXT_SELECTABLE_SELECTOR) && dom.contains(target)) {
      textPress = true
      dom.draggable = false
      return
    }
    textPress = false
    if (dom.classList.contains('doc-content-editing')) setEditing(false)
    selectObject()
    restoreDraggable()
  }
  const onMouseUp = () => {
    if (!textPress) return
    textPress = false
    restoreDraggable()

    if (!hasTextSelection()) {
      selectObject()
      return
    }
    clearSelectionForTextDrag()

    textDragActive = true
    attachKeyDownGuard()
  }
  const onDragStart = (event: DragEvent) => {
    if (textPress) event.preventDefault()
  }
  const onDoubleClick = (event: MouseEvent) => {
    if (!contentEditor) return
    const target = event.target as HTMLElement | null
    const content = target?.closest(EDITABLE_PROTECTED_SELECTOR)
    if (!content || !dom.contains(content)) return
    setEditing(true)
  }
  const onDocumentMouseDown = (event: MouseEvent) => {

    textDragActive = false
    const target = event.target
    if (
      target instanceof HTMLElement &&
      !dom.contains(target) &&
      dom.classList.contains('doc-content-editing')
    ) {
      setEditing(false)
    }
  }
  const onKeyDown = (event: KeyboardEvent) => {
    if (event.key !== 'Escape' || !dom.classList.contains('doc-content-editing')) return
    setEditing(false)
    selectObject()
    dom.focus()
  }

  setEditing(false)
  dom.addEventListener('mousedown', onMouseDown, true)
  document.addEventListener('mouseup', onMouseUp, true)
  dom.addEventListener('dragstart', onDragStart, true)
  dom.addEventListener('dblclick', onDoubleClick, true)
  document.addEventListener('mousedown', onDocumentMouseDown, true)
  dom.addEventListener('keydown', onKeyDown, true)
  document.addEventListener('selectionchange', onSelectionChange)
  return () => {
    dom.removeEventListener('mousedown', onMouseDown, true)
    document.removeEventListener('mouseup', onMouseUp, true)
    dom.removeEventListener('dragstart', onDragStart, true)
    dom.removeEventListener('dblclick', onDoubleClick, true)
    document.removeEventListener('mousedown', onDocumentMouseDown, true)
    dom.removeEventListener('keydown', onKeyDown, true)
    keyGuardRoot?.removeEventListener('keydown', onViewKeyDown, true)
    document.removeEventListener('selectionchange', onSelectionChange)
  }
}

function tdParas(td: HTMLElement): string[] {

  const wrapper = td.children.length === 1 ? td.children[0] : null
  const host = wrapper?.matches('.cell-clip, .cell-vert') ? wrapper : td
  const blocks = Array.from(host.childNodes)
  if (blocks.length > 0 && blocks.every((n) => n instanceof HTMLElement && n.tagName === 'DIV')) {
    return blocks.map((block) => {
      const el = block as HTMLElement
      return (el.innerText ?? el.textContent ?? '').replace(/\n$/, '')
    })
  }
  const text = (td.innerText ?? td.textContent ?? '').replace(/\n+$/, '')
  const paras = text.split('\n')
  if (paras.length === 1 && paras[0].trim() === '') return ['']
  return paras
}

function wireTableEditing(
  dom: HTMLElement,
  getNode: () => PmNode,
  getPos: () => number | undefined,
  view: EditorView,
): (ProtectedContentEditor & { cleanup(): void }) | null {
  const node = getNode()
  if (node.attrs.blockType !== 'table' || !node.attrs.table) return null
  const setEditable = (editable: boolean) => {
    for (const td of Array.from(dom.querySelectorAll('td'))) {
      td.setAttribute('contenteditable', editable ? 'true' : 'false')
    }
  }
  const dirty = new Set<HTMLElement>()
  dom.addEventListener('input', (e) => {
    const td = (e.target as HTMLElement | null)?.closest?.('td')
    if (td) dirty.add(td)
  })

  const commit = () => {
    const current = getNode()
    const model = current.attrs.table as TableModel
    const domTds = Array.from(dom.querySelectorAll('td'))
    let k = 0
    let changed = false
    const rows = model.rows.map((row) =>
      row.map((cell) => {
        if (cell.vMerge === 'continue') return cell
        const td = domTds[k++]
        if (!td || !dirty.has(td as HTMLElement)) return cell
        const paras = tdParas(td as HTMLElement)
        if (paras.join('\n') === cell.paras.join('\n')) return cell
        changed = true
        return { ...cell, paras }
      }),
    )
    dirty.clear()
    if (!changed) return
    const pos = getPos()
    if (typeof pos !== 'number') return
    view.dispatch(
      view.state.tr.setNodeMarkup(pos, undefined, { ...current.attrs, table: { ...model, rows } }),
    )
  }

  dom.addEventListener('focusout', (e) => {
    const next = (e as FocusEvent).relatedTarget as HTMLElement | null
    if (next && dom.contains(next)) return
    commit()
  })
  window.addEventListener('ai-docs-commit-tables', commit)
  return {
    setEditable,
    commit,
    cleanup: () => window.removeEventListener('ai-docs-commit-tables', commit),
  }
}

export function protectedText(element: HTMLElement): string {
  const text = element.innerText ?? element.textContent ?? ''
  return text === '\u00a0' ? '' : text
}

export function preventProtectedLineBreak(event: KeyboardEvent) {
  if (event.key === 'Enter') event.preventDefault()
}

function wireFieldEditing(
  dom: HTMLElement,
  getNode: () => PmNode,
  getPos: () => number | undefined,
  view: EditorView,
): (ProtectedContentEditor & { cleanup(): void }) | null {
  const field = getNode().attrs.fieldDisplay as FieldDisplay | null

  if (!field || field.kind === 'pageBreak' || getNode().attrs.chartDisplay) return null
  const targets = Array.from(
    dom.querySelectorAll<HTMLElement>('.doc-toc-title, .doc-toc-page, .doc-field-text'),
  )
  if (targets.length === 0) return null

  const setEditable = (editable: boolean) => {
    for (const target of targets)
      target.setAttribute('contenteditable', editable ? 'true' : 'false')
  }

  let dirty = false
  const markDirty = () => {
    dirty = true
  }
  const commit = () => {
    if (!dirty) return
    dirty = false
    const current = getNode()
    const currentField = current.attrs.fieldDisplay as FieldDisplay | null
    if (!currentField) return
    const next: FieldDisplay = { ...currentField }
    if (currentField.kind === 'tocLine') {
      const left = dom.querySelector<HTMLElement>('.doc-toc-title')
      const right = dom.querySelector<HTMLElement>('.doc-toc-page')
      if (left) next.left = protectedText(left)
      if (right) next.right = protectedText(right)
    } else {
      const text = dom.querySelector<HTMLElement>('.doc-field-text')
      if (text) next.left = protectedText(text)

      if (next.left !== currentField.left) delete next.runs
    }
    if (JSON.stringify(next) === JSON.stringify(currentField)) return
    const pos = getPos()
    if (typeof pos !== 'number') return
    view.dispatch(
      view.state.tr.setNodeMarkup(pos, undefined, { ...current.attrs, fieldDisplay: next }),
    )
  }
  for (const target of targets) target.addEventListener('keydown', preventProtectedLineBreak)
  dom.addEventListener('input', markDirty)
  window.addEventListener('ai-docs-commit-tables', commit)
  return {
    setEditable,
    commit,
    cleanup: () => {
      for (const target of targets) target.removeEventListener('keydown', preventProtectedLineBreak)
      dom.removeEventListener('input', markDirty)
      window.removeEventListener('ai-docs-commit-tables', commit)
    },
  }
}

function wireFormulaLatexEdit(
  dom: HTMLElement,
  getNode: () => PmNode,
  getPos: () => number | undefined,
): (() => void) | null {
  const formula = getNode().attrs.formulaDisplay as FormulaDisplay | null
  if (!formula?.latex) return null
  const host = dom.querySelector('.doc-formula-wrap') ?? dom
  const button = document.createElement('button')
  button.className = 'doc-formula-edit'
  button.title = t('editorEditFormulaLatex')
  button.textContent = t('editorEdit')
  button.setAttribute('contenteditable', 'false')
  button.addEventListener('mousedown', (e) => {
    e.preventDefault()
    e.stopPropagation()
  })
  button.addEventListener('click', (e) => {
    e.preventDefault()
    e.stopPropagation()
    const pos = getPos()
    const latex = (getNode().attrs.formulaDisplay as FormulaDisplay | null)?.latex
    if (typeof pos === 'number' && latex) {
      window.dispatchEvent(
        new CustomEvent('ai-docs-edit-inline-math', {
          detail: { pos, latex, kind: 'block' },
        }),
      )
    }
  })
  host.appendChild(button)
  return () => button.remove()
}

function wireFormulaEditing(
  dom: HTMLElement,
  getNode: () => PmNode,
  getPos: () => number | undefined,
  view: EditorView,
): (ProtectedContentEditor & { cleanup(): void }) | null {
  const formula = getNode().attrs.formulaDisplay as FormulaDisplay | null
  if (!formula?.tokens.length) return null
  const targets = Array.from(dom.querySelectorAll<HTMLElement>('.doc-formula-token'))
  if (targets.length !== formula.tokens.length) return null

  const setEditable = (editable: boolean) => {
    for (const target of targets)
      target.setAttribute('contenteditable', editable ? 'true' : 'false')
  }
  let dirty = false
  const markDirty = () => {
    dirty = true
  }
  const commit = () => {
    if (!dirty) return
    dirty = false
    const current = getNode()
    const currentFormula = current.attrs.formulaDisplay as FormulaDisplay | null
    if (!currentFormula || currentFormula.tokens.length !== targets.length) return
    const tokens = targets.map(protectedText)
    if (tokens.every((token, i) => token === currentFormula.tokens[i])) return
    const pos = getPos()
    if (typeof pos !== 'number') return

    const omml = currentFormula.omml ? patchMathTokens(currentFormula.omml, tokens) : undefined
    const nextFormula: FormulaDisplay = omml
      ? { tokens, omml, mathml: ommlToMathML(omml) }
      : { tokens }
    const attrs: Record<string, unknown> = { ...current.attrs, formulaDisplay: nextFormula }
    if (current.attrs.genXml) {
      attrs.genXml = patchMathTokens(String(current.attrs.genXml), tokens)
    }
    view.dispatch(view.state.tr.setNodeMarkup(pos, undefined, attrs))
  }
  for (const target of targets) target.addEventListener('keydown', preventProtectedLineBreak)
  dom.addEventListener('input', markDirty)
  window.addEventListener('ai-docs-commit-tables', commit)
  return {
    setEditable,
    commit,
    cleanup: () => {
      for (const target of targets) target.removeEventListener('keydown', preventProtectedLineBreak)
      dom.removeEventListener('input', markDirty)
      window.removeEventListener('ai-docs-commit-tables', commit)
    },
  }
}

function attrsEqualExcept(
  a: Record<string, unknown>,
  b: Record<string, unknown>,
  skip: string,
): boolean {
  const keys = new Set([...Object.keys(a), ...Object.keys(b)])
  for (const key of keys) {
    if (key !== skip && !Object.is(a[key], b[key])) return false
  }
  return true
}

type TextboxPara = TextboxDisplay['paras'][number]

function textboxDocJson(box: TextboxDisplay): Record<string, unknown> {
  const paras = box.paras.map((para) => ({
    type: 'docParagraph',
    attrs: {
      styleId: para.styleId ?? null,
      align: para.align ?? null,
      lineSpacing: para.lineSpacing ?? null,
      lineRule: para.lineRule ?? null,
      lineRawTwips: para.lineRawTwips ?? null,
      snapToGrid: para.snapToGrid ?? null,
      indentLeft: para.indentLeft ?? null,
      indentRight: para.indentRight ?? null,
      indentFirstLine: para.indentFirstLine ?? null,
      spaceBefore: para.spaceBefore ?? null,
      spaceAfter: para.spaceAfter ?? null,
      spaceBeforeAuto: para.spaceBeforeAuto ?? null,
      spaceAfterAuto: para.spaceAfterAuto ?? null,
      shadingFill: para.shadingFill ?? null,
      shadingDisplay: para.shadingDisplay ?? null,
      shadingClear: para.shadingClear ?? null,
      borders: para.borders ?? null,
      listMarker: para.listMarker ?? null,
    },
    content: runsToInline(para.runs),
  }))

  const fresh = box.txbxIndex === undefined && box.shapeId !== undefined && !box.readOnly
  const emptyPara = fresh
    ? { type: 'docParagraph', attrs: { align: 'center' } }
    : { type: 'docParagraph' }
  return { type: 'doc', content: paras.length > 0 ? paras : [emptyPara] }
}

function subEditorParas(sub: Editor): TextboxPara[] {
  return ((sub.getJSON().content ?? []) as PmJson[]).map((p) => {
    const para: TextboxPara = { runs: inlineToRuns(p.content ?? []) }
    const attrs = p.attrs ?? {}
    const keys = [
      'styleId',
      'align',
      'lineSpacing',
      'lineRule',
      'lineRawTwips',
      'snapToGrid',
      'indentLeft',
      'indentRight',
      'indentFirstLine',
      'spaceBefore',
      'spaceAfter',
      'spaceBeforeAuto',
      'spaceAfterAuto',
      'shadingFill',
      'shadingDisplay',
      'shadingClear',
      'borders',
      'listMarker',
    ] as const
    for (const key of keys) {
      const value = attrs[key]
      if (value !== null && value !== undefined) Object.assign(para, { [key]: value })
    }
    return para
  })
}

function mountTextboxEditors(
  dom: HTMLElement,
  getNode: () => PmNode,
  getPos: () => number | undefined,
  view: EditorView,
):
  | (ProtectedContentEditor & {
      cleanup: () => void
      sync: (boxes: TextboxDisplay[] | null) => void
    })
  | null {
  let knownBoxes = getNode().attrs.textboxes as TextboxDisplay[] | null
  if (!knownBoxes || knownBoxes.length === 0) return null

  const editors: Editor[] = []
  const boxEls = Array.from(dom.querySelectorAll('.doc-textbox')) as HTMLElement[]

  const boxStyle = (box: TextboxDisplay, el: HTMLElement) =>
    textboxBoxStyle(box, { editorChrome: el.parentElement?.classList.contains('box-rotator') })
  const minHeights = knownBoxes.map((box) => box.minHeightPx ?? box.heightPx)
  const measuredHeights = knownBoxes.map((box) => box.heightPx)
  const resizeFrames: Array<number | undefined> = []

  const refreshBand = () => {
    if (!knownBoxes || !dom.classList.contains('doc-protected-floating')) return
    const bottoms = knownBoxes.map((b, i) => textboxBandBottom(b, measuredHeights[i]))
    const band = Math.max(0, ...bottoms)
    if (band > 0) {

      dom.dataset.band = String(Math.round(band))
      dom.dataset.bands = knownBoxes
        .map((b, i) =>
          bottoms[i] > 0
            ? `${Math.max(0, Math.round(textboxBandTop(b, measuredHeights[i])))}:${Math.round(bottoms[i])}`
            : null,
        )
        .filter(Boolean)
        .join(' ')

      if (dom.dataset.bandAdj === undefined) dom.style.minHeight = `${band}px`
    }
  }
  const measureBox = (index: number) => {
    const el = boxEls[index]
    const minHeight = minHeights[index]
    if (!el || !minHeight) return
    const borderHeight = el.offsetHeight - el.clientHeight
    el.style.height = 'auto'
    const naturalHeight = Math.ceil(el.scrollHeight + borderHeight)
    const nextHeight = Math.max(minHeight, naturalHeight)
    el.style.height = `${nextHeight}px`
    measuredHeights[index] = nextHeight
    refreshBand()
  }
  const scheduleMeasure = (index: number) => {
    if (resizeFrames[index] !== undefined) cancelAnimationFrame(resizeFrames[index]!)
    resizeFrames[index] = requestAnimationFrame(() => {
      resizeFrames[index] = undefined
      measureBox(index)
    })
  }
  boxEls.forEach((el, i) => {
    const box = knownBoxes![i]
    if (!box) return

    if (box.readOnly) return
    el.replaceChildren()
    const sub: Editor = new Editor({
      element: el,
      extensions: textboxSubExtensions,
      content: textboxDocJson(box),
      editorProps: {
        attributes: { class: 'doc-textbox-editor', spellcheck: 'false' },
      },
      onFocus: () => setActiveSubEditor(sub),
      onTransaction: ({ transaction }) => {
        notifySubEditorState(transaction.docChanged)
        if (transaction.docChanged) scheduleMeasure(i)
      },
    })

    el.setAttribute('style', boxStyle(box, el))
    el.classList.toggle('doc-textbox-filled', textboxIsFilled(box))
    editors[i] = sub
  })
  if (editors.length === 0) return null

  const setEditable = (editable: boolean) => {
    for (const sub of editors) {
      if (sub && !sub.isDestroyed) sub.setEditable(editable)
    }
  }

  const commit = () => {
    const current = getNode()
    const model = current.attrs.textboxes as TextboxDisplay[] | null
    if (!model) return
    let changed = false
    const next = model.map((box, i) => {
      const sub = editors[i]
      if (!sub || sub.isDestroyed) return box
      const paras = subEditorParas(sub)

      if (box.paras.length === 0 && paras.every((p) => p.runs.every((r) => r.text === ''))) {
        return box
      }
      const same =
        paras.length === box.paras.length &&
        paras.every((p, j) => textboxParaSignature(p) === textboxParaSignature(box.paras[j]))
      const measuredHeight = minHeights[i] ? measuredHeights[i] : box.heightPx
      const sameHeight = measuredHeight === box.heightPx
      if (same && sameHeight) return box
      changed = true
      return { ...box, paras, heightPx: measuredHeight }
    })
    if (!changed) return
    const pos = getPos()
    if (typeof pos !== 'number') return
    knownBoxes = next
    view.dispatch(
      view.state.tr.setNodeMarkup(pos, undefined, { ...current.attrs, textboxes: next }),
    )
  }

  const sync = (boxes: TextboxDisplay[] | null) => {
    if (!boxes || boxes === knownBoxes) return
    knownBoxes = boxes
    boxes.forEach((box, i) => {
      const sub = editors[i]
      if (sub && !sub.isDestroyed) sub.commands.setContent(textboxDocJson(box))
      const el = boxEls[i]
      if (el) {
        el.setAttribute('style', boxStyle(box, el))
        el.classList.toggle('doc-textbox-filled', textboxIsFilled(box))
      }

      minHeights[i] = box.minHeightPx ?? box.heightPx
      measuredHeights[i] = box.heightPx
    })

    const rotator = dom.querySelector<HTMLElement>(
      ':scope > .box-rotator, :scope > .doc-textbox-side > .box-rotator',
    )
    const single = boxes[0]
    if (rotator && single && boxes.length === 1) {

      const pageFloatDy = rotator.style.getPropertyValue('--page-float-dy')
      const style = shapeRotatorStyle(single)
      if (style) rotator.setAttribute('style', style)
      else rotator.removeAttribute('style')
      if (pageFloatDy) rotator.style.setProperty('--page-float-dy', pageFloatDy)
      dom.classList.toggle('has-turned-box', !!single.rotDeg)
    }
    refreshBand()
  }

  dom.addEventListener('focusout', (e) => {
    const next = (e as FocusEvent).relatedTarget as HTMLElement | null
    if (next && dom.contains(next)) return
    commit()
  })
  window.addEventListener('ai-docs-commit-tables', commit)
  const cleanup = () => {
    window.removeEventListener('ai-docs-commit-tables', commit)
    for (const frame of resizeFrames) {
      if (frame !== undefined) cancelAnimationFrame(frame)
    }
    for (const sub of editors) {
      if (!sub) continue
      dropActiveSubEditor(sub)
      sub.destroy()
    }
  }
  return { cleanup, sync, setEditable, commit }
}

const INLINE_PIC_CLASS = 'doc-inline-pic'

function inlinePictureResizePlugin(): Plugin {
  return new Plugin({
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => {
          const target = event.target as HTMLElement
          const handle = target.closest?.('.img-resize-handle') as HTMLElement | null
          const wrapper = handle?.closest(`.${INLINE_PIC_CLASS}`) as HTMLElement | null
          const direction = handle?.dataset.resizeHandle as ImageResizeHandle | undefined
          if (!handle || !wrapper || !direction || !IMAGE_RESIZE_HANDLES.includes(direction))
            return false
          const img = wrapper.querySelector('img') as HTMLImageElement | null
          if (!img) return false
          let pos = -1
          view.state.doc.descendants((node, p) => {
            if (pos !== -1) return false
            if (node.type.name === 'docInlineImage' && view.nodeDOM(p) === wrapper) pos = p
            return pos === -1
          })
          if (pos === -1) return false
          event.preventDefault()
          event.stopPropagation()
          view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))
          view.focus()
          return startRunPictureResize(view, pos, img, direction, event)
        },
      },
    },
  })
}

function canvasZoomOf(el: Element): number {
  const zoomEl = el.closest('.doc-zoom') as HTMLElement | null
  return zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
}

function startRunPictureResize(
  view: EditorView,
  pos: number,
  img: HTMLImageElement,
  direction: ImageResizeHandle,
  event: MouseEvent,
  onPreview?: () => void,
): boolean {
  const zoom = canvasZoomOf(img)
  const attrs = view.state.doc.nodeAt(pos)?.attrs ?? {}
  const startW = Number(attrs.widthPx) > 0 ? Number(attrs.widthPx) : img.offsetWidth
  const startH = Number(attrs.heightPx) > 0 ? Number(attrs.heightPx) : img.offsetHeight
  if (!(startW > 0) || !(startH > 0)) return false
  const startX = event.clientX
  const startY = event.clientY
  const west = direction.includes('w')
  const east = direction.includes('e')
  const north = direction.includes('n')
  const south = direction.includes('s')
  const sizeAt = (e: MouseEvent) => {
    const dx = (e.clientX - startX) / zoom
    const dy = (e.clientY - startY) / zoom
    if ((west || east) && (north || south)) {
      const delta =
        (dx * (west ? -1 : 1) * startW + dy * (north ? -1 : 1) * startH) /
        Math.max(1, startW * startW + startH * startH)
      const scale = Math.max(Math.max(12 / startW, 12 / startH), 1 + delta)
      return { w: startW * scale, h: startH * scale }
    }
    if (west || east) return { w: Math.max(12, startW + (west ? -dx : dx)), h: startH }
    return { w: startW, h: Math.max(12, startH + (north ? -dy : dy)) }
  }
  const priorStyle = img.getAttribute('style')
  const onMove = (e: MouseEvent) => {
    const { w, h } = sizeAt(e)
    img.style.width = `${w}px`
    img.style.height = `${h}px`
    img.style.maxWidth = 'none'
    onPreview?.()
  }
  const onUp = (e: MouseEvent) => {
    window.removeEventListener('mousemove', onMove)
    window.removeEventListener('mouseup', onUp)
    if (priorStyle == null) img.removeAttribute('style')
    else img.setAttribute('style', priorStyle)
    const { w, h } = sizeAt(e)
    const node = view.state.doc.nodeAt(pos)
    if (!node || node.type.name !== 'docInlineImage') return
    const next: Record<string, unknown> = {
      widthPx: Math.max(1, Math.round(w)),
      heightPx: Math.max(1, Math.round(h)),
    }
    if (next.widthPx === Math.round(startW) && next.heightPx === Math.round(startH)) return
    if (node.attrs.wrap && west && node.attrs.offsetXEmu != null) {
      next.offsetXEmu = Number(node.attrs.offsetXEmu) + Math.round((startW - w) * EMU_PER_PX)
    }
    if (node.attrs.wrap && north && node.attrs.offsetYEmu != null) {
      next.offsetYEmu = Number(node.attrs.offsetYEmu) + Math.round((startH - h) * EMU_PER_PX)
    }

    const tr = view.state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...next })
    view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
  }
  window.addEventListener('mousemove', onMove)
  window.addEventListener('mouseup', onUp)
  return true
}

function selectedFloatingRunPicture(
  view: EditorView,
): { pos: number; node: PmNode; img: HTMLImageElement } | null {
  const sel = view.state.selection
  if (!(sel instanceof NodeSelection)) return null
  const { node } = sel
  if (node.type.name !== 'docInlineImage' || !node.attrs.wrap || node.attrs.rule) return null
  const dom = view.nodeDOM(sel.from)
  const img =
    dom instanceof HTMLImageElement
      ? dom
      : dom instanceof HTMLElement
        ? dom.querySelector('img')
        : null
  return img ? { pos: sel.from, node, img } : null
}

function findBehindRunPictureAt(x: number, y: number): HTMLImageElement | null {
  const hit = document
    .elementsFromPoint(x, y)
    .find(
      (el): el is HTMLImageElement =>
        el instanceof HTMLImageElement && el.classList.contains('doc-inline-img--behind'),
    )
  return hit && !pointOnTextGlyph(x, y) ? hit : null
}

function scrollPortOf(el: HTMLElement): HTMLElement | null {
  for (let n = el.parentElement; n; n = n.parentElement) {
    const overflow = getComputedStyle(n).overflowY
    if (overflow === 'auto' || overflow === 'scroll') return n
  }
  return null
}

export function runPictureAtEvent(
  view: EditorView,
  target: EventTarget | null,
  x: number,
  y: number,
): { img: HTMLImageElement; pos: number } | null {
  const img =
    ((target as HTMLElement | null)?.closest?.('img.doc-inline-img') as HTMLImageElement | null) ??
    findBehindRunPictureAt(x, y)
  if (!img || !view.dom.contains(img)) return null

  const host = img.parentElement?.classList.contains('doc-inline-img-anchor')
    ? img.parentElement
    : img
  let pos = -1
  view.state.doc.descendants((node, p) => {
    if (pos !== -1) return false
    if (node.type.name === 'docInlineImage' && view.nodeDOM(p) === host) pos = p
    return pos === -1
  })
  const node = pos === -1 ? null : view.state.doc.nodeAt(pos)
  if (!node?.attrs.wrap || node.attrs.rule) return null
  return { img, pos }
}

function startRunPictureDrag(view: EditorView, event: MouseEvent): boolean {
  if (event.button !== 0 || !view.editable) return false
  const hit = runPictureAtEvent(view, event.target, event.clientX, event.clientY)
  if (!hit) return false
  const { img, pos } = hit
  event.preventDefault()
  view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))

  view.focus()

  const zoom = canvasZoomOf(img)
  const startX = event.clientX
  const startY = event.clientY
  const startRect = img.getBoundingClientRect()

  const baseTransform = img.style.transform
  let dragging = false
  const onMove = (e: MouseEvent) => {
    const dx = (e.clientX - startX) / zoom
    const dy = (e.clientY - startY) / zoom
    if (!dragging && Math.abs(dx) < 3 && Math.abs(dy) < 3) return
    dragging = true
    document.body.classList.add('docs-run-pic-dragging')
    img.style.transform = `translate(${dx}px, ${dy}px)${baseTransform ? ` ${baseTransform}` : ''}`
  }
  const onUp = (e: MouseEvent) => {
    window.removeEventListener('mousemove', onMove)
    window.removeEventListener('mouseup', onUp)
    img.style.transform = baseTransform
    document.body.classList.remove('docs-run-pic-dragging')
    if (!dragging) return
    const current = view.state.doc.nodeAt(pos)
    if (current?.type.name !== 'docInlineImage' || !current.attrs.wrap) return
    const attrs = current.attrs
    const dx = (e.clientX - startX) / zoom
    const dy = (e.clientY - startY) / zoom
    const dropLeft = startRect.left + (e.clientX - startX)
    const dropTop = startRect.top + (e.clientY - startY)
    const wrap = String(attrs.wrap)
    const overlay = wrap === 'front' || wrap === 'behind'

    const pageRelV = attrs.relV === 'page' || attrs.relV === 'margin'
    const relV = pageRelV && !overlay ? null : attrs.relV

    const origin = img.offsetParent instanceof HTMLElement ? img.offsetParent : null
    const originRect = origin?.getBoundingClientRect()
    const shownX = originRect ? (dropLeft - originRect.left) / zoom - origin!.clientLeft : dx
    const x = attrs.offsetXEmu != null ? Number(attrs.offsetXEmu) / EMU_PER_PX + dx : shownX
    let y =
      (relV === attrs.relV && attrs.offsetYEmu != null
        ? Number(attrs.offsetYEmu) / EMU_PER_PX
        : 0) + dy
    if (wrap === 'topBottom') y = Math.max(0, y)

    let nextWrap = wrap
    const kind = /^(square|tight|through)-(?:left|right)$/.exec(wrap)?.[1]
    const colW = origin?.clientWidth ?? 0
    if (kind && colW > 0) {
      nextWrap = `${kind}-${shownX + img.offsetWidth / 2 > colW / 2 ? 'right' : 'left'}`
    }
    const tr = view.state.tr.setNodeMarkup(pos, undefined, {
      ...attrs,
      wrap: nextWrap,
      offsetXEmu: Math.round(x * EMU_PER_PX),
      offsetYEmu: Math.round(y * EMU_PER_PX),
      relV,
      lineCenterV: false,
    })
    view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
    settleDroppedImage(view, pos, dropLeft, dropTop, zoom)
  }
  window.addEventListener('mousemove', onMove)
  window.addEventListener('mouseup', onUp)
  return true
}

function floatingRunPicturePlugin(): Plugin {
  return new Plugin({
    view(view) {

      let frame: HTMLDivElement | null = null
      const frameEl = (): HTMLDivElement => {
        if (frame) return frame
        frame = document.createElement('div')
        frame.className = 'doc-run-pic-frame'
        for (const spec of imageSelectionControlsSpec())
          frame.appendChild(DOMSerializer.renderSpec(document, spec as never).dom)
        frame.addEventListener('mousedown', onHandleDown)
        document.body.appendChild(frame)
        return frame
      }
      let raf = 0
      let settleTimer = 0
      const place = () => {
        raf = 0
        const hit = view.editable && view.hasFocus() ? selectedFloatingRunPicture(view) : null
        const rect = hit?.img.getBoundingClientRect()
        if (!rect || !(rect.width > 0) || !(rect.height > 0)) {
          if (frame) frame.hidden = true
          return
        }
        const box = frameEl()
        box.hidden = false
        box.style.left = `${rect.left}px`
        box.style.top = `${rect.top}px`
        box.style.width = `${rect.width}px`
        box.style.height = `${rect.height}px`

        const port = scrollPortOf(view.dom)?.getBoundingClientRect()
        for (const handle of Array.from(box.children) as HTMLElement[]) {
          const r = handle.getBoundingClientRect()
          const cx = r.left + r.width / 2
          const cy = r.top + r.height / 2
          const shown =
            !port || (cx >= port.left && cx <= port.right && cy >= port.top && cy <= port.bottom)
          handle.style.visibility = shown ? '' : 'hidden'
        }
      }
      const schedule = () => {
        if (!raf) raf = requestAnimationFrame(place)
      }
      function onHandleDown(event: MouseEvent) {
        if (event.button !== 0) return
        const handle = (event.target as HTMLElement).closest(
          '.img-resize-handle',
        ) as HTMLElement | null
        const direction = handle?.dataset.resizeHandle as ImageResizeHandle | undefined
        const hit = selectedFloatingRunPicture(view)
        if (!direction || !IMAGE_RESIZE_HANDLES.includes(direction) || !hit) return

        event.preventDefault()
        event.stopPropagation()
        startRunPictureResize(view, hit.pos, hit.img, direction, event, place)
      }
      window.addEventListener('scroll', schedule, true)
      window.addEventListener('resize', schedule)
      return {
        update: () => {
          schedule()

          window.clearTimeout(settleTimer)
          settleTimer = window.setTimeout(schedule, 150)
        },
        destroy: () => {
          cancelAnimationFrame(raf)
          window.clearTimeout(settleTimer)
          window.removeEventListener('scroll', schedule, true)
          window.removeEventListener('resize', schedule)
          frame?.remove()
        },
      }
    },
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => startRunPictureDrag(view, event),
      },
    },
  })
}

function imageResizePlugin(): Plugin {
  return new Plugin({
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => {
          const target = event.target as HTMLElement
          if (target.classList?.contains('box-resize-handle')) {
            const boxWrapper = target.closest('.doc-protected') as HTMLElement | null
            const isChart = !!boxWrapper?.classList.contains('doc-protected-chart')
            const boxEl = boxWrapper?.querySelector(
              isChart ? '.doc-chart-canvas svg' : '.doc-textbox',
            ) as HTMLElement | null
            if (!boxWrapper || !boxEl) return false
            let boxPos = -1
            view.state.doc.descendants((node, p) => {
              if (boxPos !== -1) return false
              if (node.type.name === 'docProtected' && view.nodeDOM(p) === boxWrapper) boxPos = p
              return boxPos === -1
            })
            if (boxPos === -1) return false
            const attrs = view.state.doc.nodeAt(boxPos)?.attrs
            const boxes = attrs?.textboxes as TextboxDisplay[] | null
            const chart = attrs?.chartDisplay as ChartDisplay | null
            if (!isChart && (!Array.isArray(boxes) || boxes.length !== 1)) return false
            if (isChart && !chart) return false
            event.preventDefault()
            view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, boxPos)))

            const zoomEl = document.querySelector('.doc-zoom') as HTMLElement | null
            const zoom = zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
            const startRect = boxEl.getBoundingClientRect()
            const startW = isChart
              ? startRect.width / zoom
              : parseFloat(getComputedStyle(boxEl).width) || boxes![0].widthPx || 189
            const startH = isChart
              ? startRect.height / zoom
              : parseFloat(getComputedStyle(boxEl).height) || boxes![0].heightPx || 113
            const startX = event.clientX
            const startY = event.clientY

            const lockH = !isChart && isStraightLineKind(boxes![0].prst)
            const minW = isChart ? 120 : 24
            const minH = isChart ? 80 : 8

            const maxW = isChart ? CHART_MAX_WIDTH_PX : Infinity
            const sizeAt = (e: MouseEvent) => ({
              w: Math.min(maxW, Math.max(minW, startW + (e.clientX - startX) / zoom)),
              h: lockH ? startH : Math.max(minH, startH + (e.clientY - startY) / zoom),
            })
            const onMove = (e: MouseEvent) => {
              const { w, h } = sizeAt(e)
              boxEl.style.width = `${w}px`
              boxEl.style.height = `${h}px`
            }
            const onUp = (e: MouseEvent) => {
              window.removeEventListener('mousemove', onMove)
              window.removeEventListener('mouseup', onUp)
              const { w, h } = sizeAt(e)
              const node = view.state.doc.nodeAt(boxPos)
              if (!node) return
              if (isChart) {
                const display = node.attrs.chartDisplay as ChartDisplay | null
                if (!display) return
                view.dispatch(
                  view.state.tr.setNodeMarkup(boxPos, undefined, {
                    ...node.attrs,
                    chartDisplay: {
                      ...display,
                      widthPx: Math.round(w),

                      heightPx: Math.round(h) + chartTitleRowPx(display),
                    },
                  }),
                )
                return
              }
              const box = (node.attrs.textboxes as TextboxDisplay[] | null)?.[0]
              if (!box) return

              const next = lockH
                ? { ...box, widthPx: Math.round(w) }
                : {
                    ...box,
                    widthPx: Math.round(w),
                    heightPx: Math.round(h),
                    minHeightPx: Math.round(h),
                  }
              view.dispatch(
                view.state.tr.setNodeMarkup(boxPos, undefined, {
                  ...node.attrs,
                  textboxes: [next],
                }),
              )
            }
            window.addEventListener('mousemove', onMove)
            window.addEventListener('mouseup', onUp)
            return true
          }
          const handle = target.closest('.img-resize-handle') as HTMLElement | null
          const direction = handle?.dataset.resizeHandle as ImageResizeHandle | undefined
          if (!handle || !direction || !IMAGE_RESIZE_HANDLES.includes(direction)) return false
          const wrapper = handle.closest('.doc-protected') as HTMLElement | null
          const imageBox = handle.closest('.doc-img-wrap') as HTMLElement | null
          const img = wrapper?.querySelector('img.doc-protected-img') as HTMLImageElement | null
          if (!wrapper || !imageBox || !img) return false
          event.preventDefault()
          event.stopPropagation()

          let pos = -1
          view.state.doc.descendants((node, p) => {
            if (pos !== -1) return false
            if (node.type.name === 'docProtected' && view.nodeDOM(p) === wrapper) pos = p
            return pos === -1
          })
          if (pos === -1) return false

          view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))
          view.focus()

          const zoomEl = document.querySelector('.doc-zoom') as HTMLElement | null
          const zoom = zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1

          const selectedNode = view.state.doc.nodeAt(pos)
          const modelW = Number(selectedNode?.attrs.imageWidthPx)
          const modelH = Number(selectedNode?.attrs.imageHeightPx)
          const startW = modelW > 0 ? modelW : imageBox.offsetWidth || img.offsetWidth
          const startH = modelH > 0 ? modelH : imageBox.offsetHeight || img.offsetHeight
          if (!(startW > 0) || !(startH > 0)) return false
          const priorBoxStyle = imageBox.getAttribute('style')
          const priorImgStyle = img.getAttribute('style')
          const cropped = imageBox.classList.contains('doc-img-crop')
          const startImgW = parseFloat(img.style.width) || img.offsetWidth || startW
          const startImgH = parseFloat(img.style.height) || img.offsetHeight || startH
          const startImgLeft = parseFloat(img.style.left) || 0
          const startImgTop = parseFloat(img.style.top) || 0
          const pxLeft = /^-?\d+(?:\.\d+)?px$/.test(imageBox.style.left)
            ? parseFloat(imageBox.style.left)
            : null
          const pxTop = /^-?\d+(?:\.\d+)?px$/.test(imageBox.style.top)
            ? parseFloat(imageBox.style.top)
            : null
          const shiftsInFlow = imageBox.style.position !== 'absolute'
          const startX = event.clientX
          const startY = event.clientY
          const west = direction.includes('w')
          const east = direction.includes('e')
          const north = direction.includes('n')
          const south = direction.includes('s')

          const geometryAt = (e: MouseEvent) => {
            const dx = (e.clientX - startX) / zoom
            const dy = (e.clientY - startY) / zoom
            let w = startW
            let h = startH
            if ((west || east) && (north || south)) {

              const sx = west ? -1 : 1
              const sy = north ? -1 : 1
              const delta =
                (dx * sx * startW + dy * sy * startH) /
                Math.max(1, startW * startW + startH * startH)
              const minScale = Math.max(24 / startW, 24 / startH)
              const scale = Math.max(minScale, 1 + delta)
              w = startW * scale
              h = startH * scale
            } else if (west || east) {
              w = Math.max(24, startW + (west ? -dx : dx))
            } else if (north || south) {
              h = Math.max(24, startH + (north ? -dy : dy))
            }
            return {
              w,
              h,
              shiftX: west ? startW - w : 0,
              shiftY: north ? startH - h : 0,
            }
          }

          const restorePreview = () => {
            if (priorBoxStyle === null) imageBox.removeAttribute('style')
            else imageBox.setAttribute('style', priorBoxStyle)
            if (priorImgStyle === null) img.removeAttribute('style')
            else img.setAttribute('style', priorImgStyle)
          }
          const onMove = (e: MouseEvent) => {
            const { w, h, shiftX, shiftY } = geometryAt(e)
            imageBox.style.width = `${w}px`
            imageBox.style.height = `${h}px`
            if (pxLeft !== null) imageBox.style.left = `${pxLeft + shiftX}px`
            else if (west && shiftsInFlow) imageBox.style.left = `${shiftX}px`
            if (pxTop !== null) imageBox.style.top = `${pxTop + shiftY}px`
            else if (north && shiftsInFlow) imageBox.style.top = `${shiftY}px`
            if (cropped) {
              const sx = w / startW
              const sy = h / startH
              img.style.left = `${startImgLeft * sx}px`
              img.style.top = `${startImgTop * sy}px`
              img.style.width = `${startImgW * sx}px`
              img.style.height = `${startImgH * sy}px`
            } else {
              img.style.width = `${w}px`
              img.style.height = `${h}px`
            }
          }
          const onUp = (e: MouseEvent) => {
            window.removeEventListener('mousemove', onMove)
            window.removeEventListener('mouseup', onUp)

            if (Math.abs(e.clientX - startX) < 2 && Math.abs(e.clientY - startY) < 2) {
              restorePreview()
              return
            }
            const node = view.state.doc.nodeAt(pos)
            if (!node) {
              restorePreview()
              return
            }
            const geometry = geometryAt(e)
            const w = Math.round(geometry.w)
            const h = Math.round(geometry.h)
            const attrs: Record<string, unknown> = {
              ...node.attrs,
              imageWidthPx: w,
              imageHeightPx: h,
            }
            if (west && node.attrs.imageOffsetXEmu != null) {
              attrs.imageOffsetXEmu =
                Number(node.attrs.imageOffsetXEmu) + Math.round((startW - w) * EMU_PER_PX)
            }
            if (north && node.attrs.imageOffsetYEmu != null) {
              attrs.imageOffsetYEmu =
                Number(node.attrs.imageOffsetYEmu) + Math.round((startH - h) * EMU_PER_PX)
            }
            view.dispatch(view.state.tr.setNodeMarkup(pos, undefined, attrs))
          }
          window.addEventListener('mousemove', onMove)
          window.addEventListener('mouseup', onUp)
          return true
        },
      },
    },
  })
}

function shapeRotatePlugin(): Plugin {
  return new Plugin({
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => {
          if (event.button !== 0) return false
          const target = event.target as HTMLElement
          if (!target.classList?.contains('box-rotate-handle')) return false

          // it cannot fall through to the move/resize handlers
          if (!view.editable) return true
          const wrapper = target.closest('.doc-protected') as HTMLElement | null

          const turnEl = (wrapper?.querySelector('.box-rotator') ??
            wrapper?.querySelector('.doc-textbox')) as HTMLElement | null
          const boxEl = wrapper?.querySelector('.doc-textbox') as HTMLElement | null
          if (!wrapper || !boxEl || !turnEl) return false

          let pos = -1
          view.state.doc.descendants((node, p) => {
            if (pos !== -1) return false
            if (node.type.name === 'docProtected' && view.nodeDOM(p) === wrapper) pos = p
            return pos === -1
          })
          if (pos === -1) return false
          const node = view.state.doc.nodeAt(pos)
          const boxes = node?.attrs.textboxes as TextboxDisplay[] | null
          if (!Array.isArray(boxes) || boxes.length !== 1) return false
          event.preventDefault()
          view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))

          const rect = boxEl.getBoundingClientRect()
          const centreX = rect.left + rect.width / 2
          const centreY = rect.top + rect.height / 2
          const startRot = Number(boxes[0].rotDeg ?? 0)
          const pointerAngle = (e: MouseEvent): number =>
            (Math.atan2(e.clientY - centreY, e.clientX - centreX) * 180) / Math.PI
          const startAngle = pointerAngle(event)
          const angleAt = (e: MouseEvent): number => {
            const raw = Math.round(startRot + pointerAngle(e) - startAngle)
            const deg = ((raw % 360) + 360) % 360

            return e.shiftKey ? (Math.round(deg / 15) * 15) % 360 : deg
          }
          const baseTransform = turnEl.style.transform
          let deg = startRot
          const onMove = (e: MouseEvent) => {
            deg = angleAt(e)
            turnEl.style.transform = `rotate(${deg}deg)`
          }
          const onUp = (e: MouseEvent) => {
            window.removeEventListener('mousemove', onMove)
            window.removeEventListener('mouseup', onUp)
            deg = angleAt(e)

            turnEl.style.transform = baseTransform
            if (deg === startRot) return
            const currentNode = view.state.doc.nodeAt(pos)
            const currentBoxes = currentNode?.attrs.textboxes as TextboxDisplay[] | null
            if (!currentNode || !Array.isArray(currentBoxes) || currentBoxes.length !== 1) return
            const [box, ...rest] = currentBoxes

            const turned = deg === 0 ? { ...box, rotDeg: undefined } : { ...box, rotDeg: deg }
            const tr = view.state.tr.setNodeMarkup(pos, undefined, {
              ...currentNode.attrs,
              textboxes: [turned, ...rest],
            })

            view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
          }
          window.addEventListener('mousemove', onMove)
          window.addEventListener('mouseup', onUp)
          return true
        },
      },
    },
  })
}

const EMU_PER_PX = 9525

function pointOnTextGlyph(x: number, y: number): boolean {
  const range = document.caretRangeFromPoint(x, y)
  const tn = range?.startContainer

  if (!range || !(tn instanceof Text)) return false
  const probe = document.createRange()
  probe.setStart(tn, Math.max(0, range.startOffset - 1))
  probe.setEnd(tn, Math.min(tn.length, range.startOffset + 1))
  for (const r of probe.getClientRects()) {
    if (x >= r.left && x <= r.right && y >= r.top && y <= r.bottom) return true
  }
  return false
}

/**
 * Word parity: a press on empty text area falls through to the floating
 * picture painted below. Behind-text images are covered by the text layer's
 * hit box, so plain DOM hit-testing can never reach them; glyphs still win
 * (clicking on a character places the caret, like Word).
 */
export function findFloatImageAt(x: number, y: number): HTMLElement | null {
  if (pointOnTextGlyph(x, y)) return null
  for (const el of document.elementsFromPoint(x, y)) {
    if (!(el instanceof HTMLElement)) continue
    const wrap = el.classList.contains('doc-img-wrap')
      ? el
      : (el.closest('.doc-img-wrap') as HTMLElement | null)
    if (wrap && wrap.closest('.doc-img-float')) return wrap
  }
  return null
}

export function findBehindBoxAt(x: number, y: number): HTMLElement | null {
  if (pointOnTextGlyph(x, y)) return null
  for (const el of document.elementsFromPoint(x, y)) {
    if (!(el instanceof HTMLElement)) continue
    const box = el.closest('.doc-textbox') as HTMLElement | null
    if (
      box &&
      box.closest('.doc-protected-floating') &&
      parseInt(getComputedStyle(box).zIndex, 10) < 0
    ) {
      return box
    }
  }
  return null
}

export interface ImageParagraphAnchor {
  pos: number
  node: PmNode
  dom: HTMLElement

  rect: DOMRect
}

const IMAGE_ANCHOR_NODE_TYPES = new Set(['docParagraph', 'docHeading', 'docListItem'])

function imageParagraphAnchors(
  view: EditorView,
  imagePos: number,
  imageDom: HTMLElement,
): ImageParagraphAnchor[] {
  const anchors: ImageParagraphAnchor[] = []
  const priorDisplay = imageDom.style.display
  imageDom.style.display = 'none'
  try {
    view.state.doc.forEach((node, pos) => {
      if (pos === imagePos || !IMAGE_ANCHOR_NODE_TYPES.has(node.type.name)) return
      const dom = view.nodeDOM(pos)
      if (!(dom instanceof HTMLElement)) return
      anchors.push({ pos, node, dom, rect: dom.getBoundingClientRect() })
    })
  } finally {
    imageDom.style.display = priorDisplay
  }
  return anchors
}

export interface ImageDropPage {
  paperTop: number
  bodyTop: number
  bodyBottom: number
  paperBottom: number
}

export function imageDropPages(pm: HTMLElement, zoom: number): ImageDropPage[] {
  const pages: ImageDropPage[] = []

  const paper = pm.closest<HTMLElement>('.doc-page')
  const paperRect = paper?.getBoundingClientRect()
  const pad = paper ? getComputedStyle(paper) : null
  const padPx = (v: string | undefined) => (parseFloat(v ?? '') || 0) * zoom
  let paperTop = paperRect?.top ?? -Infinity
  let bodyTop = paperRect ? paperRect.top + padPx(pad?.paddingTop) : -Infinity
  for (const gap of Array.from(pm.querySelectorAll<HTMLElement>('.page-gap'))) {

    if (insideFloatTable(gap)) continue
    const r = gap.getBoundingClientRect()
    if (!(r.height > 0)) continue
    const px = (v: string | undefined) => (parseFloat(v ?? '') || 0) * zoom

    const bodyH = px(gap.dataset.bodyHeight)
    const bodyBottom =
      Number.isFinite(bodyTop) && bodyH > 0 ? bodyTop + bodyH : r.top + px(gap.dataset.bodyPad)
    const nextPaperTop = r.bottom - px(gap.style.getPropertyValue('--gap-mt'))
    pages.push({
      paperTop,
      bodyTop,
      bodyBottom,

      paperBottom: Math.max(bodyBottom, nextPaperTop - GAP_BAND * zoom),
    })
    bodyTop = r.bottom
    paperTop = nextPaperTop
  }

  const prev = pages.at(-1)
  if (paperRect) {
    pages.push({
      paperTop,
      bodyTop,
      bodyBottom: paperRect.bottom - padPx(pad?.paddingBottom),
      paperBottom: paperRect.bottom,
    })
  } else {
    const known = prev && Number.isFinite(prev.bodyTop)
    pages.push({
      paperTop,
      bodyTop,
      bodyBottom: known ? bodyTop + (prev.bodyBottom - prev.bodyTop) : Infinity,
      paperBottom: known ? bodyTop + (prev.paperBottom - prev.bodyTop) : Infinity,
    })
  }
  return pages
}

export function placeImageDrop(
  anchors: ImageParagraphAnchor[],
  left: number,
  top: number,
  heightPx: number,
  pages: ImageDropPage[],
  zoom: number,
): { anchor: ImageParagraphAnchor | null; top: number } {

  let page: ImageDropPage | undefined
  for (const p of pages) if (!page || top >= p.paperTop) page = p
  if (page && top > page.paperBottom) page = pages[pages.indexOf(page) + 1] ?? page
  if (!page || !(heightPx > 0)) return { anchor: pickImageParagraphAnchor(anchors, left, top), top }
  const room = page.paperBottom - page.paperTop
  if (Number.isFinite(room) && heightPx <= room) {
    top = Math.min(Math.max(top, page.paperTop), page.paperBottom - heightPx)
  }
  const onPage = anchors.filter(
    (a) => a.rect.top >= page.bodyTop - 1 && a.rect.top <= page.bodyBottom,
  )
  if (onPage.length === 0) return { anchor: pickImageParagraphAnchor(anchors, left, top), top }
  let anchor = pickImageParagraphAnchor(onPage, left, top)

  const line = 24 * zoom
  const fits = (a: ImageParagraphAnchor) =>
    a.rect.top + heightPx <= page.bodyBottom - line * (keepsWithNext(a) ? 2 : 1)
  if (anchor && !fits(anchor)) {
    let best: ImageParagraphAnchor | null = null
    for (const a of onPage) {
      if (!fits(a)) continue
      if (!best || a.rect.top > best.rect.top) best = a
    }
    if (best) anchor = best
  }
  return { anchor, top }
}

const keepsWithNext = (a: ImageParagraphAnchor): boolean =>
  a.node.type.name === 'docHeading' || a.node.attrs.keepNext === true

function pickImageParagraphAnchor(
  anchors: ImageParagraphAnchor[],
  x: number,
  y: number,
): ImageParagraphAnchor | null {
  const above = anchors.filter((anchor) => anchor.rect.top <= y)
  let best: ImageParagraphAnchor | null = null
  let bestScore = Infinity
  for (const anchor of above.length > 0 ? above : anchors) {
    const rect = anchor.rect
    const dy = y < rect.top ? rect.top - y : y > rect.bottom ? y - rect.bottom : 0
    const dx = x < rect.left ? rect.left - x : x > rect.right ? x - rect.right : 0

    const score = dy * 10000 + dx

    if (score < bestScore || (score === bestScore && rect.top > (best?.rect.top ?? -Infinity))) {
      best = anchor
      bestScore = score
    }
  }
  return best
}

function settleDroppedImage(
  view: EditorView,
  pos: number,
  dropLeft: number,
  dropTop: number,
  zoom: number,
): void {
  const node = view.state.doc.nodeAt(pos)
  const dom = view.nodeDOM(pos)
  if (!node || !(dom instanceof HTMLElement)) return
  const run = node.type.name === 'docInlineImage'
  if (!run && node.attrs.blockType !== 'image') return
  const box = run
    ? dom instanceof HTMLImageElement
      ? dom
      : dom.querySelector('img')
    : dom.querySelector('.doc-img-wrap')
  const rect = box?.getBoundingClientRect()

  if (!rect || !(rect.width > 0) || !(rect.height > 0)) return
  const dx = (dropLeft - rect.left) / zoom
  const dy = (dropTop - rect.top) / zoom
  if (Math.abs(dx) < 1 && Math.abs(dy) < 1) return
  const [xKey, yKey] = run ? ['offsetXEmu', 'offsetYEmu'] : ['imageOffsetXEmu', 'imageOffsetYEmu']
  let y = Number(node.attrs[yKey] ?? 0) + Math.round(dy * EMU_PER_PX)

  if (run && node.attrs.wrap === 'topBottom') y = Math.max(0, y)
  const tr = view.state.tr.setNodeMarkup(pos, undefined, {
    ...node.attrs,
    [xKey]: Number(node.attrs[xKey] ?? 0) + Math.round(dx * EMU_PER_PX),
    [yKey]: y,
  })
  view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
}

function floatingObjectDragPlugin(): Plugin {
  return new Plugin({
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => {
          if (event.button !== 0) return false
          const target = event.target as HTMLElement | null
          if (!target) return false

          const handle = target.closest('.doc-move-handle') as HTMLElement | null
          let body = handle ? null : (target.closest('.doc-textbox') as HTMLElement | null)
          let imgBody: HTMLElement | null = null
          if (
            !handle &&
            !body &&
            !target.closest('.img-resize-handle') &&
            !document.body.classList.contains('docs-crop-active')
          ) {
            imgBody = target.closest('.doc-img-wrap') as HTMLElement | null

            // hits no glyph falls through to the picture painted below
            if (!imgBody) imgBody = findFloatImageAt(event.clientX, event.clientY)
            if (!imgBody) body = findBehindBoxAt(event.clientX, event.clientY)
          }
          if (!handle && !body && !imgBody) return false
          const wrapper = (handle ?? body ?? imgBody)!.closest(
            '.doc-protected',
          ) as HTMLElement | null
          if (!wrapper) return false

          let pos = -1
          view.state.doc.descendants((node, p) => {
            if (pos !== -1) return false
            if (node.type.name === 'docProtected' && view.nodeDOM(p) === wrapper) pos = p
            return pos === -1
          })
          if (pos === -1) return false
          const node = view.state.doc.nodeAt(pos)
          if (!node) return false
          const isImage = node.attrs.blockType === 'image'
          const isTextbox = Array.isArray(node.attrs.textboxes) && node.attrs.textboxes.length > 0
          if (!isImage && !isTextbox) return false

          const boxes = (node.attrs.textboxes as TextboxDisplay[] | null) ?? []
          const pressedBox = body
            ? boxes[Array.from(wrapper.querySelectorAll('.doc-textbox')).indexOf(body)]
            : undefined

          const isPictureBox = !!pressedBox?.picture
          const isShapeBody = isTextbox && (!!boxes[0]?.prst || isPictureBox)
          if (!handle && !isShapeBody && !(imgBody && isImage)) return false

          event.preventDefault()
          event.stopPropagation()
          view.dispatch(selectBoxAt(view.state.tr, pos, Math.max(0, boxes.indexOf(pressedBox!))))

          view.focus()

          if (isPictureBox && boxes.length > 1) return true

          const zoomEl = document.querySelector('.doc-zoom') as HTMLElement | null
          const zoom = zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
          const startX = event.clientX
          const startY = event.clientY

          const innerWrap = wrapper.querySelector('.doc-img-wrap') as HTMLElement | null
          const startVisualRect = (innerWrap ?? wrapper).getBoundingClientRect()
          const wrapperStartRect = wrapper.getBoundingClientRect()
          const anchorLocked = !!node.attrs.imageAnchorLocked

          let paragraphAnchors: ImageParagraphAnchor[] | null = null
          let dropPages: ImageDropPage[] = []
          const dropAnchors = (): ImageParagraphAnchor[] => {
            if (paragraphAnchors) return paragraphAnchors

            if (isImage && !anchorLocked) dropPages = imageDropPages(view.dom, zoom)
            return (paragraphAnchors =
              isImage && !anchorLocked ? imageParagraphAnchors(view, pos, wrapper) : [])
          }

          const placeAt = (left: number, top: number) =>
            placeImageDrop(dropAnchors(), left, top, startVisualRect.height, dropPages, zoom)
          let paragraphAnchor: ImageParagraphAnchor | null = null
          const wrapMode = (node.attrs.imageWrap as string | null) ?? null
          const isSideFloat = !!wrapMode && /^(?:square|tight|through)-/.test(wrapMode)
          const imgW = innerWrap?.offsetWidth || Number(node.attrs.imageWidthPx ?? 0) || 0

          let colW = wrapper.clientWidth
          if (isSideFloat && wrapper.parentElement) {
            const pcs = getComputedStyle(wrapper.parentElement)
            colW =
              wrapper.parentElement.clientWidth -
              (parseFloat(pcs.paddingLeft) || 0) -
              (parseFloat(pcs.paddingRight) || 0)
          }
          const attrX = node.attrs.imageOffsetXEmu
          const attrY = node.attrs.imageOffsetYEmu
          let startPxX: number
          if (attrX != null) {
            startPxX = Number(attrX) / EMU_PER_PX
          } else if (!wrapMode && innerWrap) {

            const wr = wrapper.getBoundingClientRect()
            const ir = innerWrap.getBoundingClientRect()
            startPxX = (ir.left - wr.left) / zoom
          } else {
            const posH = node.attrs.imagePosH as string | null
            const slot = wrapMode?.endsWith('-right')
              ? 'right'
              : wrapMode === 'topBottom' || posH === 'center'
                ? 'center'
                : posH === 'right'
                  ? 'right'
                  : 'left'
            startPxX =
              slot === 'center'
                ? Math.max(0, (colW - imgW) / 2)
                : slot === 'right'
                  ? Math.max(0, colW - imgW)
                  : 0
          }
          const startPxY = attrY != null ? Number(attrY) / EMU_PER_PX : 0

          const visual = (
            isTextbox
              ? (wrapper.querySelector('.box-rotator') ?? wrapper.querySelector('.doc-textbox'))
              : wrapper.querySelector('.doc-img-crop, .doc-protected-img')
          ) as HTMLElement | null

          const baseTransform = visual?.style.transform ?? ''
          const anchorMarker = isImage
            ? (wrapper.querySelector('.doc-image-anchor-marker') as HTMLElement | null)
            : null
          const anchorMarkerTransform = anchorMarker?.style.transform ?? ''
          const anchorMarkerLeft = anchorMarker?.style.left ?? ''

          let dragging = false
          const onMove = (e: MouseEvent) => {
            const dx = (e.clientX - startX) / zoom
            const dy = (e.clientY - startY) / zoom
            if (!dragging && Math.abs(dx) < 3 && Math.abs(dy) < 3) return

            if (!dragging) dropAnchors()
            dragging = true
            if (visual) {
              visual.style.transform =
                `translate(${dx}px, ${dy}px)` + (baseTransform ? ` ${baseTransform}` : '')
            }
            if (isImage) {
              const clientDx = e.clientX - startX
              const clientDy = e.clientY - startY
              paragraphAnchor = placeAt(
                startVisualRect.left + clientDx,
                startVisualRect.top + clientDy,
              ).anchor
              if (anchorMarker && paragraphAnchor) {
                const markerY = (paragraphAnchor.rect.top - wrapperStartRect.top) / zoom
                const markerX = (paragraphAnchor.rect.left - wrapperStartRect.left) / zoom - 32
                anchorMarker.style.transform = `translateY(${markerY.toFixed(1)}px)`
                anchorMarker.style.left = `${markerX.toFixed(1)}px`
                anchorMarker.dataset.anchorTargetPos = String(paragraphAnchor.pos)
              }
            }
          }

          const onUp = (e: MouseEvent) => {
            window.removeEventListener('mousemove', onMove)
            window.removeEventListener('mouseup', onUp)
            if (visual) visual.style.transform = baseTransform
            if (anchorMarker) {
              anchorMarker.style.transform = anchorMarkerTransform
              anchorMarker.style.left = anchorMarkerLeft
              delete anchorMarker.dataset.anchorTargetPos
            }

            const dx = (e.clientX - startX) / zoom
            const dy = (e.clientY - startY) / zoom

            if (!dragging) return

            const newX = Math.round((startPxX + dx) * EMU_PER_PX)

            const dropLeft = startVisualRect.left + (e.clientX - startX)
            let dropTop = startVisualRect.top + (e.clientY - startY)
            let restDy = dy
            if (isImage) {
              const placed = placeAt(dropLeft, dropTop)
              paragraphAnchor = placed.anchor
              restDy += (placed.top - dropTop) / zoom
              dropTop = placed.top
            }
            const newY = Math.round(
              (paragraphAnchor ? (dropTop - paragraphAnchor.rect.top) / zoom : startPxY + restDy) *
                EMU_PER_PX,
            )

            const currentNode = view.state.doc.nodeAt(pos)
            if (!currentNode) return
            if (isTextbox) {
              view.dispatch(
                view.state.tr.setNodeMarkup(pos, undefined, {
                  ...currentNode.attrs,
                  imageWrap:
                    currentNode.attrs.imageWrap && currentNode.attrs.imageWrap !== SHAPE_INLINE_WRAP
                      ? currentNode.attrs.imageWrap
                      : 'square-left',
                  imageOffsetXEmu: newX,
                  imageOffsetYEmu: newY,
                  imagePosH: null,
                  imagePosV: null,
                }),
              )
            } else {

              const prev = (currentNode.attrs.imageWrap as string | null) ?? null
              const kindMatch = prev ? /^(square|tight|through)-(?:left|right)$/.exec(prev) : null
              let nextWrap = prev ?? 'square-left'
              if (!prev || kindMatch) {
                const kind = kindMatch?.[1] ?? 'square'
                const centerX = startPxX + dx + imgW / 2
                nextWrap = `${kind}-${colW > 0 && centerX > colW / 2 ? 'right' : 'left'}`
              }
              const attrs = {
                ...currentNode.attrs,
                imageWrap: nextWrap,
                imageOffsetXEmu: newX,
                imageOffsetYEmu: newY,
                imagePosH: null,
                imagePosV: null,
              }
              if (
                paragraphAnchor &&
                !currentNode.attrs.imageAnchorLocked &&
                !currentNode.attrs.blockRevision
              ) {

                const movedNode = currentNode.type.create(
                  attrs,
                  currentNode.content,
                  currentNode.marks,
                )
                const tr = view.state.tr.delete(pos, pos + currentNode.nodeSize)
                const insertPos = tr.mapping.map(paragraphAnchor.pos)
                tr.insert(insertPos, movedNode)
                tr.setSelection(NodeSelection.create(tr.doc, insertPos))
                view.dispatch(tr)
                settleDroppedImage(view, insertPos, dropLeft, dropTop, zoom)
              } else {
                view.dispatch(view.state.tr.setNodeMarkup(pos, undefined, attrs))
                settleDroppedImage(view, pos, dropLeft, dropTop, zoom)
              }
            }
          }

          window.addEventListener('mousemove', onMove)
          window.addEventListener('mouseup', onUp)
          return true
        },
      },
    },
  })
}

export type DomSpec = [string, Record<string, string>, ...unknown[]]

export const TextboxParagraph = Node.create({
  name: 'docParagraph',
  group: 'block',
  content: 'inline*',
  addAttributes() {
    return {
      styleId: { default: null as string | null },
      align: { default: null as string | null },
      lineSpacing: { default: null as number | null },
      lineRule: { default: null as string | null },
      lineRawTwips: { default: null as number | null },
      snapToGrid: { default: null as boolean | null },
      indentLeft: { default: null as number | null },
      indentRight: { default: null as number | null },
      indentFirstLine: { default: null as number | null },
      spaceBefore: { default: null as number | null },
      spaceAfter: { default: null as number | null },
      spaceBeforeAuto: { default: null as boolean | null },
      spaceAfterAuto: { default: null as boolean | null },
      shadingFill: { default: null as string | null },
      shadingDisplay: { default: null as string | null },
      shadingClear: { default: null as boolean | null },
      borders: { default: null as string | null },
      listMarker: { default: null as TextboxListMarker | null },
    }
  },
  parseHTML() {
    return [{ tag: 'div.doc-textbox-para' }, { tag: 'p' }]
  },
  renderHTML({ node }) {

    const lineRule = (node.attrs.lineRule as 'auto' | 'atLeast' | 'exact' | null) ?? undefined
    const lineRawTwips =
      node.attrs.lineRawTwips != null ? Number(node.attrs.lineRawTwips) : undefined
    const lineSpacing = node.attrs.lineSpacing ? Number(node.attrs.lineSpacing) : undefined
    const marker = node.attrs.listMarker as TextboxListMarker | null
    const classes = ['doc-textbox-para']

    if (node.content.size === 0 && !marker) classes.push('doc-textbox-para-empty')
    if ((lineRule === 'exact' && lineRawTwips) || lineRule === 'atLeast')
      classes.push('doc-lh-fixed')
    if (node.attrs.snapToGrid === false) classes.push('doc-nosnap')
    const attrs: Record<string, string> = { class: classes.join(' ') }
    if (node.attrs.styleId) attrs['data-style'] = String(node.attrs.styleId)
    const fontStyles: string[] = []
    const para = layoutParaOf(node)
    if (node.textContent && !isSpaceOnlyParagraph(para)) {
      const box = textParaLineBox(para, { fontBox: true, leadGapZero: true, struts: false })
      fontStyles.push(...box.styles)
      for (const extra of box.classes) attrs.class += ` ${extra}`
    } else if (node.textContent) {

      fontStyles.push('--doc-line-factor:var(--doc-line-factor-latin,1.2)')
    }
    const mult = cssAutoLineMult(lineRule, lineRawTwips, lineSpacing)
    const leadTop = cssLeadTop(lineRule, lineRawTwips, lineSpacing)
    if (marker)
      attrs['data-marker'] = marker.symbol ? substituteMarker(marker.text).text : marker.text
    if (marker?.picBulletSrc) attrs['data-marker-pic'] = ''

    const indentLeft = (node.attrs.indentLeft as number | null) ?? marker?.indentLeft ?? null
    const indentRight = (node.attrs.indentRight as number | null) ?? marker?.indentRight ?? null
    const ownFirstLine = node.attrs.indentFirstLine as number | null
    const firstLine = Number(ownFirstLine ?? marker?.firstLine ?? -(marker?.hanging ?? 0))
    const hanging = marker && firstLine < 0 ? -firstLine : 0

    const markerTab = marker && !hanging && firstLine <= 0 ? ';--li-tab:36pt' : ''
    const shdBg = (node.attrs.shadingDisplay ?? node.attrs.shadingFill) as string | null
    const styles = [
      node.attrs.align ? textAlignDecl(String(node.attrs.align)) : '',
      ...fontStyles,
      cssLineHeight(lineRule, lineRawTwips, lineSpacing)
        ? `line-height:${cssLineHeight(lineRule, lineRawTwips, lineSpacing)}`
        : '',
      cssExactLineCap(lineRule, lineRawTwips)
        ? `--doc-lh-cap:${cssExactLineCap(lineRule, lineRawTwips)}`
        : lineRule === 'atLeast'
          ? '--doc-lh-cap:initial'
          : '',

      mult ? `--doc-line-mult:${mult}` : '',
      leadTop ? `--doc-lead-top:${leadTop}` : '',
      node.attrs.snapToGrid === false ? '--doc-grid-pitch:0.0001px' : '',

      ...effectivePPrCss(
        { indentLeftTwips: indentLeft, indentRightTwips: indentRight },
        { snap: false },
      ),

      marker
        ? `--li-hang:${hanging / 20}pt;text-indent:${firstLine > 0 ? firstLine / 20 : 0}pt${markerTab}`
        : ownFirstLine != null
          ? `text-indent:${Number(ownFirstLine) / 20}pt`
          : '',
      marker?.szHalfPoints ? `--li-marker-size:${marker.szHalfPoints / 2}pt` : '',
      marker?.picBulletSrc ? `--li-marker-pic:url("${marker.picBulletSrc}")` : '',
      ...(marker?.symbol ? substituteMarker(marker.text).styles : []),
      marker?.oversized ? MARKER_NATURAL_LINE_HEIGHT : '',
      ...effectivePPrCss(
        {
          spaceBeforeTwips: node.attrs.spaceBefore as number | null,
          spaceAfterTwips: node.attrs.spaceAfter as number | null,
          spaceBeforeAuto: node.attrs.spaceBeforeAuto as boolean | null,
          spaceAfterAuto: node.attrs.spaceAfterAuto as boolean | null,
        },
        { snap: false },
      ),
      shdBg
        ? `background-color:#${shdBg};${dkBackground(`#${shdBg}`)}`
        : node.attrs.shadingClear
          ? 'background-color:transparent'
          : '',
    ]
      .filter(Boolean)
      .join(';')
    if (styles) attrs.style = styles
    {
      const ink = fillInk(shdBg)
      if (ink) attrs['data-ink'] = ink
    }
    return ['div', attrs, 0]
  },
})

export function textboxOrderedMarkerTexts(
  markers: ReadonlyArray<TextboxListMarker | null | undefined>,
): Array<string | null> {
  const counters = new Map<string, number>()
  return markers.map((marker) => {
    if (!marker || marker.kind !== 'ordered' || marker.numId == null) return null
    const ilvl = marker.ilvl ?? 0
    for (const k of Array.from(counters.keys())) {
      if (k.startsWith(`${marker.numId}:`) && Number(k.split(':')[1]) > ilvl) counters.delete(k)
    }
    const key = `${marker.numId}:${ilvl}`
    const next = (counters.get(key) ?? 0) + 1
    counters.set(key, next)
    return `${next}.`
  })
}

export const TextboxListRenumber = Extension.create({
  name: 'textboxListRenumber',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey('textboxListRenumber'),
        appendTransaction: (transactions, _oldState, newState) => {
          const ours = transactions.some((tr) => tr.getMeta('textboxListRenumber'))
          const structural = transactions.some((tr) => tr.docChanged)
          if (!structural || ours) return null
          const markers: Array<TextboxListMarker | null> = []
          const positions: number[] = []
          newState.doc.forEach((node, pos) => {
            markers.push(node.attrs.listMarker as TextboxListMarker | null)
            positions.push(pos)
          })
          const fixes: Array<{ pos: number; text: string }> = []
          textboxOrderedMarkerTexts(markers).forEach((text, i) => {
            if (text !== null && markers[i]?.text !== text) fixes.push({ pos: positions[i], text })
          })
          if (fixes.length === 0) return null
          const tr = newState.tr
          tr.setMeta('textboxListRenumber', true)
          for (const fix of fixes) {
            const node = newState.doc.nodeAt(fix.pos)
            if (!node) continue
            tr.setNodeMarkup(fix.pos, undefined, {
              ...node.attrs,
              listMarker: { ...(node.attrs.listMarker as TextboxListMarker), text: fix.text },
            })
          }
          return tr
        },
      }),
    ]
  },
})

export const textboxSubExtensions = [
  Node.create({ name: 'doc', topNode: true, content: 'block+' }),
  DocText,
  DocHardBreak,
  TextboxParagraph,
  TabStopExtension,
  InactiveSelectionExtension,

  DocInlineImage,
  BoldMark,
  ItalicMark,
  UnderlineMark,
  StrikeMark,
  LinkMark,

  RefFieldMark,
  InstrFieldMark,
  SymMark,
  CtrlCheckboxMark,
  CheckboxToggleExtension,
  DoubleClickWordExtension,
  TextStyleMark,
  FormatOffClearExtension,
  CommentMark,

  InsMark,
  DelMark,
  TextboxListRenumber,
  UndoRedo,
]

export interface SearchHighlight {
  ranges: Array<{ from: number; to: number }>
  activeIndex: number
}

const AUTOLINK_URL = /(?:https?:\/\/|www\.)[^\s\ufffc]+$/i
const AUTOLINK_TRAILING = /[.,;:!?)\]}'"\u00bb\u203a]+$/

export const AutoLinkOnDelimiter = Extension.create({
  name: 'autoLinkOnDelimiter',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey('autoLinkOnDelimiter'),
        props: {
          handleKeyDown(view, event) {
            if (event.key !== ' ' && event.key !== 'Enter') return false
            if (event.altKey || event.ctrlKey || event.metaKey) return false
            const { state } = view
            const { $from, empty } = state.selection
            if (!empty || !view.editable || !$from.parent.isTextblock) return false
            const linkType = state.schema.marks.link
            if (!linkType) return false
            const before = $from.parent.textBetween(0, $from.parentOffset, undefined, '\ufffc')
            const match = AUTOLINK_URL.exec(before)
            if (!match) return false
            let url = match[0]
            const trailing = AUTOLINK_TRAILING.exec(url)
            if (trailing) url = url.slice(0, -trailing[0].length)
            if (url.length < 5) return false
            const start = $from.pos - ($from.parentOffset - match.index)
            const end = start + url.length

            if (state.doc.rangeHasMark(start, end, linkType)) return false
            const href = /^www\./i.test(url) ? `http://${url}` : url
            view.dispatch(state.tr.addMark(start, end, linkType.create({ href, rId: null })))
            return false
          },
        },
      }),
    ]
  },
})

export const editorExtensions = [
  StreamingTailGuardExtension,
  ScriptFonts,
  DocDocument,
  DocText,
  DocHardBreak,
  DocNoteRef,
  DocXeMark,
  DocRuby,
  DocInlineImage,
  DocInlineMath,
  DocParagraph,
  DocHeading,
  DocListItem,
  DocTable,
  DocTableRow,
  DocTableCell,
  DocTableHeader,
  DocNestedTable,
  DocCellBoxes,
  DocProtected,
  BoldMark,
  ItalicMark,
  UnderlineMark,
  StrikeMark,
  LinkMark,
  RefFieldMark,
  InstrFieldMark,
  SymMark,
  CtrlCheckboxMark,
  RprChangeMark,
  TextStyleMark,
  DocRedaction,
  FormatOffClearExtension,
  CommentMark,
  InsMark,
  DelMark,
  UndoRedo,
  MultiSelect,
  SearchHighlightExtension,
  FormattingMarksExtension,
  PendingCommentHighlightExtension,
  ResolvedCommentsExtension,
  FieldCodesExtension,
  NativeTableSupport,

  CrossCellDrag,
  TableHandle,
  TrackChangesExtension,
  LineFactorExtension,
  ListNumberingExtension,
  AnchorLineExtension,
  RuleOverlayExtension,
  PaginationGapsExtension,
  RowFillsExtension,
  FloatVShiftsExtension,
  FloatTableSpacingExtension,
  InactiveSelectionExtension,
  CheckboxToggleExtension,
  DoubleClickWordExtension,
  OutlineViewExtension,
  PageGapNavExtension,
  TrailingTableExitExtension,
  Gapcursor,
  ImageCopyExtension,
  EnterReplacesSelection,
  HeadingEnterNextStyle,
  WordSelectAllDelete,
  AutoLinkOnDelimiter,
  AutoCorrectExtension,
  WordEditorShortcuts,
  CaretMarksMemory,
  ColumnLayoutExtension,
  WrapObstaclesExtension,
  TabStopExtension,
  JustifyShrinkExtension,
  CjkPunctShrinkExtension,
  WsRunLineHeightExtension,
  DropCapExtension,
  ParaBorderMergeExtension,
  SdtExtension,
  MoveRevisionExtension,
  PPrChangeExtension,
  ParaMarkDelExtension,
  RevisionOriginalExtension,
  BalloonMarkersExtension,
  AutoDirectionExtension,
]
