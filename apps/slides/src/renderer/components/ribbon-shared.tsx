import type { Dispatch, MouseEvent as ReactMouseEvent, ReactNode, SetStateAction } from 'react'
import { ChevronDown } from 'lucide-react'
import type {
  AnimDirection,
  AnimEffectKind,
  AnimTrigger,
  AnimationItem,
  EditChartOp,
  EditTableStyleOp,
  GetLayoutsResult,
  GradientFillSpec,
  InsertKind,
  TransitionKind,
} from '../../shared/ipc'
import type { InkTool } from '../ink'
import type { InkPreset } from '../ink-presets'
import type { WordArtPreset } from '@neuprose/ui'
import type { ChartPresetDef, IconDef, SmartArtDef } from '../insert-presets'
import type { ZoomMode } from '../zoom-actions'
import type { SlideThemePreset } from '../themes'
import type { ChartStyleInfo } from '@neuprose/pptx-render'
import { BUILTIN_FONT_FAMILIES } from '@neuprose/ui'
import type { Model3dRotation } from '@neuprose/pptx-engine/model3d'
import type { ContextElementType, ContextTabRequest } from './context-tabs'
import { useI18n } from '../i18n/locale'
import { layoutLabel } from '../layout-names'

export type InsertDropKey =
  'shapes' | 'icons' | 'chart' | 'smartart' | 'wordart' | 'zoom' | 'addanim'

export const BIG = 20

export type FormatCmd =
  | 'bold'
  | 'italic'
  | 'underline'
  | 'strikeThrough'
  | 'superscript'
  | 'subscript'
  | 'removeFormat'
  | 'fontSizeUp'
  | 'fontSizeDown'

export type SlidesViewMode = 'normal' | 'outline' | 'sorter' | 'reading'

export const FONT_FAMILIES = BUILTIN_FONT_FAMILIES

export { FONT_SIZES } from '@neuprose/pptx-ops/font-size'

export const TEXT_COLORS = [
  '#000000',
  '#5A5A5A',
  '#FFFFFF',
  '#C43E1C',
  '#E97132',
  '#FFC000',
  '#4EA72E',
  '#0F9ED5',
  '#0A50A1',
  '#7030A0',
]

const STYLE_ACCENTS = [
  '#5A5A5A',
  '#C43E1C',
  '#E97132',
  '#FFC000',
  '#4EA72E',
  '#0F9ED5',
  '#0A50A1',
  '#7030A0',
]

function shade(hex: string, f: number): string {
  const n = parseInt(hex.slice(1), 16)
  const ch = (v: number) => Math.round(f >= 0 ? v + (255 - v) * f : v * (1 + f))
  const rgb = (ch((n >> 16) & 255) << 16) | (ch((n >> 8) & 255) << 8) | ch(n & 255) | (1 << 24)
  return `#${rgb.toString(16).slice(1).toUpperCase()}`
}

export interface ShapeStylePreset {
  fill: string
  stroke: string

  dash?: string
}

export const SHAPE_STYLE_PRESETS: ShapeStylePreset[] = [
  ...STYLE_ACCENTS.map((c) => ({ fill: '#FFFFFF', stroke: c })),
  ...STYLE_ACCENTS.map((c) => ({ fill: shade(c, 0.8), stroke: c })),
  ...STYLE_ACCENTS.map((c) => ({ fill: c, stroke: shade(c, -0.35) })),
]

export const RIBBON_SHAPE_STYLES: ShapeStylePreset[] = [
  ...SHAPE_STYLE_PRESETS,
  ...STYLE_ACCENTS.map((c) => ({ fill: '#FFFFFF', stroke: c, dash: 'dash' })),
]

export function RbCaret() {
  return <ChevronDown className="rb-caret" size={12} strokeWidth={2} aria-hidden="true" />
}

export function LayoutList({
  layouts,
  size,
  onPick,
}: {
  layouts: GetLayoutsResult['layouts'] | null
  size: GetLayoutsResult['size'] | null
  onPick: (path: string) => void
}) {
  const { t } = useI18n()
  const W = 120
  const H = 68
  const cx = size?.cx || 9144000
  const cy = size?.cy || 5143500
  const list = layouts ?? []
  return (
    <div className="rb-layout-list">
      {list.map((lay) => {
        const name = layoutLabel(lay.name, t)
        return (
          <button
            key={lay.path}
            className="rb-layout-item"
            onClick={() => onPick(lay.path)}
            data-tip={name}
          >
            <div className="rb-layout-preview" data-doc-content="">
              {lay.placeholders.map((ph, i) => (
                <div
                  key={i}
                  className="rb-layout-ph"
                  style={{
                    left: Math.round((ph.x / cx) * W),
                    top: Math.round((ph.y / cy) * H),
                    width: Math.max(8, Math.round((ph.cx / cx) * W)),
                    height: Math.max(6, Math.round((ph.cy / cy) * H)),
                  }}
                >
                  <span>
                    {ph.type === 'title' || ph.type === 'ctrTitle'
                      ? 'T'
                      : ph.type === 'body' || ph.type === 'obj'
                        ? '≡'
                        : ''}
                  </span>
                </div>
              ))}
            </div>
            <div className="rb-layout-name">{name}</div>
          </button>
        )
      })}
      {list.length === 0 && <div className="rb-layout-empty">{t('ribbonNoLayouts')}</div>}
    </div>
  )
}

export type RibbonPanelKey =
  | 'file'
  | 'color'
  | 'font'
  | 'size'
  | 'lineSpacing'
  | 'para'
  | 'layoutPick'
  | 'slideSize'
  | 'transparency'
  | 'pictureBorder'
  | 'changeShape'
  | 'shapeStyle'
  | 'shapeFill'
  | 'table'
  | 'layout'
  | 'translate'
  | 'arrange'
  | 'insert'
  | 'chart'
  | 'collapse'
  | 'pen'
  | 'slideShow'
  | 'record'

export function closeSiblingPanels(
  e: ReactMouseEvent<HTMLElement>,
  closePanels: (keep: RibbonPanelKey[]) => void,
  own: RibbonPanelKey,
): void {
  const nested = e.currentTarget.closest('.rb-drop') != null
  closePanels(nested ? [own, 'collapse', 'para'] : [own])
}

export function Group({
  label,
  children,
  groupId,
  collapse,
}: {
  label: string
  children: ReactNode

  groupId?: string

  collapse?: { collapsed: boolean; open: boolean; onToggle: () => void; icon: ReactNode }
}) {
  if (collapse?.collapsed) {
    return (
      <div className="ribbon-group" data-rbgroup={groupId}>
        <div className="ribbon-group-items">
          <div className="rb-drop-wrap">
            <button
              className={`rb-big ${collapse.open ? 'active' : ''}`}
              data-tip={label}
              onMouseDown={(e) => e.stopPropagation()}
              onClick={collapse.onToggle}
            >
              <span className="rb-big-icon">
                {collapse.icon}
                <RbCaret />
              </span>
              <span>{label}</span>
            </button>
            {collapse.open && (
              <div className="rb-drop rb-collapse-panel" onMouseDown={(e) => e.stopPropagation()}>
                {children}
              </div>
            )}
          </div>
        </div>
        <div className="ribbon-group-label">{label}</div>
      </div>
    )
  }
  return (
    <div className="ribbon-group" data-rbgroup={groupId}>
      <div className="ribbon-group-items">{children}</div>
      <div className="ribbon-group-label">{label}</div>
    </div>
  )
}

export interface Props {
  hasDoc: boolean

  deckEmpty: boolean

  canUndo: boolean
  canRedo: boolean

  dirty: boolean
  editing: boolean
  autoSave: boolean
  onAutoSaveChange: (on: boolean) => void
  onOpen: () => void
  onSave: () => void
  onUndo: () => void
  onRedo: () => void
  onSaveAs: () => void

  onNameWithAi: () => void

  onExportPdf: () => void
  onPrint: () => void

  onExportImages: () => void

  onExportImagesJpg: () => void
  onFormat: (cmd: FormatCmd) => void
  zoom: number
  onZoom: (z: number | ((current: number) => number)) => void
  showThumbs: boolean
  onToggleThumbs: () => void
  aiOpen: boolean
  onToggleAi: () => void

  onAiPreset: (text: string, opts?: { slideShot?: boolean }) => void

  onPickShape: (kind: InsertKind) => void

  onInsertImage: () => void

  onFormatBackground: () => void

  onApplyTheme: (preset: SlideThemePreset) => void

  onAddSlide: () => void

  onAddSlideWithLayout: (layoutPath: string) => void

  onAddSection: () => void

  layouts: GetLayoutsResult['layouts'] | null

  layoutSize: GetLayoutsResult['size'] | null
  formatOpen: boolean
  onToggleFormat: () => void
  hasSelection: boolean

  hasTextSelection: boolean
  canPaste: boolean
  onCopy: () => void
  onCut: () => void
  onPaste: () => void

  hasBrushFormat: boolean

  brushMode: 'once' | 'continuous' | null

  onFormatBrushClick: () => void

  onFormatBrushDoubleClick: () => void

  onTextColor: (hex: string) => void

  curFontFamily: string | null
  curFontSizePt: number | null

  curFontSizeMixed?: boolean

  curBulletChar: string | null

  curAlign: 'left' | 'center' | 'right' | 'justify' | null

  curRtl: boolean | null

  onFontFamily: (family: string) => void
  onFontSize: (pt: number) => void

  onAlign: (align: 'left' | 'center' | 'right' | 'justify') => void

  onDirection: (rtl: boolean) => void

  onStrike: () => void

  onTextToggle: (kind: 'bold' | 'italic' | 'underline') => void

  onElementTextColor: (hex: string) => void

  onFindReplace: () => void

  animByParagraph: boolean
  onToggleAnimByParagraph: () => void

  onSetLayout: (layoutPath: string) => void
  onResetLayout: () => void

  onSlideSize: (cx: number, cy: number) => void
  getSlideSize: () => Promise<{ cx: number; cy: number } | null>

  onCustomSlideSize: () => void

  onParagraphFormat: (patch: {
    bullet?: 'char' | 'number' | 'blip' | 'none'
    bulletChar?: string
    bulletFont?: string
    numType?: string
    startAt?: number
    bulletImage?: { base64: string; ext: string }
    bulletHangEmu?: number
    bulletSizePct?: number
    bulletColor?: string
    lineSpacingPct?: number
    spaceBeforePt?: number
    spaceAfterPt?: number
    indentDelta?: 1 | -1
  }) => void
  onInsertTable: (rows: number, cols: number) => void

  transition: TransitionKind

  onTransition: (kind: TransitionKind, allSlides: boolean) => void

  selectedAnimEffect: AnimEffectKind | null

  selectionIsMedia: boolean

  timingAnim: AnimationItem | null

  timingIdx: number

  onApplyAnimation: (effect: AnimEffectKind | 'none') => void

  onAnimHoverPreview: (effect: AnimEffectKind, motionPath?: string) => void
  onAnimHoverEnd: () => void

  onAddAnimation: (effect: AnimEffectKind) => void

  onApplyMotionPath: (path: string) => void

  onAnimTiming: (patch: {
    trigger?: AnimTrigger
    durationMs?: number
    delayMs?: number
    direction?: AnimDirection
    effect?: AnimEffectKind
  }) => void

  onMoveAnim: (idx: number, dir: -1 | 1) => void

  animPaneOpen: boolean
  onToggleAnimPane: () => void

  animCount: number

  onAnimPreview: () => void

  onSlideShow: (fromStart: boolean) => void

  onPresenterView: (fromStart: boolean) => void

  onCustomShow: () => void

  onRehearse: () => void

  onRecord: (fromStart: boolean) => void

  onClearNarration: (all: boolean) => void

  currentHidden: boolean

  onToggleHidden: () => void

  inkTool: InkTool
  onInkTool: (tool: InkTool) => void
  inkPresets: InkPreset[]
  inkActiveId: string
  onInkPresets: (presets: InkPreset[]) => void
  onInkActivate: (id: string) => void

  inkCount: number

  onInkClearAll: () => void

  viewMode: SlidesViewMode
  onViewMode: (mode: SlidesViewMode) => void

  onSlideMaster: () => void

  onZoomFit: () => void
  showRuler: boolean
  onToggleRuler: () => void
  showGrid: boolean
  onToggleGrid: () => void
  showGuides: boolean
  onToggleGuides: () => void

  showNotes: boolean
  onToggleNotes: () => void

  commentsOpen: boolean
  onToggleComments: () => void

  onNewComment: () => void

  commentCount: number

  onInsertIcon: (def: IconDef, color: string) => void

  onInsertChart: (kind: ChartPresetDef['kind']) => void

  onInsertSmartArt: (def: SmartArtDef) => void

  onInsertWordArt: (preset: WordArtPreset) => void

  onInsertField: (type: 'datetime' | 'slidenum') => void

  onOpenLink: () => void

  onOpenZoom: (mode: ZoomMode) => void

  hasSections: boolean

  slideCount: number
  currentSlide: number

  onOpenHeaderFooter: () => void

  onOpenEquation: () => void

  onInsertMedia: (kind: 'video' | 'audio') => void

  onInsertModel3d: () => void

  recording: boolean
  onToggleScreenRecord: () => void

  contextElementType?: ContextElementType

  onModel3dView?: (rot: Model3dRotation) => void

  tabRequest?: ContextTabRequest | null

  contextElementId?: string

  contextSlideIndex?: number

  contextChartStyle?: ChartStyleInfo | null

  chartColorSchemes?: Array<{ key: string; label: string; colors: string[] }> | null

  contextPictureCanCutout?: boolean

  onPictureCrop?: () => void

  cropActive?: boolean

  onPictureOpacity?: (opacity: number) => void

  onPictureCutout?: () => void

  onPictureReplace?: () => void

  onPictureRotate?: (deltaDeg: -90 | 90) => void

  contextPictureStroke?: { color: string; widthPt: number; dashPreset?: string } | null

  onPictureStroke?: (stroke: { color: string; widthPt: number; dash?: string } | null) => void

  onChangeShape?: (prst: string) => void

  onShapeStyle?: (style: ShapeStylePreset) => void

  onShapeFill?: (fill: string | GradientFillSpec) => void

  onShapeFillImage?: (mode: 'stretch' | 'tile', source?: { base64: string; ext: string }) => void

  contextShapeFill?: string | null

  onEditTableStyle?: (op: Omit<EditTableStyleOp, 'slideIndex' | 'sourceId'>) => void

  tableStyleFlags?: { firstRow: boolean; bandRow: boolean; rtl?: boolean } | null

  tableActiveCell?: { row: number; col: number } | null

  onEditChart?: (op: Omit<EditChartOp, 'slideIndex' | 'sourceId'>) => void

  onOpenChartDataDialog?: () => void

  onArrange?: (
    op:
      | 'left'
      | 'center-h'
      | 'right'
      | 'top'
      | 'center-v'
      | 'bottom'
      | 'distribute-h'
      | 'distribute-v',
  ) => void

  onFlip?: (axis: 'h' | 'v') => void

  canDistribute?: boolean
}

export interface RibbonTabCtx extends Pick<
  Props,
  | 'aiOpen'
  | 'brushMode'
  | 'canDistribute'
  | 'canPaste'
  | 'curBulletChar'
  | 'curAlign'
  | 'curRtl'
  | 'curFontFamily'
  | 'curFontSizeMixed'
  | 'curFontSizePt'
  | 'currentSlide'
  | 'deckEmpty'
  | 'editing'
  | 'formatOpen'
  | 'hasBrushFormat'
  | 'hasDoc'
  | 'hasSelection'
  | 'hasTextSelection'
  | 'layouts'
  | 'layoutSize'
  | 'onAddSection'
  | 'onAddSlide'
  | 'onAddSlideWithLayout'
  | 'onAiPreset'
  | 'onAlign'
  | 'onDirection'
  | 'onArrange'
  | 'onFlip'
  | 'onCopy'
  | 'onCut'
  | 'onElementTextColor'
  | 'onFindReplace'
  | 'onFontFamily'
  | 'onFontSize'
  | 'onFormat'
  | 'onFormatBrushClick'
  | 'onFormatBrushDoubleClick'
  | 'onPickShape'
  | 'onInsertChart'
  | 'onInsertField'
  | 'onInsertIcon'
  | 'onInsertImage'
  | 'onInsertMedia'
  | 'onInsertModel3d'
  | 'onInsertSmartArt'
  | 'onInsertTable'
  | 'onInsertWordArt'
  | 'onOpenZoom'
  | 'hasSections'
  | 'onNewComment'
  | 'onOpenEquation'
  | 'onOpenHeaderFooter'
  | 'onOpenLink'
  | 'onParagraphFormat'
  | 'onPaste'
  | 'onResetLayout'
  | 'onSetLayout'
  | 'onSlideShow'
  | 'onStrike'
  | 'onTextColor'
  | 'onTextToggle'
  | 'onToggleAi'
  | 'onToggleFormat'
  | 'onToggleScreenRecord'
  | 'recording'
  | 'slideCount'
  | 'zoom'
> {
  arrangeOpen: boolean
  closePanels: (keep: RibbonPanelKey[]) => void
  collapseOpen: string | null
  collapsedGroups: string[]
  colorOpen: boolean
  commitFontDraft: () => void
  commitSizeDraft: () => void
  fontDraft: string | null
  setFontDraft: Dispatch<SetStateAction<string | null>>
  dropBig: (
    key: InsertDropKey,
    icon: ReactNode,
    label: string,
    title: string,
    content: ReactNode,
    disabled?: boolean,
  ) => ReactNode
  fmtBtn: (cmd: FormatCmd, label: ReactNode, title: string, className?: string) => ReactNode
  fontOpen: boolean
  iconColor: string
  lastBulletColor: string
  lastColor: string
  layoutOpen: boolean
  layoutPickOpen: boolean
  lineSpacingOpen: boolean
  onCustomBulletColor: (value: string) => void
  onCustomTextColor: (value: string) => void
  paraOpen: boolean
  setArrangeOpen: Dispatch<SetStateAction<boolean>>
  setCollapseOpen: Dispatch<SetStateAction<string | null>>
  setColorOpen: Dispatch<SetStateAction<boolean>>
  setFontOpen: Dispatch<SetStateAction<boolean>>
  setIconColor: Dispatch<SetStateAction<string>>
  setInsertDrop: Dispatch<SetStateAction<InsertDropKey | null>>
  setLastColor: Dispatch<SetStateAction<string>>
  setLayoutOpen: Dispatch<SetStateAction<boolean>>
  setLayoutPickOpen: Dispatch<SetStateAction<boolean>>
  setLineSpacingOpen: Dispatch<SetStateAction<boolean>>
  setParaOpen: Dispatch<SetStateAction<boolean>>
  setSizeDraft: Dispatch<SetStateAction<string | null>>
  setSizeOpen: Dispatch<SetStateAction<boolean>>
  setSlideShowFromStart: Dispatch<SetStateAction<boolean>>
  setSlideShowOpen: Dispatch<SetStateAction<boolean>>
  setTableDialogOpen: Dispatch<SetStateAction<boolean>>
  setTableHover: Dispatch<SetStateAction<{ r: number; c: number }>>
  setTableOpen: Dispatch<SetStateAction<boolean>>
  sizeDraft: string | null
  sizeOpen: boolean

  slideShowFromStart: boolean
  slideShowOpen: boolean
  t: ReturnType<typeof useI18n>['t']
  tableDialogOpen: boolean
  tableHover: { r: number; c: number }
  tableOpen: boolean
}
