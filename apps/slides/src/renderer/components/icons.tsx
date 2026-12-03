import type { ReactNode } from 'react'
import {
  PilcrowLeft,
  PilcrowRight,
  AArrowDown,
  AArrowUp,
  AlignCenter,
  AlignCenterHorizontal,
  AlignCenterVertical,
  AlignEndHorizontal,
  AlignEndVertical,
  AlignHorizontalDistributeCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  AlignStartHorizontal,
  AlignStartVertical,
  AlignVerticalDistributeCenter,
  AppWindow,
  ArrowDown,
  ArrowDownRight,
  ArrowRight,
  ArrowUpDown,
  Ban,
  BarChart3,
  BookOpen,
  Box,
  CalendarClock,
  Check,
  CheckCheck,
  Circle,
  Clipboard,
  Clock,
  Columns2,
  Columns3,
  Copy,
  Crop,
  Droplets,
  Eraser,
  EyeOff,
  FileCheck2,
  FilePlus,
  FileText,
  FlipHorizontal2,
  FlipVertical2,
  Frame,
  GitCompareArrows,
  Grid3X3,
  Hash,
  Highlighter,
  Image as LucideImage,
  ImagePlus,
  IndentDecrease,
  IndentIncrease,
  Languages,
  Layers,
  LayoutGrid,
  LayoutPanelTop,
  Library,
  Link2,
  List,
  ListOrdered,
  ListTree,
  Lock,
  Maximize2,
  MessageSquarePlus,
  Monitor,
  MonitorPlay,
  Moon,
  MousePointer2,
  MoveHorizontal,
  Network,
  NotebookPen,
  Omega,
  PaintBucket,
  PaintRoller,
  Palette,
  PanelBottom,
  PanelLeft,
  PanelLeftClose,
  PanelRightClose,
  PanelTop,
  Paperclip,
  PenTool,
  Pencil,
  Play,
  PlayCircle,
  Plus,
  Presentation,
  Proportions,
  Quote,
  RectangleHorizontal,
  Redo2,
  RefreshCw,
  RotateCcw,
  RotateCw,
  Ruler,
  Save,
  Scissors,
  Search,
  Send,
  Settings,
  Shapes,
  Sigma,
  SlidersHorizontal,
  Smile,
  Sparkles,
  SpellCheck,
  SplitSquareHorizontal,
  Square,
  SquarePlus,
  Star,
  Subscript,
  Superscript,
  SwatchBook,
  Table,
  TableProperties,
  Tag,
  TextCursorInput,
  Timer,
  Trash2,
  Type,
  Undo2,
  Video,
  Volume2,
  Wand2,
  WrapText,
  X,
  ZoomIn,
  ZoomOut,
  type LucideIcon,
} from 'lucide-react'
import type { AnimEffectKind } from '../../shared/ipc'

interface IconProps {
  size?: number
}

function Lucide({ icon: Comp, size = 18 }: { icon: LucideIcon; size?: number }) {
  return <Comp size={size} strokeWidth={1.75} aria-hidden />
}

function pinnedStroke(size: number): number {
  const painted = size >= 20 ? 1.65 : size >= 13 ? 1.45 : 1.25
  return (painted * 24) / size
}

function Svg({ size = 20, children }: IconProps & { children: ReactNode }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={pinnedStroke(size)}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {children}
    </svg>
  )
}

export function IconGlyph({ body, size = 18 }: { body: string; size?: number }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={pinnedStroke(size)}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
      dangerouslySetInnerHTML={{ __html: body }}
    />
  )
}

export function IconFind({ size = 18 }: IconProps) {
  return <Lucide icon={Search} size={size} />
}

export function IconBullets({ size = 18 }: IconProps) {
  return <Lucide icon={List} size={size} />
}

export function IconNumbered({ size = 18 }: IconProps) {
  return <Lucide icon={ListOrdered} size={size} />
}

export function IconIndentDec({ size = 18 }: IconProps) {
  return <Lucide icon={IndentDecrease} size={size} />
}

export function IconIndentInc({ size = 18 }: IconProps) {
  return <Lucide icon={IndentIncrease} size={size} />
}

export function IconAlignLeft({ size = 18 }: IconProps) {
  return <Lucide icon={AlignLeft} size={size} />
}

export function IconDirLtr(props: IconProps) {
  return <Lucide icon={PilcrowRight} size={props.size ?? 20} />
}

export function IconDirRtl(props: IconProps) {
  return <Lucide icon={PilcrowLeft} size={props.size ?? 20} />
}

export function IconAlignCenter({ size = 18 }: IconProps) {
  return <Lucide icon={AlignCenter} size={size} />
}

export function IconAlignRight({ size = 18 }: IconProps) {
  return <Lucide icon={AlignRight} size={size} />
}

export function IconAlignJustify({ size = 18 }: IconProps) {
  return <Lucide icon={AlignJustify} size={size} />
}

export function IconLineSpacing({ size = 18 }: IconProps) {
  return <Lucide icon={ArrowUpDown} size={size} />
}

export function IconClearFormat({ size = 18 }: IconProps) {
  return <Lucide icon={Eraser} size={size} />
}

export function IconGrowFont({ size = 18 }: IconProps) {
  return <Lucide icon={AArrowUp} size={size} />
}

export function IconShrinkFont({ size = 18 }: IconProps) {
  return <Lucide icon={AArrowDown} size={size} />
}

export function IconSuperscript({ size = 18 }: IconProps) {
  return <Lucide icon={Superscript} size={size} />
}

export function IconSubscript({ size = 18 }: IconProps) {
  return <Lucide icon={Subscript} size={size} />
}

export function IconCharSpacing({ size = 18 }: IconProps) {
  return <Lucide icon={MoveHorizontal} size={size} />
}

export function IconTextHighlight({ size = 18 }: IconProps) {
  return <Lucide icon={Highlighter} size={size} />
}

export function IconHighlight({ size = 18 }: IconProps) {
  return <Lucide icon={Highlighter} size={size} />
}

export function IconPaste({ size = 18 }: IconProps) {
  return <Lucide icon={Clipboard} size={size} />
}

export function IconCut({ size = 18 }: IconProps) {
  return <Lucide icon={Scissors} size={size} />
}

export function IconCopy({ size = 18 }: IconProps) {
  return <Lucide icon={Copy} size={size} />
}

export function IconShapeStyle({ size = 18 }: IconProps) {
  return <Lucide icon={Layers} size={size} />
}

export function IconFillColor({ size = 18 }: IconProps) {
  return <Lucide icon={PaintBucket} size={size} />
}

export function IconOutlineColor({ size = 18 }: IconProps) {
  return <Lucide icon={Frame} size={size} />
}

export function IconFormatPainter({ size = 18 }: IconProps) {
  return <Lucide icon={PaintRoller} size={size} />
}

export function IconSlideLayout({ size = 18 }: IconProps) {
  return <Lucide icon={LayoutPanelTop} size={size} />
}

export function IconTable({ size = 18 }: IconProps) {
  return <Lucide icon={Table} size={size} />
}

export function IconPicture({ size = 18 }: IconProps) {
  return <Lucide icon={LucideImage} size={size} />
}

export function IconShapes({ size = 18 }: IconProps) {
  return <Lucide icon={Shapes} size={size} />
}

export function IconLink({ size = 18 }: IconProps) {
  return <Lucide icon={Link2} size={size} />
}

export function IconComment({ size = 18 }: IconProps) {
  return <Lucide icon={MessageSquarePlus} size={size} />
}

export function IconPageBreak({ size = 18 }: IconProps) {
  return <Lucide icon={FilePlus} size={size} />
}

export function IconHeader({ size = 18 }: IconProps) {
  return <Lucide icon={PanelTop} size={size} />
}

export function IconFooter({ size = 18 }: IconProps) {
  return <Lucide icon={PanelBottom} size={size} />
}

export function IconPageNumber({ size = 18 }: IconProps) {
  return <Lucide icon={Hash} size={size} />
}

export function IconSymbol({ size = 18 }: IconProps) {
  return <Lucide icon={Omega} size={size} />
}

export function IconEquation({ size = 18 }: IconProps) {
  return <Lucide icon={Sigma} size={size} />
}

export function IconSlideMaster({ size = 18 }: IconProps) {
  return <Lucide icon={Presentation} size={size} />
}

export function IconTheme({ size = 18 }: IconProps) {
  return <Lucide icon={Palette} size={size} />
}

export function IconThemeFonts({ size = 18 }: IconProps) {
  return <Lucide icon={Type} size={size} />
}

export function IconThemeColors({ size = 18 }: IconProps) {
  return <Lucide icon={SwatchBook} size={size} />
}

export function IconPageColor({ size = 18 }: IconProps) {
  return <Lucide icon={PaintBucket} size={size} />
}

export function IconWatermark({ size = 18 }: IconProps) {
  return <Lucide icon={Droplets} size={size} />
}

export function IconPageBorders({ size = 18 }: IconProps) {
  return <Lucide icon={Frame} size={size} />
}

export function IconMargins({ size = 18 }: IconProps) {
  return <Lucide icon={Ruler} size={size} />
}

export function IconOrientation({ size = 18 }: IconProps) {
  return <Lucide icon={Proportions} size={size} />
}

export function IconPageSize({ size = 18 }: IconProps) {
  return <Lucide icon={Proportions} size={size} />
}

export function IconApplyAll({ size = 18 }: IconProps) {
  return <Lucide icon={CheckCheck} size={size} />
}

export function IconColumns({ size = 18 }: IconProps) {
  return <Lucide icon={Columns3} size={size} />
}

export function IconToc({ size = 18 }: IconProps) {
  return <Lucide icon={Library} size={size} />
}

export function IconRefresh({ size = 18 }: IconProps) {
  return <Lucide icon={RefreshCw} size={size} />
}

export function IconFootnote({ size = 18 }: IconProps) {
  return <Lucide icon={FileText} size={size} />
}

export function IconEndnote({ size = 18 }: IconProps) {
  return <Lucide icon={FileText} size={size} />
}

export function IconCitation({ size = 18 }: IconProps) {
  return <Lucide icon={Quote} size={size} />
}

export function IconBook({ size = 18 }: IconProps) {
  return <Lucide icon={BookOpen} size={size} />
}

export function IconCaption({ size = 18 }: IconProps) {
  return <Lucide icon={Tag} size={size} />
}

export function IconIndex({ size = 18 }: IconProps) {
  return <Lucide icon={ListTree} size={size} />
}

export function IconWordCount({ size = 18 }: IconProps) {
  return <Lucide icon={Hash} size={size} />
}

export function IconSpellcheck({ size = 18 }: IconProps) {
  return <Lucide icon={SpellCheck} size={size} />
}

export function IconSparkle({ size = 18 }: IconProps) {
  return <Lucide icon={Sparkles} size={size} />
}

export function IconRemoveBg({ size = 18 }: IconProps) {
  return <Lucide icon={Wand2} size={size} />
}

export function IconWand({ size = 18 }: IconProps) {
  return <Lucide icon={Wand2} size={size} />
}

export function IconTranslate({ size = 18 }: IconProps) {
  return <Lucide icon={Languages} size={size} />
}

export function IconTrackChanges({ size = 18 }: IconProps) {
  return <Lucide icon={FileCheck2} size={size} />
}

export function IconAccept({ size = 18 }: IconProps) {
  return <Lucide icon={Check} size={size} />
}

export function IconReject({ size = 18 }: IconProps) {
  return <Lucide icon={X} size={size} />
}

export function IconCompare({ size = 18 }: IconProps) {
  return <Lucide icon={GitCompareArrows} size={size} />
}

export function IconLock({ size = 18 }: IconProps) {
  return <Lucide icon={Lock} size={size} />
}

export function IconZoomOut({ size = 18 }: IconProps) {
  return <Lucide icon={ZoomOut} size={size} />
}

export function IconZoomIn({ size = 18 }: IconProps) {
  return <Lucide icon={ZoomIn} size={size} />
}

export function IconZoom100({ size = 18 }: IconProps) {
  return <Lucide icon={Maximize2} size={size} />
}

export function IconPageWidth({ size = 18 }: IconProps) {
  return <Lucide icon={Proportions} size={size} />
}

export function IconFitWindow({ size = 18 }: IconProps) {
  return <Lucide icon={Maximize2} size={size} />
}

export function IconAiPanel({ size = 18 }: IconProps) {
  return <Lucide icon={Sparkles} size={size} />
}

export function IconMoon({ size = 18 }: IconProps) {
  return <Lucide icon={Moon} size={size} />
}

export function IconReadMode({ size = 18 }: IconProps) {
  return <Lucide icon={BookOpen} size={size} />
}

export function IconOutlineView({ size = 18 }: IconProps) {
  return <Lucide icon={ListTree} size={size} />
}

export function IconRuler({ size = 18 }: IconProps) {
  return <Lucide icon={Ruler} size={size} />
}

export function IconNavPane({ size = 18 }: IconProps) {
  return <Lucide icon={PanelLeft} size={size} />
}

export function IconSplit({ size = 18 }: IconProps) {
  return <Lucide icon={SplitSquareHorizontal} size={size} />
}

export function IconPrintLayout({ size = 18 }: IconProps) {
  return <Lucide icon={LayoutGrid} size={size} />
}

export function IconWebLayout({ size = 18 }: IconProps) {
  return <Lucide icon={Frame} size={size} />
}

export function IconGridlines({ size = 18 }: IconProps) {
  return <Lucide icon={Grid3X3} size={size} />
}

export function IconNewWindow({ size = 18 }: IconProps) {
  return <Lucide icon={AppWindow} size={size} />
}

export function IconArrangeAll({ size = 18 }: IconProps) {
  return <Lucide icon={Columns2} size={size} />
}

export function IconSwitchWindows({ size = 18 }: IconProps) {
  return <Lucide icon={AppWindow} size={size} />
}

export function IconPosition({ size = 18 }: IconProps) {
  return <Lucide icon={Layers} size={size} />
}

export function IconWrapText({ size = 18 }: IconProps) {
  return <Lucide icon={WrapText} size={size} />
}

export function IconDoc({ size = 18 }: IconProps) {
  return <Lucide icon={FileText} size={size} />
}

export function IconSend({ size = 16 }: IconProps) {
  return <Lucide icon={Send} size={size} />
}

export function IconStop({ size = 16 }: IconProps) {
  return <Square size={size} strokeWidth={1.75} fill="currentColor" aria-hidden />
}

export function IconGear({ size = 16 }: IconProps) {
  return <Lucide icon={Settings} size={size} />
}

export function IconSidebarCollapse({ size = 18 }: IconProps) {
  return <Lucide icon={PanelRightClose} size={size} />
}

export function IconSidebarCollapseLeft({ size = 18 }: IconProps) {
  return <Lucide icon={PanelLeftClose} size={size} />
}

export function IconClock({ size = 16 }: IconProps) {
  return <Lucide icon={Clock} size={size} />
}

export function IconPaperclip({ size = 16 }: IconProps) {
  return <Lucide icon={Paperclip} size={size} />
}

export function IconNewChat({ size = 16 }: IconProps) {
  return <Lucide icon={MessageSquarePlus} size={size} />
}

export function IconSave({ size = 16 }: IconProps) {
  return <Lucide icon={Save} size={size} />
}

export function IconUndo({ size = 16 }: IconProps) {
  return <Lucide icon={Undo2} size={size} />
}

export function IconRedo({ size = 16 }: IconProps) {
  return <Lucide icon={Redo2} size={size} />
}

export function IconCursor({ size = 18 }: IconProps) {
  return <Lucide icon={MousePointer2} size={size} />
}

export function IconPen({ size = 18 }: IconProps) {
  return <Lucide icon={PenTool} size={size} />
}

export function IconHighlighterPen({ size = 18 }: IconProps) {
  return <Lucide icon={Highlighter} size={size} />
}

export function IconPencilInk({ size = 18 }: IconProps) {
  return <Lucide icon={Pencil} size={size} />
}

export function IconPlus({ size = 18 }: IconProps) {
  return <Lucide icon={Plus} size={size} />
}

export function IconTrash({ size = 18 }: IconProps) {
  return <Lucide icon={Trash2} size={size} />
}

export function IconPalette({ size = 18 }: IconProps) {
  return <Lucide icon={Palette} size={size} />
}

export function IconEraser({ size = 18 }: IconProps) {
  return <Lucide icon={Eraser} size={size} />
}

export function IconTextBox({ size = 18 }: IconProps) {
  return <Lucide icon={TextCursorInput} size={size} />
}

export function IconNewSlide({ size = 18 }: IconProps) {
  return <Lucide icon={SquarePlus} size={size} />
}

export function IconSection({ size = 18 }: IconProps) {
  return <Lucide icon={ListTree} size={size} />
}

export function IconRect({ size = 18 }: IconProps) {
  return <Lucide icon={RectangleHorizontal} size={size} />
}

export function IconRoundRect({ size = 18 }: IconProps) {
  return <Lucide icon={Square} size={size} />
}

export function IconEllipse({ size = 18 }: IconProps) {
  return <Lucide icon={Circle} size={size} />
}

export function IconPlayFromStart({ size = 18 }: IconProps) {
  return <Lucide icon={PlayCircle} size={size} />
}

export function IconPlayCurrent({ size = 18 }: IconProps) {
  return <Lucide icon={MonitorPlay} size={size} />
}

export function IconPlayBoxed({ size = 16 }: IconProps) {
  return <Lucide icon={Play} size={size} />
}

export function IconNotes({ size = 16 }: IconProps) {
  return <Lucide icon={NotebookPen} size={size} />
}

export function IconPresenterView({ size = 18 }: IconProps) {
  return <Lucide icon={Presentation} size={size} />
}

export function IconCustomShow({ size = 18 }: IconProps) {
  return <Lucide icon={Monitor} size={size} />
}

export function IconSetupShow({ size = 18 }: IconProps) {
  return <Lucide icon={SlidersHorizontal} size={size} />
}

export function IconHideSlide({ size = 18 }: IconProps) {
  return <Lucide icon={EyeOff} size={size} />
}

export function IconRehearse({ size = 18 }: IconProps) {
  return <Lucide icon={Timer} size={size} />
}

export function IconRecord({ size = 18 }: IconProps) {
  return <Lucide icon={Circle} size={size} />
}

export function IconChart({ size = 18 }: IconProps) {
  return <Lucide icon={BarChart3} size={size} />
}

export function IconSmartArt({ size = 18 }: IconProps) {
  return <Lucide icon={Network} size={size} />
}

export function IconWordArt({ size = 18 }: IconProps) {
  return <Lucide icon={Type} size={size} />
}

export function IconIconLib({ size = 18 }: IconProps) {
  return <Lucide icon={Smile} size={size} />
}

export function IconVideo({ size = 18 }: IconProps) {
  return <Lucide icon={Video} size={size} />
}

export function IconAudio({ size = 18 }: IconProps) {
  return <Lucide icon={Volume2} size={size} />
}

export function IconScreenRec({ size = 18 }: IconProps) {
  return <Lucide icon={Monitor} size={size} />
}

export function Icon3d({ size = 18 }: IconProps) {
  return <Lucide icon={Box} size={size} />
}

export function IconZoomJump({ size = 18 }: IconProps) {
  return <Lucide icon={Maximize2} size={size} />
}

export function IconDateTime({ size = 18 }: IconProps) {
  return <Lucide icon={CalendarClock} size={size} />
}

export function IconObjAlignLeft({ size = 18 }: IconProps) {
  return <Lucide icon={AlignStartVertical} size={size} />
}

export function IconObjAlignCenterH({ size = 18 }: IconProps) {
  return <Lucide icon={AlignCenterVertical} size={size} />
}

export function IconObjAlignRight({ size = 18 }: IconProps) {
  return <Lucide icon={AlignEndVertical} size={size} />
}

export function IconObjAlignTop({ size = 18 }: IconProps) {
  return <Lucide icon={AlignStartHorizontal} size={size} />
}

export function IconObjAlignMiddle({ size = 18 }: IconProps) {
  return <Lucide icon={AlignCenterHorizontal} size={size} />
}

export function IconObjAlignBottom({ size = 18 }: IconProps) {
  return <Lucide icon={AlignEndHorizontal} size={size} />
}

export function IconObjDistributeH({ size = 18 }: IconProps) {
  return <Lucide icon={AlignHorizontalDistributeCenter} size={size} />
}

export function IconObjDistributeV({ size = 18 }: IconProps) {
  return <Lucide icon={AlignVerticalDistributeCenter} size={size} />
}

export function IconObjFlipH({ size = 18 }: IconProps) {
  return <Lucide icon={FlipHorizontal2} size={size} />
}

export function IconObjFlipV({ size = 18 }: IconProps) {
  return <Lucide icon={FlipVertical2} size={size} />
}

export function IconSwitchRowCol({ size = 18 }: IconProps) {
  return <Lucide icon={RefreshCw} size={size} />
}

export function IconEditChartData({ size = 18 }: IconProps) {
  return <Lucide icon={TableProperties} size={size} />
}

export function IconChangeChartType({ size = 18 }: IconProps) {
  return <Lucide icon={BarChart3} size={size} />
}

const ANIM_EFFECT_BODIES: Record<AnimEffectKind, ReactNode> = {
  appear: (
    <>
      <rect x="4" y="5" width="16" height="14" rx="2" strokeDasharray="3 2.2" />
      <rect x="8.2" y="9.2" width="7.6" height="5.6" rx="1" fill="currentColor" stroke="none" />
    </>
  ),
  fade: (
    <>
      <rect
        x="4.5"
        y="6.5"
        width="4.6"
        height="11"
        rx="1"
        fill="currentColor"
        stroke="none"
        opacity="0.2"
      />
      <rect
        x="9.7"
        y="6.5"
        width="4.6"
        height="11"
        rx="1"
        fill="currentColor"
        stroke="none"
        opacity="0.5"
      />
      <rect x="14.9" y="6.5" width="4.6" height="11" rx="1" fill="currentColor" stroke="none" />
    </>
  ),
  flyIn: (
    <>
      <rect x="5.5" y="3.5" width="13" height="8" rx="1.5" />
      <path d="M12 21 V14.5 M8.8 17.4 L12 14.2 l3.2 3.2" />
    </>
  ),
  wipe: (
    <>
      <rect x="3.5" y="6" width="17" height="12" rx="1.5" />
      <rect x="3.5" y="6" width="8.2" height="12" rx="1" fill="currentColor" stroke="none" />
      <path d="M13.3 12 h4.8 M15.9 9.8 l2.2 2.2 -2.2 2.2" />
    </>
  ),
  wipeDown: (
    <>
      <rect x="3.5" y="4.5" width="17" height="15" rx="1.5" />
      <rect x="3.5" y="4.5" width="17" height="6.4" rx="1" fill="currentColor" stroke="none" />
      <path d="M12 12.6 V17.3 M9.9 15.3 L12 17.4 l2.1 -2.1" />
    </>
  ),
  splitIn: (
    <>
      <rect x="3.5" y="6" width="17" height="12" rx="1.5" />
      <path d="M5.8 12 h4.4 M8.3 9.9 l2.1 2.1 -2.1 2.1 M18.2 12 h-4.4 M15.7 9.9 l-2.1 2.1 2.1 2.1" />
    </>
  ),
  bounce: (
    <>
      <path d="M3.5 19.5 C6 7.5, 8.5 7.5, 11 19.5 C12.8 13, 14.6 13, 16.4 19.5" />
      <circle cx="19.3" cy="17.8" r="1.9" fill="currentColor" stroke="none" />
    </>
  ),
  flipIn: (
    <>
      <rect x="4" y="6" width="7" height="12" rx="1" />
      <path d="M13.5 4.2 L20 6.4 V17.6 L13.5 19.8 Z" />
    </>
  ),
  zoom: (
    <>
      <rect x="9.2" y="9.2" width="5.6" height="5.6" rx="1" fill="currentColor" stroke="none" />
      <path d="M8 8 L4.5 4.5 M4.5 8 V4.5 H8" />
      <path d="M16 16 L19.5 19.5 M19.5 16 V19.5 H16" />
    </>
  ),
  pulse: (
    <>
      <circle cx="12" cy="12" r="2.2" fill="currentColor" stroke="none" />
      <circle cx="12" cy="12" r="5.6" opacity="0.65" />
      <circle cx="12" cy="12" r="9" opacity="0.35" />
    </>
  ),
  spin: (
    <>
      <path d="M12 5.4 A 6.6 6.6 0 1 1 5.4 12" />
      <path d="M3.3 13.9 L5.4 11.5 7.7 13.8" />
    </>
  ),
  grow: (
    <>
      <rect x="7.5" y="7.5" width="9" height="9" rx="1.5" />
      <path d="M4.5 19.5 L19.5 4.5 M4.5 15.2 V19.5 H8.8 M19.5 8.8 V4.5 H15.2" />
    </>
  ),
  teeter: (
    <>
      <rect x="5" y="9.5" width="14" height="9" rx="1.5" transform="rotate(-8 12 14)" />
      <path d="M6 6.6 A 7.5 4.5 0 0 1 18 6.6" />
      <path d="M5.2 4.2 L6 6.8 8.6 6.1 M18.8 4.2 L18 6.8 15.4 6.1" />
    </>
  ),
  disappear: <rect x="4" y="5" width="16" height="14" rx="2" strokeDasharray="3 2.2" />,
  fadeOut: (
    <>
      <rect x="4.5" y="6.5" width="4.6" height="11" rx="1" fill="currentColor" stroke="none" />
      <rect
        x="9.7"
        y="6.5"
        width="4.6"
        height="11"
        rx="1"
        fill="currentColor"
        stroke="none"
        opacity="0.5"
      />
      <rect
        x="14.9"
        y="6.5"
        width="4.6"
        height="11"
        rx="1"
        fill="currentColor"
        stroke="none"
        opacity="0.2"
      />
    </>
  ),
  flyOut: (
    <>
      <rect x="5.5" y="3.5" width="13" height="8" rx="1.5" />
      <path d="M12 14.2 V20.7 M8.8 17.5 L12 20.7 l3.2 -3.2" />
    </>
  ),
  wipeOut: (
    <>
      <rect x="3.5" y="6" width="17" height="12" rx="1.5" />
      <rect x="12.3" y="6" width="8.2" height="12" rx="1" fill="currentColor" stroke="none" />
      <path d="M10.7 12 H5.9 M8.1 9.8 L5.9 12 l2.2 2.2" />
    </>
  ),
  shrink: (
    <>
      <rect
        x="9.6"
        y="9.6"
        width="4.8"
        height="4.8"
        rx="1"
        fill="currentColor"
        stroke="none"
        transform="rotate(15 12 12)"
      />
      <path d="M4.5 4.5 L8.3 8.3 M8.3 5.1 V8.3 H5.1" />
      <path d="M19.5 19.5 L15.7 15.7 M15.7 18.9 V15.7 H18.9" />
    </>
  ),
  zoomOut: (
    <>
      <rect x="3.5" y="3.5" width="17" height="17" rx="1.5" strokeDasharray="2.6 2" />
      <path d="M5.6 5.6 L9.4 9.4 M9.4 6.2 V9.4 H6.2" />
      <path d="M18.4 18.4 L14.6 14.6 M14.6 17.8 V14.6 H17.8" />
    </>
  ),
  motionPath: (
    <>
      <path d="M4.5 6 C10 3, 14 9, 18.6 15.8" strokeDasharray="3 2.2" />
      <path d="M18.9 10.9 l0.5 5.4 -5.4 -0.6" />
    </>
  ),
  mediaPlay: (
    <>
      <circle cx="12" cy="12" r="8.5" />
      <path d="M10 8.5 L15.5 12 L10 15.5 Z" fill="currentColor" stroke="none" />
    </>
  ),
  mediaPause: (
    <>
      <circle cx="12" cy="12" r="8.5" />
      <path d="M9.6 8.5 V15.5 M14.4 8.5 V15.5" strokeWidth="2.2" />
    </>
  ),
  mediaStop: (
    <>
      <circle cx="12" cy="12" r="8.5" />
      <rect x="9" y="9" width="6" height="6" rx="0.8" fill="currentColor" stroke="none" />
    </>
  ),
}

export function AnimEffectIcon({ kind, size }: { kind: AnimEffectKind; size?: number }) {
  return <Svg size={size}>{ANIM_EFFECT_BODIES[kind]}</Svg>
}

export function IconTransNone(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.75" y="6" width="14.5" height="12" rx="2" />
      <path d="M6.5 16.5 17.5 7.5" />
    </Svg>
  )
}

export function IconTransMorph(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M4.75 9h11.5M13.5 6.25 16.25 9l-2.75 2.75" />
      <path d="M19.25 15H7.75M10.5 17.75 7.75 15l2.75-2.75" />
    </Svg>
  )
}

export function IconTransFade(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.75" y="4.75" width="11" height="9.5" rx="1.6" strokeDasharray="2.4 2.2" />
      <rect x="8.25" y="9.75" width="11" height="9.5" rx="1.6" />
    </Svg>
  )
}

export function IconTransPush(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.75" y="6" width="14.5" height="12" rx="2" />
      <path d="M12 15.5v-6M9.25 12.25 12 9.5l2.75 2.75" />
    </Svg>
  )
}

export function IconTransWipe(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.75" y="6" width="14.5" height="12" rx="2" />
      <path d="M7.5 12h6M11.25 9.75 13.5 12l-2.25 2.25" />
    </Svg>
  )
}

export function IconTransSplit(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.75" y="6" width="14.5" height="12" rx="2" />
      <path d="M12 8.5v7" />
      <path d="M9.5 12H7M8.25 10.75 7 12l1.25 1.25M14.5 12H17M15.75 10.75 17 12l-1.25 1.25" />
    </Svg>
  )
}

export function IconTransCircle(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="12" cy="12" r="7.25" />
      <circle cx="12" cy="12" r="3.25" />
    </Svg>
  )
}

export function IconTransCover(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M14.5 8.25V6.25a1.5 1.5 0 0 0-1.5-1.5H6.25a1.5 1.5 0 0 0-1.5 1.5V13a1.5 1.5 0 0 0 1.5 1.5h2" />
      <rect x="9.75" y="9.75" width="9.5" height="9.5" rx="1.6" />
    </Svg>
  )
}

export function IconTransPull(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.75" y="4.75" width="9.5" height="9.5" rx="1.6" />
      <path d="M9.5 15.75v2a1.5 1.5 0 0 0 1.5 1.5h6.75a1.5 1.5 0 0 0 1.5-1.5V11a1.5 1.5 0 0 0-1.5-1.5h-2" />
    </Svg>
  )
}

export function IconTransDissolve(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.75" y="6" width="14.5" height="12" rx="2" />
      <circle cx="9" cy="10" r="0.8" fill="currentColor" stroke="none" />
      <circle cx="13.75" cy="9.25" r="0.8" fill="currentColor" stroke="none" />
      <circle cx="15.75" cy="13.25" r="0.8" fill="currentColor" stroke="none" />
      <circle cx="8.25" cy="14" r="0.8" fill="currentColor" stroke="none" />
      <circle cx="12" cy="14.75" r="0.8" fill="currentColor" stroke="none" />
    </Svg>
  )
}

export function IconTransZoom(props: IconProps) {
  return <Lucide icon={Maximize2} size={props.size ?? 18} />
}

export function IconTransRandom(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="5" y="5" width="14" height="14" rx="2.5" />
      <circle cx="9.25" cy="9.25" r="1" fill="currentColor" stroke="none" />
      <circle cx="14.75" cy="9.25" r="1" fill="currentColor" stroke="none" />
      <circle cx="12" cy="12" r="1" fill="currentColor" stroke="none" />
      <circle cx="9.25" cy="14.75" r="1" fill="currentColor" stroke="none" />
      <circle cx="14.75" cy="14.75" r="1" fill="currentColor" stroke="none" />
    </Svg>
  )
}

export function IconAnimStar({ size = 18 }: IconProps) {
  return <Lucide icon={Star} size={size} />
}

export function IconAnimNone({ size = 18 }: IconProps) {
  return <Lucide icon={Ban} size={size} />
}

export function IconPathRight({ size = 18 }: IconProps) {
  return <Lucide icon={ArrowRight} size={size} />
}

export function IconPathDown({ size = 18 }: IconProps) {
  return <Lucide icon={ArrowDown} size={size} />
}

export function IconPathDiagonal({ size = 18 }: IconProps) {
  return <Lucide icon={ArrowDownRight} size={size} />
}

export function IconPathCircle({ size = 18 }: IconProps) {
  return <Lucide icon={RefreshCw} size={size} />
}

export function IconPathZigzag(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M4.75 15.5 8.75 9.5l3.75 5.5 4.25-6.25" />
      <path d="M17.5 12.9V8.25h-4.6" />
    </Svg>
  )
}

export function IconCrop({ size = 18 }: IconProps) {
  return <Lucide icon={Crop} size={size} />
}

export function IconNoneX({ size = 18 }: IconProps) {
  return <Lucide icon={X} size={size} />
}

export function IconRotateRight({ size = 18 }: IconProps) {
  return <Lucide icon={RotateCw} size={size} />
}

export function IconRotateLeft({ size = 18 }: IconProps) {
  return <Lucide icon={RotateCcw} size={size} />
}

export function IconReplacePicture({ size = 18 }: IconProps) {
  return <Lucide icon={ImagePlus} size={size} />
}
