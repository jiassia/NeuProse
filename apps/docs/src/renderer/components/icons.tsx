import type { ReactNode } from 'react'
import {
  AArrowDown,
  AArrowUp,
  AppWindow,
  ArrowDownAZ,
  CaseSensitive,
  PanelsTopBottom,
  PanelsTopLeft,
  PilcrowLeft,
  PilcrowRight,
  SquareCheckBig,
  Subscript,
  Superscript,
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  ArrowUpDown,
  BookOpen,
  Check,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Clipboard,
  Clock,
  Columns3,
  Copy,
  Crop,
  Droplets,
  Eraser,
  Eye,
  EyeOff,
  FileCheck2,
  FileOutput,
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
  KeyRound,
  Languages,
  Layers,
  LayoutGrid,
  Library,
  Link2,
  List,
  ListOrdered,
  ListTree,
  Lock,
  Mail,
  Maximize2,
  MessageSquare,
  MessageSquarePlus,
  MessagesSquare,
  Moon,
  MousePointer2,
  Omega,
  PaintBucket,
  PaintRoller,
  Palette,
  PanelBottom,
  Quote,
  PanelLeft,
  PanelLeftClose,
  PanelTop,
  Paperclip,
  PenTool,
  Pencil,
  Pilcrow,
  Plus,
  Proportions,
  Redo2,
  RefreshCw,
  Replace,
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
  Sparkles,
  SpellCheck,
  SplitSquareHorizontal,
  Square,
  SwatchBook,
  Table,
  TextCursorInput,
  Trash2,
  Type,
  Undo2,
  Wand2,
  WrapText,
  X,
  ZoomIn,
  ZoomOut,
  BarChart3,
  AlertCircle,
} from 'lucide-react'

interface IconProps {
  size?: number
}

function Lucide({ icon: Comp, size = 18 }: { icon: typeof Save; size?: number }) {
  return <Comp size={size} strokeWidth={1.75} aria-hidden />
}

function pinnedStroke(size: number, paint?: number): number {
  const painted = paint ?? (size >= 20 ? 1.5 : size >= 13 ? 1.25 : 1.1)
  return (painted * 16) / size
}

function Svg({ size = 20, paint, children }: IconProps & { paint?: number; children: ReactNode }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 16 16"
      fill="none"
      stroke="currentColor"
      strokeWidth={pinnedStroke(size, paint)}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {children}
    </svg>
  )
}

export function IconBullets({ size = 18 }: IconProps) {
  return <Lucide icon={List} size={size} />
}

export function IconNumbered({ size = 18 }: IconProps) {
  return <Lucide icon={ListOrdered} size={size} />
}

export function IconMultilevel({ size = 18 }: IconProps) {
  return <Lucide icon={ListTree} size={size} />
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

export function IconAlignCenter({ size = 18 }: IconProps) {
  return <Lucide icon={AlignCenter} size={size} />
}

export function IconAlignRight({ size = 18 }: IconProps) {
  return <Lucide icon={AlignRight} size={size} />
}

export function IconAlignJustify({ size = 18 }: IconProps) {
  return <Lucide icon={AlignJustify} size={size} />
}

export function IconDirLtr(props: IconProps) {
  return <Lucide icon={PilcrowRight} size={props.size ?? 20} />
}

export function IconDirRtl(props: IconProps) {
  return <Lucide icon={PilcrowLeft} size={props.size ?? 20} />
}

export function IconLineSpacing({ size = 18 }: IconProps) {
  return <Lucide icon={ArrowUpDown} size={size} />
}

export function IconClearFormat({ size = 18 }: IconProps) {
  return <Lucide icon={Eraser} size={size} />
}

function LetterA({ dx = 0 }: { dx?: number }) {
  return <path d={`M${2.43 + dx} 12.5 ${5.67 + dx} 4l3.25 8.5M${3.55 + dx} 9.56h4.24`} />
}

export function IconGrowFont(props: IconProps) {
  return <Lucide icon={AArrowUp} size={props.size ?? 20} />
}

export function IconShrinkFont(props: IconProps) {
  return <Lucide icon={AArrowDown} size={props.size ?? 20} />
}

export function IconChangeCase(props: IconProps) {
  return <Lucide icon={CaseSensitive} size={props.size ?? 20} />
}

export function IconFontColorA(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <LetterA dx={2.33} />
    </Svg>
  )
}

export function IconSuperscript(props: IconProps) {
  return <Lucide icon={Superscript} size={props.size ?? 20} />
}

export function IconSubscript(props: IconProps) {
  return <Lucide icon={Subscript} size={props.size ?? 20} />
}

export function IconHighlight({ size = 18 }: IconProps) {
  return <Lucide icon={Highlighter} size={size} />
}

const PAGE = <path d="M4.92 3h4.62l1.93 1.93v8.09h-6.55z" />

function TextGlyph({
  x,
  y,
  s,
  children,
  bold,
}: {
  x: number
  y: number
  s: number
  children: string
  bold?: boolean
}) {
  return (
    <text
      x={x}
      y={y}
      fontSize={s}
      fill="currentColor"
      stroke="none"
      fontFamily="var(--as-font-ui)"
      fontWeight={bold ? 700 : 400}
    >
      {children}
    </text>
  )
}

export function IconPaste({ size = 18 }: IconProps) {
  return <Lucide icon={Clipboard} size={size} />
}

const PASTE_BOARD = (
  <>
    <path d="M 5.43 12.11 H 3.93 C 3.23 12.11 2.67 11.54 2.67 10.84 V 4.53 C 2.67 3.83 3.23 3.26 3.93 3.26 H 4.88 M 11.51 5.16 V 4.53 C 11.51 3.83 10.94 3.26 10.25 3.26 H 9.3" />
    <rect x="5.19" y="2" width="3.79" height="1.89" rx="0.63" />
    <path d="M 12.14 5.16 H 6.46 C 5.76 5.16 5.19 5.72 5.19 6.42 V 12.74 C 5.19 13.43 5.76 14 6.46 14 H 12.14 C 12.84 14 13.4 13.43 13.4 12.74 V 6.42 C 13.4 5.72 12.84 5.16 12.14 5.16 Z" />
  </>
)

export function IconPasteSource(props: IconProps) {
  return (
    <Svg {...props}>
      {PASTE_BOARD}
      <path d="M 11.6 6.9 L 8.6 9.9 M 8.6 9.9 C 7.6 9.9 7.1 10.6 7.1 11.7 C 7.9 11.9 9 11.6 9.2 10.5" />
    </Svg>
  )
}

export function IconPasteMerge(props: IconProps) {
  return (
    <Svg {...props}>
      {PASTE_BOARD}
      <path d="M 7 7.2 L 9.3 9.5 L 7 11.8 M 11.6 7.2 L 9.3 9.5 L 11.6 11.8" />
    </Svg>
  )
}

export function IconPasteText(props: IconProps) {
  return (
    <Svg {...props}>
      {PASTE_BOARD}
      <path d="M 7.2 12 L 9.3 7 L 11.4 12 M 7.9 10.4 H 10.7" />
    </Svg>
  )
}

export function IconCut({ size = 18 }: IconProps) {
  return <Lucide icon={Scissors} size={size} />
}

export function IconCopy({ size = 18 }: IconProps) {
  return <Lucide icon={Copy} size={size} />
}

export function IconFormatPainter({ size = 18 }: IconProps) {
  return <Lucide icon={PaintRoller} size={size} />
}

export function IconTable({ size = 18 }: IconProps) {
  return <Lucide icon={Table} size={size} />
}

export function IconPicture({ size = 18 }: IconProps) {
  return <Lucide icon={LucideImage} size={size} />
}

export function IconRemoveBg(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.85" width="9.96" height="8.3" rx="0.66" strokeDasharray="2.2 1.6" />
      <circle cx="8" cy="6.92" r="1.41" />
      <path d="M 5.43 12.15 c 0.33 -1.91 1.41 -2.9 2.57 -2.9 s 2.24 1 2.57 2.91" />
    </Svg>
  )
}

export function IconCrop({ size = 18 }: IconProps) {
  return <Lucide icon={Crop} size={size} />
}

export function IconRotateRight({ size = 18 }: IconProps) {
  return <Lucide icon={RotateCw} size={size} />
}

export function IconRotateLeft({ size = 18 }: IconProps) {
  return <Lucide icon={RotateCcw} size={size} />
}

export function IconFlipH({ size = 18 }: IconProps) {
  return <Lucide icon={FlipHorizontal2} size={size} />
}

export function IconFlipV({ size = 18 }: IconProps) {
  return <Lucide icon={FlipVertical2} size={size} />
}

export function IconReplacePicture({ size = 18 }: IconProps) {
  return <Lucide icon={ImagePlus} size={size} />
}

export function IconChart({ size = 18 }: IconProps) {
  return <Lucide icon={BarChart3} size={size} />
}

export function IconShapes({ size = 18 }: IconProps) {
  return <Lucide icon={Shapes} size={size} />
}

export function IconSearch({ size = 18 }: IconProps) {
  return <Lucide icon={Search} size={size} />
}

export function IconLink({ size = 18 }: IconProps) {
  return <Lucide icon={Link2} size={size} />
}

export function IconComment({ size = 18 }: IconProps) {
  return <Lucide icon={MessageSquarePlus} size={size} />
}

export function IconCommentPrev(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 2.99 3.91 h 10.01 v 6.83 h -5.46 L 4.81 13.46 v -2.73 h -1.82 z" />
      <path d="M 9 5.5 L 7 7.33 L 9 9.15" />
    </Svg>
  )
}

export function IconCommentNext(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 2.99 3.91 h 10.01 v 6.83 h -5.46 L 4.81 13.46 v -2.73 h -1.82 z" />
      <path d="M 7 5.5 L 9 7.33 L 7 9.15" />
    </Svg>
  )
}

export function IconComments({ size = 18 }: IconProps) {
  return <Lucide icon={MessagesSquare} size={size} />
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

export function IconTableDelete(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.26" y="3.62" width="8.03" height="7.3" rx="0.58" />
      <path
        d="M 3.26 6.03 h 8.03 M 3.26 8.51 h 8.03 M 5.96 3.62 v 7.3 M 8.58 3.62 v 7.3"
        strokeWidth="1"
      />
      <path d="M 9.17 9.17 h 4.09 v 4.09 H 9.17 z" fill="var(--surface, #fff)" stroke="none" />
      <path d="m 9.97 9.97 2.63 2.63 M 12.6 9.97 l -2.63 2.63" strokeWidth="1" />
    </Svg>
  )
}

export function IconAutoFit(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.1" y="4" width="9.8" height="8" rx="0.65" />
      <path d="M 6.35 4 v 8 M 9.65 4 v 8 M 3.1 8 h 9.8" strokeWidth="1" />
      <path d="M 1.35 8 h 2.6 M 1.35 8 l 1 -1 M 1.35 8 l 1 1" />
      <path d="M 14.65 8 h -2.6 M 14.65 8 l -1 -1 M 14.65 8 l -1 1" />
    </Svg>
  )
}

export function IconRepeatHeader(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.45" width="8.8" height="9.1" rx="0.65" />
      <path d="M 3 6.2 h 8.8 M 3 9.35 h 8.8 M 7.4 3.45 v 9.1" strokeWidth="1" />
      <path d="M 3.6 4.8 h 7.6" strokeWidth="1.5" />
      <path d="M 11.35 10.15 a 2.15 2.15 0 1 1 -0.5 2.25" />
      <path d="m 10.2 10.15 1.3 -0.05 -0.35 1.22" />
    </Svg>
  )
}

export function IconTableProperties(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.85" y="3.2" width="7.7" height="9.6" rx="0.65" />
      <path d="M 2.85 6.4 h 7.7 M 2.85 9.6 h 7.7 M 6.7 3.2 v 9.6" strokeWidth="1" />
      <path d="M 11.7 5.15 h 2.15 M 11.7 8 h 2.15 M 11.7 10.85 h 2.15" />
      <circle cx="12.35" cy="5.15" r="0.55" fill="currentColor" stroke="none" />
      <circle cx="13.15" cy="8" r="0.55" fill="currentColor" stroke="none" />
      <circle cx="12.65" cy="10.85" r="0.55" fill="currentColor" stroke="none" />
    </Svg>
  )
}

export function IconRowInsertAbove(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 8 6.18 V 2.98 M 6.63 4.35 8 2.98 l 1.37 1.37" />
      <rect x="3.44" y="7.62" width="9.12" height="5.32" rx="0.61" />
      <path d="M 3.44 10.28 h 9.12 M 8 7.62 v 5.32" strokeWidth="1" />
    </Svg>
  )
}

export function IconRowInsertBelow(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.44" y="3.06" width="9.12" height="5.32" rx="0.61" />
      <path d="M 3.44 5.72 h 9.12 M 8 3.06 v 5.32" strokeWidth="1" />
      <path d="M 8 9.82 v 3.19 M 6.63 11.65 8 13.02 l 1.37 -1.37" />
    </Svg>
  )
}

export function IconColInsertLeft(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 6.18 8 H 2.98 M 4.35 6.63 2.98 8 l 1.37 1.37" />
      <rect x="7.62" y="3.44" width="5.32" height="9.12" rx="0.61" />
      <path d="M 10.28 3.44 v 9.12 M 7.62 8 h 5.32" strokeWidth="1" />
    </Svg>
  )
}

export function IconColInsertRight(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.06" y="3.44" width="5.32" height="9.12" rx="0.61" />
      <path d="M 5.72 3.44 v 9.12 M 3.06 8 h 5.32" strokeWidth="1" />
      <path d="M 9.82 8 h 3.19 M 11.65 6.63 13.02 8 l -1.37 1.37" />
    </Svg>
  )
}

export function IconMergeCells(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="4.15" width="10.01" height="7.7" rx="0.62" />
      <path d="M 8 4.15 v 1.54 M 8 10.31 v 1.54" strokeWidth="1" />
      <path d="M 4.46 8 h 2.31 M 5.77 7 6.77 8 5.77 9" />
      <path d="M 11.54 8 h -2.31 M 10.23 7 9.23 8 l 1 1" />
    </Svg>
  )
}

export function IconSplitCells(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="4.15" width="10.01" height="7.7" rx="0.62" />
      <path d="M 8 4.15 v 7.7" strokeWidth="1" />
      <path d="M 6.92 8 h -2.31 M 5.61 7 4.61 8 l 1 1" />
      <path d="M 9.08 8 h 2.31 M 10.39 7 11.39 8 l -1 1" />
    </Svg>
  )
}

export function IconRowDelete(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.44" width="9.96" height="9.13" rx="0.66" />
      <path d="M 3.02 6.51 h 9.96 M 3.02 9.49 h 9.96" strokeWidth="1" />
      <path d="m 6.01 6.92 3.98 2.16 M 9.99 6.92 6.01 9.08" />
    </Svg>
  )
}

export function IconColDelete(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.44" y="3.02" width="9.13" height="9.96" rx="0.66" />
      <path d="M 6.51 3.02 v 9.96 M 9.49 3.02 v 9.96" strokeWidth="1" />
      <path d="m 6.92 6.01 2.16 3.98 M 9.08 6.01 6.92 9.99" />
    </Svg>
  )
}

export function IconCellAlignTop(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.44" width="9.96" height="9.13" rx="0.66" />
      <path d="M 5.1 5.68 h 5.81 M 5.1 7.5 h 3.74" />
    </Svg>
  )
}

export function IconCellAlignMiddle(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.44" width="9.96" height="9.13" rx="0.66" />
      <path d="M 5.1 7.09 h 5.81 M 5.1 8.91 h 3.74" />
    </Svg>
  )
}

export function IconCellAlignBottom(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.44" width="9.96" height="9.13" rx="0.66" />
      <path d="M 5.1 8.5 h 5.81 M 5.1 10.32 h 3.74" />
    </Svg>
  )
}

export function IconBorderAll(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.02" width="9.96" height="9.96" rx="0.42" />
      <path d="M 3.02 8 h 9.96 M 8 3.02 v 9.96" />
    </Svg>
  )
}

export function IconBorderOuter(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.02" width="9.96" height="9.96" rx="0.42" />
      <path
        d="M 3.02 8 h 9.96 M 8 3.02 v 9.96"
        strokeWidth="1"
        strokeDasharray="1.5 1.7"
        opacity="0.55"
      />
    </Svg>
  )
}

export function IconBorderInner(props: IconProps) {
  return (
    <Svg {...props}>
      <rect
        x="3.02"
        y="3.02"
        width="9.96"
        height="9.96"
        rx="0.42"
        strokeWidth="1"
        strokeDasharray="1.5 1.7"
        opacity="0.55"
      />
      <path d="M 3.02 8 h 9.96 M 8 3.02 v 9.96" />
    </Svg>
  )
}

export function IconBorderNone(props: IconProps) {
  return (
    <Svg {...props}>
      <rect
        x="3.02"
        y="3.02"
        width="9.96"
        height="9.96"
        rx="0.42"
        strokeWidth="1"
        strokeDasharray="1.5 1.7"
        opacity="0.55"
      />
      <path
        d="M 3.02 8 h 9.96 M 8 3.02 v 9.96"
        strokeWidth="1"
        strokeDasharray="1.5 1.7"
        opacity="0.55"
      />
    </Svg>
  )
}

function IconBorderDashedFrame() {
  return (
    <rect
      x="3.02"
      y="3.02"
      width="9.96"
      height="9.96"
      rx="0.42"
      strokeWidth="1"
      strokeDasharray="1.5 1.7"
      opacity="0.55"
    />
  )
}

export function IconBorderTop(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 3.02 h 9.96" />
    </Svg>
  )
}

export function IconBorderBottom(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 12.98 h 9.96" />
    </Svg>
  )
}

export function IconBorderLeft(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 3.02 v 9.96" />
    </Svg>
  )
}

export function IconBorderRight(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 12.98 3.02 v 9.96" />
    </Svg>
  )
}

export function IconBorderInsideH(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 8 h 9.96" />
    </Svg>
  )
}

export function IconBorderInsideV(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 8 3.02 v 9.96" />
    </Svg>
  )
}

export function IconBorderDiagonalDown(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 3.02 L 12.98 12.98" />
    </Svg>
  )
}

export function IconBorderDiagonalUp(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 12.98 L 12.98 3.02" />
    </Svg>
  )
}

export function IconTheme(props: IconProps) {
  return (
    <Svg {...props}>
      <TextGlyph x={1.5} y={11.5} s={11}>
        A
      </TextGlyph>
      <TextGlyph x={8.5} y={11.5} s={8}>
        a
      </TextGlyph>
      <path d="M2.5 13.8h11" strokeWidth="1" />
    </Svg>
  )
}

export function IconThemeFonts(props: IconProps) {
  return (
    <Svg {...props}>
      <TextGlyph x={2} y={12} s={11}>
        F
      </TextGlyph>
      <path d="M9.5 12 12 4.5 14.5 12M10.3 9.6h3.4" strokeWidth="1" />
    </Svg>
  )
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

export function IconOrientation(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.2" y="4.8" width="6" height="8" rx="0.64" />
      <rect x="6" y="7.6" width="7.2" height="5.2" rx="0.64" fill="var(--surface, #fff)" />
      <path d="M 10.4 3.36 a 4 4 0 0 1 2.4 2.08 M 12.8 3.6 v 2 h -2" strokeWidth="1" />
    </Svg>
  )
}

export function IconPageSize({ size = 18 }: IconProps) {
  return <Lucide icon={Proportions} size={size} />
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

export function IconFootnote(props: IconProps) {
  return (
    <Svg {...props}>
      <TextGlyph x={1.5} y={12} s={9}>
        AB
      </TextGlyph>
      <TextGlyph x={11.5} y={8} s={7} bold>
        1
      </TextGlyph>
    </Svg>
  )
}

export function IconEndnote(props: IconProps) {
  return (
    <Svg {...props}>
      <TextGlyph x={1.5} y={12} s={9}>
        AB
      </TextGlyph>
      <TextGlyph x={11.3} y={8} s={7} bold>
        n
      </TextGlyph>
    </Svg>
  )
}

export function IconCitation({ size = 18 }: IconProps) {
  return <Lucide icon={Quote} size={size} />
}

export function IconBook({ size = 18 }: IconProps) {
  return <Lucide icon={BookOpen} size={size} />
}

export function IconCaption(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.02 5.1 h 7.06 L 12.98 8 l -2.9 2.91 H 3.02 z" />
      <circle cx="5.51" cy="8" r="0.75" fill="currentColor" stroke="none" />
    </Svg>
  )
}

export function IconIndex(props: IconProps) {
  return (
    <Svg {...props}>
      <TextGlyph x={1.8} y={6.5} s={6.5}>
        A
      </TextGlyph>
      <TextGlyph x={1.8} y={13.5} s={6.5}>
        B
      </TextGlyph>
      <path d="M8 4.5h6M8 8h6M8 11.5h6" />
    </Svg>
  )
}

export function IconWordCount(props: IconProps) {
  return (
    <Svg {...props}>
      <TextGlyph x={1.6} y={8} s={8}>
        123
      </TextGlyph>
      <path d="M2 11h12M2 13.5h8" />
    </Svg>
  )
}

export function IconSpellcheck({ size = 18 }: IconProps) {
  return <Lucide icon={SpellCheck} size={size} />
}

export function IconSparkle({ size = 18 }: IconProps) {
  return <Lucide icon={Sparkles} size={size} />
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

export function IconKey({ size = 18 }: IconProps) {
  return <Lucide icon={KeyRound} size={size} />
}

export function IconEye({ size = 18 }: IconProps) {
  return <Lucide icon={Eye} size={size} />
}

export function IconEyeOff({ size = 18 }: IconProps) {
  return <Lucide icon={EyeOff} size={size} />
}

export function IconAlert({ size = 18 }: IconProps) {
  return <Lucide icon={AlertCircle} size={size} />
}

export function IconZoom({ size = 18 }: IconProps) {
  return <Lucide icon={Search} size={size} />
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

export function IconWholePage({ size = 18 }: IconProps) {
  return <Lucide icon={FileText} size={size} />
}

export function IconMultiPage({ size = 18 }: IconProps) {
  return <Lucide icon={LayoutGrid} size={size} />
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
  return <Lucide icon={FileText} size={size} />
}

export function IconWebLayout({ size = 18 }: IconProps) {
  return <Lucide icon={Frame} size={size} />
}

export function IconGridlines({ size = 18 }: IconProps) {
  return <Lucide icon={Grid3X3} size={size} />
}

export function IconNewWindow(props: IconProps) {
  return <Lucide icon={AppWindow} size={props.size ?? 20} />
}

export function IconArrangeAll(props: IconProps) {
  return <Lucide icon={PanelsTopBottom} size={props.size ?? 20} />
}

export function IconSwitchWindows(props: IconProps) {
  return <Lucide icon={PanelsTopLeft} size={props.size ?? 20} />
}

export function IconPosition(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3" width="10.01" height="10.01" rx="0.77" />
      <rect x="5.69" y="5.69" width="4.62" height="4.62" />
    </Svg>
  )
}

export function IconWrapText(props: IconProps) {
  return <Lucide icon={WrapText} size={props.size ?? 20} />
}

export function IconBringForward(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 5.69 5.69 8 3.38 10.31 5.69" />
      <rect x="3" y="8" width="10.01" height="4.62" rx="0.62" />
    </Svg>
  )
}

export function IconBringToFront(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 5.69 6.46 8 4.15 10.31 6.46 M 5.69 3.38 8 1.08 10.31 3.38" />
      <rect x="3" y="9.23" width="10.01" height="3.38" rx="0.62" />
    </Svg>
  )
}

export function IconSendBackward(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.38" width="10.01" height="4.62" rx="0.62" />
      <path d="M 5.69 10.31 8 12.62 10.31 10.31" />
    </Svg>
  )
}

export function IconSendToBack(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.38" width="10.01" height="3.38" rx="0.62" />
      <path d="M 5.69 9.54 8 11.85 10.31 9.54 M 5.69 12.62 8 14.92 10.31 12.62" />
    </Svg>
  )
}

export function IconDoc(props: IconProps) {
  return <Lucide icon={FileText} size={props.size ?? 20} />
}

export function IconSend(props: IconProps) {
  return <Lucide icon={Send} size={props.size ?? 20} />
}

export function IconStop(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3" width="10" height="10" rx="1.88" fill="currentColor" stroke="none" />
    </Svg>
  )
}

export function IconGear(props: IconProps) {
  return <Lucide icon={Settings} size={props.size ?? 20} />
}

export function IconSidebarCollapse({ size = 20 }: IconProps) {
  return <Lucide icon={PanelLeftClose} size={size} />
}

export function IconClock(props: IconProps) {
  return <Lucide icon={Clock} size={props.size ?? 20} />
}

export function IconPaperclip(props: IconProps) {
  return <Lucide icon={Paperclip} size={props.size ?? 20} />
}

export function IconNewChat(props: IconProps) {
  return <Lucide icon={MessageSquarePlus} size={props.size ?? 20} />
}

function SvgRatio({ size = 24, children }: IconProps & { children: ReactNode }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.5}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {children}
    </svg>
  )
}

export function IconSave({ size = 18 }: IconProps) {
  return <Lucide icon={Save} size={size} />
}

export function IconUndo({ size = 18 }: IconProps) {
  return <Lucide icon={Undo2} size={size} />
}

export function IconRedo({ size = 18 }: IconProps) {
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

export function IconEraser({ size = 18 }: IconProps) {
  return <Lucide icon={Eraser} size={size} />
}

export function IconTextBox({ size = 18 }: IconProps) {
  return <Lucide icon={TextCursorInput} size={size} />
}

export function IconWordArt(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M8 3 3.5 13h2.3l1-2.5h2.4l1 2.5h2.3L8 3Z" />
      <path d="M5.6 9.2h4.8" />
    </Svg>
  )
}

export function IconPencil(props: IconProps) {
  return <Lucide icon={Pencil} size={props.size ?? 20} />
}

export function IconTrash(props: IconProps) {
  return <Lucide icon={Trash2} size={props.size ?? 20} />
}

export function IconCaret({ size = 12 }: IconProps) {
  return <ChevronDown className="rb-caret-svg" size={size} strokeWidth={2} aria-hidden />
}

export function IconPalette({ size = 18 }: IconProps) {
  return <Lucide icon={Palette} size={size} />
}

export function IconSort(props: IconProps) {
  return <Lucide icon={ArrowDownAZ} size={props.size ?? 20} />
}

export function IconPilcrow({ size = 18 }: IconProps) {
  return <Lucide icon={Pilcrow} size={size} />
}

export function IconShading({ size = 18 }: IconProps) {
  return <Lucide icon={PaintBucket} size={size} />
}

export function IconCheck({ size = 18 }: IconProps) {
  return <Lucide icon={Check} size={size} />
}

export function IconCheckbox(props: IconProps) {
  return <Lucide icon={Square} size={props.size ?? 20} />
}

export function IconCheckboxChecked(props: IconProps) {
  return <Lucide icon={SquareCheckBig} size={props.size ?? 20} />
}

export function IconStyles(props: IconProps) {
  return (
    <Svg {...props} paint={1.3}>
      <path d="M 1.6 13.4 5.6 2.6 l 4 10.8 M 3 9.6 h 5.2" />
      <path d="M 9.6 12.2 l 4.3 -4.3 1.3 1.3 -4.3 4.3 q -1 0.9 -2.3 0.5 q 0.3 -1.1 1 -1.8 z" />
    </Svg>
  )
}

export function IconStylesPane(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2" y="2.5" width="12" height="11" rx="1" />
      <path d="M 4 10.6 5.9 5.6 7.8 10.6 M 4.7 9 7.1 9" />
      <path d="M 9.6 6 12.2 6 M 9.6 8.2 12.2 8.2 M 9.6 10.4 12.2 10.4" />
    </Svg>
  )
}

export function IconClose({ size = 18 }: IconProps) {
  return <Lucide icon={X} size={size} />
}

export function IconReplace({ size = 18 }: IconProps) {
  return <Lucide icon={Replace} size={size} />
}

export function IconSelectAll({ size = 18 }: IconProps) {
  return <Lucide icon={Square} size={size} />
}

export function IconConvert({ size = 18 }: IconProps) {
  return <Lucide icon={FileOutput} size={size} />
}

export function IconMail({ size = 18 }: IconProps) {
  return <Lucide icon={Mail} size={size} />
}

export function IconMergeField(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 6.4 4.2 3.6 8l2.8 3.8" />
      <path d="M 11.2 4.2 14 8l-2.8 3.8" />
    </Svg>
  )
}

export function IconChevronLeft({ size = 18 }: IconProps) {
  return <Lucide icon={ChevronLeft} size={size} />
}

export function IconChevronRight({ size = 18 }: IconProps) {
  return <Lucide icon={ChevronRight} size={size} />
}
