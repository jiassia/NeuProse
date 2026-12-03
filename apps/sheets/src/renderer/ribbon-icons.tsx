import type { ReactElement, ReactNode } from 'react'
import {
  AArrowDown,
  AArrowUp,
  Accessibility,
  AlignCenter,
  AlignCenterHorizontal,
  AlignLeft,
  AlignRight,
  AlertTriangle,
  AppWindow,
  AreaChart,
  ArrowDown,
  ArrowDownAZ,
  ArrowDownToLine,
  ArrowDownUp,
  ArrowLeft,
  ArrowLeftRight,
  ArrowRight,
  ArrowUp,
  ArrowUpAZ,
  ArrowUpDown,
  ArrowUpToLine,
  Ban,
  BarChart2,
  BarChart3,
  BarChartHorizontal,
  BookOpen,
  BringToFront,
  Calculator,
  Check,
  CheckSquare,
  ChevronDown,
  CircleDot,
  CirclePlus,
  Clipboard,
  ClipboardList,
  Clock,
  Columns2,
  Columns3,
  Copy,
  Crosshair,
  Database,
  Delete,
  DollarSign,
  Ellipsis,
  Eye,
  FileText,
  Filter,
  FilterX,
  Frame,
  FunctionSquare,
  Globe,
  Grid3X3,
  HelpCircle,
  Hexagon,
  Image as LucideImage,
  IndentDecrease,
  IndentIncrease,
  KeyRound,
  Languages,
  Lightbulb,
  LineChart,
  Link2,
  Lock,
  LockOpen,
  MessageSquarePlus,
  MinusSquare,
  Omega,
  PaintBucket,
  PaintRoller,
  Palette,
  Pencil,
  PieChart,
  Play,
  Proportions,
  Radar,
  Redo2,
  RefreshCw,
  Rows3,
  Save,
  SaveAll,
  ScatterChart,
  Scissors,
  Search,
  SendToBack,
  Shapes,
  Sigma,
  Snowflake,
  Sparkles,
  SplitSquareHorizontal,
  Square,
  SquareDashed,
  Subscript,
  Superscript,
  Table,
  Tag,
  TextCursorInput,
  Trash2,
  TrendingUp,
  Type,
  Undo2,
  WrapText,
  X,
  Zap,
  type LucideIcon,
} from 'lucide-react'

function Lucide({
  icon: Comp,
  size = 18,
  className,
}: {
  icon: LucideIcon
  size?: number
  className?: string
}): ReactElement {
  return <Comp className={className} size={size} strokeWidth={1.75} aria-hidden="true" />
}

export function CaretIcon(): ReactElement {
  return <ChevronDown className="chev" size={12} strokeWidth={2} aria-hidden="true" />
}

function BorderSvg({ children }: { children: ReactNode }): ReactElement {
  return (
    <svg
      className="border-icon"
      width="16"
      height="16"
      viewBox="0 0 16 16"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.35"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      {children}
    </svg>
  )
}

function BorderDashedFrame(): ReactElement {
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

export function BorderAllIcon(): ReactElement {
  return (
    <BorderSvg>
      <rect x="3.02" y="3.02" width="9.96" height="9.96" rx="0.42" />
      <path d="M 3.02 8 h 9.96 M 8 3.02 v 9.96" />
    </BorderSvg>
  )
}

export function BorderOuterIcon(): ReactElement {
  return (
    <BorderSvg>
      <rect x="3.02" y="3.02" width="9.96" height="9.96" rx="0.42" />
      <path
        d="M 3.02 8 h 9.96 M 8 3.02 v 9.96"
        strokeWidth="1"
        strokeDasharray="1.5 1.7"
        opacity="0.55"
      />
    </BorderSvg>
  )
}

export function BorderThickOuterIcon(): ReactElement {
  return (
    <BorderSvg>
      <rect x="3.22" y="3.22" width="9.56" height="9.56" rx="0.42" strokeWidth="2.1" />
      <path
        d="M 3.02 8 h 9.96 M 8 3.02 v 9.96"
        strokeWidth="1"
        strokeDasharray="1.5 1.7"
        opacity="0.55"
      />
    </BorderSvg>
  )
}

export function BorderTopIcon(): ReactElement {
  return (
    <BorderSvg>
      <BorderDashedFrame />
      <path d="M 3.02 3.02 h 9.96" />
    </BorderSvg>
  )
}

export function BorderBottomIcon(): ReactElement {
  return (
    <BorderSvg>
      <BorderDashedFrame />
      <path d="M 3.02 12.98 h 9.96" />
    </BorderSvg>
  )
}

export function BorderLeftIcon(): ReactElement {
  return (
    <BorderSvg>
      <BorderDashedFrame />
      <path d="M 3.02 3.02 v 9.96" />
    </BorderSvg>
  )
}

export function BorderRightIcon(): ReactElement {
  return (
    <BorderSvg>
      <BorderDashedFrame />
      <path d="M 12.98 3.02 v 9.96" />
    </BorderSvg>
  )
}

export function BorderNoneIcon(): ReactElement {
  return (
    <BorderSvg>
      <BorderDashedFrame />
      <path
        d="M 3.02 8 h 9.96 M 8 3.02 v 9.96"
        strokeWidth="1"
        strokeDasharray="1.5 1.7"
        opacity="0.55"
      />
    </BorderSvg>
  )
}

export function SaveIcon(): ReactElement {
  return <Lucide icon={Save} size={16} />
}

export function SaveAsIcon(): ReactElement {
  return <Lucide icon={SaveAll} size={16} />
}

export function UndoIcon(): ReactElement {
  return <Lucide icon={Undo2} size={16} />
}

export function RedoIcon(): ReactElement {
  return <Lucide icon={Redo2} size={16} />
}

const SPARKLE_ICON = <Lucide icon={Sparkles} size={18} />
const CLOCK_ICON = <Lucide icon={Clock} size={18} />
const REFRESH_ICON = <Lucide icon={RefreshCw} size={18} />

export const RIBBON_GLYPH_ICONS: Record<string, ReactElement> = {

  '≡': <Lucide icon={AlignLeft} size={16} />,
  '≣': <Lucide icon={AlignCenter} size={16} />,
  'lines-right': <Lucide icon={AlignRight} size={16} />,
  '⤒': <Lucide icon={ArrowUpToLine} size={16} />,
  '⤓': <Lucide icon={ArrowDownToLine} size={16} />,
  wrap: <Lucide icon={WrapText} size={16} />,
  '⇤': <Lucide icon={IndentDecrease} size={16} />,
  '⇥': <Lucide icon={IndentIncrease} size={16} />,

  '▮▬': <Lucide icon={BarChart3} size={18} />,
  'chart-hbar': <Lucide icon={BarChartHorizontal} size={18} />,
  'chart-line': <Lucide icon={LineChart} size={18} />,
  '◪': <Lucide icon={AreaChart} size={18} />,
  '◔': <Lucide icon={PieChart} size={18} />,
  '∴': <Lucide icon={ScatterChart} size={18} />,
  asterisk: <Lucide icon={Radar} size={18} />,
  '◍': <Lucide icon={PieChart} size={18} />,
  '𝄜': <Lucide icon={BarChart2} size={18} />,

  clipboard: <Lucide icon={Clipboard} size={20} />,
  'paste-special': <Lucide icon={ClipboardList} size={16} />,
  cut: <Lucide icon={Scissors} size={16} />,
  '⧉': <Lucide icon={Copy} size={16} />,
  brush: <Lucide icon={PaintRoller} size={16} />,

  search: <Lucide icon={Search} size={18} />,
  '▽': <Lucide icon={Filter} size={18} />,
  '⊘': <Lucide icon={FilterX} size={18} />,
  '⌖': <Lucide icon={Crosshair} size={18} />,

  comment: <Lucide icon={MessageSquarePlus} size={18} />,
  trash: <Lucide icon={Trash2} size={18} />,
  check: <Lucide icon={Check} size={18} />,
  checkbox: <Lucide icon={CheckSquare} size={18} />,
  warning: <Lucide icon={AlertTriangle} size={18} />,
  question: <Lucide icon={HelpCircle} size={18} />,
  bulb: <Lucide icon={Lightbulb} size={18} />,
  glasses: <Lucide icon={Eye} size={18} />,
  pen: <Lucide icon={Pencil} size={18} />,

  'chart-bar': <Lucide icon={BarChart3} size={18} />,
  'chart-trend': <Lucide icon={TrendingUp} size={18} />,
  '〜': <Lucide icon={TrendingUp} size={18} />,
  '✦': SPARKLE_ICON,
  '✧': SPARKLE_ICON,
  '∑': <Lucide icon={Sigma} size={18} />,
  Σ: <Lucide icon={Sigma} size={18} />,
  abacus: <Lucide icon={Calculator} size={18} />,

  '▦': <Lucide icon={Grid3X3} size={18} />,
  '⊞': <Lucide icon={Table} size={18} />,
  '▤': <Lucide icon={Rows3} size={18} />,
  '⊟': <Lucide icon={MinusSquare} size={18} />,
  '⊕': <Lucide icon={CirclePlus} size={18} />,
  '⊙': <Lucide icon={CircleDot} size={18} />,
  '⿴': <Lucide icon={Frame} size={18} />,
  '⤢': <Lucide icon={Proportions} size={18} />,
  '▭': <Lucide icon={FileText} size={18} />,
  '⬚': <Lucide icon={SquareDashed} size={18} />,
  '┆': <Lucide icon={SplitSquareHorizontal} size={18} />,
  freeze: <Lucide icon={Snowflake} size={18} />,

  palette: <Lucide icon={Palette} size={18} />,
  picture: <Lucide icon={LucideImage} size={18} />,
  '◇': <Lucide icon={Shapes} size={18} />,
  link: <Lucide icon={Link2} size={18} />,
  page: <Lucide icon={FileText} size={18} />,
  note: <Lucide icon={FileText} size={18} />,
  book: <Lucide icon={BookOpen} size={18} />,
  database: <Lucide icon={Database} size={18} />,
  globe: <Lucide icon={Globe} size={18} />,
  tag: <Lucide icon={Tag} size={18} />,
  lock: <Lucide icon={Lock} size={18} />,
  'lock-key': <Lucide icon={KeyRound} size={18} />,
  play: <Lucide icon={Play} size={18} />,
  flash: <Lucide icon={Zap} size={18} />,
  accessibility: <Lucide icon={Accessibility} size={18} />,
  'clock-9': CLOCK_ICON,
  'clock-1': CLOCK_ICON,
  'clock-3': CLOCK_ICON,
  '⟳': REFRESH_ICON,
  '↻': REFRESH_ICON,
  close: <Lucide icon={X} size={16} />,

  '↓': <Lucide icon={ArrowDownAZ} size={18} />,
  '↑': <Lucide icon={ArrowUpAZ} size={18} />,
  '⇄': <Lucide icon={ArrowLeftRight} size={18} />,
  '⇅': <Lucide icon={ArrowUpDown} size={18} />,
  '⇶': <Lucide icon={ArrowRight} size={18} />,

  A: <Lucide icon={Type} size={18} />,
  window: <Lucide icon={AppWindow} size={18} />,
  '◫': <Lucide icon={Columns2} size={18} />,
  '▥': <Lucide icon={Columns3} size={18} />,
  '⬡': <Lucide icon={Hexagon} size={18} />,

  '⌫': <Lucide icon={Delete} size={18} />,
  '⇢': <Lucide icon={ArrowRight} size={16} />,
  '⇠': <Lucide icon={ArrowLeft} size={16} />,
  '→': <Lucide icon={ArrowRight} size={16} />,
  '←': <Lucide icon={ArrowLeft} size={16} />,
  width: <Lucide icon={ArrowLeftRight} size={16} />,
  height: <Lucide icon={ArrowUpDown} size={16} />,
  'A↑': <Lucide icon={AArrowUp} size={16} />,
  'A↓': <Lucide icon={AArrowDown} size={16} />,

  '⊡': <Lucide icon={Grid3X3} size={16} />,
  'border-color': <Lucide icon={Pencil} size={14} />,
  '◧': <Lucide icon={PaintBucket} size={16} />,
  '∅': <Lucide icon={Ban} size={16} />,
  '⇔': <Lucide icon={ArrowLeftRight} size={16} />,
  'text-direction': <Lucide icon={ArrowDown} size={16} />,

  'bring-front': <Lucide icon={BringToFront} size={18} />,
  'send-back': <Lucide icon={SendToBack} size={18} />,
  shape: <Lucide icon={Square} size={18} />,
  unlock: <Lucide icon={LockOpen} size={18} />,
  key: <Lucide icon={KeyRound} size={18} />,
  'text-box': <Lucide icon={TextCursorInput} size={18} />,
  'ƒx': <Lucide icon={FunctionSquare} size={18} />,
  'ƒ': <Lucide icon={FunctionSquare} size={18} />,
  $: <Lucide icon={DollarSign} size={16} />,
  '?': <Lucide icon={HelpCircle} size={16} />,
  θ: <Lucide icon={Sigma} size={18} />,
  '⋯': <Lucide icon={Ellipsis} size={16} />,
  文: <Lucide icon={Languages} size={18} />,
  '⫴': <Lucide icon={AlignCenterHorizontal} size={18} />,
  Alt: <Lucide icon={FileText} size={18} />,
  π: <Lucide icon={Sigma} size={18} />,
  Ω: <Lucide icon={Omega} size={18} />,
  '⇳': <Lucide icon={ArrowUpDown} size={16} />,
  '○': <Lucide icon={CheckSquare} size={16} />,
  'x²': <Lucide icon={Superscript} size={16} />,
  'x₂': <Lucide icon={Subscript} size={16} />,
}
