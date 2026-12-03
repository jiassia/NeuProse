import type { ReactElement, ReactNode } from 'react'
import {
  AlertCircle,
  ArrowDownUp,
  ArrowLeftRight,
  ArrowUpRight,
  BookOpen,
  Check,
  CheckSquare,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Circle,
  Columns2,
  Crop,
  Droplet,
  Droplets,
  Eye,
  EyeOff,
  FileDown,
  FilePlus,
  FilePlus2,
  FileText,
  FileX2,
  FlipHorizontal2,
  FlipVertical2,
  Highlighter,
  Image as LucideImage,
  ImageDown,
  ImagePlus,
  Info,
  Layers,
  LayoutGrid,
  Link2,
  ListChecks,
  ListTree,
  Lock,
  Maximize2,
  Merge,
  MessageSquare,
  MessageSquarePlus,
  Moon,
  PenLine,
  PenTool,
  Pentagon,
  Printer,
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
  Sparkles,
  SplitSquareHorizontal,
  Square,
  Strikethrough,
  TextCursorInput,
  Trash2,
  Type,
  Underline,
  Undo2,
  Wand2,
  Waves,
  X,
  type LucideIcon,
} from 'lucide-react'

export function pinnedStroke(size: number): number {
  const painted = size >= 20 ? 1.5 : size >= 13 ? 1.25 : 1.1
  return (painted * 24) / size
}

function Lucide({
  icon: Comp,
  size = 18,
  className,
}: {
  icon: LucideIcon
  size?: number
  className?: string
}): ReactElement {
  return <Comp className={className} size={size} strokeWidth={1.75} aria-hidden />
}

export function Icon({
  size = 18,
  children,
}: {
  size?: number
  children: ReactNode
}): ReactElement {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.75}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {children}
    </svg>
  )
}

export const IconThumbs = () => <Lucide icon={LayoutGrid} size={18} />
export const IconHighlight = () => <Lucide icon={Highlighter} size={18} />
export const IconUnderline = () => <Lucide icon={Underline} size={18} />
export const IconSquiggly = () => <Lucide icon={Waves} size={18} />
export const IconStrike = () => <Lucide icon={Strikethrough} size={18} />
export const IconEditText = () => <Lucide icon={TextCursorInput} size={18} />
export const IconInk = () => <Lucide icon={PenTool} size={18} />
export const IconRect = () => <Lucide icon={Square} size={18} />
export const IconEllipse = () => <Lucide icon={Circle} size={18} />
export const IconArrow = () => <Lucide icon={ArrowUpRight} size={18} />
export const IconNote = () => <Lucide icon={MessageSquarePlus} size={18} />
export const IconCaret = () => <Lucide icon={ChevronDown} size={16} />
export const IconPolygon = () => <Lucide icon={Pentagon} size={18} />
export const IconSign = () => <Lucide icon={PenLine} size={18} />
export const IconMeasure = () => <Lucide icon={Ruler} size={18} />
export const IconProtect = () => <Lucide icon={Lock} size={18} />
export const IconPreviousField = () => <Lucide icon={ChevronLeft} size={18} />
export const IconNextField = () => <Lucide icon={ChevronRight} size={18} />
export const IconCompleteForm = () => <Lucide icon={CheckSquare} size={18} />
export const IconFormAiFill = () => <Lucide icon={Sparkles} size={18} />
export const IconFormText = () => <Lucide icon={Type} size={18} />
export const IconFormCheck = () => <Lucide icon={Check} size={18} />
export const IconFormCross = () => <Lucide icon={X} size={18} />
export const IconExportImg = () => <Lucide icon={ImageDown} size={18} />
export const IconConvertPdf = () => <Lucide icon={RefreshCw} size={18} />
export const IconInsertImage = () => <Lucide icon={ImagePlus} size={18} />
export const IconEditImage = () => <Lucide icon={LucideImage} size={18} />
export const IconNight = () => <Lucide icon={Moon} size={18} />
export const IconSpread = () => <Lucide icon={Columns2} size={18} />
export const IconSinglePage = () => <Lucide icon={FileText} size={18} />
export const IconWatermark = () => <Lucide icon={Droplets} size={18} />
export const IconProps = () => <Lucide icon={Info} size={18} />
export const IconRotateL = () => <Lucide icon={RotateCcw} size={18} />
export const IconRotateR = () => <Lucide icon={RotateCw} size={18} />
export const IconDeletePage = () => <Lucide icon={FileX2} size={18} />
export const IconExtract = () => <Lucide icon={FileDown} size={18} />
export const IconInsertPdf = () => <Lucide icon={FilePlus2} size={18} />
export const IconInsertBlank = () => <Lucide icon={FilePlus} size={18} />
export const IconRotateAll = () => <Lucide icon={RefreshCw} size={18} />
export const IconReverse = () => <Lucide icon={ArrowDownUp} size={18} />
export const IconSplitPdf = () => <Lucide icon={Scissors} size={18} />
export const IconMergePdf = () => <Lucide icon={Merge} size={18} />
export const IconMergePages = () => <Lucide icon={LayoutGrid} size={18} />
export const IconReplacePages = () => <Lucide icon={Replace} size={18} />
export const IconSplitPages = () => <Lucide icon={SplitSquareHorizontal} size={18} />
export const IconCropPages = () => <Lucide icon={Crop} size={18} />
export const IconPageSize = () => <Lucide icon={Proportions} size={18} />
export const IconFitWidth = () => <Lucide icon={ArrowLeftRight} size={18} />
export const IconFitPage = () => <Lucide icon={Maximize2} size={18} />
export const IconOutline = () => <Lucide icon={ListTree} size={18} />
export const IconDrawColor = () => <Lucide icon={Droplet} size={18} />

export const RbCaret = () => <ChevronDown className="rb-caret" size={12} strokeWidth={2} aria-hidden />
export const IconSearch = () => <Lucide icon={Search} size={18} />
export const IconPrint = () => <Lucide icon={Printer} size={18} />

export const IconRatio = ({ size = 16, children }: { size?: number; children: ReactNode }) => (
  <svg
    width={size}
    height={size}
    viewBox="0 0 24 24"
    fill="none"
    stroke="currentColor"
    strokeWidth={1.75}
    strokeLinecap="round"
    strokeLinejoin="round"
    aria-hidden
  >
    {children}
  </svg>
)

export const IconUndo = () => <Lucide icon={Undo2} size={16} />
export const IconRedo = () => <Lucide icon={Redo2} size={16} />
export const IconSave = () => <Lucide icon={Save} size={16} />

export const IconLayerUp = () => <Lucide icon={Layers} size={16} />
export const IconLayerDown = () => <Lucide icon={BookOpen} size={16} />
export const IconTrash = () => <Lucide icon={Trash2} size={16} />
export const IconRotateCw = () => <Lucide icon={RotateCw} size={16} />
export const IconRotateCcw = () => <Lucide icon={RotateCcw} size={16} />
export const IconSwapImage = () => <Lucide icon={ImagePlus} size={16} />
export const IconFlipH = () => <Lucide icon={FlipHorizontal2} size={16} />
export const IconFlipV = () => <Lucide icon={FlipVertical2} size={16} />
export const IconCrop = () => <Lucide icon={Crop} size={16} />
export const IconCutout = () => <Lucide icon={Wand2} size={16} />
export const IconOpacity = () => <Lucide icon={Droplet} size={16} />

export const IconAiSummarize = () => <Lucide icon={Sparkles} size={18} />
export const IconAiKeyPoints = () => <Lucide icon={ListChecks} size={18} />

export function IconComments({ size = 18 }: { size?: number }): ReactElement {
  return <Lucide icon={MessageSquare} size={size} />
}

export function IconEye({ size = 16 }: { size?: number }): ReactElement {
  return <Lucide icon={Eye} size={size} />
}

export function IconEyeOff({ size = 16 }: { size?: number }): ReactElement {
  return <Lucide icon={EyeOff} size={size} />
}

export function IconAlert({ size = 13 }: { size?: number }): ReactElement {
  return <Lucide icon={AlertCircle} size={size} />
}

export function IconLink({ size = 18 }: { size?: number }): ReactElement {
  return <Lucide icon={Link2} size={size} />
}
