import React from 'react'
import {
  AlertCircle,
  ArrowUp,
  BarChart3,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Copy,
  Ellipsis,
  Eye,
  FileText,
  Folder,
  GitBranch,
  Globe,
  GripVertical,
  Image as LucideImage,
  List,
  PanelLeftClose,
  Paperclip,
  Pencil,
  Plus,
  Quote,
  Search,
  Settings,
  Sparkles,
  Square,
  SquarePen,
  StopCircle,
  Terminal,
  Undo2,
  Users,
  X,
  type LucideIcon,
} from 'lucide-react'

export type PanelIconName =
  | 'chevron-right'
  | 'chevron-down'
  | 'compose'
  | 'ellipsis'
  | 'sidebar'
  | 'arrow-up'
  | 'stop'
  | 'check-circle'
  | 'exclaim-circle'
  | 'stop-circle'
  | 'person-2'
  | 'doc'
  | 'search'
  | 'pencil'
  | 'eye'
  | 'gear'
  | 'terminal'
  | 'sparkles'
  | 'plus'
  | 'paperclip'
  | 'folder'
  | 'copy'
  | 'quote'
  | 'branch'
  | 'chart'
  | 'undo'
  | 'xmark'
  | 'photo'
  | 'globe'
  | 'list'
  | 'check'
  | 'grabber'

const ICON_MAP: Record<PanelIconName, LucideIcon> = {
  'chevron-right': ChevronRight,
  'chevron-down': ChevronDown,
  compose: SquarePen,
  ellipsis: Ellipsis,
  sidebar: PanelLeftClose,
  'arrow-up': ArrowUp,
  stop: Square,
  'check-circle': CheckCircle2,
  'exclaim-circle': AlertCircle,
  'stop-circle': StopCircle,
  'person-2': Users,
  doc: FileText,
  search: Search,
  pencil: Pencil,
  eye: Eye,
  gear: Settings,
  terminal: Terminal,
  sparkles: Sparkles,
  plus: Plus,
  paperclip: Paperclip,
  folder: Folder,
  copy: Copy,
  quote: Quote,
  branch: GitBranch,
  chart: BarChart3,
  undo: Undo2,
  xmark: X,
  photo: LucideImage,
  globe: Globe,
  list: List,
  check: Check,
  grabber: GripVertical,
}

export function PanelIcon({
  name,
  size = 16,
  className,
}: {
  readonly name: PanelIconName
  readonly size?: number
  readonly className?: string
}): React.JSX.Element {
  const Icon = ICON_MAP[name]
  const isFilledStop = name === 'stop'
  return (
    <Icon
      className={`asp-icon${className ? ` ${className}` : ''}`}
      data-icon={name}
      size={size}
      strokeWidth={name === 'arrow-up' || name === 'check' ? 2.1 : 1.75}
      fill={isFilledStop ? 'currentColor' : 'none'}
      aria-hidden="true"
      focusable="false"
    />
  )
}

export function ActivityRing({ size = 14 }: { readonly size?: number }): React.JSX.Element {
  return (
    <svg
      className="asp-activity-ring"
      width={size}
      height={size}
      viewBox="0 0 16 16"
      fill="none"
      aria-hidden="true"
      focusable="false"
    >
      <circle cx="8" cy="8" r="6" stroke="currentColor" strokeOpacity="0.18" strokeWidth="1.8" />
      <path d="M8 2a6 6 0 0 1 6 6" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
    </svg>
  )
}
