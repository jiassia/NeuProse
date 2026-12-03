import {
  Anchor,
  ArrowLeftRight,
  Bold,
  ChevronDown,
  ChevronUp,
  CloudUpload,
  Code,
  Columns2,
  Ellipsis,
  FileCode2,
  GitFork,
  Hash,
  Italic,
  ListChecks,
  Minus,
  Palette,
  Quote,
  Rows2,
  SaveAll,
  SlidersHorizontal,
  Sparkles,
  Strikethrough,
  TableProperties,
  Trash2,
  Wand2,
  type LucideIcon,
} from 'lucide-react'

export {
  IconBullets,
  IconCaret,
  IconHighlight,
  IconNumbered,
  IconOutlineView,
  IconIndentDec,
  IconIndentInc,
  IconTable,
  IconPicture,
  IconLink,
  IconSave,
  IconUndo,
  IconRedo,
  IconCopy,
  IconSearch,
  IconEyeOff,
  IconSpellcheck,
} from '../../../../docs/src/renderer/components/icons'

interface IconProps {
  size?: number
}

function Lucide({ icon: Comp, size = 16 }: { icon: LucideIcon; size?: number }) {
  return <Comp size={size} strokeWidth={1.75} aria-hidden />
}

export function IconBold({ size = 16 }: IconProps) {
  return <Lucide icon={Bold} size={size} />
}

export function IconItalic({ size = 16 }: IconProps) {
  return <Lucide icon={Italic} size={size} />
}

export function IconStrike({ size = 16 }: IconProps) {
  return <Lucide icon={Strikethrough} size={size} />
}

export function IconSaveAs({ size = 16 }: IconProps) {
  return <Lucide icon={SaveAll} size={size} />
}

export function IconWand({ size = 16 }: IconProps) {
  return <Lucide icon={Wand2} size={size} />
}

export function IconSparkles({ size = 15 }: IconProps) {
  return <Lucide icon={Sparkles} size={size} />
}

export function IconMore({ size = 16 }: IconProps) {
  return <Lucide icon={Ellipsis} size={size} />
}

export function IconChevronUp({ size = 16 }: IconProps) {
  return <Lucide icon={ChevronUp} size={size} />
}

export function IconChevronDown({ size = 16 }: IconProps) {
  return <Lucide icon={ChevronDown} size={size} />
}

export function IconTaskList({ size = 16 }: IconProps) {
  return <Lucide icon={ListChecks} size={size} />
}

export function IconHr({ size = 16 }: IconProps) {
  return <Lucide icon={Minus} size={size} />
}

export function IconSourceCode({ size = 16 }: IconProps) {
  return <Lucide icon={FileCode2} size={size} />
}

export function IconProperties({ size = 16 }: IconProps) {
  return <Lucide icon={SlidersHorizontal} size={size} />
}

export function IconRowInsertAbove({ size = 16 }: IconProps) {
  return <Lucide icon={Rows2} size={size} />
}

export function IconRowInsertBelow({ size = 16 }: IconProps) {
  return <Lucide icon={Rows2} size={size} />
}

export function IconColInsertLeft({ size = 16 }: IconProps) {
  return <Lucide icon={Columns2} size={size} />
}

export function IconColInsertRight({ size = 16 }: IconProps) {
  return <Lucide icon={Columns2} size={size} />
}

export function IconRowDelete({ size = 16 }: IconProps) {
  return <Lucide icon={Trash2} size={size} />
}

export function IconColDelete({ size = 16 }: IconProps) {
  return <Lucide icon={Trash2} size={size} />
}

export function IconTableDelete({ size = 16 }: IconProps) {
  return <Lucide icon={Trash2} size={size} />
}

export function IconHeaderRow({ size = 16 }: IconProps) {
  return <Lucide icon={TableProperties} size={size} />
}

export function IconInlineCode({ size = 16 }: IconProps) {
  return <Lucide icon={Code} size={size} />
}

export function IconQuoteMark({ size = 16 }: IconProps) {
  return <Lucide icon={Quote} size={size} />
}

export function IconCloudUpload({ size = 16 }: IconProps) {
  return <Lucide icon={CloudUpload} size={size} />
}

export function IconPalette({ size = 16 }: IconProps) {
  return <Lucide icon={Palette} size={size} />
}

export function IconTag({ size = 16 }: IconProps) {
  return <Lucide icon={Hash} size={size} />
}

export function IconBacklinks({ size = 16 }: IconProps) {
  return <Lucide icon={ArrowLeftRight} size={size} />
}

export function IconGraph({ size = 16 }: IconProps) {
  return <Lucide icon={GitFork} size={size} />
}

export function IconBlockLink({ size = 16 }: IconProps) {
  return <Lucide icon={Anchor} size={size} />
}
