import {
  ChevronDown,
  CornerDownLeft,
  Eraser,
  Pause,
  Pencil,
  Play,
  Send,
  Square,
  Trash2,
} from 'lucide-react'

export interface IconProps {
  size?: number
}

export function IconSend({ size = 16 }: IconProps) {
  return <Send size={size} strokeWidth={1.75} aria-hidden />
}

export function IconStop({ size = 16 }: IconProps) {
  return <Square size={size} strokeWidth={1.75} fill="currentColor" aria-hidden />
}

export function IconEnter({ size = 16 }: IconProps) {
  return <CornerDownLeft size={size} strokeWidth={1.75} aria-hidden />
}

export function IconPencil({ size = 16 }: IconProps) {
  return <Pencil size={size} strokeWidth={1.75} aria-hidden />
}

export function IconTrash({ size = 16 }: IconProps) {
  return <Trash2 size={size} strokeWidth={1.75} aria-hidden />
}

export function IconBroom({ size = 16 }: IconProps) {
  return <Eraser size={size} strokeWidth={1.75} aria-hidden />
}

export function IconChevronDown({ size = 16 }: IconProps) {
  return <ChevronDown size={size} strokeWidth={1.75} aria-hidden />
}

export function IconPause({ size = 16 }: IconProps) {
  return <Pause size={size} strokeWidth={1.75} aria-hidden />
}

export function IconPlay({ size = 16 }: IconProps) {
  return <Play size={size} strokeWidth={1.75} fill="currentColor" aria-hidden />
}
