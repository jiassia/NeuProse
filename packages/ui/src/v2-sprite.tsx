import React, { memo } from 'react'
import {
  AArrowDown,
  AArrowUp,
  Accessibility,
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
  Archive,
  ArrowDown,
  ArrowDownAZ,
  ArrowDownRight,
  ArrowDownToLine,
  ArrowDownUp,
  ArrowDownZA,
  ArrowLeft,
  ArrowRight,
  ArrowRightLeft,
  ArrowUp,
  ArrowUpDown,
  ArrowUpRight,
  Ban,
  Bold,
  Book,
  BookOpenText,
  Bookmark,
  BookmarkPlus,
  Bot,
  Box,
  Brain,
  Calendar,
  Camera,
  Captions,
  CaseSensitive,
  ChartArea,
  ChartBar,
  ChartLine,
  ChartNoAxesCombined,
  ChartPie,
  ChartScatter,
  Check,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  CircleCheck,
  CircleDot,
  CircleHelp,
  CircleX,
  ClipboardPaste,
  ClipboardType,
  Clock,
  CloudUpload,
  Code,
  Columns,
  Columns3,
  Combine,
  Copy,
  CopyMinus,
  CopyPlus,
  Crop,
  Crosshair,
  Currency,
  Database,
  Download,
  Droplets,
  Ellipse,
  Ellipsis,
  Eraser,
  Expand,
  ExternalLink,
  Eye,
  EyeOff,
  File,
  FileCheck2,
  FileCode,
  FileCode2,
  FileDown,
  FileJson,
  FileOutput,
  FilePlus,
  FilePlus2,
  FileSearch2,
  FileText,
  FileX2,
  Files,
  Filter,
  FlipHorizontal,
  FlipVertical,
  Folder,
  FolderOpen,
  FolderPlus,
  FunctionSquare,
  GitBranch,
  GitCompareArrows,
  Grid,
  GripVertical,
  Group,
  Hash,
  Heading,
  Highlighter,
  History,
  Home,
  House,
  Image,
  ImageUp,
  Import,
  Indent,
  Info,
  Italic,
  Key,
  Keyboard,
  Languages,
  Layers,
  LayoutPanelTop,
  LetterSpacing,
  Link,
  List,
  ListChecks,
  ListFilterPlus,
  ListOrdered,
  ListTodo,
  ListTree,
  Lock,
  Logs,
  Mail,
  Maximize2,
  Menu,
  MessageSquare,
  MessageSquarePlus,
  MessagesSquare,
  Mic,
  Minimize,
  Minus,
  MonitorPlay,
  Moon,
  MoreVertical,
  MousePointer2,
  MoveHorizontal,
  MoveVertical,
  Network,
  NotebookPen,
  Omega,
  Opacity,
  Outdent,
  PaintBucket,
  PaintRoller,
  Paintbrush,
  Palette,
  PanelBottom,
  PanelRight,
  PanelTop,
  PanelsLeftRight,
  PanelsTopBottom,
  PanelsTopLeft,
  Paperclip,
  Pause,
  Pen,
  PenTool,
  Pencil,
  Pentagon,
  Percent,
  Pilcrow,
  PilcrowLeft,
  PilcrowRight,
  Play,
  Plug,
  Plus,
  Presentation,
  Printer,
  Puzzle,
  Quote,
  Receipt,
  RectangleHorizontal,
  Redo,
  RefreshCw,
  RemoveFormatting,
  Replace,
  Reply,
  RotateCcw,
  RotateCw,
  Ruler,
  Save,
  SaveAll,
  Scan,
  ScanText,
  Scissors,
  Search,
  Send,
  Server,
  Settings,
  Shapes,
  Share,
  Share2,
  ShieldCheck,
  Sidebar,
  Sigma,
  Signature,
  Sliders,
  SlidersHorizontal,
  Snowflake,
  Sparkles,
  SpellCheck,
  Square,
  SquareCheck,
  SquareCode,
  SquareDashed,
  SquarePen,
  SquarePlus,
  SquareX,
  Stamp,
  Star,
  Strikethrough,
  Subscript,
  Sun,
  Superscript,
  Table,
  Table2,
  TableCellsMerge,
  TableCellsSplit,
  TableProperties,
  Tag,
  Target,
  Terminal,
  Text,
  TextCursorInput,
  TextSelect,
  Timeline,
  Timer,
  Trash,
  TriangleAlert,
  Type,
  Underline,
  Undo,
  Unlink,
  Unlock,
  Upload,
  Users,
  Video,
  Volume2,
  Wand,
  Waves,
  WifiOff,
  Workflow,
  WrapText,
  Wrench,
  X,
  Zap,
  ZoomIn,
  ZoomOut,
  type LucideIcon,
} from 'lucide-react'

export const V2_ICON_NAMES = [
  "home",
  "home-filled",
  "sidebar",
  "sidebar-right",
  "chevron-left",
  "chevron-right",
  "chevron-up",
  "chevron-down",
  "arrow-left",
  "arrow-right",
  "arrow-up",
  "arrow-down",
  "menu",
  "more",
  "more-vertical",
  "close",
  "plus",
  "minus",
  "check",
  "search",
  "search-filled",
  "zoom-in",
  "zoom-out",
  "zoom-actual",
  "expand",
  "collapse",
  "fit-width",
  "fit-page",
  "split-horizontal",
  "split-vertical",
  "grid",
  "list",
  "drag-handle",
  "window",
  "windows",
  "file",
  "file-text",
  "file-sheet",
  "file-slides",
  "file-pdf",
  "file-markdown",
  "file-code",
  "file-json",
  "file-plus",
  "folder",
  "folder-open",
  "folder-plus",
  "save",
  "save-as",
  "download",
  "upload",
  "export",
  "import",
  "share",
  "copy",
  "duplicate",
  "rename",
  "trash",
  "archive",
  "clock",
  "history",
  "restore",
  "refresh",
  "print",
  "external-link",
  "link",
  "unlink",
  "star",
  "tag",
  "paperclip",
  "bold",
  "italic",
  "underline",
  "strike",
  "font",
  "font-size",
  "grow-font",
  "shrink-font",
  "text-color",
  "highlight",
  "clear-format",
  "change-case",
  "superscript",
  "subscript",
  "letter-spacing",
  "line-spacing",
  "paragraph",
  "bullets",
  "numbered",
  "multilevel",
  "checklist",
  "align-left",
  "align-center",
  "align-right",
  "align-justify",
  "indent",
  "outdent",
  "direction-ltr",
  "direction-rtl",
  "heading",
  "quote",
  "inline-code",
  "horizontal-rule",
  "page-break",
  "paste",
  "paste-text",
  "paste-source",
  "paste-merge",
  "cut",
  "format-painter",
  "select-all",
  "replace",
  "styles",
  "text-box",
  "word-art",
  "word-count",
  "symbol",
  "equation",
  "book",
  "outline",
  "bookmark",
  "bookmark-plus",
  "columns",
  "margins",
  "orientation",
  "page-size",
  "header",
  "footer",
  "page-number",
  "footnote",
  "endnote",
  "citation",
  "caption",
  "index",
  "spellcheck",
  "translate",
  "track-changes",
  "accept-change",
  "reject-change",
  "compare",
  "comment",
  "comments",
  "comment-prev",
  "comment-next",
  "reply",
  "watermark",
  "page-color",
  "page-border",
  "multi-page",
  "ruler",
  "table",
  "table-properties",
  "table-delete",
  "row-insert-above",
  "row-insert-below",
  "column-insert-left",
  "column-insert-right",
  "row-delete",
  "column-delete",
  "merge-cells",
  "split-cells",
  "auto-fit",
  "repeat-header",
  "cell-top",
  "cell-middle",
  "cell-bottom",
  "border-all",
  "border-outer",
  "border-inner",
  "border-none",
  "border-top",
  "border-bottom",
  "border-left",
  "border-right",
  "border-horizontal",
  "border-vertical",
  "border-diagonal-down",
  "border-diagonal-up",
  "border-outer-thick",
  "fill-color",
  "shading",
  "row-height",
  "column-width",
  "number-format",
  "percent",
  "currency",
  "sort",
  "sort-descending",
  "filter",
  "filter-advanced",
  "remove-duplicates",
  "conditional-format",
  "validation",
  "dropdown",
  "name-range",
  "formula",
  "sum",
  "formula-trace",
  "goal-seek",
  "subtotal",
  "consolidate",
  "database",
  "pivot",
  "slicer",
  "timeline",
  "freeze",
  "fill-down",
  "flash-fill",
  "text-to-columns",
  "group",
  "chart-bar",
  "chart-line",
  "chart-pie",
  "chart-area",
  "chart-scatter",
  "chart-data",
  "chart-type",
  "switch-row-column",
  "sparkline",
  "image",
  "image-replace",
  "crop",
  "remove-background",
  "opacity",
  "shapes",
  "rectangle",
  "rounded-rectangle",
  "ellipse",
  "polygon",
  "arrow-shape",
  "shape-style",
  "outline-color",
  "palette",
  "theme",
  "theme-font",
  "theme-colors",
  "pen",
  "pencil",
  "ink",
  "eraser",
  "cursor",
  "rotate-right",
  "rotate-left",
  "flip-horizontal",
  "flip-vertical",
  "layers",
  "bring-forward",
  "bring-front",
  "send-backward",
  "send-back",
  "position",
  "wrap-text",
  "shadow",
  "reflection",
  "glow",
  "soft-edges",
  "vertices",
  "cube",
  "alt-text",
  "screenshot",
  "slide",
  "slide-plus",
  "slide-layout",
  "slide-master",
  "section",
  "play",
  "play-start",
  "play-current",
  "pause",
  "stop",
  "record",
  "microphone",
  "audio",
  "video",
  "screen-record",
  "presenter",
  "notes",
  "timer",
  "hide-slide",
  "custom-show",
  "smart-art",
  "align-object-left",
  "align-object-right",
  "align-object-center",
  "align-object-top",
  "align-object-bottom",
  "align-object-middle",
  "distribute-horizontal",
  "distribute-vertical",
  "animation",
  "animation-none",
  "animation-order",
  "transition",
  "transition-morph",
  "transition-fade",
  "transition-push",
  "transition-wipe",
  "transition-split",
  "transition-circle",
  "transition-cover",
  "transition-pull",
  "transition-dissolve",
  "transition-zoom",
  "transition-random",
  "path-right",
  "path-down",
  "path-diagonal",
  "path-circle",
  "path-zigzag",
  "signature",
  "measure",
  "highlight-wave",
  "form-text",
  "checkbox",
  "checkbox-checked",
  "checkbox-cross",
  "form-complete",
  "field-prev",
  "field-next",
  "page-extract",
  "page-insert",
  "page-delete",
  "page-merge",
  "page-split",
  "page-replace",
  "page-reverse",
  "compress",
  "ocr",
  "scan-focus",
  "redaction",
  "seal",
  "protect",
  "sparkles",
  "agent-filled",
  "wand",
  "send",
  "new-chat",
  "branch",
  "agents",
  "handoff",
  "review",
  "task",
  "tool",
  "checkpoint",
  "receipt",
  "usage",
  "context",
  "focus-lock",
  "skill",
  "model",
  "connection",
  "network",
  "server",
  "terminal",
  "logs",
  "question",
  "info",
  "warning",
  "error",
  "success",
  "pending",
  "offline",
  "lock",
  "unlock",
  "key",
  "eye",
  "eye-off",
  "settings",
  "sliders",
  "sun",
  "moon",
  "language",
  "keyboard",
  "mail",
  "calendar",
  "accessibility",
  "reduce-motion",
  "undo",
  "redo",
  "graph",
  "backlinks",
  "block-link",
  "frontmatter",
  "cloud-upload",
  "mermaid",
  "code-block",
  "syntax-collapse",
  "upload-image",
  "apply-all",
  "zoom-jump",
  "outline-tree",
  "convert",
  "merge-field"
] as const

export type V2IconName = (typeof V2_ICON_NAMES)[number]

export const V2_SYMBOL_COUNT = V2_ICON_NAMES.length

const V2_ICON_SET = new Set<string>(V2_ICON_NAMES)

export function resolveV2SymbolId(name: string): string {
  const trimmed = name.trim()
  if (trimmed.startsWith('as-')) {
    return trimmed
  }
  return `as-${trimmed}`
}

export function hasV2Icon(name: string): boolean {
  const shortName = name.startsWith('as-') ? name.slice(3) : name
  return V2_ICON_SET.has(shortName)
}

const LUCIDE_V2_ICONS: Partial<Record<V2IconName, LucideIcon>> = {
  'home': Home,
  'home-filled': House,
  'sidebar': Sidebar,
  'sidebar-right': PanelRight,
  'chevron-left': ChevronLeft,
  'chevron-right': ChevronRight,
  'chevron-up': ChevronUp,
  'chevron-down': ChevronDown,
  'arrow-left': ArrowLeft,
  'arrow-right': ArrowRight,
  'arrow-up': ArrowUp,
  'arrow-down': ArrowDown,
  'menu': Menu,
  'more': Ellipsis,
  'more-vertical': MoreVertical,
  'close': X,
  'plus': Plus,
  'minus': Minus,
  'check': Check,
  'search': Search,
  'search-filled': Search,
  'zoom-in': ZoomIn,
  'zoom-out': ZoomOut,
  'expand': Expand,
  'collapse': Minimize,
  'fit-width': MoveHorizontal,
  'fit-page': Maximize2,
  'split-horizontal': PanelsTopBottom,
  'split-vertical': PanelsLeftRight,
  'grid': Grid,
  'list': List,
  'drag-handle': GripVertical,
  'window': AppWindow,
  'windows': PanelsTopLeft,
  'file': File,
  'file-text': FileText,
  'file-sheet': Table2,
  'file-slides': Presentation,
  'file-pdf': FileSearch2,
  'file-markdown': FileCode2,
  'file-code': FileCode,
  'file-json': FileJson,
  'file-plus': FilePlus,
  'folder': Folder,
  'folder-open': FolderOpen,
  'folder-plus': FolderPlus,
  'save': Save,
  'save-as': SaveAll,
  'download': Download,
  'upload': Upload,
  'export': FileOutput,
  'import': Import,
  'share': Share,
  'copy': Copy,
  'duplicate': CopyPlus,
  'rename': SquarePen,
  'trash': Trash,
  'archive': Archive,
  'clock': Clock,
  'history': History,
  'restore': History,
  'refresh': RefreshCw,
  'print': Printer,
  'external-link': ExternalLink,
  'link': Link,
  'unlink': Unlink,
  'star': Star,
  'tag': Tag,
  'paperclip': Paperclip,
  'bold': Bold,
  'italic': Italic,
  'underline': Underline,
  'strike': Strikethrough,
  'font': Type,
  'grow-font': AArrowUp,
  'shrink-font': AArrowDown,
  'highlight': Highlighter,
  'clear-format': RemoveFormatting,
  'change-case': CaseSensitive,
  'superscript': Superscript,
  'subscript': Subscript,
  'letter-spacing': LetterSpacing,
  'line-spacing': ArrowUpDown,
  'paragraph': Pilcrow,
  'bullets': List,
  'numbered': ListOrdered,
  'multilevel': ListTree,
  'checklist': ListChecks,
  'align-left': AlignLeft,
  'align-center': AlignCenter,
  'align-right': AlignRight,
  'align-justify': AlignJustify,
  'indent': Indent,
  'outdent': Outdent,
  'direction-ltr': PilcrowRight,
  'direction-rtl': PilcrowLeft,
  'heading': Heading,
  'quote': Quote,
  'inline-code': Code,
  'horizontal-rule': Minus,
  'paste': ClipboardPaste,
  'paste-text': ClipboardType,
  'cut': Scissors,
  'format-painter': PaintRoller,
  'select-all': TextSelect,
  'replace': Replace,
  'styles': Paintbrush,
  'text-box': TextCursorInput,
  'symbol': Omega,
  'equation': Sigma,
  'book': Book,
  'outline': ListTree,
  'bookmark': Bookmark,
  'bookmark-plus': BookmarkPlus,
  'columns': Columns,
  'header': PanelTop,
  'footer': PanelBottom,
  'page-number': Hash,
  'citation': BookOpenText,
  'caption': Captions,
  'index': ListOrdered,
  'spellcheck': SpellCheck,
  'translate': Languages,
  'track-changes': GitCompareArrows,
  'accept-change': FileCheck2,
  'reject-change': FileX2,
  'compare': GitCompareArrows,
  'comment': MessageSquare,
  'comments': MessagesSquare,
  'reply': Reply,
  'watermark': Droplets,
  'page-color': PaintBucket,
  'page-border': SquareDashed,
  'multi-page': Files,
  'ruler': Ruler,
  'table': Table,
  'table-properties': TableProperties,
  'merge-cells': TableCellsMerge,
  'split-cells': TableCellsSplit,
  'fill-color': PaintBucket,
  'shading': PaintBucket,
  'row-height': MoveVertical,
  'column-width': MoveHorizontal,
  'number-format': Hash,
  'percent': Percent,
  'currency': Currency,
  'sort': ArrowDownAZ,
  'sort-descending': ArrowDownZA,
  'filter': Filter,
  'filter-advanced': ListFilterPlus,
  'remove-duplicates': CopyMinus,
  'conditional-format': Paintbrush,
  'validation': ListChecks,
  'dropdown': ChevronDown,
  'name-range': Tag,
  'formula': FunctionSquare,
  'sum': Sigma,
  'formula-trace': Workflow,
  'goal-seek': Target,
  'consolidate': Combine,
  'database': Database,
  'slicer': SlidersHorizontal,
  'timeline': Timeline,
  'freeze': Snowflake,
  'fill-down': ArrowDownToLine,
  'flash-fill': Zap,
  'text-to-columns': Columns3,
  'group': Group,
  'chart-bar': ChartBar,
  'chart-line': ChartLine,
  'chart-pie': ChartPie,
  'chart-area': ChartArea,
  'chart-scatter': ChartScatter,
  'sparkline': ChartNoAxesCombined,
  'image': Image,
  'crop': Crop,
  'opacity': Opacity,
  'shapes': Shapes,
  'rectangle': RectangleHorizontal,
  'ellipse': Ellipse,
  'polygon': Pentagon,
  'arrow-shape': ArrowUpRight,
  'palette': Palette,
  'theme': Palette,
  'pen': Pen,
  'pencil': Pencil,
  'ink': PenTool,
  'eraser': Eraser,
  'cursor': MousePointer2,
  'rotate-right': RotateCw,
  'rotate-left': RotateCcw,
  'flip-horizontal': FlipHorizontal,
  'flip-vertical': FlipVertical,
  'layers': Layers,
  'position': Crosshair,
  'wrap-text': WrapText,
  'glow': Sparkles,
  'cube': Box,
  'alt-text': Text,
  'screenshot': Camera,
  'slide': Presentation,
  'slide-plus': SquarePlus,
  'slide-layout': LayoutPanelTop,
  'play': Play,
  'pause': Pause,
  'stop': Square,
  'record': CircleDot,
  'microphone': Mic,
  'audio': Volume2,
  'video': Video,
  'screen-record': MonitorPlay,
  'presenter': Presentation,
  'notes': NotebookPen,
  'timer': Timer,
  'smart-art': Network,
  'align-object-left': AlignStartVertical,
  'align-object-right': AlignEndVertical,
  'align-object-center': AlignCenterVertical,
  'align-object-top': AlignStartHorizontal,
  'align-object-bottom': AlignEndHorizontal,
  'align-object-middle': AlignCenterHorizontal,
  'distribute-horizontal': AlignHorizontalDistributeCenter,
  'distribute-vertical': AlignVerticalDistributeCenter,
  'animation': Sparkles,
  'animation-none': Ban,
  'animation-order': ListOrdered,
  'path-right': ArrowRight,
  'path-down': ArrowDown,
  'path-diagonal': ArrowDownRight,
  'signature': Signature,
  'measure': Ruler,
  'highlight-wave': Waves,
  'form-text': Type,
  'checkbox': Square,
  'checkbox-checked': SquareCheck,
  'checkbox-cross': SquareX,
  'form-complete': ListChecks,
  'field-prev': ChevronLeft,
  'field-next': ChevronRight,
  'page-extract': FileDown,
  'page-insert': FilePlus2,
  'page-delete': FileX2,
  'page-replace': Replace,
  'page-reverse': ArrowDownUp,
  'ocr': ScanText,
  'scan-focus': Scan,
  'seal': Stamp,
  'protect': ShieldCheck,
  'sparkles': Sparkles,
  'agent-filled': Bot,
  'wand': Wand,
  'send': Send,
  'new-chat': MessageSquarePlus,
  'branch': GitBranch,
  'agents': Users,
  'handoff': ArrowRightLeft,
  'review': FileSearch2,
  'task': ListTodo,
  'tool': Wrench,
  'receipt': Receipt,
  'usage': ChartPie,
  'skill': Puzzle,
  'model': Brain,
  'connection': Plug,
  'network': Network,
  'server': Server,
  'terminal': Terminal,
  'logs': Logs,
  'question': CircleHelp,
  'info': Info,
  'warning': TriangleAlert,
  'error': CircleX,
  'success': CircleCheck,
  'pending': Clock,
  'offline': WifiOff,
  'lock': Lock,
  'unlock': Unlock,
  'key': Key,
  'eye': Eye,
  'eye-off': EyeOff,
  'settings': Settings,
  'sliders': Sliders,
  'sun': Sun,
  'moon': Moon,
  'language': Languages,
  'keyboard': Keyboard,
  'mail': Mail,
  'calendar': Calendar,
  'accessibility': Accessibility,
  'undo': Undo,
  'redo': Redo,
  'graph': Share2,
  'cloud-upload': CloudUpload,
  'mermaid': Workflow,
  'code-block': SquareCode,
  'upload-image': ImageUp,
  'outline-tree': ListTree,
}

export const V2SpriteRoot = memo(function V2SpriteRoot(): React.JSX.Element {
  return (
    <svg
      id="as-v2-sprite-root"
      data-as-v2-sprite="true"
      aria-hidden="true"
      width={0}
      height={0}
      style={{
        position: 'absolute',
        width: 0,
        height: 0,
        overflow: 'hidden',
        pointerEvents: 'none',
      }}
    >
      {Object.entries(LUCIDE_V2_ICONS).map(([name, Icon]) => (
        <symbol key={name} id={`as-${name}`} viewBox="0 0 24 24">
          <Icon size={24} strokeWidth={1.75} aria-hidden="true" focusable="false" />
        </symbol>
      ))}
      <symbol id="as-zoom-actual" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <circle cx="10.5" cy="10.5" r="6.5" />
        <path d="m15.3 15.3 5.2 5.2M8 8.5l2-1v6M7.8 13.5h4.4" />
      </symbol>
      <symbol id="as-font-size" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 5h12M9 5v15M6 20h6M16 10h6M19 10v10M17 20h4" />
      </symbol>
      <symbol id="as-text-color" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="m6 17 6-14 6 14M8 12h8M4 21h16" strokeWidth="1.8" />
      </symbol>
      <symbol id="as-page-break" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M5 9V3h14v6M5 15v6h14v-6M2 12h2m3 0h3m3 0h3m3 0h3" />
      </symbol>
      <symbol id="as-paste-source" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="4.5" y="5" width="15" height="16" rx="1.6" />
        <rect x="8" y="2.5" width="8" height="5" rx="1.4" />
        <path d="m9.5 11-2 3 2 3m5-6 2 3-2 3" />
      </symbol>
      <symbol id="as-paste-merge" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="4.5" y="5" width="15" height="16" rx="1.6" />
        <rect x="8" y="2.5" width="8" height="5" rx="1.4" />
        <path d="M8 11c0 5 8 2 8 7M16 11c0 4-8 3-8 7M10 18h4" />
      </symbol>
      <symbol id="as-word-art" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="m3 20 7-17 7 17M6 13h8M7 21c5-3 9-3 14 0M18 4l3 7" />
      </symbol>
      <symbol id="as-word-count" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 4h12M3 8h9M3 12h7M15 12v9M12 15h7M11 18h9M17 12v9" />
      </symbol>
      <symbol id="as-margins" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="4" y="2.5" width="16" height="19" rx="1.4" />
        <rect x="7" y="6" width="10" height="12" rx="0.5" strokeDasharray="2 2" />
      </symbol>
      <symbol id="as-orientation" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="2.5" y="3" width="11" height="16" rx="1.2" />
        <path d="M13.5 10H21v11H10v-2M17 4l3 3-3 3M20 7h-3" />
      </symbol>
      <symbol id="as-page-size" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="7" y="3" width="14" height="18" rx="1.4" />
        <path d="M3 4v16m-2-2 2 2 2-2m-4-12 2-2 2 2" />
      </symbol>
      <symbol id="as-footnote" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M7 2.75h7.5L19 7.25V20a1.25 1.25 0 0 1-1.25 1.25H6.25A1.25 1.25 0 0 1 5 20V4a1.25 1.25 0 0 1 1.25-1.25H7Z" />
        <path d="M14.5 2.75v4.5H19" />
        <path d="M8 11h8M8 14h6M8 17h8M9 19h2" />
      </symbol>
      <symbol id="as-endnote" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M7 2.75h7.5L19 7.25V20a1.25 1.25 0 0 1-1.25 1.25H6.25A1.25 1.25 0 0 1 5 20V4a1.25 1.25 0 0 1 1.25-1.25H7Z" />
        <path d="M14.5 2.75v4.5H19" />
        <path d="M8 11h7M8 14h7M10 18h6M13 17v3" />
      </symbol>
      <symbol id="as-comment-prev" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M5 4h14a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2h-9l-5 3v-3a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2Z" />
        <path d="m13 8-4 3 4 3" />
      </symbol>
      <symbol id="as-comment-next" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M5 4h14a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2h-9l-5 3v-3a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2Z" />
        <path d="m11 8 4 3-4 3" />
      </symbol>
      <symbol id="as-table-delete" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="14" height="15" rx="1.4" />
        <path d="M3 9L17 9" />
        <path d="M10.0 4L10.0 19" />
        <path d="m17 14 5 6m0-6-5 6" />
      </symbol>
      <symbol id="as-row-insert-above" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="8" width="18" height="8" rx="1" />
        <path d="M9 8v8M15 8v8" />
        <path d="M8 4L16 4" />
        <path d="M12 2L12 6" />
      </symbol>
      <symbol id="as-row-insert-below" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="8" width="18" height="8" rx="1" />
        <path d="M9 8v8M15 8v8" />
        <path d="M8 20L16 20" />
        <path d="M12 18L12 22" />
      </symbol>
      <symbol id="as-column-insert-left" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="8" y="3" width="8" height="18" rx="1" />
        <path d="M8 9h8M8 15h8" />
        <path d="M4 8L4 16" />
        <path d="M2 12L6 12" />
      </symbol>
      <symbol id="as-column-insert-right" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="8" y="3" width="8" height="18" rx="1" />
        <path d="M8 9h8M8 15h8" />
        <path d="M20 8L20 16" />
        <path d="M18 12L22 12" />
      </symbol>
      <symbol id="as-row-delete" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1" />
        <path d="M3 9h18M3 15h18M9 4v5M15 4v5M9 15v5M15 15v5M8 12h8" />
      </symbol>
      <symbol id="as-column-delete" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1" />
        <path d="M9 4v16M15 4v16M3 9h6M15 9h6M3 15h6M15 15h6M10.5 12h3" />
      </symbol>
      <symbol id="as-auto-fit" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1" />
        <path d="M9 4v16M15 4v16M4 12h16m-14-2-2 2 2 2m12-4 2 2-2 2" />
      </symbol>
      <symbol id="as-repeat-header" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1" />
        <path d="M3 9h18M9 9v11M15 9v11M7 6.5h10" />
        <path d="m12 12 3 2-3 2-3-2Z" />
      </symbol>
      <symbol id="as-cell-top" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1" />
        <path d="M8 8L16 8" />
        <path d="M8 11L16 11" />
        <path d="M8 14L16 14" />
        <path d="M6 6L6 6.2" />
      </symbol>
      <symbol id="as-cell-middle" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1" />
        <path d="M8 9L16 9" />
        <path d="M8 12L16 12" />
        <path d="M8 15L16 15" />
        <path d="M6 12L6 12.2" />
      </symbol>
      <symbol id="as-cell-bottom" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1" />
        <path d="M8 10L16 10" />
        <path d="M8 13L16 13" />
        <path d="M8 16L16 16" />
        <path d="M6 18L6 18.2" />
      </symbol>
      <symbol id="as-border-all" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeWidth="1.75" />
      </symbol>
      <symbol id="as-border-outer" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M3 3h18v18H3Z" strokeWidth="1.75" />
      </symbol>
      <symbol id="as-border-inner" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M3 12h18M12 3v18" strokeWidth="1.75" />
      </symbol>
      <symbol id="as-border-none" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
      </symbol>
      <symbol id="as-border-top" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M3 3h18" strokeWidth="1.75" />
      </symbol>
      <symbol id="as-border-bottom" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M3 21h18" strokeWidth="1.75" />
      </symbol>
      <symbol id="as-border-left" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M3 3v18" strokeWidth="1.75" />
      </symbol>
      <symbol id="as-border-right" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M21 3v18" strokeWidth="1.75" />
      </symbol>
      <symbol id="as-border-horizontal" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M3 12h18" strokeWidth="1.75" />
      </symbol>
      <symbol id="as-border-vertical" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M12 3v18" strokeWidth="1.75" />
      </symbol>
      <symbol id="as-border-diagonal-down" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M3 3l18 18" strokeWidth="1.75" />
      </symbol>
      <symbol id="as-border-diagonal-up" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M3 21 21 3" strokeWidth="1.75" />
      </symbol>
      <symbol id="as-border-outer-thick" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h18v18H3ZM3 12h18M12 3v18" strokeOpacity=".22" strokeDasharray="1.5 2" />
        <path d="M3 3h18v18H3Z" strokeWidth="2.7" />
      </symbol>
      <symbol id="as-subtotal" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h10M3 7h10M3 11h10M3 16h10M3 20h10M17 3h4v8h-4M17 16h4v4h-4M19 11v5" />
      </symbol>
      <symbol id="as-pivot" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="3" width="18" height="18" rx="1.5" />
        <path d="M3 9h18M9 3v18M12 17h5v-5m-5 0h5m0 0v5" />
      </symbol>
      <symbol id="as-chart-data" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3v18h18M7 16V9M12 16V4M17 16v-5" />
        <rect x="14" y="14" width="8" height="8" rx="1" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
        <path d="M14 18h8M18 14v8" />
      </symbol>
      <symbol id="as-chart-type" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3v18h18M6 16V9M10 16V6m4 7 3-5 4 3" />
      </symbol>
      <symbol id="as-switch-row-column" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="3" width="18" height="18" rx="1.5" />
        <path d="M3 9h18M9 3v18M12 16h6m-2-2 2 2-2 2M16 12v6" />
      </symbol>
      <symbol id="as-image-replace" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M21 12V5a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h7M3 16l6-6 5 5" />
        <circle cx="8" cy="7" r="1.2" />
        <path d="M14 17h8m-3-3 3 3-3 3M22 21h-8m3-3-3 3 3 3" />
      </symbol>
      <symbol id="as-remove-background" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="3" width="18" height="18" rx="2" />
        <path d="m3 15 6-6 5 5 3-3 4 4M3 21 21 3" strokeDasharray="2 3" />
        <circle cx="8" cy="7" r="1.2" />
      </symbol>
      <symbol id="as-rounded-rectangle" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="5" width="18" height="14" rx="3.5" />
      </symbol>
      <symbol id="as-shape-style" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="3" width="13" height="13" rx="2.2" />
        <circle cx="16" cy="16" r="6" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
        <path d="M13 16h6M16 13v6" />
      </symbol>
      <symbol id="as-outline-color" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="4" y="4" width="16" height="16" rx="3" />
        <path d="M2 22h20" strokeWidth="2.5" />
      </symbol>
      <symbol id="as-theme-font" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="3" width="18" height="18" rx="3" />
        <path d="m7 17 5-10 5 10M9 13h6" />
      </symbol>
      <symbol id="as-theme-colors" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <circle cx="8" cy="8" r="5" />
        <circle cx="16" cy="8" r="5" />
        <circle cx="12" cy="16" r="5" />
      </symbol>
      <symbol id="as-bring-forward" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="7" width="13" height="13" rx="1.5" />
        <rect x="8" y="2.5" width="13" height="13" rx="1.5" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
        <path d="M11 9h7m-3.5-3.5v7" />
      </symbol>
      <symbol id="as-bring-front" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="7" width="13" height="13" rx="1.5" />
        <rect x="8" y="2.5" width="13" height="13" rx="1.5" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
        <path d="M11 8h7M11 11h7M11 5h7" />
      </symbol>
      <symbol id="as-send-backward" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="8" y="2.5" width="13" height="13" rx="1.5" />
        <rect x="3" y="7" width="13" height="13" rx="1.5" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
        <path d="M6 13h7" />
      </symbol>
      <symbol id="as-send-back" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="8" y="2.5" width="13" height="13" rx="1.5" />
        <rect x="3" y="7" width="13" height="13" rx="1.5" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
        <path d="M6 10h7M6 13h7M6 16h7" />
      </symbol>
      <symbol id="as-shadow" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="7" y="7" width="14" height="14" rx="2" fill="currentColor" fillOpacity=".2" stroke="none" />
        <rect x="3" y="3" width="14" height="14" rx="2" />
      </symbol>
      <symbol id="as-reflection" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="4" y="3" width="16" height="8" rx="1.5" />
        <rect x="4" y="15" width="16" height="6" rx="1.5" strokeOpacity=".3" />
        <path d="M2 13h20" />
      </symbol>
      <symbol id="as-soft-edges" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="6" y="6" width="12" height="12" rx="2" />
        <rect x="3" y="3" width="18" height="18" rx="4" strokeOpacity=".25" strokeDasharray="1 3" />
      </symbol>
      <symbol id="as-vertices" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="m4 18 4-14 12 5-2 12Z" />
        <rect x="2.6" y="16.6" width="2.8" height="2.8" rx="0.4" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
        <rect x="6.6" y="2.6" width="2.8" height="2.8" rx="0.4" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
        <rect x="18.6" y="7.6" width="2.8" height="2.8" rx="0.4" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
        <rect x="16.6" y="19.6" width="2.8" height="2.8" rx="0.4" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
      </symbol>
      <symbol id="as-slide-master" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="5" y="2" width="17" height="13" rx="1.3" />
        <path d="M5 7H2v15h17v-7M9 5h9M9 9h6" />
      </symbol>
      <symbol id="as-section" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 4h18M3 9h18M3 14h18M3 19h12M18 17v4m-2-2h4" />
      </symbol>
      <symbol id="as-play-start" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3v18m5-18 13 9-13 9Z" />
      </symbol>
      <symbol id="as-play-current" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="2.5" y="4" width="19" height="16" rx="1.5" />
        <path d="m9 8 7 4-7 4Z" />
      </symbol>
      <symbol id="as-hide-slide" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="14" rx="1.5" />
        <path d="M12 18v4M8 22h8M2 2l20 20" />
      </symbol>
      <symbol id="as-custom-show" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="2.5" y="3" width="19" height="17" rx="1.4" />
        <path d="M7 7h3M7 12h3M7 17h3m5-10 4 5-4 5Z" />
      </symbol>
      <symbol id="as-transition" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="2.5" y="4" width="12" height="16" rx="1.2" />
        <rect x="9.5" y="4" width="12" height="16" rx="1.2" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
        <path d="M6 12h12m-3-3 3 3-3 3" />
      </symbol>
      <symbol id="as-transition-morph" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="2" y="5" width="8" height="14" rx="1" />
        <circle cx="17" cy="12" r="5" />
        <path d="M10 12h2" />
      </symbol>
      <symbol id="as-transition-fade" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1.5" />
        <path d="M7 7v10M12 7v10M17 7v10" strokeOpacity=".3" strokeWidth="2.7" />
      </symbol>
      <symbol id="as-transition-push" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1.5" />
        <path d="M3 12h16m-5-5 5 5-5 5" />
      </symbol>
      <symbol id="as-transition-wipe" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1.5" />
        <path d="M12 4v16M5 7h4M5 10h4M5 13h4M5 16h4" />
      </symbol>
      <symbol id="as-transition-split" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1.5" />
        <path d="M12 4v16M10 12H5m2-2-2 2 2 2M14 12h5m-2-2 2 2-2 2" />
      </symbol>
      <symbol id="as-transition-circle" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1.5" />
        <circle cx="12" cy="12" r="5" />
      </symbol>
      <symbol id="as-transition-cover" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1.5" />
        <path d="M3 7h12v10H3m8-8 4 3-4 3" />
      </symbol>
      <symbol id="as-transition-pull" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1.5" />
        <path d="M9 4v16m9-8H6m3-3-3 3 3 3" />
      </symbol>
      <symbol id="as-transition-dissolve" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1.5" />
        <rect x="6" y="7" width="1.5" height="1.5" rx="0.25" fill="currentColor" stroke="none" />
        <rect x="10" y="7" width="1.5" height="1.5" rx="0.25" fill="currentColor" stroke="none" />
        <rect x="14" y="7" width="1.5" height="1.5" rx="0.25" fill="currentColor" stroke="none" />
        <rect x="18" y="7" width="1.5" height="1.5" rx="0.25" fill="currentColor" stroke="none" />
        <rect x="6" y="11" width="1.5" height="1.5" rx="0.25" fill="currentColor" stroke="none" />
        <rect x="14" y="11" width="1.5" height="1.5" rx="0.25" fill="currentColor" stroke="none" />
        <rect x="18" y="11" width="1.5" height="1.5" rx="0.25" fill="currentColor" stroke="none" />
        <rect x="10" y="15" width="1.5" height="1.5" rx="0.25" fill="currentColor" stroke="none" />
        <rect x="18" y="15" width="1.5" height="1.5" rx="0.25" fill="currentColor" stroke="none" />
      </symbol>
      <symbol id="as-transition-zoom" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="4" width="18" height="16" rx="1.5" />
        <rect x="8" y="8" width="8" height="8" rx="0.7" />
        <path d="M3 4l5 4M21 20l-5-4" />
      </symbol>
      <symbol id="as-transition-random" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 6h3c5 0 7 12 12 12h3m-3-3 3 3-3 3M3 18h3c5 0 7-12 12-12h3m-3-3 3 3-3 3" />
      </symbol>
      <symbol id="as-path-circle" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M21 12a9 9 0 1 1-2.6-6.4M21 3v6h-6" />
      </symbol>
      <symbol id="as-path-zigzag" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 19 9 5l6 14 6-14m-5 2 5-2 1 6" />
      </symbol>
      <symbol id="as-page-merge" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="2" y="3" width="8" height="11" rx="1" />
        <rect x="14" y="3" width="8" height="11" rx="1" />
        <path d="M6 14v4h12v-4M12 18v4m-3-3 3 3 3-3" />
      </symbol>
      <symbol id="as-page-split" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="5" y="2" width="14" height="10" rx="1" />
        <path d="M12 12v4H5v5m14 0v-5h-7M2 18l3 3 3-3m8 0 3 3 3-3" />
      </symbol>
      <symbol id="as-compress" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M7 2.75h7.5L19 7.25V20a1.25 1.25 0 0 1-1.25 1.25H6.25A1.25 1.25 0 0 1 5 20V4a1.25 1.25 0 0 1 1.25-1.25H7Z" />
        <path d="M14.5 2.75v4.5H19" />
        <path d="M8 11l3 3m-3 0h3v-3M16 18l-3-3m3 0h-3v3" />
      </symbol>
      <symbol id="as-redaction" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M7 2.75h7.5L19 7.25V20a1.25 1.25 0 0 1-1.25 1.25H6.25A1.25 1.25 0 0 1 5 20V4a1.25 1.25 0 0 1 1.25-1.25H7Z" />
        <path d="M14.5 2.75v4.5H19" />
        <path d="M8 11h8M8 14.5h8M8 18h5" strokeWidth="2.6" />
      </symbol>
      <symbol id="as-checkpoint" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M5 3v18M5 4h13l-3 5 3 5H5" />
        <circle cx="5" cy="21" r="1" fill="currentColor" />
      </symbol>
      <symbol id="as-context" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M7 2H2v5M17 2h5v5M2 17v5h5M22 17v5h-5" />
        <path d="M6 7h12M6 12h12M6 17h8" />
      </symbol>
      <symbol id="as-focus-lock" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M7 2H2v5M17 2h5v5M2 17v5h5M22 17v5h-5" />
        <rect x="7" y="10" width="10" height="8" rx="1.4" />
        <path d="M9 10V7a3 3 0 0 1 6 0v3" />
      </symbol>
      <symbol id="as-reduce-motion" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <circle cx="12" cy="12" r="8" />
        <path d="M2 3l20 18M7 9l9 3-9 3M2 8h2M20 16h2" />
      </symbol>
      <symbol id="as-backlinks" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 7h10a6 6 0 0 1 0 12H9M7 3 3 7l4 4" />
        <path d="M7 14h4M5 18h2" />
      </symbol>
      <symbol id="as-block-link" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="3" y="3" width="8" height="8" rx="1.2" />
        <rect x="13" y="13" width="8" height="8" rx="1.2" />
        <path d="m9 9 6 6" />
      </symbol>
      <symbol id="as-frontmatter" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 4h5M3 12h5M3 20h5" />
        <rect x="12" y="2" width="9" height="4" rx="1" />
        <rect x="12" y="10" width="9" height="4" rx="1" />
        <rect x="12" y="18" width="9" height="4" rx="1" />
      </symbol>
      <symbol id="as-syntax-collapse" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M3 3h6M3 7h6M4 2l-1 7M8 2 7 9M13 3h8M17 3v7M3 17h18m-4-4 4 4-4 4" />
      </symbol>
      <symbol id="as-apply-all" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="2" y="3" width="14" height="13" rx="1.4" />
        <rect x="8" y="8" width="14" height="13" rx="1.4" fill="white" style={{ fill: "var(--icon-surface,#FFFFFF)" }} />
        <path d="m11 14 3 3 5-6" />
      </symbol>
      <symbol id="as-zoom-jump" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <rect x="2" y="3" width="12" height="9" rx="1.2" />
        <rect x="10" y="14" width="12" height="8" rx="1.2" />
        <path d="M8 12v6h2M6 7h4M8 5v4" />
      </symbol>
      <symbol id="as-convert" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M7 2.75h7.5L19 7.25V20a1.25 1.25 0 0 1-1.25 1.25H6.25A1.25 1.25 0 0 1 5 20V4a1.25 1.25 0 0 1 1.25-1.25H7Z" />
        <path d="M14.5 2.75v4.5H19" />
        <path d="M2 11h7m-3-3 3 3-3 3M22 17h-7m3-3-3 3 3 3" />
      </symbol>
      <symbol id="as-merge-field" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.75" strokeLinecap="round" strokeLinejoin="round">
        <path d="M8 3H4v18h4M16 3h4v18h-4M8 12h8m-5-3 3 3-3 3" />
      </symbol>
    </svg>
  )
})

export interface V2IconProps extends Omit<React.SVGProps<SVGSVGElement>, 'name'> {

  name: V2IconName | (string & {})

  size?: number | undefined

  title?: string | undefined
}

export const V2Icon = memo(function V2Icon({
  name,
  size = 16,
  title,
  className,
  style,
  strokeWidth = 1.75,
  ...rest
}: V2IconProps): React.JSX.Element {
  const symbolId = resolveV2SymbolId(name)
  const mergedClassName = className ? `as-v2-icon ${className}` : 'as-v2-icon'
  return (
    <svg
      {...rest}
      viewBox="0 0 24 24"
      width={size}
      height={size}
      fill="none"
      stroke="currentColor"
      strokeWidth={strokeWidth}
      strokeLinecap="round"
      strokeLinejoin="round"
      className={mergedClassName}
      style={{
        flexShrink: 0,
        verticalAlign: 'middle',
        ...style,
      }}
      role={title ? 'img' : undefined}
      aria-label={title}
      aria-hidden={title ? undefined : true}
    >
      <use href={`#${symbolId}`} />
    </svg>
  )
})
