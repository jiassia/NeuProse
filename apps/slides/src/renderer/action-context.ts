import type { RehearsalSource } from '../shared/rehearsal'
import type { NarrationTake } from './narration/use-recording'
import type { PathCmd } from './edit-points'
import type React from 'react'
import type { GroupRenderNode, RenderNode, RenderSlide } from '@neuprose/pptx-render'
import type {
  AnimationItem,
  GetLayoutsResult,
  LinkTargetOp,
  MasterPartItem,
  PasteSlideMode,
  SectionInfo,
  TransitionKind,
} from '../shared/ipc'
import type { BrushFormat } from './format-brush'
import type { InkTool } from './ink'
import type { SlidesViewMode } from './components/ribbon-shared'
import type { CustomShow } from './slideshow-utils'

type Set<T> = React.Dispatch<React.SetStateAction<T>>

export interface EditCaret {
  x: number
  y: number
  select?: 'word'
}

export interface EditingState {
  sourceId: string
  caret?: EditCaret
  groupId?: string
  replaceWith?: string

  selectAll?: boolean

  discardIfEmpty?: boolean
}

export interface EditingCellState {
  sourceId: string
  row: number
  col: number
}

export type TimedRehearsal = { source: RehearsalSource; seconds: number[] }
export type DocumentRecording = NarrationTake & { source: RehearsalSource }

export interface SlideShowState {
  startAt: number
  customOrder?: number[]
  captured?: { slides: RenderSlide[]; source: RehearsalSource }
  rehearse?: boolean

  record?: boolean
}

export type CtxMenuState =
  | { kind: 'element'; x: number; y: number; targetId: string; cell?: { row: number; col: number } }
  | { kind: 'canvas'; x: number; y: number }

  | { kind: 'text'; x: number; y: number; collapsed: boolean }
  | { kind: 'thumb'; x: number; y: number; index: number }

  | { kind: 'gap'; x: number; y: number; pos: number }

  | { kind: 'section'; x: number; y: number; sectionId: string | null }
  | null

export interface CropTargetState {
  sourceId: string

  box: { x: number; y: number; w: number; h: number }
  srcRect?: { l: number; t: number; r: number; b: number }

  fullBox: { x: number; y: number; w: number; h: number }

  dataUrl?: string
}

export interface EditPointsState {
  sourceId: string
  vertex: number | null

  dragging?: boolean
}

export interface CutoutTargetState {
  sourceId: string
  dataUrl: string
}

export interface LinkDialogState {

  sourceId: string | null
  initial: LinkTargetOp | null

  run?: boolean
}

export interface RedactDialogState {

  sourceId: string | null

  run: boolean

  seed: string
}

export interface UngroupedSet {
  slidePath: string
  sourceIds: string[]
}

export interface HfDialogState {
  footer: string | null
  slideNum: boolean
  date: string | null
}

export interface ChartDataDialogInit {
  target: { slideIndex: number; sourceId: string }
  kind: string
  title: string
  categories: string[]
  series: Array<{ name: string; values: number[] }>
}

export interface ActionCtx {

  slides: RenderSlide[]
  setSlides: Set<RenderSlide[]>
  current: number
  setCurrent: Set<number>

  selectedSlides: number[]
  setSelectedSlides: Set<number[]>

  slide: RenderSlide | undefined
  path: string | null
  setPath: Set<string | null>
  setDirty: Set<boolean>
  setStatus: Set<string>
  images: Map<string, HTMLImageElement>

  selectedIds: string[]
  setSelectedIds: Set<string[]>
  editing: EditingState | null
  setEditing: Set<EditingState | null>
  editingCell: EditingCellState | null
  setEditingCell: Set<EditingCellState | null>
  enteredGroupId: string | null
  setEnteredGroupId: Set<string | null>
  enteredGroupNode: GroupRenderNode | null
  selectedNode: RenderNode | null
  ungroupedSets: UngroupedSet[]
  setUngroupedSets: Set<UngroupedSet[]>

  setHasClipboard: Set<boolean>
  hasClipboard: boolean
  canPasteSlide: boolean
  setCanPasteSlide: Set<boolean>

  pasteFloater: { index: number; mode: PasteSlideMode } | null
  setPasteFloater: Set<{ index: number; mode: PasteSlideMode } | null>
  brushFormat: BrushFormat | null
  setBrushFormat: Set<BrushFormat | null>
  brushMode: 'once' | 'continuous' | null
  setBrushMode: Set<'once' | 'continuous' | null>

  inkTool: InkTool
  setInkTool: Set<InkTool>
  viewMode: SlidesViewMode

  animations: AnimationItem[]
  setAnimations: Set<AnimationItem[]>
  selAnim: number
  setSelAnim: Set<number>
  setHoverAnim: Set<{ nonce: number; items: AnimationItem[] } | null>
  setTransition: Set<TransitionKind>
  animByParagraph: boolean
  timingIdx: number

  slideShow: SlideShowState | null
  setSlideShow: Set<SlideShowState | null>
  presenter: { startAt: number } | null
  setPresenter: Set<{ startAt: number } | null>
  setCustomShows: Set<CustomShow[]>
  setCustomShowDlgOpen: Set<boolean>
  pendingRehearse: TimedRehearsal | null
  setPendingRehearse: Set<TimedRehearsal | null>

  pendingRecording: DocumentRecording | null
  setPendingRecording: Set<DocumentRecording | null>

  sections: SectionInfo[]
  setSections: Set<SectionInfo[]>
  renamingSec: { id: string; value: string } | null
  setRenamingSec: Set<{ id: string; value: string } | null>
  setCollapsedSecs: Set<globalThis.Set<string>>

  ctxMenu: CtxMenuState
  setCtxMenu: Set<CtxMenuState>
  cropTarget: CropTargetState | null
  setCropTarget: Set<CropTargetState | null>

  overlayOpen: boolean
  cutoutTarget: CutoutTargetState | null
  setCutoutTarget: Set<CutoutTargetState | null>
  editPointsTarget: EditPointsState | null
  setEditPointsTarget: Set<EditPointsState | null>

  commitEditPoints: (
    sourceId: string,
    path: { w: number; h: number; cmds: PathCmd[] },
    preview: boolean,
  ) => void
  linkDialog: LinkDialogState | null
  setLinkDialog: Set<LinkDialogState | null>
  redactDialog: RedactDialogState | null
  setRedactDialog: Set<RedactDialogState | null>
  setHfDialog: Set<HfDialogState | null>
  setEqDialogOpen: Set<boolean>
  setChartDataDialogInit: Set<ChartDataDialogInit | null>
  setChartDataDialogOpen: Set<boolean>
  setFindOpen: Set<boolean>
  setPrintDlgOpen: Set<boolean>

  zoom: number
  setZoom: Set<number>
  masterItems: MasterPartItem[] | null

  layouts: GetLayoutsResult['layouts'] | null
  showRuler: boolean
  showGrid: boolean
  showGuides: boolean
  toggleRuler: () => void
  toggleGrid: () => void
  toggleGuides: () => void

  recorderRef: { current: { rec: MediaRecorder; stream: MediaStream } | null }
  setRecording: Set<boolean>

  editingActiveRef: { current: boolean }

  applySlide: (slideIndex: number, updated: RenderSlide) => void

  applyDeck: (all: RenderSlide[], goTo?: number) => void
  flushNotes: () => Promise<void>
  findNodeCtx: (id: string) => { node: RenderNode; groupId?: string } | null
  groupIdOf: (id: string) => string | undefined
  startEdit: (sourceId: string, caret?: { x: number; y: number }) => void
  undo: () => Promise<void>
  redo: () => Promise<void>
  onTransform: (
    sourceId: string,
    box: { x: number; y: number; w: number; h: number; rotationDeg: number },
    preview?: boolean,
    groupId?: string,
  ) => Promise<void>

  openBgFormat: () => void

  openFormat: (section?: 'size') => void

  newComment: () => void

  openChangeShape: (targetId: string, x: number, y: number) => void
}
