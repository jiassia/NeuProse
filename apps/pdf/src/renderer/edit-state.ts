import type { LocalMarkup } from './annotations'
import type { LocalDrawing } from './DrawLayer'
import type { LocalImageEdit } from './ImageEditLayer'
import type { SavedNoteAnnot } from './note-threads'
import type { HeaderFooterConfig, WatermarkConfig } from './stamps'
import type { LocalTextEdit, LocalTextInsert } from './text-edit-preview'
import type {
  BlankPageInput,
  FormValueInput,
  MarkupType,
  MetadataInput,
  OutlineEntryInput,
  PageImageRef,
} from '../shared/ipc'

export const MARKUP_TYPE_BY_ANNOT: Record<number, MarkupType> = {
  9: 'highlight',
  10: 'underline',
  11: 'squiggly',
  12: 'strikeout',
}

export const rectsNear = (a: readonly number[], b: readonly number[], tolerance = 2): boolean =>
  a.length === 4 &&
  b.length === 4 &&
  a.every((value, index) => Math.abs(value - b[index]!) <= tolerance)

export interface StampConfig {
  wm: WatermarkConfig | null
  hf: HeaderFooterConfig | null
}

export interface SavedMarkupAnnot {
  pageIndex: number

  objNum: number
  type: MarkupType
  quads: number[][]
  rect: [number, number, number, number]
}

export interface LocalAnnotDelete {
  id: string
  annot: SavedMarkupAnnot | SavedNoteAnnot
}

export interface LocalNoteEdit {
  id: string
  annot: SavedNoteAnnot
  contents: string
}

export interface LocalBlankPage {
  id: string
  input: BlankPageInput
}

export interface EditSnapshot {
  markups: LocalMarkup[]
  annotDeletes: LocalAnnotDelete[]
  noteEdits: LocalNoteEdit[]
  drawings: LocalDrawing[]
  textEdits: LocalTextEdit[]
  textInserts: LocalTextInsert[]
  imageEdits: LocalImageEdit[]
  stampCfg: StampConfig | null
  formEdits: Map<string, FormValueInput>
  blankPages: LocalBlankPage[]
  rotations: Map<number, number>
  deleted: Set<number>
  order: number[] | null
  metadata: MetadataInput | null
}

export interface SavedSnapshot {
  attachments: import('./attachment-save').AttachmentChanges
  attachmentBaseline: ReadonlyMap<string, string>

  restoreEpoch?: number
  markupIds: Set<string>
  annotDeleteIds: Set<string>
  noteEditIds: Set<string>

  noteEditWritten: Map<number, string>
  drawingIds: Set<string>
  textEditIds: Set<string>
  textInsertIds: Set<string>
  imageEditIds: Set<string>
  stampCfg: StampConfig | null
  formEdits: Map<string, FormValueInput>
  blankPageIds: Set<string>
  rotations: Map<number, number>
  metadata: MetadataInput | null

  outline: OutlineEntryInput[] | null

  pageMap: Map<number, number>
}

export type AnnotSelection =
  | {
      kind: 'markup' | 'drawing' | 'textEdit' | 'textInsert' | 'imageEdit'
      id: string
      x: number
      y: number
    }
  | { kind: 'savedMarkup'; annot: SavedMarkupAnnot; x: number; y: number }
  | { kind: 'pageImage'; ref: PageImageRef; x: number; y: number }
  | { kind: 'stamp'; x: number; y: number }
