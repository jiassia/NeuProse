export interface NotesDraft {
  index: number
  text: string

  base: string
  partPath?: string
}

export interface LoadedNotes {
  index: number
  text: string
}

export function startNotesDraft(
  prev: NotesDraft | null,
  loaded: LoadedNotes | null,
  index: number,
  text: string,
  partPath: string | undefined,
): NotesDraft {
  const base = prev?.index === index ? prev.base : loaded?.index === index ? loaded.text : ''
  return { index, text, base, partPath }
}

export function notesBaselineAfterFlush(
  loaded: LoadedNotes | null,
  index: number,
  storedText: string,
): LoadedNotes | null {
  if (loaded && loaded.index !== index) return loaded
  return { index, text: storedText }
}

export function notesDraftIndex(
  draft: Pick<NotesDraft, 'index' | 'partPath'>,
  slides: readonly { partPath?: string }[],
): number {
  if (draft.partPath) return slides.findIndex((s) => s.partPath === draft.partPath)
  return draft.index < slides.length ? draft.index : -1
}

export function retargetNotesDraft(
  draft: NotesDraft,
  slides: readonly { partPath?: string }[],
  storedNotes: string,
): NotesDraft | null {
  const index = notesDraftIndex(draft, slides)
  if (index < 0 || storedNotes !== draft.base) return null
  return index === draft.index ? draft : { ...draft, index }
}
