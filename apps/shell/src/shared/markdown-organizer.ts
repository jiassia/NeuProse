export interface MarkdownOrganizerRequest {
  root: string
  files: string[]
  mode: 'merge' | 'split'
  directory: string
  name: string
  level: number
}

export interface MarkdownOrganizerPreview {
  token: string
  outputs: { path: string; sources: string[]; sample: string }[]
  issues: { path: string; kind: 'collision' | 'footnote' | 'anchor' | 'link' | 'reference' | 'metadata'; detail: string }[]
  linkChanges: number
  canSave: boolean
}

export type MarkdownOrganizerCommand =
  | { stage: 'preview'; input: MarkdownOrganizerRequest }
  | { stage: 'save'; input: MarkdownOrganizerRequest; token: string }
  | { stage: 'undo'; token: string }

export type MarkdownOrganizerResult =
  | { status: 'preview'; preview: MarkdownOrganizerPreview }
  | { status: 'saved'; token: string; paths: string[] }
  | { status: 'undone' }
