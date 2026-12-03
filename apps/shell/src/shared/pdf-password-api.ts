export const PDF_PASSWORD_CHANNELS = {
  getState: 'pdf-password:get-state',
  submit: 'pdf-password:submit',
  cancel: 'pdf-password:cancel',
  changed: 'pdf-password:changed',
} as const

export interface PdfPasswordUiStrings {
  title: string

  prompt: string

  retryPrompt: string
  ok: string
  cancel: string

  verifying: string

  label: string

  placeholder: string

  show: string
  hide: string
}

export interface PdfPasswordUiState {

  fileName: string

  retry: boolean

  busy: boolean

  lang: string
  strings: PdfPasswordUiStrings
}

export interface PdfPasswordWindowApi {
  getState(): Promise<PdfPasswordUiState | null>
  submit(password: string): void
  cancel(): void
  onState(handler: (state: PdfPasswordUiState) => void): () => void
}
