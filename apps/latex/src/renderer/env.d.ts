/// <reference types="vite/client" />

import type { LatexApi } from '../shared/ipc'

declare global {
  interface Window {
    latexApi: LatexApi
  }
}

export {}
