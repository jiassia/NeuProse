declare module '*.md?raw' {
  const content: string
  export default content
}

import type { DesktopApi } from '../shared/desktop-api'
import type { ProjectApi } from '@neuprose/project-store'

declare global {
  interface Window {
    readonly desktopApi: DesktopApi
    readonly projectApi: ProjectApi

    readonly nativeSpell?: {
      readonly isWordMisspelled: (word: string) => boolean
      readonly getWordSuggestions: (word: string) => string[]
    }
  }
}

export {}
