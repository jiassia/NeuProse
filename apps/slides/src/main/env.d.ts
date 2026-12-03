declare module '*?asset' {
  const path: string
  export default path
}

declare module 'bidi-js' {
  interface BidiApi {
    getEmbeddingLevels(
      text: string,
      explicitDirection?: 'ltr' | 'rtl',
    ): { levels: Uint8Array; paragraphs: Array<{ start: number; end: number; level: number }> }
  }
  export default function bidiFactory(): BidiApi
}

declare module '*/harfbuzzjs/dist/harfbuzz.js' {
  function createHarfBuzz(moduleArg?: Record<string, unknown>): Promise<unknown>
  export default createHarfBuzz
}
