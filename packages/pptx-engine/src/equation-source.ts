export interface NativeEquationSource {
  omml: string
  latex?: string
  source: 'stored-latex' | 'omml'
}
const SOURCE_MARKER = 'neuprose-equation-source-v1:'
const MAX_SOURCE_CHARS = 200000
function base64Utf8(value: string): string {
  const bytes = new TextEncoder().encode(value)
  let binary = ''
  for (let i = 0; i < bytes.length; i += 0x8000)
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(binary)
}
export function equationSourceComment(latex: string, omml: string): string {
  if (!latex.trim() || latex.length > MAX_SOURCE_CHARS || omml.length > MAX_SOURCE_CHARS)
    throw new Error('Equation source exceeds the supported authoring budget.')
  return `<!--${SOURCE_MARKER}${base64Utf8(JSON.stringify({ latex, omml }))}-->`
}
export function equationSourceFromRawXml(rawXml: string): NativeEquationSource | undefined {
  const omml = /<m:oMath(?=[\s>])(?:\s[^>]*)?>[\s\S]*?<\/m:oMath>/.exec(rawXml)?.[0]
  if (!omml || omml.length > MAX_SOURCE_CHARS) return undefined
  const comment = /<!--neuprose-equation-source-v1:([A-Za-z0-9+/=]+)-->/.exec(rawXml)?.[1]
  if (comment && comment.length < MAX_SOURCE_CHARS * 4) {
    try {
      const binary = atob(comment),
        bytes = Uint8Array.from(binary, (char) => char.charCodeAt(0))
      const saved = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes)) as {
        latex?: unknown
        omml?: unknown
      }
      if (
        saved.omml === omml &&
        typeof saved.latex === 'string' &&
        saved.latex.trim() &&
        saved.latex.length <= MAX_SOURCE_CHARS
      )
        return { omml, latex: saved.latex, source: 'stored-latex' }
    } catch {

    }
  }
  return { omml, source: 'omml' }
}
