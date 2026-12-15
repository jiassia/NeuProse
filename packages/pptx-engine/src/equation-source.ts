import { XMLValidator } from 'fast-xml-parser'

/** Accept one self-contained Word math expression; never carry external relationships into a slide. */
export function standaloneWordEquation(xml: string): string {
  const math = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  if (xml.length > 200000 || !/^<m:oMath(?=[\s>])/.test(xml) || !xml.endsWith('</m:oMath>') ||
      /<!|<\?|\br:(?:id|embed|link)\s*=/.test(xml) || /<\/?(?![mw]:)[A-Za-z]/.test(xml) ||
      [...xml.matchAll(/\bxmlns:([\w.-]+)=["']([^"']+)["']/g)].some(([, prefix, uri]) =>
        (prefix === 'm' && uri !== math) || (prefix === 'w' && uri !== word)) ||
      XMLValidator.validate(xml) !== true) throw new Error('Unsupported Word OMML expression')
  const namespaced = xml.replace(/^<m:oMath\b([^>]*)>/, (_tag, attrs: string) =>
    '<m:oMath' + attrs + (/\bxmlns:m=/.test(attrs) ? '' : ' xmlns:m="' + math + '"') +
    (/\bxmlns:w=/.test(attrs) ? '' : ' xmlns:w="' + word + '"') + '>')
  return namespaced
}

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
