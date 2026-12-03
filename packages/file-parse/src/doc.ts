import WordExtractor from 'word-extractor'
import './vendor'

function normalizeText(text: string): string {
  return text.replace(/\r\n?/g, '\n').trim()
}

export async function docToText(bytes: Uint8Array): Promise<string> {
  const document = await new WordExtractor().extract(Buffer.from(bytes))
  const body = document.getBody({ filterUnicode: false })
  const textboxes = document.getTextboxes({
    filterUnicode: false,
    includeHeadersAndFooters: false,
  })
  return normalizeText([body, textboxes].filter((part) => part.trim()).join('\n'))
}
