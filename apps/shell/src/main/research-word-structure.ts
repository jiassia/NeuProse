import { decodeEntities } from '@neuprose/docx-engine'
import { scanBody } from '../../../../packages/docx-engine/src/scan'

export interface WordFragment {
  name: string
  xml: string
}

const openingTag = /^<[^\s/>]+(?:"[^"]*"|'[^']*'|[^"'>])*>/
const wrappers = new Set(['w:customXml', 'w:ins', 'w:moveTo', 'w:sdt', 'w:sdtContent'])
const deleted = new Set(['w:del', 'w:moveFrom'])
const textContainers = new Set(['w:p', 'w:r', 'w:hyperlink', 'w:smartTag', 'w:fldSimple'])
const nonTextContent = new Set([
  'w:drawing',
  'w:object',
  'w:pict',
  'w:sym',
  'w:altChunk',
  'w:tbl',
  'w:footnoteReference',
  'w:endnoteReference',
  'm:oMath',
  'm:oMathPara',
])

function openingXml(fragment: WordFragment): string {
  return openingTag.exec(fragment.xml)?.[0] ?? ''
}

export function wordAttribute(
  fragment: WordFragment | undefined,
  name: string,
): string | undefined {
  if (!fragment) return
  const value = new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(openingXml(fragment))
  if (value) return decodeEntities(value[1] ?? value[2]!)
}

export function wordFragment(xml: string): WordFragment {
  return { name: /^<([^\s/>]+)/.exec(xml)?.[1] ?? '', xml }
}

export function wordChildren(fragment: WordFragment): WordFragment[] {
  const start = openingXml(fragment)
  const end = fragment.xml.lastIndexOf('</' + fragment.name + '>')
  if (end < start.length) return []
  const content = '<w:body>' + fragment.xml.slice(start.length, end) + '</w:body>'
  return scanBody(content).elements.map((child) => ({
    name: child.name,
    xml: content.slice(child.start, child.end),
  }))
}

export function visibleWordChildren(fragment: WordFragment): WordFragment[] {
  if (fragment.name !== 'mc:AlternateContent') return wordChildren(fragment)
  const children = wordChildren(fragment)
  const branch =
    children.find((child) => child.name === 'mc:Choice') ??
    children.find((child) => child.name === 'mc:Fallback')
  return branch ? wordChildren(branch) : []
}

export function wordElements(fragments: WordFragment[], names: string[]): WordFragment[] {
  return fragments.flatMap((fragment) => {
    if (names.includes(fragment.name)) return [fragment]
    if (wrappers.has(fragment.name) || fragment.name === 'mc:AlternateContent')
      return wordElements(visibleWordChildren(fragment), names)
    return []
  })
}

export function omitWordFragment(fragment: WordFragment): boolean {
  return deleted.has(fragment.name) || /Pr$/.test(fragment.name)
}

export function wordParagraphText(fragment: WordFragment): string {
  switch (fragment.name) {
    case 'w:t': {
      const start = openingXml(fragment)
      const end = fragment.xml.lastIndexOf('</w:t>')
      return end < 0 ? '' : decodeEntities(fragment.xml.slice(start.length, end))
    }
    case 'w:tab':
    case 'w:ptab':
      return '\t'
    case 'w:br':
    case 'w:cr':
      return '\n'
    case 'w:noBreakHyphen':
      return '\u2011'
    case 'w:softHyphen':
      return '\u00ad'
  }
  return textContainers.has(fragment.name) ||
    wrappers.has(fragment.name) ||
    fragment.name === 'mc:AlternateContent'
    ? visibleWordChildren(fragment).map(wordParagraphText).join('')
    : ''
}

export function wordParagraphStyle(fragment: WordFragment): string | undefined {
  const props = wordChildren(fragment).find((child) => child.name === 'w:pPr')
  return wordAttribute(
    props && wordChildren(props).find((child) => child.name === 'w:pStyle'),
    'w:val',
  )
}

export function wordCaptionKind(text: string): 'image' | 'table' | undefined {
  const reference =
    /^(figure|fig\.?|chart|图|圖|table|tab\.?|表)\s*(?=[\d０-９一二三四五六七八九十])/iu.exec(
      text.trim(),
    )
  if (reference) return /^(table|tab\.?|表)$/iu.test(reference[1]!) ? 'table' : 'image'
}

export function adjacentWordCaption(
  kind: 'image' | 'table',
  before?: { text: string; style?: string },
  after?: { text: string; style?: string },
): string | undefined {
  const captions = [before, after].filter((candidate) => {
    if (!candidate?.text.trim()) return false
    const label = wordCaptionKind(candidate.text)
    return label === kind || (label === undefined && /^caption$/iu.test(candidate.style ?? ''))
  })
  return captions.length === 1 ? captions[0]?.text : undefined
}

function hasNonTextContent(fragment: WordFragment): boolean {
  if (nonTextContent.has(fragment.name)) return true
  if (omitWordFragment(fragment) || fragment.name === 'w:t') return false
  return visibleWordChildren(fragment).some(hasNonTextContent)
}

export function readWordTableGrid(fragment: WordFragment) {
  const children = wordChildren(fragment)
  let nativeImportIssue: string | undefined
  let headerCount = 0
  const rows = wordElements(children, ['w:tr']).map((row) => {
    const children = wordChildren(row)
    const props = children.find((child) => child.name === 'w:trPr')
    for (const prop of props ? wordChildren(props) : []) {
      const value = wordAttribute(prop, 'w:val')
      if (prop.name === 'w:tblHeader' && !['0', 'false', 'off'].includes(value ?? '')) headerCount++
      if ((prop.name === 'w:gridBefore' || prop.name === 'w:gridAfter') && value !== '0')
        nativeImportIssue = 'The Word table has an incomplete grid'
    }
    return wordElements(children, ['w:tc']).map((cell) => {
      const children = wordChildren(cell)
      const blocks = wordElements(children, ['w:p', 'w:tbl'])
      const props = children.find((child) => child.name === 'w:tcPr')
      if (
        props &&
        wordChildren(props).some(
          (prop) =>
            prop.name === 'w:vMerge' ||
            prop.name === 'w:hMerge' ||
            (prop.name === 'w:gridSpan' && wordAttribute(prop, 'w:val') !== '1'),
        )
      )
        nativeImportIssue = 'The Word table has merged cells'
      if (children.some(hasNonTextContent))
        nativeImportIssue = 'The Word table contains embedded objects or nested tables'
      return blocks
        .filter((child) => child.name === 'w:p')
        .map(wordParagraphText)
        .join('\n')
    })
  })
  const width = rows[0]?.length ?? 0
  if (headerCount > 1) nativeImportIssue = 'The Word table has multiple designated header rows'
  if (
    rows.length < 2 ||
    rows.length > 2000 ||
    width < 2 ||
    width > 12 ||
    rows.some((row) => row.length !== width)
  )
    nativeImportIssue ??=
      'The Word table must have a rectangular grid of 2–2000 rows and 2–12 columns'
  const props = children.find((child) => child.name === 'w:tblPr')
  const title = wordAttribute(
    props && wordChildren(props).find((child) => child.name === 'w:tblCaption'),
    'w:val',
  )
  return { rows, title, nativeImportIssue }
}
