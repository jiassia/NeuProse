import JSZip from 'jszip'
import { parseDocx, patchParagraphTexts } from '@neuprose/docx-engine'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'

/** Limit closed-file review writes to one unprotected body paragraph. Preserve all unrelated package entries. */
export async function readWordReview(bytes: Buffer) {
  const parsed = await parseDocx(bytes)
  const paragraphs = parsed.blocks.filter(b => !b.hidden && ['paragraph', 'heading', 'listItem'].includes(b.type))
    .map(block => ({ xml: block.originalXml, text: block.runs?.map(run => run.text).join('') ?? '' }))
  const text = paragraphs.map(p => p.text).join('\n')
  const replace = async (before: string, after: string) => {
    const match = paragraphs.filter(p => p.text.includes(before))
    const paragraph = match[0], xml = paragraph?.xml
    if (match.length !== 1 || !xml || !paragraph || paragraph.text.indexOf(before) !== paragraph.text.lastIndexOf(before) ||
        /[\r\n]/.test(after) || /<(?:m:|w:(?:fldChar|instrText|fldSimple|sdt|ins|del|drawing|object|footnoteReference|endnoteReference|commentRangeStart|commentRangeEnd|hyperlink|tab|br)\b)/.test(xml))
      throw new RuntimeError('CAPABILITY_UNSUPPORTED', '请在 Word 编辑器中审阅跨段、字段或带保护对象的文字。')
    const patched = patchParagraphTexts(xml, paragraph.text.replace(before, () => after))
    const archive = await JSZip.loadAsync(bytes)
    const body = await archive.file('word/document.xml')?.async('string')
    if (!patched || !body || body.indexOf(xml) < 0 || body.indexOf(xml) !== body.lastIndexOf(xml))
      throw new RuntimeError('CONFLICT', '无法唯一定位原始 Word 段落。')
    archive.file('word/document.xml', body.replace(xml, () => patched))
    const out = await archive.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
    const roundtrip = await parseDocx(out)
    const reopened = roundtrip.blocks.filter(b => !b.hidden && ['paragraph', 'heading', 'listItem'].includes(b.type))
      .map(b => b.runs?.map(run => run.text).join('') ?? '').join('\n')
    if (reopened !== text.replace(before, () => after)) throw new RuntimeError('CONFLICT', '转换后的 Word 段落未通过重开核验。')
    return out
  }
  return { text, replace }
}
