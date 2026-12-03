import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import type { Selection } from '@tiptap/pm/state'

const ASIAN_RE =
  /[ᄀ-ᇿ⺀-⿟、-〿぀-ヿ㄀-ㄯ㄰-㆏㇀-ㇿ㐀-䶿一-鿿가-힯豈-﫿！-｠￠-￦]|[\uD840-\uD8BF][\uDC00-\uDFFF]/g





/* eslint-disable no-misleading-character-class -- Thai/Lao etc ranges contain combining marks but are intentional word characters */
const NON_ASIAN_WORD_RE =
  /[A-Za-z0-9À-ɏͰ-ϿЀ-ӿ֐-׿؀-ۿḀ-ỿ\u0E00-\u0EFF\u1000-\u109F\u10A0-\u10FF\u1780-\u17FF\u0530-\u058F\u0900-\u097F\u0F00-\u0FFF]+(?:['-][A-Za-z0-9À-ɏͰ-ϿЀ-ӿ֐-׿؀-ۿḀ-ỿ\u0E00-\u0EFF\u1000-\u109F\u10A0-\u10FF\u1780-\u17FF\u0530-\u058F\u0900-\u097F\u0F00-\u0FFF]+)*/g
/* eslint-enable no-misleading-character-class */

export function asianCharCount(text: string): number {
  return (text.match(ASIAN_RE) ?? []).length
}

export function nonAsianWordCount(text: string): number {
  return (text.match(NON_ASIAN_WORD_RE) ?? []).length
}

export function countWords(text: string): number {
  return asianCharCount(text) + nonAsianWordCount(text)
}

export function selectedWordCount(doc: ProseMirrorNode, selection: Selection): number {

  return countWords(doc.textBetween(selection.from, selection.to, ' ', leafTextForWordCount))
}

export function documentTextForWordCount(doc: ProseMirrorNode): string {

  return doc.textBetween(0, doc.content.size, ' ', leafTextForWordCount)
}

export function leafTextForWordCount(leaf: ProseMirrorNode): string {
  if (leaf.type.name === 'docInlineMath') return String(leaf.attrs.text ?? '')
  if (leaf.type.name === 'docRuby') return String(leaf.attrs.base ?? '')
  return leaf.type.spec.leafText?.(leaf) ?? ''
}
