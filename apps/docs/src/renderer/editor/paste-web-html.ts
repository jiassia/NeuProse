import type { Fragment as PmFragment, Mark, MarkType, Schema } from '@tiptap/pm/model'
import { Fragment } from '@tiptap/pm/model'

export function isForeignPasteHtml(html: string): boolean {
  return !html.includes('data-pm-slice') && !html.includes('data-doc-style')
}

const PUSHDOWN_PROPS = ['font-family', 'font-size', 'color'] as const

const TABLE_SUBTREE = /^(TABLE|THEAD|TBODY|TFOOT|TR|TD|TH)$/

export function pushDownWebInlineStyles(html: string): string {
  try {
    const doc = new window.DOMParser().parseFromString(html, 'text/html')
    const body = doc.body
    const textNodes: Text[] = []
    const collect = (el: Element): void => {
      for (const child of [...el.childNodes]) {
        if (child.nodeType === 3  ) {
          if ((child.textContent ?? '').trim()) textNodes.push(child as Text)
        } else if (child.nodeType === 1  ) {
          const tag = (child as Element).tagName
          if (TABLE_SUBTREE.test(tag) || tag === 'SCRIPT' || tag === 'STYLE') continue
          collect(child as Element)
        }
      }
    }
    collect(body)
    if (textNodes.length === 0) return html

    const effective = (node: Text, prop: string): string => {
      for (let el = node.parentElement; el; el = el.parentElement) {
        const v = el.style.getPropertyValue(prop)
        if (v) return v
        if (el === body) break
      }
      return ''
    }

    let changed = false
    for (const node of textNodes) {
      const parent = node.parentElement
      if (!parent) continue
      const wanted: Array<[string, string]> = []
      for (const prop of PUSHDOWN_PROPS) {
        const v = effective(node, prop)
        if (v) wanted.push([prop, v])
      }
      if (wanted.length === 0) continue
      if (parent.tagName === 'SPAN') {

        for (const [prop, v] of wanted) {
          if (!parent.style.getPropertyValue(prop)) {
            parent.style.setProperty(prop, v)
            changed = true
          }
        }
      } else {
        const span = doc.createElement('span')
        for (const [prop, v] of wanted) span.style.setProperty(prop, v)
        parent.insertBefore(span, node)
        span.appendChild(node)
        changed = true
      }
    }
    return changed ? body.innerHTML : html
  } catch {
    return html
  }
}

const FONT_SLOT_ATTRS = ['font', 'fontAscii', 'csFont', 'eaSlotEmpty'] as const

export function caretFontSlots(
  marks: readonly Mark[],
  markType: MarkType,
): Record<string, unknown> | null {
  const style = marks.find((m) => m.type === markType)
  if (!style) return null
  const slots: Record<string, unknown> = {}
  for (const attr of FONT_SLOT_ATTRS) {
    if (style.attrs[attr] != null) slots[attr] = style.attrs[attr]
  }
  return 'font' in slots || 'fontAscii' in slots || 'csFont' in slots ? slots : null
}

export function fillMissingRunFonts(
  fragment: PmFragment,
  slots: Record<string, unknown>,
  schema: Schema,
): PmFragment {
  const markType = schema.marks.docTextStyle
  if (!markType) return fragment
  const mapped: import('@tiptap/pm/model').Node[] = []
  fragment.forEach((node) => {
    if (node.type.spec.tableRole === 'table') {
      mapped.push(node)
      return
    }
    if (node.isText) {
      const style = node.marks.find((m) => m.type === markType)
      if (style && (style.attrs.font || style.attrs.fontAscii || style.attrs.csFont)) {
        mapped.push(node)
        return
      }
      const attrs = style ? { ...style.attrs, ...slots } : slots
      const mark = markType.create(attrs)
      mapped.push(node.mark(mark.addToSet(node.marks)))
      return
    }
    mapped.push(node.copy(fillMissingRunFonts(node.content, slots, schema)))
  })
  return Fragment.from(mapped)
}
