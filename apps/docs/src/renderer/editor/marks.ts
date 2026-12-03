import { Extension, Mark, combineTransactionSteps, getChangedRanges } from '@tiptap/core'
import { runFaceDecls } from '../text-layout/run-faces'
import type { Mark as PmMark } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import {} from '@tiptap/pm/tables'
import { cssRunFontFamily, wordSlotFaces } from '../line-metrics'
import { isEastAsianFontName } from '../font-list'
import { t } from '../i18n/locale'
import { dkBackground } from './dark-page'
import { runBorderDecls } from './run-border'
import { fillInk } from './shading-ink'
import { textColorDecls } from './text-color'
import { DEFAULT_BALLOON_MODE, type BalloonMode, type RevisionDisplayMode } from './revision-view'
import { parseTextOutlineAttr, textOutlineDecl } from './text-outline'
import {
  charScaleXDecls,
  doubleStrikeDecl,
  glowDecl,
  paperColorEffect,
  parseGlowAttr,
  parseTextEffectAttr,
  positionDecl,
  textEffectDecls,
} from './text-effects'
import { symbolGlyph, symbolPuaChar } from '@neuprose/docx-engine'
import { symbolFontCovers } from '../font-check'

export const BoldMark = Mark.create({
  name: 'bold',
  parseHTML() {
    return [
      { tag: 'strong' },

      {
        tag: 'b',
        getAttrs: (el) => ((el as HTMLElement).style.fontWeight !== 'normal' ? null : false),
      },
      {
        style: 'font-weight',
        getAttrs: (value) =>
          value === 'bold' || value === 'bolder' || parseInt(String(value), 10) >= 600
            ? null
            : false,
      },
    ]
  },
  renderHTML() {
    return ['strong', 0]
  },
  addKeyboardShortcuts() {
    return { 'Mod-b': () => this.editor.commands.toggleMark('bold') }
  },
})

export const ItalicMark = Mark.create({
  name: 'italic',
  parseHTML() {
    return [{ tag: 'em' }, { tag: 'i' }, { style: 'font-style=italic' }]
  },
  renderHTML() {
    return ['em', 0]
  },
  addKeyboardShortcuts() {
    return { 'Mod-i': () => this.editor.commands.toggleMark('italic') }
  },
})

export const UnderlineMark = Mark.create({
  name: 'underline',
  parseHTML() {
    return [
      { tag: 'u' },
      {
        style: 'text-decoration',
        getAttrs: (value) => (String(value).includes('underline') ? null : false),
      },
    ]
  },
  renderHTML() {
    return ['u', 0]
  },
  addKeyboardShortcuts() {
    return { 'Mod-u': () => this.editor.commands.toggleMark('underline') }
  },
})

export const StrikeMark = Mark.create({
  name: 'strike',
  parseHTML() {
    return [
      { tag: 's' },
      { tag: 'del' },
      { tag: 'strike' },
      {
        style: 'text-decoration',
        getAttrs: (value) => (String(value).includes('line-through') ? null : false),
      },
    ]
  },
  renderHTML() {
    return ['s', 0]
  },
})

export const LinkMark = Mark.create({
  name: 'link',
  inclusive: false,
  addAttributes() {
    return {
      href: { default: '' },
      rId: { default: null as string | null },
      tooltip: { default: null as string | null },
      plain: { default: false },
    }
  },
  parseHTML() {
    return [
      {
        tag: 'a[href]',
        getAttrs: (el) => {
          const href = (el as HTMLElement).getAttribute('href') ?? ''
          const title = (el as HTMLElement).getAttribute('title')

          return { href, tooltip: title === href ? null : title }
        },
      },
    ]
  },
  renderHTML({ mark }) {
    return [
      'a',
      {
        href: mark.attrs.href,
        class: mark.attrs.plain ? 'doc-link doc-link-plain' : 'doc-link',

        title: mark.attrs.tooltip ? String(mark.attrs.tooltip) : String(mark.attrs.href ?? ''),
      },
      0,
    ]
  },
})

export const CommentMark = Mark.create({
  name: 'comment',
  inclusive: false,
  addAttributes() {
    return {
      ids: { default: '' },
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-comment-ids]' }]
  },
  renderHTML({ mark }) {
    return ['span', { 'data-comment-ids': mark.attrs.ids, class: 'doc-comment' }, 0]
  },
})

export const InsMark = Mark.create({
  name: 'ins',
  inclusive: false,
  addAttributes() {
    return {
      author: { default: '' },
      date: { default: null as string | null },
      dateUtc: { default: null as string | null },
      id: { default: null as string | null },
      move: { default: null as string | null },
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-ins-author]' }]
  },
  renderHTML({ mark }) {
    const moved = !!mark.attrs.move
    return [
      'span',
      {
        'data-ins-author': mark.attrs.author,
        class: moved ? 'doc-ins doc-move-to' : 'doc-ins',
        title: `${t(moved ? 'editorMovedBy' : 'editorInsertedBy', { author: String(mark.attrs.author) })}${mark.attrs.date ? ` · ${String(mark.attrs.date).slice(0, 10)}` : ''}`,
      },
      0,
    ]
  },
})

export const DelMark = Mark.create({
  name: 'del',
  inclusive: false,
  addAttributes() {
    return {
      author: { default: '' },
      date: { default: null as string | null },
      dateUtc: { default: null as string | null },
      id: { default: null as string | null },
      move: { default: null as string | null },
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-del-author]' }]
  },
  renderHTML({ mark }) {
    const moved = !!mark.attrs.move
    return [
      'span',
      {
        'data-del-author': mark.attrs.author,
        class: moved ? 'doc-del doc-move-from' : 'doc-del',
        title: `${t(moved ? 'editorMovedBy' : 'editorDeletedBy', { author: String(mark.attrs.author) })}${mark.attrs.date ? ` · ${String(mark.attrs.date).slice(0, 10)}` : ''}`,
      },
      0,
    ]
  },
})

export const HIGHLIGHT_CSS: Record<string, string> = {
  yellow: '#FFFF00',
  green: '#00FF00',
  cyan: '#00FFFF',
  magenta: '#FF00FF',
  blue: '#0000FF',
  red: '#FF0000',
  darkBlue: '#00008B',
  darkCyan: '#008B8B',
  darkGreen: '#006400',
  darkMagenta: '#8B008B',
  darkRed: '#8B0000',
  darkYellow: '#808000',
  darkGray: '#808080',
  lightGray: '#C0C0C0',
  black: '#000000',
  white: '#FFFFFF',
}

export const RefFieldMark = Mark.create({
  name: 'refField',
  addAttributes() {

    return { name: { default: '' }, instr: { default: null }, dirty: { default: false } }
  },
  parseHTML() {
    return [{ tag: 'span[data-ref-field]' }]
  },
  renderHTML({ mark }) {
    return [
      'span',
      {
        'data-ref-field': String(mark.attrs.name),
        class: 'doc-ref-field',
        title: t('editorCrossReference', { name: String(mark.attrs.name) }),
      },
      0,
    ]
  },
})

export const SymMark = Mark.create({
  name: 'docSym',
  inclusive: false,

  priority: 90,
  addAttributes() {
    return { font: { default: '' }, char: { default: '' } }
  },
  parseHTML() {
    return [{ tag: 'span[data-sym-char]' }]
  },
  renderHTML({ mark }) {
    const font = String(mark.attrs.font)
    const char = String(mark.attrs.char)
    const glyph = symbolGlyph(font, char)
    const pua = symbolPuaChar(char)

    const ownFont = !!font && pua !== null && (glyph === pua || symbolFontCovers(font, pua))
    return [
      'span',
      {
        'data-sym-font': font,
        'data-sym-char': char,
        ...(ownFont ? { style: `font-family:"${font.replace(/"/g, '')}"` } : {}),
      },
      0,
    ]
  },
})

export const revisionDisplayState = {
  mode: 'all' as RevisionDisplayMode,
  balloons: DEFAULT_BALLOON_MODE as BalloonMode,

  balloonsActive: false,
}

const revisionOriginalKey = new PluginKey('revisionOriginal')

export const RevisionOriginalExtension = Extension.create({
  name: 'revisionOriginal',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: revisionOriginalKey,
        props: {
          decorations(state) {
            if (revisionDisplayState.mode !== 'original') return DecorationSet.empty
            const decos: Decoration[] = []
            state.doc.descendants((node, pos) => {
              if (!node.isText) return
              const rpr = node.marks.find((m) => m.type.name === 'rprChange')
              if (!rpr) return
              const old = (rpr.attrs.old ?? {}) as Record<string, unknown>
              const styles = [
                `font-weight:${old.bold ? 600 : 400}`,
                `font-style:${old.italic ? 'italic' : 'normal'}`,
              ]
              if (old.color) styles.push(...textColorDecls(String(old.color)))
              if (old.sizeHalfPoints) styles.push(`font-size:${Number(old.sizeHalfPoints) / 2}pt`)
              if (old.font || old.fontAscii) {
                const ea = old.font ? String(old.font) : null
                const ascii = old.fontAscii ? String(old.fontAscii) : null
                styles.push(`font-family:${cssRunFontFamily(ascii, ea)}`)
              }
              decos.push(Decoration.inline(pos, pos + node.nodeSize, { style: styles.join(';') }))
            })
            return decos.length > 0 ? DecorationSet.create(state.doc, decos) : DecorationSet.empty
          },
        },
      }),
    ]
  },
})

export const RprChangeMark = Mark.create({
  name: 'rprChange',
  addAttributes() {
    return {
      author: { default: '' },
      date: { default: null as string | null },
      dateUtc: { default: null as string | null },
      id: { default: null as string | null },
      old: { default: null as Record<string, unknown> | null, rendered: false },

      oldRPr: { default: null as string | null, rendered: false },
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-rpr-change]' }]
  },
  renderHTML({ mark }) {
    return [
      'span',
      {
        'data-rpr-change': '1',
        'data-rpr-author': mark.attrs.author,
        class: 'has-rpr-change',
        title: t('editorFormatChangeBy', {
          author: String(mark.attrs.author || t('editorUnknownAuthor')),
        }),
      },
      0,
    ]
  },
})

export const InstrFieldMark = Mark.create({
  name: 'instrField',
  inclusive: false,
  addAttributes() {

    return {
      instr: { default: '' },
      beginXml: { default: null },
      dirty: { default: false },
      fieldId: { default: null, rendered: false },
      fieldPart: { default: null, rendered: false },
    }
  },
  parseHTML() {
    return [
      {
        tag: 'span[data-instr-field]',

        getAttrs: (el) => ({ instr: el.getAttribute('data-instr-field') ?? '' }),
      },
    ]
  },
  renderHTML({ mark }) {
    const instruction = String(mark.attrs.instr)
    const zoteroClass = /^\s*(?:ADDIN\s+)?(?:ZOTERO_|CSL_)/i.test(instruction)
      ? ' zotero-ref-field'
      : ''
    return [
      'span',
      {
        'data-instr-field': instruction,
        class: `doc-ref-field${zoteroClass}`,
        title: t('editorFieldHint', { instr: instruction }),
      },
      0,
    ]
  },
})

export const CtrlCheckboxMark = Mark.create({
  name: 'ctrlCheckbox',
  inclusive: false,
  addAttributes() {
    return { sdtPr: { default: '' } }
  },
  parseHTML() {
    return [{ tag: 'span[data-ctrl-checkbox]' }]
  },
  renderHTML() {
    return ['span', { 'data-ctrl-checkbox': '', class: 'doc-checkbox-control' }, 0]
  },
})

const CSS_ONLY_FAMILY =
  /^(?:math|ui-serif|ui-sans-serif|ui-monospace|ui-rounded|-apple-system|BlinkMacSystemFont)$/i

export function fontAttrsFromFamilyChain(chain: string | undefined): Record<string, unknown> {
  const families = (chain ?? '')
    .split(',')
    .map((x) => x.trim().replace(/^["']|["']$/g, ''))
    .filter(
      (x) =>
        x &&

        !/^var\(|\)$/.test(x) &&
        !/^(serif|sans-serif|monospace|cursive|fantasy|system-ui)$/i.test(x) &&
        !CSS_ONLY_FAMILY.test(x) &&

        !/^neuprose /i.test(x) &&
        !/ go$/i.test(x) &&
        !/^noto (naskh|sans) arabic (w|ta|tnr)$/i.test(x),
    )
  const ea = families.find(
    (f, i) => isEastAsianFontName(f) && (i === 0 || !/^noto (sans|serif) cjk sc$/i.test(f)),
  )
  const latin = families.find((f) => !isEastAsianFontName(f))
  if (!ea && !latin) return {}
  return { font: ea ?? latin, ...(latin ? { fontAscii: latin } : {}) }
}

const CLIPBOARD_TEXT_STYLE_TYPES: Record<string, 'string' | 'number' | 'boolean'> = {
  color: 'string',
  sizeHalfPoints: 'number',
  font: 'string',
  eaSlotEmpty: 'boolean',
  fontAscii: 'string',
  eastAsiaFont: 'string',
  csFont: 'string',
  charSpacingTwips: 'number',
  charScaleEm: 'number',
  charScaleX: 'string',
  charScalePct: 'number',
  kern: 'boolean',
  kernHalfPoints: 'number',
  highlight: 'string',
  shading: 'string',
  textOutline: 'string',
  textEffect: 'string',
  dstrike: 'boolean',
  glow: 'string',
  positionHalfPoints: 'number',
  bdr: 'string',
  vertAlign: 'string',
  em: 'string',
  boldOff: 'boolean',
  italicOff: 'boolean',
  caps: 'string',
  vanish: 'boolean',
  vanishOwn: 'boolean',
  eaLang: 'string',
  styleId: 'string',
}

function clipboardTextStyleAttrs(el: HTMLElement): Record<string, unknown> | null {
  const raw = el.getAttribute?.('data-doc-style')
  if (!raw || raw === '1') return null
  let parsed: unknown
  try {
    parsed = JSON.parse(raw)
  } catch {
    return null
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) return null
  const attrs: Record<string, unknown> = {}
  for (const [key, type] of Object.entries(CLIPBOARD_TEXT_STYLE_TYPES)) {
    const v = (parsed as Record<string, unknown>)[key]
    if (typeof v !== type) continue
    if (type === 'number' && !Number.isFinite(v)) continue
    attrs[key] = v
  }
  return Object.keys(attrs).length > 0 ? attrs : null
}

function textStyleAttrsFromDom(el: HTMLElement): Record<string, unknown> | false {
  const attrs: Record<string, unknown> = {}
  const st = el.style
  const hex = (css: string): string | null => {
    if (!css) return null
    const rgb = /rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/.exec(css)
    if (rgb) {
      return [rgb[1], rgb[2], rgb[3]]
        .map((n) => Number(n).toString(16).padStart(2, '0'))
        .join('')
        .toUpperCase()
    }
    const m = /^#([0-9a-fA-F]{6})$/.exec(css.trim())
    return m ? m[1].toUpperCase() : null
  }
  const color = hex(st.color)
  if (color && color !== '000000') attrs.color = color
  const size = st.fontSize
  if (size) {
    const v = parseFloat(size)
    if (Number.isFinite(v) && v > 0) {
      if (size.endsWith('pt')) attrs.sizeHalfPoints = Math.round(v * 2)
      else if (size.endsWith('px')) attrs.sizeHalfPoints = Math.round(v * 1.5)
    }
  }
  Object.assign(attrs, fontAttrsFromFamilyChain(st.fontFamily))
  const spacing = parseFloat(st.letterSpacing)
  if (Number.isFinite(spacing) && spacing !== 0) {
    attrs.charSpacingTwips = Math.round(
      st.letterSpacing.endsWith('px') ? spacing * 15 : spacing * 20,
    )
  }
  if (st.verticalAlign === 'super') attrs.vertAlign = 'superscript'
  else if (st.verticalAlign === 'sub') attrs.vertAlign = 'subscript'
  const styleId = el.getAttribute('data-style')
  if (styleId) attrs.styleId = styleId
  return Object.keys(attrs).length > 0 ? attrs : false
}

export const TextStyleMark = Mark.create({
  name: 'docTextStyle',
  addAttributes() {
    return {
      color: { default: null as string | null },
      sizeHalfPoints: { default: null as number | null },
      font: { default: null as string | null },

      eaSlotEmpty: { default: null as boolean | null },

      fontAscii: { default: null as string | null },
      eastAsiaFont: { default: null as string | null, rendered: false },

      csFont: { default: null as string | null },
      charSpacingTwips: { default: null as number | null },

      charScaleEm: { default: null as number | null },

      charScaleX: { default: null as string | null },

      charScalePct: { default: null as number | null },

      kern: { default: null as boolean | null },

      kernHalfPoints: { default: null as number | null },
      highlight: { default: null as string | null },

      shading: { default: null as string | null },

      shadingDisplay: { default: null as string | null, rendered: false },

      textOutline: { default: null as string | null },

      textEffect: { default: null as string | null },

      dstrike: { default: null as boolean | null },

      glow: { default: null as string | null },

      positionHalfPoints: { default: null as number | null },

      bdr: { default: null as string | null },
      vertAlign: { default: null as 'superscript' | 'subscript' | null },

      em: { default: null as string | null },

      boldOff: { default: null as boolean | null },
      italicOff: { default: null as boolean | null },

      caps: { default: null as 'all' | 'small' | 'none' | null },

      vanish: { default: null as boolean | null },

      vanishOwn: { default: null as boolean | null },

      eaLang: { default: null as string | null },

      cs: { default: null as boolean | null, rendered: false },

      rtl: { default: null as boolean | null, rendered: false },
      styleId: { default: null as string | null },

      rawRPr: { default: null as string | null, rendered: false },

      themeRFonts: { default: null as string | null, rendered: false },

      themeColor: { default: null as string | null, rendered: false },

      csSize: { default: null as number | null, rendered: false },

      csBold: { default: null as boolean | null, rendered: false },
      csItalic: { default: null as boolean | null, rendered: false },

      tblRun: { default: null as string | null, rendered: false },
    }
  },
  parseHTML() {
    return [
      {
        tag: 'span[data-doc-style]',

        getAttrs: (el) =>
          clipboardTextStyleAttrs(el as HTMLElement) ??
          (textStyleAttrsFromDom(el as HTMLElement) || {}),
      },
      { tag: 'sup', attrs: { vertAlign: 'superscript' } },
      { tag: 'sub', attrs: { vertAlign: 'subscript' } },

      { tag: 'span', getAttrs: (el) => textStyleAttrsFromDom(el as HTMLElement) },
    ]
  },
  renderHTML({ mark }) {
    const styles: string[] = []
    let cutAdjusted = false
    const effect = parseTextEffectAttr(mark.attrs.textEffect)

    if (mark.attrs.color && !paperColorEffect(effect))
      styles.push(...textColorDecls(String(mark.attrs.color)))
    const tbl = tblRunOf(mark.attrs)
    if (mark.attrs.sizeHalfPoints || tbl?.sizeHalfPoints) {
      const half = Number(mark.attrs.sizeHalfPoints || tbl?.sizeHalfPoints)
      styles.push(`font-size:${half / 2}pt`)

      if (half <= 2) styles.push('line-height:0')
    }
    if (mark.attrs.font || mark.attrs.fontAscii || mark.attrs.csFont) {
      const face = runFaceDecls(mark.attrs, mark.attrs.csFont ? String(mark.attrs.csFont) : null)
      styles.push(...face.decls)
      cutAdjusted = face.cutAdjusted
    }
    if (!mark.attrs.font && !mark.attrs.fontAscii && !mark.attrs.csFont && tbl?.fontAscii) {
      const family = cssRunFontFamily(wordSlotFaces(tbl.fontAscii, null).ascii, null)
      styles.push(`font-family:${family}`, `--doc-run-ff:${family}`)
    }
    const charSpacingTwips = mark.attrs.charSpacingTwips ?? tbl?.charSpacingTwips
    const spacingPt = charSpacingTwips ? Number(charSpacingTwips) / 20 : 0
    const scaleEm = mark.attrs.charScaleEm ? Number(mark.attrs.charScaleEm) : 0
    if (spacingPt && scaleEm) styles.push(`letter-spacing:calc(${spacingPt}pt + ${scaleEm}em)`)
    else if (spacingPt) styles.push(`letter-spacing:${spacingPt}pt`)
    else if (scaleEm) styles.push(`letter-spacing:${scaleEm}em`)
    else if (charSpacingTwips === 0) styles.push('letter-spacing:0')
    if (mark.attrs.kern != null) styles.push(`font-kerning:${mark.attrs.kern ? 'normal' : 'none'}`)
    const shading = (mark.attrs.shadingDisplay ?? mark.attrs.shading) as string | null

    if (shading) styles.push(`background-color:#${shading}`)
    if (mark.attrs.highlight) {
      styles.push(
        `background-color:${HIGHLIGHT_CSS[mark.attrs.highlight as string] ?? mark.attrs.highlight}`,
      )
    }
    if (mark.attrs.highlight || shading) {

      styles.push(
        dkBackground(
          mark.attrs.highlight
            ? (HIGHLIGHT_CSS[mark.attrs.highlight as string] ?? String(mark.attrs.highlight))
            : `#${shading}`,
        ),
      )
    }
    if (mark.attrs.textOutline) {
      const outline = parseTextOutlineAttr(String(mark.attrs.textOutline))
      if (outline) styles.push(textOutlineDecl(outline))
    }
    if (effect) styles.push(...textEffectDecls(effect))
    if (mark.attrs.dstrike) styles.push(doubleStrikeDecl())
    if (mark.attrs.glow) {
      const glow = parseGlowAttr(String(mark.attrs.glow))
      if (glow) styles.push(glowDecl(glow))
    }
    if (mark.attrs.positionHalfPoints)
      styles.push(positionDecl(Number(mark.attrs.positionHalfPoints)))
    if (mark.attrs.charScaleX) styles.push(...charScaleXDecls(String(mark.attrs.charScaleX)))
    if (mark.attrs.bdr) styles.push(...runBorderDecls(String(mark.attrs.bdr)))
    if (mark.attrs.vertAlign === 'superscript') styles.push('vertical-align:super;font-size:0.75em')
    if (mark.attrs.vertAlign === 'subscript') styles.push('vertical-align:sub;font-size:0.75em')
    if (mark.attrs.em) {
      const em = String(mark.attrs.em)
      const shape =
        em === 'circle' ? 'open circle' : em === 'comma' ? 'filled sesame' : 'filled dot'

      const pos = em === 'comma' || em === 'circle' ? 'over' : 'under'
      styles.push(`text-emphasis:${shape}`, `text-emphasis-position:${pos} right`)
    }
    if (mark.attrs.boldOff) styles.push('font-weight:normal')
    if (mark.attrs.italicOff) styles.push('font-style:normal')
    if (mark.attrs.vanish) styles.push('display:none')
    const caps = mark.attrs.caps ?? tbl?.caps
    if (caps === 'all') styles.push('text-transform:uppercase')
    else if (caps === 'small') styles.push('font-variant-caps:small-caps')
    else if (caps === 'none') styles.push('text-transform:none', 'font-variant-caps:normal')

    const clip: Record<string, unknown> = {}
    for (const key of Object.keys(CLIPBOARD_TEXT_STYLE_TYPES)) {
      const v = mark.attrs[key]
      if (v != null) clip[key] = v
    }
    const attrs: Record<string, string> = {
      'data-doc-style': Object.keys(clip).length > 0 ? JSON.stringify(clip) : '1',
      style: styles.join(';'),
    }
    if (mark.attrs.styleId) attrs['data-style'] = String(mark.attrs.styleId)

    const cls: string[] = []
    if (mark.attrs.cs) cls.push('doc-cs')
    if (mark.attrs.csBold != null) cls.push(mark.attrs.csBold ? 'doc-cs-b' : 'doc-cs-nb')
    if (mark.attrs.csItalic != null) cls.push(mark.attrs.csItalic ? 'doc-cs-i' : 'doc-cs-ni')
    if (cls.length > 0) attrs['class'] = cls.join(' ')

    if (mark.attrs.csFont) attrs['data-cs'] = ''

    if (cutAdjusted) attrs['data-cut-adj'] = ''
    {
      const ink = fillInk(shading)
      if (ink) attrs['data-ink'] = ink
    }
    return ['span', attrs, 0]
  },
})

interface TblRunProps {
  sizeHalfPoints?: number
  fontAscii?: string
  caps?: 'none' | 'all' | 'small'
  charSpacingTwips?: number
}

function tblRunOf(attrs: Record<string, unknown>): TblRunProps | undefined {
  if (typeof attrs.tblRun !== 'string') return undefined
  try {
    return JSON.parse(attrs.tblRun) as TblRunProps
  } catch {
    return undefined
  }
}

const FORMAT_OFF_PAIRS = [
  { mark: 'bold', off: 'boldOff' },
  { mark: 'italic', off: 'italicOff' },
] as const

export const FormatOffClearExtension = Extension.create({
  name: 'formatOffClear',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey('formatOffClear'),
        appendTransaction: (trs, oldState, state) => {
          if (!trs.some((tr) => tr.docChanged || tr.storedMarksSet)) return null
          const styleType = state.schema.marks.docTextStyle
          if (!styleType) return null
          let tr: typeof state.tr | null = null

          const clearedAttrs = (marks: readonly PmMark[]): Record<string, unknown> | null => {
            const style = marks.find((m) => m.type === styleType)
            if (!style) return null
            let attrs = style.attrs
            for (const { mark, off } of FORMAT_OFF_PAIRS) {
              const on = marks.some((m) => m.type.name === mark)
              if (attrs[off] === true && on) attrs = { ...attrs, [off]: false }
              else if (attrs[off] === false && !on) attrs = { ...attrs, [off]: true }
            }
            return attrs === style.attrs ? null : attrs
          }

          const docTrs = trs.filter((t) => t.docChanged)
          if (docTrs.length) {
            const transform = combineTransactionSteps(oldState.doc, [...docTrs])
            for (const { newRange } of getChangedRanges(transform)) {
              state.doc.nodesBetween(newRange.from, newRange.to, (node, pos) => {
                if (!node.isText) return
                const attrs = clearedAttrs(node.marks)
                if (!attrs) return
                tr ??= state.tr
                tr.addMark(pos, pos + node.nodeSize, styleType.create(attrs))
              })
            }
          }

          const stored = state.storedMarks
          if (stored) {
            const attrs = clearedAttrs(stored)
            if (attrs) {
              tr ??= state.tr
              tr.setStoredMarks(
                stored.map((m) => (m.type === styleType ? styleType.create(attrs) : m)),
              )
            }
          }
          return tr
        },
      }),
    ]
  },
})
