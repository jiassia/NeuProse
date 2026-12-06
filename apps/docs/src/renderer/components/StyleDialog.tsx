import { useMemo, useState, type CSSProperties } from 'react'
import { Dropdown } from '@neuprose/ui'
import type { StyleInfo, StyleParaProps, StyleRunProps, StyleUpsert } from '@neuprose/docx-engine'
import { useI18n } from '../i18n/locale'
import { fontFamiliesFor } from '../font-list'
import { cssFontFamily } from '../line-metrics'
import { styleLabel, type StyleMap } from '../style-gallery'
import { useModalKeys } from './modal-keys'

type Align = NonNullable<StyleParaProps['align']>
const ALIGNS: Align[] = ['left', 'center', 'right', 'justify']
const LINE_SPACINGS = [1, 1.15, 1.5, 2, 2.5, 3]

export interface StyleFormValues {
  name: string
  type: 'paragraph' | 'character'
  basedOn: string | null
  font: string

  eastAsiaFont: string
  sizePt: number | null
  bold: boolean
  italic: boolean

  color: string
  align: Align | null
  spaceBeforePt: number | null
  spaceAfterPt: number | null
  lineSpacing: number | null
}

type Field = keyof StyleFormValues

const toPt = (twips: number | undefined): number | null =>
  twips === undefined ? null : Math.round((twips / 20) * 10) / 10

export function formValuesOf(info: StyleInfo): StyleFormValues {
  const d = info.display ?? {}
  return {
    name: info.name,
    type: info.type === 'character' ? 'character' : 'paragraph',
    basedOn: info.basedOn ?? null,
    font: d.fontAscii ?? d.font ?? '',
    eastAsiaFont: d.eastAsiaFont ?? '',
    sizePt: d.sizeHalfPoints !== undefined ? d.sizeHalfPoints / 2 : null,
    bold: !!d.bold,
    italic: !!d.italic,
    color: d.color && d.color !== 'auto' ? d.color.toUpperCase() : '',
    align: d.align && d.align !== 'distribute' ? d.align : null,
    spaceBeforePt: toPt(d.spaceBeforeTwips),
    spaceAfterPt: toPt(d.spaceAfterTwips),
    lineSpacing: d.lineSpacing ?? null,
  }
}

export function styleIdFor(name: string, taken: (id: string) => boolean): string {
  const base = name.replace(/[^A-Za-z0-9_-]/g, '') || 'Style'
  let id = base
  for (let n = 1; taken(id); n++) id = `${base}${n}`
  return id
}

export function upsertFromForm(
  styleId: string,
  values: StyleFormValues,
  touched: ReadonlySet<Field> | 'all',
  creating: boolean,
): StyleUpsert {
  const has = (f: Field) => touched === 'all' || touched.has(f)
  const up: StyleUpsert = { styleId }
  if (creating) up.type = values.type
  if (has('name')) up.name = values.name.trim()
  if (has('basedOn')) up.basedOn = values.basedOn
  const rPr: StyleRunProps = {}
  if (has('font')) rPr.font = values.font.trim() || null
  if (has('eastAsiaFont')) rPr.eastAsiaFont = values.eastAsiaFont.trim() || null
  if (has('sizePt')) rPr.sizeHalfPoints = values.sizePt ? Math.round(values.sizePt * 2) : null
  if (has('bold')) rPr.bold = values.bold
  if (has('italic')) rPr.italic = values.italic
  if (has('color')) rPr.color = values.color || null
  if (Object.keys(rPr).length) up.rPr = rPr
  if (values.type === 'paragraph') {
    const pPr: StyleParaProps = {}
    if (has('align')) pPr.align = values.align
    if (has('spaceBeforePt'))
      pPr.spaceBeforeTwips =
        values.spaceBeforePt === null ? null : Math.round(values.spaceBeforePt * 20)
    if (has('spaceAfterPt'))
      pPr.spaceAfterTwips =
        values.spaceAfterPt === null ? null : Math.round(values.spaceAfterPt * 20)
    if (has('lineSpacing')) pPr.lineSpacing = values.lineSpacing
    if (Object.keys(pPr).length) up.pPr = pPr
  }
  return up
}

interface Props {

  target: StyleInfo | null
  initial: StyleFormValues
  styles: StyleMap

  pending: Readonly<Record<string, StyleUpsert>>
  onSubmit: (up: StyleUpsert) => void
  onClose: () => void
}

export function StyleDialog({ target, initial, styles, pending, onSubmit, onClose }: Props) {
  const { t, lang } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const [values, setValues] = useState(initial)
  const [touched, setTouched] = useState<Set<Field>>(() => new Set())
  const set = <F extends Field>(f: F, v: StyleFormValues[F]) => {
    setValues((prev) => ({ ...prev, [f]: v }))
    setTouched((prev) => new Set(prev).add(f))
  }
  const creating = target === null
  const fontList = (picked: string) => {
    const list = [...fontFamiliesFor(lang)]
    if (picked && !list.includes(picked)) list.unshift(picked)
    return list
  }
  const fonts = useMemo(() => fontList(values.font), [lang, values.font])
  const eastAsiaFonts = useMemo(() => fontList(values.eastAsiaFont), [lang, values.eastAsiaFont])
  const bases = useMemo(
    () =>
      [...styles.values()].filter(
        (s) => s.type === values.type && !s.linkedCharShell && s.styleId !== target?.styleId,
      ),
    [styles, values.type, target],
  )
  const name = values.name.trim()
  const lower = name.toLowerCase()
  const nameTaken =
    !!name &&
    ([...styles.values()].some(
      (s) => s.styleId !== target?.styleId && s.name.toLowerCase() === lower,
    ) ||
      Object.values(pending).some(
        (up) =>
          up.styleId !== target?.styleId &&
          (up.name ?? styles.get(up.styleId)?.name ?? up.styleId).toLowerCase() === lower,
      ))
  const canSubmit = !!name && !nameTaken
  const submit = () => {
    if (!canSubmit) return
    const id = creating
      ? styleIdFor(name, (candidate) => styles.has(candidate) || candidate in pending)
      : target.styleId
    onSubmit(upsertFromForm(id, values, creating ? 'all' : touched, creating))
  }
  const preview: CSSProperties = {
    fontFamily:
      [values.font, values.eastAsiaFont]
        .filter(Boolean)
        .map((f) => cssFontFamily(f))
        .join(', ') || undefined,
    fontSize: values.sizePt ? `${Math.min(28, Math.max(9, values.sizePt))}px` : undefined,
    fontWeight: values.bold ? 700 : 400,
    fontStyle: values.italic ? 'italic' : 'normal',
    color: values.color ? `#${values.color}` : undefined,
    textAlign: values.align ?? undefined,
  }
  const num = (v: string): number | null => (v.trim() === '' ? null : Math.max(0, Number(v) || 0))

  return (
    <div
      className="modal-backdrop as-v2-backdrop"
      ref={modalKeys.ref}
      onKeyDown={modalKeys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <div className="modal style-dialog as-v2-modal" role="dialog" aria-modal="true">
        <h2>{t(creating ? 'ribbonStyleDialogNew' : 'ribbonStyleDialogModify')}</h2>
        <div className="font-dialog-row">
          <label>
            {t('ribbonStyleDialogName')}
            <input
              value={values.name}
              autoFocus
              onChange={(e) => set('name', e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && submit()}
            />
          </label>
          <label>
            {t('ribbonStyleDialogType')}
            <Dropdown
              value={values.type}
              disabled={!creating}
              ariaLabel={t('ribbonStyleDialogType')}
              options={[
                { value: 'paragraph', label: t('ribbonStyleTypeParagraph') },
                { value: 'character', label: t('ribbonStyleTypeCharacter') },
              ]}
              onPick={(v) => {
                set('type', v)
                set('basedOn', null)
              }}
            />
          </label>
        </div>
        {nameTaken && <div className="style-dialog-error">{t('ribbonStyleDialogNameTaken')}</div>}
        <div className="font-dialog-row">
          <label>
            {t('ribbonStyleDialogBasedOn')}
            <Dropdown
              value={values.basedOn ?? ''}
              ariaLabel={t('ribbonStyleDialogBasedOn')}
              options={[
                { value: '', label: t('ribbonStyleDialogNoBase') },
                ...bases.map((s) => ({ value: s.styleId, label: styleLabel(s, t) })),
              ]}
              onPick={(v) => set('basedOn', v || null)}
            />
          </label>
        </div>
        <div className="font-dialog-row">
          <label>
            {t('ribbonFontLatin')}
            <Dropdown
              value={values.font}
              ariaLabel={t('ribbonFontLatin')}
              options={[
                { value: '', label: '\u2014' },
                ...fonts.map((f) => ({ value: f, label: f })),
              ]}
              onPick={(v) => set('font', v)}
            />
          </label>
          <label>
            {t('ribbonFontEastAsia')}
            <Dropdown
              value={values.eastAsiaFont}
              ariaLabel={t('ribbonFontEastAsia')}
              options={[
                { value: '', label: '\u2014' },
                ...eastAsiaFonts.map((f) => ({ value: f, label: f })),
              ]}
              onPick={(v) => set('eastAsiaFont', v)}
            />
          </label>
          <label className="style-dialog-num">
            {t('appFontSizeLabel')}
            <input
              type="number"
              min={1}
              max={1638}
              step={0.5}
              value={values.sizePt ?? ''}
              onChange={(e) => set('sizePt', num(e.target.value))}
            />
          </label>
          <label className="font-check">
            <input
              type="checkbox"
              checked={values.bold}
              onChange={(e) => set('bold', e.target.checked)}
            />
            {t('appFontBold')}
          </label>
          <label className="font-check">
            <input
              type="checkbox"
              checked={values.italic}
              onChange={(e) => set('italic', e.target.checked)}
            />
            {t('appFontItalic')}
          </label>
          <label className="style-dialog-color">
            {t('appFontColor')}
            <input
              type="color"
              className="font-color-input"
              value={`#${values.color || '000000'}`}
              onChange={(e) => set('color', e.target.value.slice(1).toUpperCase())}
            />
          </label>
        </div>
        {values.type === 'paragraph' && (
          <div className="font-dialog-row">
            <label>
              {t('appAlignment')}
              <Dropdown<Align | ''>
                value={values.align ?? ''}
                ariaLabel={t('appAlignment')}
                options={[
                  { value: '', label: '\u2014' },
                  ...ALIGNS.map((a) => ({
                    value: a,
                    label: t(
                      a === 'left'
                        ? 'appAlignLeft'
                        : a === 'center'
                          ? 'appAlignCenter'
                          : a === 'right'
                            ? 'appAlignRight'
                            : 'appAlignJustify',
                    ),
                  })),
                ]}
                onPick={(v) => set('align', v || null)}
              />
            </label>
            <label className="style-dialog-num">
              {t('appSpaceBefore')}
              <input
                type="number"
                min={0}
                step={1}
                value={values.spaceBeforePt ?? ''}
                onChange={(e) => set('spaceBeforePt', num(e.target.value))}
              />
            </label>
            <label className="style-dialog-num">
              {t('appSpaceAfter')}
              <input
                type="number"
                min={0}
                step={1}
                value={values.spaceAfterPt ?? ''}
                onChange={(e) => set('spaceAfterPt', num(e.target.value))}
              />
            </label>
            <label className="style-dialog-num">
              {t('appLineSpacingLabel')}
              <Dropdown
                value={values.lineSpacing === null ? '' : String(values.lineSpacing)}
                ariaLabel={t('appLineSpacingLabel')}
                options={[
                  { value: '', label: '\u2014' },
                  ...LINE_SPACINGS.map((v) => ({ value: String(v), label: String(v) })),
                ]}
                onPick={(v) => set('lineSpacing', v === '' ? null : Number(v))}
              />
            </label>
          </div>
        )}
        <div className="style-dialog-preview" style={preview}>
          AaBbCcYyZz
        </div>
        <div className="modal-actions">
          <button className="btn-ghost" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button className="btn-primary" disabled={!canSubmit} onClick={submit}>
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
