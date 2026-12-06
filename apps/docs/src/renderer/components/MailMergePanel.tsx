import { useMemo, useState } from 'react'
import type { Editor } from '@tiptap/core'
import { Dropdown } from '@neuprose/ui'
import { mergeFieldInstruction } from '@neuprose/docx-engine'
import type { MergeDataSource, MergeOutputMode } from '../../shared/ipc'
import type { PmNode } from '../editor/convert'
import { documentText, substituteMergeFields } from '../mail-merge/template'
import type { MailMergeRequest, MailMergeResponse } from '../mail-merge/output'
import {
  AVERY_5160,
  clampGridCount,
  customGridLayout,
  envelopeLayout,
  unsupportedLabelBlocks,
  type EnvelopePresetId,
  type MergePageLayout,
} from '../mail-merge/layout'
import { useI18n } from '../i18n/locale'
import { useModalKeys } from './modal-keys'

export interface MailMergePanelProps {
  editor: Editor

  source: MergeDataSource | null

  onPickSource: () => void

  onInsertField: (instr: string) => void

  onMerge: (request: MailMergeRequest) => Promise<MailMergeResponse>

  recordIndex: number
  onRecordIndex: (index: number) => void
  onClose: () => void
}

export function MailMergePanel({
  editor,
  source,
  onPickSource,
  onInsertField,
  onMerge,
  recordIndex,
  onRecordIndex,
  onClose,
}: MailMergePanelProps) {
  const { t } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const [mode, setMode] = useState<MergeOutputMode>('perRecord')
  const [namePattern, setNamePattern] = useState('')

  const [labelStock, setLabelStock] = useState<'avery5160' | 'custom'>('avery5160')
  const [paper, setPaper] = useState<'letter' | 'a4'>('letter')
  const [gridColumns, setGridColumns] = useState(3)
  const [gridRows, setGridRows] = useState(10)
  const [envelopeSize, setEnvelopeSize] = useState<EnvelopePresetId>('size10')
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const [done, setDone] = useState('')

  const layoutOf = (): MergePageLayout | undefined => {
    if (mode === 'labels') {
      return labelStock === 'avery5160'
        ? AVERY_5160
        : customGridLayout(paper, gridColumns, gridRows)
    }
    if (mode === 'envelopes') return envelopeLayout(envelopeSize)
    return undefined
  }

  const droppedLabelBlocks = useMemo(
    () => (mode === 'labels' ? unsupportedLabelBlocks(editor.getJSON() as PmNode) : 0),
    [editor, mode],
  )

  const records = source?.records ?? []
  const record = records[recordIndex]

  const preview = useMemo(() => {
    if (!record) return ''
    return documentText(substituteMergeFields(editor.getJSON() as PmNode, record))
  }, [editor, record])

  const insertField = (name: string) => {
    onInsertField(mergeFieldInstruction(name))
  }

  const runMerge = async () => {
    if (!source || records.length === 0) return
    setBusy(true)
    setError('')
    setDone('')
    try {
      const result = await onMerge({
        mode,
        records,
        fields: source.fields,
        namePattern,
        layout: layoutOf(),
      })
      if (result.canceled) {
        setBusy(false)
        return
      }
      if (!result.ok) {
        setError(result.error ?? t('ribbonMailingsMergeFailed'))
        setBusy(false)
        return
      }
      setDone(t('ribbonMailingsMerged', { n: result.count ?? records.length }))
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err))
    } finally {
      setBusy(false)
    }
  }

  return (
    <div
      className="modal-backdrop as-v2-backdrop"
      ref={modalKeys.ref}
      onKeyDown={modalKeys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <div className="modal modal-mailmerge as-v2-modal" role="dialog" aria-modal="true">
        <h2>{t('ribbonMailingsPanelTitle')}</h2>

        <div className="mailmerge-section">
          <div className="mailmerge-label">{t('ribbonMailingsSource')}</div>
          <div className="modal-row">
            <span className="mailmerge-source-name">
              {source ? source.name : t('ribbonMailingsNoSource')}
            </span>
            <button onClick={onPickSource}>{t('ribbonMailingsSelectSource')}</button>
          </div>
        </div>

        <div className="mailmerge-section">
          <div className="mailmerge-label">{t('ribbonMailingsFields')}</div>
          {source && source.fields.length > 0 ? (
            <div className="mailmerge-fields">
              {source.fields.map((name) => (
                <button
                  key={name}
                  className="mailmerge-field"
                  data-tip={t('ribbonMailingsInsertFieldTip')}
                  onClick={() => insertField(name)}
                >
                  {name}
                </button>
              ))}
            </div>
          ) : (
            <div className="mailmerge-empty">{t('ribbonMailingsNoFields')}</div>
          )}
        </div>

        {source && records.length > 0 && (
          <div className="mailmerge-section">
            <div className="mailmerge-label">{t('ribbonMailingsPreview')}</div>
            <div className="modal-row">
              <button disabled={recordIndex <= 0} onClick={() => onRecordIndex(recordIndex - 1)}>
                {t('ribbonMailingsPrev')}
              </button>
              <span className="mailmerge-counter">
                {t('ribbonMailingsRecord', { n: recordIndex + 1, total: records.length })}
              </span>
              <button
                disabled={recordIndex >= records.length - 1}
                onClick={() => onRecordIndex(recordIndex + 1)}
              >
                {t('ribbonMailingsNext')}
              </button>
            </div>
            <pre className="mailmerge-preview">{preview}</pre>
          </div>
        )}

        {source && records.length > 0 && (
          <div className="mailmerge-section">
            <div className="mailmerge-label">{t('ribbonMailingsOutput')}</div>
            <div className="modal-row">
              <label className="mailmerge-radio">
                <input
                  type="radio"
                  name="mailmerge-output"
                  checked={mode === 'perRecord'}
                  onChange={() => setMode('perRecord')}
                />
                {t('ribbonMailingsOutputPerRecord')}
              </label>
              <label className="mailmerge-radio">
                <input
                  type="radio"
                  name="mailmerge-output"
                  checked={mode === 'single'}
                  onChange={() => setMode('single')}
                />
                {t('ribbonMailingsOutputSingle')}
              </label>
            </div>
            <div className="modal-row">
              <label className="mailmerge-radio">
                <input
                  type="radio"
                  name="mailmerge-output"
                  checked={mode === 'labels'}
                  onChange={() => setMode('labels')}
                />
                {t('ribbonMailingsOutputLabels')}
              </label>
              <label className="mailmerge-radio">
                <input
                  type="radio"
                  name="mailmerge-output"
                  checked={mode === 'envelopes'}
                  onChange={() => setMode('envelopes')}
                />
                {t('ribbonMailingsOutputEnvelopes')}
              </label>
            </div>
            {mode === 'labels' && (
              <div className="mailmerge-pattern">
                <label className="mailmerge-radio">
                  <input
                    type="radio"
                    name="mailmerge-stock"
                    checked={labelStock === 'avery5160'}
                    onChange={() => setLabelStock('avery5160')}
                  />
                  {t('ribbonMailingsStock5160')}
                </label>
                <label className="mailmerge-radio">
                  <input
                    type="radio"
                    name="mailmerge-stock"
                    checked={labelStock === 'custom'}
                    onChange={() => setLabelStock('custom')}
                  />
                  {t('ribbonMailingsStockCustom')}
                </label>
                {droppedLabelBlocks > 0 && (
                  <div className="mailmerge-note">
                    {t('ribbonMailingsLabelsDroppedHint', { n: droppedLabelBlocks })}
                  </div>
                )}
                {labelStock === 'custom' && (
                  <div className="modal-row">
                    <Dropdown<'letter' | 'a4'>
                      value={paper}
                      ariaLabel={t('ribbonPaperSizeDialogTitle')}
                      options={[
                        { value: 'letter', label: 'Letter' },
                        { value: 'a4', label: 'A4' },
                      ]}
                      onPick={setPaper}
                    />
                    <label>
                      {t('ribbonMailingsLabelColumns')}
                      <input
                        type="number"
                        min={1}
                        max={20}
                        value={gridColumns}
                        onChange={(e) => setGridColumns(clampGridCount(Number(e.target.value)))}
                      />
                    </label>
                    <label>
                      {t('ribbonMailingsLabelRows')}
                      <input
                        type="number"
                        min={1}
                        max={20}
                        value={gridRows}
                        onChange={(e) => setGridRows(clampGridCount(Number(e.target.value)))}
                      />
                    </label>
                  </div>
                )}
              </div>
            )}
            {mode === 'envelopes' && (
              <>
                <label className="mailmerge-pattern">
                  {t('ribbonMailingsEnvelopeSize')}
                  <Dropdown<EnvelopePresetId>
                    value={envelopeSize}
                    ariaLabel={t('ribbonMailingsEnvelopeSize')}
                    options={[
                      { value: 'size10', label: 'Size 10' },
                      { value: 'dl', label: 'DL' },
                      { value: 'c5', label: 'C5' },
                      { value: 'c6', label: 'C6' },
                    ]}
                    onPick={setEnvelopeSize}
                  />
                </label>
                <div className="mailmerge-note">{t('ribbonMailingsEnvelopeNote')}</div>
              </>
            )}
            {(mode === 'perRecord' || mode === 'envelopes') && (
              <label className="mailmerge-pattern">
                {t('ribbonMailingsNamePattern')}
                <input
                  value={namePattern}
                  placeholder={t('ribbonMailingsNamePatternPh')}
                  onChange={(e) => setNamePattern(e.target.value)}
                />
              </label>
            )}
            <div className="modal-row">
              <button className="btn-primary" disabled={busy} onClick={() => void runMerge()}>
                {t('ribbonMailingsFinish')}
              </button>
            </div>
          </div>
        )}

        {error && <div className="modal-error">{error}</div>}
        {done && <div className="mailmerge-done">{done}</div>}

        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonMailingsClose')}</button>
        </div>
      </div>
    </div>
  )
}
