import { useEffect, useState } from 'react'
import type { Editor } from '@tiptap/core'
import { mergeFieldInstruction } from '@neuprose/docx-engine'
import type { MergeDataSource } from '../../shared/ipc'
import type { MailMergeRequest, MailMergeResponse } from '../mail-merge/output'
import { useI18n } from '../i18n/locale'
import { MailMergePanel } from './MailMergePanel'
import { IconCaret, IconChevronLeft, IconChevronRight, IconMail, IconMergeField } from './icons'
import { BIG, type SetDropdown, toggleDropdown } from './ribbon-tabs'

export interface MailingsTabProps {
  editor: Editor
  hasDoc: boolean
  dropdown: string | null
  setDropdown: SetDropdown

  source: MergeDataSource | null

  onPickSource: () => void

  onInsertField: (instr: string) => void

  onMerge: (request: MailMergeRequest) => Promise<MailMergeResponse>
}

export function MailingsTab({
  editor,
  hasDoc,
  dropdown,
  setDropdown,
  source,
  onPickSource,
  onInsertField,
  onMerge,
}: MailingsTabProps) {
  const { t } = useI18n()
  const [panelOpen, setPanelOpen] = useState(false)
  const [recordIndex, setRecordIndex] = useState(0)

  useEffect(() => setRecordIndex(0), [source?.path])

  const records = source?.records ?? []
  const hasRecords = records.length > 0
  const insertField = (name: string) => {
    onInsertField(mergeFieldInstruction(name))
    setDropdown(() => null)
  }

  return (
    <>
      <div className="ribbon-group">
        <div className="ribbon-group-items">
          <button
            className="rb-big"
            disabled={!hasDoc}
            data-tip={t('ribbonMailingsStartTip')}
            onClick={() => setPanelOpen(true)}
          >
            <span className="rb-big-icon">
              <IconMail size={BIG} />
            </span>
            <span>{t('ribbonMailingsStart')}</span>
          </button>
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc || !source || source.fields.length === 0}
              data-tip={t('ribbonMailingsInsertFieldTip')}
              onClick={() => toggleDropdown(setDropdown, 'mergefield')}
            >
              <span className="rb-big-icon">
                <IconMergeField size={BIG} />
                <IconCaret />
              </span>
              <span>{t('ribbonMailingsInsertField')}</span>
            </button>
            {dropdown === 'mergefield' && source && (
              <div data-rb-panel="" className="layout-menu rb-field-list as-v2-menu" role="menu">
                <div className="rb-drop-title">{t('ribbonMailingsFields')}</div>
                {source.fields.map((name) => (
                  <button key={name} className="rb-field-item" onClick={() => insertField(name)}>
                    {name}
                  </button>
                ))}
              </div>
            )}
          </div>
          <div className="rb-col">
            <button
              className="rb-small"
              disabled={!hasRecords}
              data-tip={t('ribbonMailingsPrevTip')}
              onClick={() => setRecordIndex((index) => Math.max(index - 1, 0))}
            >
              <IconChevronLeft size={16} />
              <span>{t('ribbonMailingsPrev')}</span>
            </button>
            <button
              className="rb-small"
              disabled={!hasRecords}
              data-tip={t('ribbonMailingsNextTip')}
              onClick={() => setRecordIndex((index) => Math.min(index + 1, records.length - 1))}
            >
              <IconChevronRight size={16} />
              <span>{t('ribbonMailingsNext')}</span>
            </button>
          </div>
        </div>
        <div className="ribbon-group-label">
          {hasRecords
            ? `${t('ribbonGroupMailMerge')} · ${t('ribbonMailingsRecord', { n: recordIndex + 1, total: records.length })}`
            : t('ribbonGroupMailMerge')}
        </div>
      </div>

      {panelOpen && (
        <MailMergePanel
          editor={editor}
          source={source}
          onPickSource={onPickSource}
          onInsertField={onInsertField}
          onMerge={onMerge}
          recordIndex={recordIndex}
          onRecordIndex={setRecordIndex}
          onClose={() => setPanelOpen(false)}
        />
      )}
    </>
  )
}
