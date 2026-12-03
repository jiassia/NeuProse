import { V2Icon } from '@neuprose/ui'
import { useI18n } from '../i18n/locale'

interface Props {

  value: string
  onChange: (value: string) => void
  readOnly?: boolean
  onSelectionChange?: (from: number, to: number) => void
}

export function FrontmatterPanel({ value, onChange, readOnly, onSelectionChange }: Props) {
  const { t } = useI18n()
  const rows = Math.min(16, Math.max(3, value.split('\n').length))
  return (
    <div className="fm-panel">
      <div className="fm-head">
        <V2Icon name="frontmatter" size={15} />
        <span className="fm-title">{t('fmProperties')}</span>
      </div>
      <textarea
        className="fm-textarea as-v2-scroll"
        value={value}
        rows={rows}
        spellCheck={false}
        readOnly={readOnly}
        placeholder="key: value"
        onSelect={(e) =>
          onSelectionChange?.(e.currentTarget.selectionStart, e.currentTarget.selectionEnd)
        }
        onChange={(e) => {
          onChange(e.target.value)
          onSelectionChange?.(e.currentTarget.selectionStart, e.currentTarget.selectionEnd)
        }}
      />
    </div>
  )
}
