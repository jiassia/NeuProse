import type { ImportProgress } from './import-progress'
import { importPercent } from './import-progress'

export interface ImportProgressCardProps {

  readonly progress: ImportProgress | null

  readonly label: string

  readonly cancelLabel: string

  readonly onCancel: () => void
}

export function ImportProgressCard({
  progress,
  label,
  cancelLabel,
  onCancel,
}: ImportProgressCardProps): React.JSX.Element {
  const percent = progress ? Math.round(importPercent(progress) * 100) : 0
  return (
    <div className="workbook-opening-card">
      <div>{label}</div>
      {progress && (
        <>
          <div
            className="workbook-opening-bar"
            role="progressbar"
            aria-valuemin={0}
            aria-valuemax={100}
            aria-valuenow={percent}
          >
            <div className="workbook-opening-bar-fill" style={{ width: `${percent}%` }} />
          </div>
          <div className="workbook-opening-percent">{`${percent}%`}</div>
          <button type="button" className="workbook-opening-cancel" onClick={onCancel}>
            {cancelLabel}
          </button>
        </>
      )}
    </div>
  )
}
