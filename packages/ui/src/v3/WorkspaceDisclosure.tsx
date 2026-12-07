import type React from 'react'
import { V2Icon, type V2IconName } from '../v2-sprite'

/** Styled `<summary>` for the workspace sections of the conversation menu: optional leading
 * icon, 13px label, optional secondary meta text, optional count badge and a trailing chevron
 * that rotates while the parent `<details>` is open. The label stays the first text node so
 * text matching on the summary (`/^写作任务$/`) keeps working. */
export function DisclosureSummary({
  icon,
  label,
  meta,
  count,
}: {
  icon?: V2IconName | undefined
  label: React.ReactNode
  meta?: React.ReactNode
  count?: React.ReactNode
}): React.JSX.Element {
  return (
    <summary className="ai-v3-disclosure">
      {icon && (
        <span className="ai-v3-disclosure-icon" aria-hidden="true">
          <V2Icon name={icon} size={15} />
        </span>
      )}
      <span className="ai-v3-disclosure-label">{label}</span>
      {meta !== undefined && meta !== '' && <span className="ai-v3-disclosure-meta">{meta}</span>}
      {count !== undefined && <span className="ai-v3-disclosure-count">{count}</span>}
      <span className="ai-v3-disclosure-chevron" aria-hidden="true">
        <V2Icon name="chevron-right" size={13} />
      </span>
    </summary>
  )
}
