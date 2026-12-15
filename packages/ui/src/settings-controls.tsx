import React from 'react'
import { V2Icon, hasV2Icon, type V2IconName } from './v2-sprite'

export interface InsetSectionProps {
  readonly title?: React.ReactNode | undefined
  readonly footer?: React.ReactNode | undefined
  readonly className?: string | undefined
  readonly groupClassName?: string | undefined
  readonly children: React.ReactNode
}

export function InsetSection({
  title,
  footer,
  className,
  groupClassName,
  children,
}: InsetSectionProps): React.JSX.Element {
  const headingId = React.useId()
  return (
    <section
      aria-labelledby={title != null ? headingId : undefined}
      className={`as-v2-inset-section${className ? ` ${className}` : ''}`}
    >
      {title != null ? <h3 id={headingId} className="as-v2-inset-section-title">{title}</h3> : null}
      <div className={`as-v2-inset-group${groupClassName ? ` ${groupClassName}` : ''}`}>
        {children}
      </div>
      {footer !== undefined ? <p className="as-v2-inset-footer">{footer}</p> : null}
    </section>
  )
}

export interface InsetGroupProps {
  readonly className?: string | undefined
  readonly children: React.ReactNode
}

export function InsetGroup({ className, children }: InsetGroupProps): React.JSX.Element {
  return <div className={`as-v2-inset-group${className ? ` ${className}` : ''}`}>{children}</div>
}

export interface InsetRowProps {
  readonly label: React.ReactNode
  readonly description?: React.ReactNode | undefined
  readonly icon?: V2IconName | React.ReactNode | undefined

  readonly control?: React.ReactNode | undefined

  readonly onClick?: (() => void) | undefined

  readonly chevron?: boolean | undefined
  readonly disabled?: boolean | undefined

  readonly stacked?: boolean | undefined
  readonly className?: string | undefined
  readonly children?: React.ReactNode | undefined
}

function renderOptionalIcon(icon: V2IconName | React.ReactNode): React.ReactNode {
  if (typeof icon === 'string' && hasV2Icon(icon)) {
    return <V2Icon name={icon} size={17} />
  }
  return icon
}

export function InsetRow({
  label,
  description,
  icon,
  control,
  onClick,
  chevron,
  disabled = false,
  stacked = false,
  className,
  children,
}: InsetRowProps): React.JSX.Element {
  const showChevron = chevron ?? (Boolean(onClick) && control === undefined && children === undefined)
  const trailing = control ?? children
  const classes = [
    'as-v2-inset-row',
    onClick ? 'as-v2-inset-row--interactive' : '',
    stacked ? 'as-v2-inset-row--stacked' : '',
    className ?? '',
  ]
    .filter(Boolean)
    .join(' ')

  const content = (
    <>
      <div className="as-v2-inset-row-leading">
        {icon !== undefined ? (
          <span className="as-v2-inset-row-icon" aria-hidden="true">
            {renderOptionalIcon(icon)}
          </span>
        ) : null}
        <div className="as-v2-inset-row-copy">
          <span className="as-v2-inset-row-label">{label}</span>
          {description !== undefined ? (
            <span className="as-v2-inset-row-desc">{description}</span>
          ) : null}
        </div>
      </div>
      {trailing !== undefined || showChevron ? (
        <div className="as-v2-inset-row-control">
          {trailing}
          {showChevron ? <V2Icon name="chevron-right" size={14} strokeWidth={1.8} /> : null}
        </div>
      ) : null}
    </>
  )

  if (onClick) {
    return (
      <button type="button" className={classes} disabled={disabled} onClick={onClick}>
        {content}
      </button>
    )
  }
  return <div className={classes}>{content}</div>
}

export interface RibbonCheckboxProps {
  readonly checked: boolean | 'mixed'
  readonly onChange: (next: boolean) => void
  readonly label: React.ReactNode
  readonly disabled?: boolean | undefined

  readonly tip?: string | undefined

  readonly variant?: 'ribbon' | 'form' | undefined

  readonly keepFocus?: boolean | undefined
  readonly className?: string | undefined
}

export function RibbonCheckbox({
  checked,
  onChange,
  label,
  disabled = false,
  tip,
  variant = 'ribbon',
  keepFocus = false,
  className,
}: RibbonCheckboxProps): React.JSX.Element {
  const isOn = checked === true || checked === 'mixed'
  const classes = [
    'as-v2-check',
    variant === 'form' ? 'as-v2-check--form' : '',
    isOn ? 'is-checked' : '',
    className ?? '',
  ]
    .filter(Boolean)
    .join(' ')

  return (
    <button
      type="button"
      role="checkbox"
      aria-checked={checked}
      disabled={disabled}
      data-tip={tip}
      className={classes}
      onMouseDown={keepFocus ? (e) => e.preventDefault() : undefined}
      onClick={() => {
        if (!disabled) onChange(checked !== true)
      }}
    >
      <span className="as-v2-check-box" aria-hidden="true">
        {checked === 'mixed' ? (
          <V2Icon name="minus" size={11} strokeWidth={2.4} />
        ) : checked ? (
          <V2Icon name="check" size={11} strokeWidth={2.4} />
        ) : null}
      </span>
      <span>{label}</span>
    </button>
  )
}

export { RibbonCheckbox as CheckboxChoice }

export interface RibbonCheckboxGroupProps {
  readonly className?: string | undefined
  readonly children: React.ReactNode
}

export function RibbonCheckboxGroup({
  className,
  children,
}: RibbonCheckboxGroupProps): React.JSX.Element {
  return (
    <div className={`as-v2-check-grid${className ? ` ${className}` : ''}`}>{children}</div>
  )
}

export interface SwitchToggleProps {
  readonly checked: boolean
  readonly onChange: (next: boolean) => void
  readonly ariaLabel?: string | undefined
  readonly title?: string | undefined
  readonly ariaLabelledBy?: string | undefined
  readonly disabled?: boolean | undefined
  readonly className?: string | undefined
}

export function SwitchToggle({
  checked,
  onChange,
  ariaLabel,
  title,
  ariaLabelledBy,
  disabled = false,
  className,
}: SwitchToggleProps): React.JSX.Element {
  return (
    <button
      type="button"
      role="switch"
      aria-checked={checked}
      aria-label={ariaLabel}
      title={title ?? ariaLabel}
      aria-labelledby={ariaLabelledBy}
      disabled={disabled}
      className={`as-v2-switch${checked ? ' is-checked' : ''}${className ? ` ${className}` : ''}`}
      onClick={() => {
        if (!disabled) onChange(!checked)
      }}
    >
      <span className="as-v2-switch-thumb" aria-hidden="true" />
    </button>
  )
}

export interface PillToggleProps {
  readonly pressed: boolean
  readonly onToggle: (next: boolean) => void
  readonly label: React.ReactNode
  readonly icon?: V2IconName | React.ReactNode | undefined
  readonly disabled?: boolean | undefined
  readonly tip?: string | undefined
  readonly className?: string | undefined
}

export function PillToggle({
  pressed,
  onToggle,
  label,
  icon,
  disabled = false,
  tip,
  className,
}: PillToggleProps): React.JSX.Element {
  return (
    <button
      type="button"
      aria-pressed={pressed}
      disabled={disabled}
      data-tip={tip}
      className={`as-v2-pill-toggle${pressed ? ' is-active' : ''}${className ? ` ${className}` : ''}`}
      onClick={() => {
        if (!disabled) onToggle(!pressed)
      }}
    >
      {icon !== undefined ? renderOptionalIcon(icon) : null}
      <span>{label}</span>
    </button>
  )
}
