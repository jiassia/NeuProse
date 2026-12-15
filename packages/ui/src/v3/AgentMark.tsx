import React from 'react'

export function AgentMark(): React.JSX.Element {
  const id = React.useId()
  return (
    <svg className="asp-mark" width="20" height="20" viewBox="48 4 80 80" fill="none" aria-hidden="true">
      <defs>
        <linearGradient id={id} x1="0" y1="0" x2=".9" y2="1">
          <stop stopColor="var(--as-accent)" />
          <stop offset="1" stopColor="var(--as-action)" />
        </linearGradient>
      </defs>
      <path d="M50 45 88 35l38 10-38 17Z" fill="var(--as-action-pressed)" />
      <path d="M64 54 88 12l24 42Z" fill="currentColor" />
      <path d="M64 54 88 12v46Z" fill="var(--as-on-action)" opacity=".78" />
      <path d="M88 12v46l24-4Z" fill="var(--as-on-action)" opacity=".32" />
      <path d="M50 45 88 57l38-12-17 23H67Z" fill={'url(#' + id + ')'} />
      <path d="M50 45 88 57 67 68Z" fill="var(--as-on-action)" opacity=".27" />
      <path d="M126 45 88 57l21 11Z" fill="var(--as-action-pressed)" opacity=".45" />
    </svg>
  )
}
