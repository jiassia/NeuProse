import { Component, type ErrorInfo, type ReactNode } from 'react'

/** Must match RENDERER_CRASH_MARKER in apps/shell/src/main/tab-manager.ts. */
export const RENDERER_CRASH_MARKER = '[neuprose-renderer-crash]'

/**
 * Without a boundary, any uncaught render/commit/effect error makes React unmount the whole tree,
 * which leaves a live renderer with an empty page (an all-blank Word tab). Catch it, log it with a
 * marker the shell's tab manager watches for, and let the shell show its reload/close panel.
 */
export class RootErrorBoundary extends Component<{ children: ReactNode }, { failed: boolean }> {
  state = { failed: false }

  static getDerivedStateFromError(): { failed: boolean } {
    return { failed: true }
  }

  componentDidCatch(error: unknown, info: ErrorInfo): void {
    const message = error instanceof Error ? `${error.name}: ${error.message}` : String(error)
    const stack = error instanceof Error ? (error.stack ?? '') : ''
    console.error(`${RENDERER_CRASH_MARKER} ${message}\n${stack}\n${info.componentStack ?? ''}`)
  }

  render(): ReactNode {
    return this.state.failed ? null : this.props.children
  }
}
