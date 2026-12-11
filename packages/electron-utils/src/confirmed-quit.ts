interface QuitApp {
  on(event: 'before-quit', handler: (event: { preventDefault(): void }) => void): unknown
  quit(): void
}
interface CloseWindow {
  on(event: 'close', handler: (event: { preventDefault(): void }) => void): unknown
  once(event: 'closed', handler: () => void): unknown
  isDestroyed(): boolean
  close(): void
}
export function createQuitCoordinator(app: QuitApp, onConfirmedQuit?: () => void) {
  const checks = new Map<() => Promise<boolean>, () => Promise<void>>()
  let attempting = false
  let committed = false
  app.on('before-quit', (event) => {
    if (committed || checks.size === 0) return
    event.preventDefault()
    if (attempting) return
    attempting = true
    void (async () => {
      try {
        // 整轮确认期间不销毁窗口，也不停止任何编辑服务。
        for (const check of checks.keys()) if (!(await check())) return
        // Only after every window accepted can we prepare views for destruction.
        await Promise.all([...checks.values()].map(prepare => prepare()))
        // Capture app state after the last window agreed, but before any window
        // starts closing. Persisting session metadata must not prevent quitting.
        try { onConfirmedQuit?.() } catch (error) { console.warn('[quit] failed to checkpoint:', error) }
        committed = true
        app.quit()
      } finally {
        attempting = false
      }
    })()
  })
  return (win: CloseWindow, confirm: () => Promise<boolean>, close?: () => void, prepareClose?: () => void | Promise<void>) => {
    let pending: Promise<boolean> | undefined
    let preparing: Promise<void> | undefined
    let localConfirmed = false
    let localClosing = false
    const check = () => pending ??= Promise.resolve().then(confirm).catch((error) => {
      console.error('[quit] close confirmation failed:', error)
      return false
    }).finally(() => { pending = undefined })
    const prepare = () => preparing ??= Promise.resolve().then(prepareClose).catch(() => {
      console.warn('[quit] close preparation did not complete')
    }).finally(() => { preparing = undefined })
    checks.set(check, prepare)
    win.once('closed', () => checks.delete(check))
    win.on('close', (event) => {
      if (localConfirmed) return
      if (committed) {
        if (close) { localConfirmed = true; close() }
        return
      }
      event.preventDefault()
      if (attempting || pending || localClosing) return
      void check().then(async (ok) => {
        if (!ok || attempting || win.isDestroyed()) return
        localClosing = true
        try {
          await prepare()
          if (attempting || win.isDestroyed()) return
          localConfirmed = true
          if (close) close(); else win.close()
        } finally {
          localClosing = false
        }
      })
    })
  }
}
