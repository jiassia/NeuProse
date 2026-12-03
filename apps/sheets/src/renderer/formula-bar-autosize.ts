import { DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY, ICommandService } from '@univerjs/core'
import { DocSkeletonManagerService, RichTextEditingMutation } from '@univerjs/docs'
import { IRenderManagerService } from '@univerjs/engine-render'
import { IEditorBridgeService } from '@univerjs/sheets-ui'

import type { UniverRuntime } from './univer-state'

const COLLAPSED_PX = 28
const EXPANDED_PX = 80

const VERTICAL_PAD_PX = 9

const MAX_PX = 124

export function installFormulaBarAutosize(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const renderManagerService = injector.get(IRenderManagerService)
  const commandService = injector.get(ICommandService)
  const bridge = injector.get(IEditorBridgeService)

  let disposed = false
  let raf = 0
  let settleTimer: ReturnType<typeof setTimeout> | undefined
  let appliedPx: number | null = null
  let observedBar: HTMLElement | null = null
  let barObserver: ResizeObserver | null = null
  let classObserver: MutationObserver | null = null

  const contentHeight = (): number | null => {
    const skeleton = renderManagerService
      .getRenderById(DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY)
      ?.with(DocSkeletonManagerService)
      .getSkeleton()
    const page = skeleton?.getSkeletonData()?.pages[0]
    return typeof page?.height === 'number' && Number.isFinite(page.height) ? page.height : null
  }

  const watch = (bar: HTMLElement) => {
    if (observedBar === bar) return
    barObserver?.disconnect()
    classObserver?.disconnect()
    observedBar = bar

    appliedPx = null
    barObserver = new ResizeObserver(schedule)
    barObserver.observe(bar)
    classObserver = new MutationObserver(schedule)
    classObserver.observe(bar, { attributes: true, attributeFilter: ['class'] })
  }

  const measure = () => {
    const bar = document.querySelector<HTMLElement>('[data-u-comp="formula-bar"]')
    if (!bar) return
    watch(bar)
    if (bar.offsetParent === null) return

    if (bridge.isVisible().visible) return
    const height = contentHeight()
    if (height === null) return
    const base = bar.classList.contains('univer-h-20') ? EXPANDED_PX : COLLAPSED_PX
    const fit = Math.ceil(height) + VERTICAL_PAD_PX
    const target = Math.min(Math.max(fit, base), MAX_PX)
    const next = target > base ? target : null
    if (next === appliedPx) return
    appliedPx = next
    bar.style.height = next === null ? '' : `${next}px`
  }

  const schedule = () => {
    if (disposed) return
    cancelAnimationFrame(raf)

    raf = requestAnimationFrame(() => {
      raf = requestAnimationFrame(measure)
    })
  }

  const editCellSub = bridge.currentEditCellState$.subscribe(() => {
    schedule()
    clearTimeout(settleTimer)
    settleTimer = setTimeout(schedule, 30)
  })

  const visibleSub = bridge.visible$.subscribe((state) => {
    if (!state.visible) schedule()
  })

  const commandSub = commandService.onCommandExecuted((command) => {
    if (
      command.id === RichTextEditingMutation.id &&
      (command.params as { unitId?: string } | undefined)?.unitId ===
        DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY
    ) {
      schedule()
    }
  })

  return {
    dispose() {
      disposed = true
      cancelAnimationFrame(raf)
      clearTimeout(settleTimer)
      editCellSub.unsubscribe()
      visibleSub.unsubscribe()
      commandSub.dispose()
      barObserver?.disconnect()
      classObserver?.disconnect()
      if (observedBar) observedBar.style.height = ''
    },
  }
}
