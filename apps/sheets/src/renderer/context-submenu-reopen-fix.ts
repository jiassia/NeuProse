const SUBMENU_SELECTOR = '[data-u-context-menu-submenu]'

export function installContextSubmenuReopenFix(root: HTMLElement = document.body): {
  dispose(): void
} {
  let frame = 0
  const nudged = new WeakSet<Element>()

  const check = () => {
    frame = 0
    for (const submenu of root.querySelectorAll<HTMLElement>(SUBMENU_SELECTOR)) {
      if (submenu.style.visibility !== 'hidden') {
        nudged.delete(submenu)
        continue
      }
      if (nudged.has(submenu)) continue
      nudged.add(submenu)
      submenu.dispatchEvent(new Event('scroll'))
    }
  }

  const schedule = () => {
    if (frame) return

    frame = requestAnimationFrame(() => {
      frame = requestAnimationFrame(check)
    })
  }

  const observer = new MutationObserver(schedule)
  observer.observe(root, {
    childList: true,
    subtree: true,
    attributes: true,
    attributeFilter: ['style'],
  })
  return {
    dispose() {
      observer.disconnect()
      if (frame) cancelAnimationFrame(frame)
      frame = 0
    },
  }
}
