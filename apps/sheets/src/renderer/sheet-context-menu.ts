export interface SheetContextMenuAction {

  readonly statsMenu: boolean

  readonly suppressNativeMenu: boolean
}

export function sheetContextMenuAction(target: EventTarget | null): SheetContextMenuAction {
  if (!(target instanceof Element)) return { statsMenu: false, suppressNativeMenu: false }

  const section = target.closest('#univer-container section[data-range-selector]')
  const tabBar = section?.querySelector('[data-u-comp="slide-tab-bar"]')
  if (section && tabBar) {

    const tabStrip = Array.from(section.children).find((child) => child.contains(tabBar))
    if (tabStrip && !tabStrip.contains(target)) return { statsMenu: true, suppressNativeMenu: true }
  }
  if (target.closest('#univer-container')) {

    const editable =
      target.closest(
        'input, textarea, [contenteditable="true"], [contenteditable="plaintext-only"]',
      ) !== null
    return { statsMenu: false, suppressNativeMenu: !editable }
  }
  return { statsMenu: false, suppressNativeMenu: false }
}
