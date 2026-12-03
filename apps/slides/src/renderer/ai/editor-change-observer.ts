export function observeSlideEditorChanges(
  root: HTMLElement,
  isChanged: () => boolean,
  onChange: (changed: boolean) => void,
): () => void {
  let previous: boolean | undefined
  const check = () => {
    let changed = true
    try { changed = isChanged() } catch {   }
    if (changed !== previous) {
      previous = changed
      onChange(changed)
    }
  }
  const observer = new MutationObserver(check)
  observer.observe(root, { subtree: true, childList: true, characterData: true, attributes: true })
  check()
  return () => observer.disconnect()
}
