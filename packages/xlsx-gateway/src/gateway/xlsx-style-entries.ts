interface ChildElement {

  readonly name: string

  readonly xml: string

  readonly inner: string
}

const MARKUP =
  /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)([^\s/>!?]+)(?:[^>"']|"[^"]*"|'[^']*')*?(\/?)>/g

function childElements(inner: string): ChildElement[] {
  const children: ChildElement[] = []
  let depth = 0
  let open: { name: string; start: number; innerStart: number } | null = null
  for (const match of inner.matchAll(MARKUP)) {
    const [markup, closing, name, selfClosing] = match
    if (name === undefined) continue
    const at = match.index
    if (closing) {
      depth -= 1
      if (depth === 0 && open !== null) {
        children.push({
          name: open.name,
          xml: inner.slice(open.start, at + markup.length),
          inner: inner.slice(open.innerStart, at),
        })
        open = null
      }
      if (depth < 0) return children
      continue
    }
    if (selfClosing) {
      if (depth === 0) children.push({ name, xml: markup, inner: '' })
      continue
    }
    if (depth === 0) open = { name, start: at, innerStart: at + markup.length }
    depth += 1
  }
  return children
}

function localName(name: string): string {
  return name.slice(name.indexOf(':') + 1)
}

function isAlternateContent(name: string): boolean {
  return localName(name) === 'AlternateContent'
}

function chosenBranch(alternateContentInner: string): ChildElement | null {
  const branches = childElements(alternateContentInner)
  return (
    branches.find((branch) => localName(branch.name) === 'Fallback') ??
    branches.find((branch) => localName(branch.name) === 'Choice') ??
    null
  )
}

export function styleEntrySlots(sectionInner: string, tag: string): string[] {
  return childElements(sectionInner)
    .filter((child) => child.name === tag || isAlternateContent(child.name))
    .map((child) => child.xml)
}

export function resolvedStyleEntries(sectionInner: string, tag: string): string[] {
  return childElements(sectionInner).flatMap((child) => {
    if (child.name === tag) return [child.xml]
    if (!isAlternateContent(child.name)) return []
    const branch = chosenBranch(child.inner)
    return branch === null ? [] : resolvedStyleEntries(branch.inner, tag)
  })
}

export function resolveStyleEntry(slot: string, tag: string): string {
  if (!slot.startsWith('<') || !isAlternateContent(/^<([^\s/>]+)/.exec(slot)?.[1] ?? '')) {
    return slot
  }
  const [block] = childElements(slot)
  const branch = block === undefined ? null : chosenBranch(block.inner)
  const entries = branch === null ? [] : resolvedStyleEntries(branch.inner, tag)
  if (entries.length !== 1) {
    throw new Error(
      `The workbook stylesheet wraps a ${tag} entry in a compatibility block it cannot read — ` +
        'style edits cannot be saved.',
    )
  }
  return entries[0]!
}
