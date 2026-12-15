import { PDFArray, PDFDict, PDFHexString, PDFName, PDFNumber, PDFObject, PDFRef, PDFString, type PDFDocument } from 'pdf-lib'

const OUTLINES = PDFName.of('Outlines')
const DEST = PDFName.of('Dest')
const DESTS = PDFName.of('Dests')
const FIRST = PDFName.of('First')
const LAST = PDFName.of('Last')
const NEXT = PDFName.of('Next')
const PREV = PDFName.of('Prev')
const COUNT = PDFName.of('Count')
const ACTION = PDFName.of('A')
const D = PDFName.of('D')
const S = PDFName.of('S')
const GOTO = PDFName.of('GoTo')
const NAMES = PDFName.of('Names')
const KIDS = PDFName.of('Kids')

function nameOf(value: PDFObject | undefined): string | undefined {
  if (value instanceof PDFName || value instanceof PDFString || value instanceof PDFHexString) {
    return value.decodeText()
  }
  return undefined
}

export function pruneDeletedOutlineTargets(doc: PDFDocument, deleted: ReadonlySet<PDFRef>): void {
  if (!deleted.size) return
  const lookup = (value: PDFObject | undefined) => doc.context.lookup(value)
  const root = lookup(doc.catalog.get(OUTLINES))
  if (!(root instanceof PDFDict)) return

  let named: Map<string, PDFObject> | undefined
  const namedDestinations = () => {
    if (named) return named
    named = new Map()
    const legacy = lookup(doc.catalog.get(DESTS))
    if (legacy instanceof PDFDict) {
      for (const [key, value] of legacy.entries()) named.set(key.decodeText(), value)
    }
    const names = lookup(doc.catalog.get(NAMES))
    if (!(names instanceof PDFDict)) return named
    const pending = [lookup(names.get(DESTS))]
    const visited = new Set<PDFDict>()
    while (pending.length) {
      const branch = pending.pop()
      if (!(branch instanceof PDFDict) || visited.has(branch)) continue
      visited.add(branch)
      const pairs = lookup(branch.get(NAMES))
      if (pairs instanceof PDFArray) {
        for (let i = 0; i + 1 < pairs.size(); i += 2) {
          const key = nameOf(lookup(pairs.get(i)))
          if (key !== undefined) named.set(key, pairs.get(i + 1))
        }
      }
      const kids = lookup(branch.get(KIDS))
      if (kids instanceof PDFArray) {
        for (const ref of kids.asArray()) pending.push(lookup(ref))
      }
    }
    return named
  }

  const isDeleted = (raw: PDFObject | undefined): boolean => {
    let destination = lookup(raw)
    const name = nameOf(destination)
    if (name !== undefined) destination = lookup(namedDestinations().get(name))
    if (destination instanceof PDFDict) destination = lookup(destination.get(D))
    const page = destination instanceof PDFArray && destination.get(0)
    return page instanceof PDFRef && deleted.has(page)
  }

  const visited = new Set<PDFDict>([root])
  const visit = (parent: PDFDict, depth: number): { count: number; changed: boolean } => {
    const count = lookup(parent.get(COUNT))
    const originalCount = count instanceof PDFNumber ? count.asNumber() : 0
    if (depth > 128) return { count: originalCount, changed: false }
    const kept: { ref: PDFRef; node: PDFDict }[] = []
    let visible = 0
    let changed = false
    let ref = parent.get(FIRST)
    while (ref instanceof PDFRef) {
      const node = lookup(ref)
      if (!(node instanceof PDFDict) || visited.has(node)) break
      visited.add(node)
      const current = ref
      ref = node.get(NEXT)
      const child = visit(node, depth + 1)
      const action = lookup(node.get(ACTION))
      const deadAction = action instanceof PDFDict && lookup(action.get(S)) === GOTO && isDeleted(action.get(D))
      const deadDest = isDeleted(node.get(DEST))
      if (deadDest || deadAction) {
        changed = true
        if (deadDest) node.delete(DEST)
        if (deadAction) node.delete(ACTION)
        if (!node.has(FIRST) && !node.has(DEST) && !node.has(ACTION)) continue
      }
      kept.push({ ref: current, node })
      visible += 1 + Math.max(0, child.count)
      changed ||= child.changed
    }
    if (!changed) return { count: originalCount, changed }

    const first = kept[0]?.ref
    const last = kept.at(-1)?.ref
    if (first && last) {
      parent.set(FIRST, first)
      parent.set(LAST, last)
    } else {
      parent.delete(FIRST)
      parent.delete(LAST)
    }
    for (const [i, { node }] of kept.entries()) {
      const prev = kept[i - 1]?.ref
      const next = kept[i + 1]?.ref
      if (prev) node.set(PREV, prev)
      else node.delete(PREV)
      if (next) node.set(NEXT, next)
      else node.delete(NEXT)
    }
    const updatedCount = originalCount < 0 ? -visible : visible
    if (updatedCount) parent.set(COUNT, PDFNumber.of(updatedCount))
    else parent.delete(COUNT)
    return { count: updatedCount, changed }
  }

  if (visit(root, 0).changed && !root.has(FIRST)) doc.catalog.delete(OUTLINES)
}
