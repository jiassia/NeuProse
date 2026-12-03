import type { Node as PmNode } from '@tiptap/pm/model'

export function cachedByDoc<T>(compute: (doc: PmNode) => T): (doc: PmNode) => T {
  const cache = new WeakMap<PmNode, { value: T }>()
  return (doc) => {
    const hit = cache.get(doc)
    if (hit) return hit.value
    const value = compute(doc)
    cache.set(doc, { value })
    return value
  }
}
