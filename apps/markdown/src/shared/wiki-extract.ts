const WIKI_TARGET_RE = /!?\[\[([^[|\n]+?)(?:\|[^[|\n]*)?\]\]/g

const TAG_RE = /(^|[^\w#/])#(\p{L}[\p{L}\p{N}/_-]*)/gu

// 提取 Markdown 源码中的 [[双链]] 与 ![[嵌入]] 目标（忽略围栏代码块和行内代码）
export function extractWikiTargets(text: string): string[] {
  const out: string[] = []
  const seen = new Set<string>()
  let inFence = false
  let fence = ''
  for (const line of text.split('\n')) {
    const opens = /^\s{0,3}(```|~~~)/.exec(line)
    if (opens) {
      const marker = opens[1]!
      if (!inFence) {
        inFence = true
        fence = marker
      } else if (marker === fence) {
        inFence = false
        fence = ''
      }
      continue
    }
    if (inFence) continue
    const clean = line.replace(/`[^`\n]*`/g, ' ')
    for (const match of clean.matchAll(WIKI_TARGET_RE)) {
      const target = match[1]!
      if (!seen.has(target)) {
        seen.add(target)
        out.push(target)
      }
    }
  }
  return out
}

// 提取 Markdown 源码中的 #标签（忽略围栏代码块、行内代码与链接 URL）
export function extractTags(text: string): string[] {
  const out: string[] = []
  const seen = new Set<string>()
  let inFence = false
  let fence = ''
  for (const line of text.split('\n')) {
    const opens = /^\s{0,3}(```|~~~)/.exec(line)
    if (opens) {
      const marker = opens[1]!
      if (!inFence) {
        inFence = true
        fence = marker
      } else if (marker === fence) {
        inFence = false
        fence = ''
      }
      continue
    }
    if (inFence) continue
    const clean = line
      .replace(/`[^`\n]*`/g, ' ')
      .replace(/\]\([^)\n]*\)/g, ']')
      .replace(/<[a-z][a-z0-9+.-]*:[^>\s]*>/gi, ' ')
      .replace(/\b[a-z][a-z0-9+.-]*:\/\/\S+/gi, ' ')
    for (const match of clean.matchAll(TAG_RE)) {
      const tag = match[2]!
      if (!seen.has(tag)) {
        seen.add(tag)
        out.push(tag)
      }
    }
  }
  return out
}
