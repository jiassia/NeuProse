import type { Patch } from './source-edits'

self.onmessage = ({ data }: MessageEvent<{ source: string; offset: number; search: string; replacement: string }>) => {
  try {
    const regex = new RegExp(data.search, 'gu'), patches: Patch[] = []
    let size = 0
    for (const match of data.source.matchAll(regex)) {
      if (!match[0] || patches.length >= 1000) throw new Error('不支持零宽匹配或超过 1000 项的批量修改。')
      const from = data.offset + match.index!
      size += data.replacement.length
      if (size > 512000) throw new Error('替换文本超过限制。')
      patches.push({ from, to: from + match[0].length, oldText: match[0], newText: data.replacement })
    }
    self.postMessage({ patches })
  } catch { self.postMessage({ error: '正则无效、包含零宽匹配或替换数量超过限制。' }) }
}
