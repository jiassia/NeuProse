import { readFile } from 'node:fs/promises'
import { nodeFs, resolveWikiLinks } from './wiki-resolve'
import type { WikiHeadEntry } from '../shared/ipc'

const HEADING_RE = /^(#{1,6})\s+(.+?)\s*#*\s*$/
const FENCE_RE = /^ {0,3}(`{3,}|~{3,})/
const TRAILING_ID_RE = /(?:^|\s)\^([A-Za-z0-9-]+)\s*$/
const LONE_ID_RE = /^\^([A-Za-z0-9-]+)\s*$/

export const MAX_HEAD_ENTRIES_PER_KIND = 200

export function parseWikiHeads(raw: string): WikiHeadEntry[] {
  const lines = raw.split('\n')
  const out: WikiHeadEntry[] = []
  let headings = 0
  let blocks = 0
  let fence: string | null = null

  let at = 0
  if (lines[0]?.trimEnd() === '---') {
    at = 1
    while (at < lines.length && lines[at].trimEnd() !== '---') at++
    at++
  }

  let previous = ''
  for (; at < lines.length; at++) {
    const line = lines[at]!
    const open = FENCE_RE.exec(line)
    if (fence !== null) {

      const run = open?.[1]
      if (run && run[0] === fence[0] && run.length >= fence.length && line.trim() === run) {
        fence = null
        previous = ''
      }
      continue
    }
    if (open) {
      fence = open[1]!
      previous = ''
      continue
    }
    if (line.trim() === '') continue
    const lone = LONE_ID_RE.exec(line)
    if (lone) {
      if (blocks < MAX_HEAD_ENTRIES_PER_KIND) {
        out.push({ kind: 'block', id: lone[1]!, text: previous })
        blocks++
      }
      previous = line
      continue
    }
    const heading = HEADING_RE.exec(line)
    if (heading) {

      const marker = TRAILING_ID_RE.exec(heading[2]!)
      const text = heading[2]!.replace(/\s*\^[A-Za-z0-9-]+\s*$/, '').trim()
      if (text) {
        if (headings < MAX_HEAD_ENTRIES_PER_KIND) {
          out.push({ kind: 'heading', text, level: heading[1]!.length })
          headings++
        }
        if (marker && blocks < MAX_HEAD_ENTRIES_PER_KIND) {
          out.push({
            kind: 'block',
            id: marker[1]!,

            text: `${heading[1]} ${heading[2]!.slice(0, marker.index).trim()}`.trim(),
          })
          blocks++
        }
      }
      previous = line
      continue
    }
    const trailing = TRAILING_ID_RE.exec(line)
    if (trailing) {
      if (blocks < MAX_HEAD_ENTRIES_PER_KIND) {
        out.push({ kind: 'block', id: trailing[1]!, text: line.slice(0, trailing.index).trim() })
        blocks++
      }
    }
    previous = line
  }
  return out
}

export async function wikiHeads(
  target: string,
  fromPath: string,
  root: string,
): Promise<WikiHeadEntry[]> {
  if (!target) return []
  let hit: { found: boolean; path: string } | undefined
  try {
    hit = (await resolveWikiLinks([target], { fromPath, root }, nodeFs())).get(target)
  } catch {
    return []
  }
  if (!hit?.found) return []
  const raw = await readFile(hit.path, 'utf8').catch(() => null)
  return raw === null ? [] : parseWikiHeads(raw)
}
