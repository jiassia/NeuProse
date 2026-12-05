import { posix as path } from 'node:path'
import type { MarkdownOrganizerPreview } from '../shared/markdown-organizer'

type Issue = MarkdownOrganizerPreview['issues'][number]
interface Source { path: string; text: string }
interface Heading { line: number; title: string; slug: string; depth: number }
interface Document extends Source {
  lines: string[]
  protectedLines: Set<number>
  metadata: string[]
  headings: Heading[]
  notes: Map<string, { index: number; lines: string[] }>
  references: Map<string, { index: number; line: string }>
}
interface Part {
  source: Document
  start: number
  end: number
  output: string
}

const notePattern = /^ {0,3}\[\^([^\]\s]+)\]:/
const linkPattern = /(?<!\\)(!?\[[^\[\]\n]*(?:\\\][^\[\]\n]*)*\]\()(<[^<>\n]+>|[^()\s<>]*)(?=\s+(?:["']|\))|\))/g
const wikiPattern = /(?<!\\)(!?\[\[)([^|\]\n]+)(\|[^\]\n]+)?(\]\])/g
const slug = (title: string) => title.trim().toLowerCase().replace(/[^\p{L}\p{M}\p{N}\s_-]/gu, '').replace(/\s+/g, '-')
const normalizeLabel = (text: string) => text.trim().replace(/\s+/g, ' ').toLowerCase()
const encodedPath = (value: string) => value.split('/').map(part =>
  encodeURIComponent(part).replace(/[()]/g, char => char === '(' ? '%28' : '%29')).join('/')

function parse(source: Source, issues: Issue[]): Document {
  const lines = source.text.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n').split('\n')
  const protectedLines = new Set<number>(), metadata: string[] = [], headings: Heading[] = []
  const notes: Document['notes'] = new Map(), references: Document['references'] = new Map()
  if (lines[0] === '---') {
    const last = lines.findIndex((line, index) => index > 0 && /^(?:---|\.\.\.)\s*$/.test(line))
    if (last > 0) metadata.push(...lines.slice(0, last + 1))
  }
  let fence: { char: string; length: number } | undefined
  let comment = false
  const used = new Set<string>()
  for (let line = metadata.length; line < lines.length; line++) {
    const raw = lines[line]!
    const marker = /^ {0,3}(\x60{3,}|~{3,})(.*)$/.exec(raw)
    if (comment || (!fence && /^\s*<!--/.test(raw))) {
      protectedLines.add(line)
      comment = !raw.includes('-->')
      continue
    }
    if (fence || marker) {
      protectedLines.add(line)
      if (marker && !fence) fence = { char: marker[1]![0]!, length: marker[1]!.length }
      else if (marker && fence && marker[1]![0] === fence.char && marker[1]!.length >= fence.length && !marker[2]!.trim())
        fence = undefined
      continue
    }
    const note = notePattern.exec(raw)
    if (note) {
      const body = [raw]
      let end = line + 1
      while (/^(?: {4}|\t)/.test(lines[end] ?? '') ||
          (!lines[end]?.trim() && /^(?: {4}|\t)/.test(lines[end + 1] ?? ''))) body.push(lines[end++]!)
      const id = normalizeLabel(note[1]!)
      if (notes.has(id)) issues.push({ kind: 'footnote', path: source.path, detail: 'Duplicate definition [^' + id + ']' })
      else notes.set(id, { index: line, lines: body })
      for (let index = line + 1; index < end; index++) protectedLines.add(index)
      line = end - 1
      continue
    }
    const ref = /^ {0,3}\[([^\]]+)\]:\s*\S/.exec(raw)
    if (ref) {
      const key = normalizeLabel(ref[1]!)
      if (references.has(key)) issues.push({ path: source.path, kind: 'reference', detail: 'Duplicate definition [' + key + ']' })
      else references.set(key, { index: line, line: raw })
    }
    const atx = /^ {0,3}(#{1,6})(?:[ \t]+|$)(.*?)\s*#*\s*$/.exec(raw)
    const setext = raw.trim() && !/^\s*(?:[-*>|#]|\d+\.)/.test(raw) && /^ {0,3}(=+|-+)\s*$/.exec(lines[line + 1] ?? '')
    if (!atx && !setext) continue
    const title = (atx?.[2] ?? raw).replace(/\[([^\]]+)\]\([^)\n]*\)/g, '$1').replace(/[*_\x60]/g, '').trim()
    const base = slug(title)
    if (!base) continue
    let key = base
    for (let suffix = 1; used.has(key); suffix++) key = base + '-' + suffix
    used.add(key)
    headings.push({ line, title, slug: key, depth: atx ? atx[1]!.length : setext && setext[1]![0] === '=' ? 1 : 2 })
    if (setext) line++
  }
  return { ...source, lines, headings, notes, references, metadata, protectedLines }
}

function prose(text: string, transform: (value: string) => string) {
  // Preserve inline code and HTML tags while rewriting ordinary Markdown text.
  return text.split(/(\x60+[^]*?\x60+)/).map((segment, index) =>
    index % 2 ? segment : transform(segment)).join('')
}

export function organizeMarkdown(
  sources: Source[],
  request: { mode: 'merge' | 'split'; directory: string; name: string; level: number },
) {
  const issues: Issue[] = []
  const docs = sources.map(source => parse(source, issues))
  const parts: Part[] = []
  const { mode, directory, name, level } = request
  if (mode === 'merge') {
    for (const source of docs) parts.push({ source, start: source.metadata.length, end: source.lines.length, output: path.join(directory, name) })
  } else {
    const source = docs[0]!
    const starts = source.headings.filter(heading => heading.depth === level)
    if (!starts.length) throw new Error('No headings at the selected level.')
    if (source.lines.slice(source.metadata.length, starts[0]!.line).some(line => line.trim()))
      parts.push({ source, start: source.metadata.length, end: starts[0]!.line, output: path.join(directory, '00-preface.md') })
    starts.forEach((heading, index) => parts.push({ source, start: heading.line, end: starts[index + 1]?.line ?? source.lines.length,
      output: path.join(directory, String(index + 1).padStart(2, '0') + '-' + slug(heading.title).slice(0, 70) + '.md') }))
  }
  if (parts.length > 100) throw new Error('Choose a heading level with up to 100 chapters.')
  const byPath = new Map(docs.map(source => [source.path, source]))
  const anchorTargets = new Map<Heading, { file: string; slug: string }>()
  const usedAnchors = new Map<string, Set<string>>()
  for (const part of parts) {
    const used = usedAnchors.get(part.output) ?? new Set<string>()
    usedAnchors.set(part.output, used)
    for (const heading of part.source.headings.filter(item => item.line >= part.start && item.line < part.end)) {
      const base = slug(heading.title)
      let key = base
      for (let suffix = 1; used.has(key); suffix++) key = base + '-' + suffix
      used.add(key)
      anchorTargets.set(heading, { file: part.output, slug: key })
    }
  }
  const refOwners = new Map<string, string>()
  for (const doc of docs) {
    for (const ref of doc.references.keys()) {
      if (refOwners.has(ref)) issues.push({ path: doc.path, kind: 'reference', detail: '[' + ref + '] also defined in ' + refOwners.get(ref) })
      else refOwners.set(ref, doc.path)
    }
  }
  let changes = 0
  const outputs = new Map<string, { chunks: string[]; sources: string[] }>()
  function relativeFrom(part: Part, target: string) {
    return path.relative(path.dirname(part.output), target)
  }
  function relocate(part: Part, raw: string, wiki = false) {
    if (!raw || raw === '#') return raw
    if (/^(?:[a-z][a-z\d+.+-]*:|\/\/)/i.test(raw)) return raw
    if (/^[/\\]/.test(raw) || raw.includes('?')) {
      issues.push({ path: part.source.path, kind: 'link', detail: raw })
      return raw
    }
    const at = raw.indexOf('#')
    const fragment = at >= 0 ? raw.slice(at + 1) : ''
    const rawPath = at >= 0 ? raw.slice(0, at) : raw
    let decoded: string, id: string
    try { decoded = decodeURIComponent(rawPath); id = decodeURIComponent(fragment) }
    catch { issues.push({ path: part.source.path, kind: 'link', detail: raw }); return raw }
    let target = decoded ? path.normalize(path.join(path.dirname(part.source.path), decoded.replaceAll('\\', '/'))) : part.source.path
    if (target === '..' || target.startsWith('../') || target.startsWith('/')) {
      issues.push({ path: part.source.path, kind: 'link', detail: raw })
      return raw
    }
    if (wiki && decoded && !path.extname(target)) {
      const exact = byPath.get(target + '.md') ?? byPath.get(target + '.markdown')
      const wanted = path.basename(decoded)
      const named = docs.filter(doc => path.basename(doc.path, path.extname(doc.path)) === wanted)
      if (exact) target = exact.path
      else if (named.length === 1 && !decoded.includes('/')) target = named[0]!.path
      else {
        issues.push({ path: part.source.path, kind: 'link', detail: raw })
        return raw
      }
    }
    const document = byPath.get(target)
    if (fragment && document) {
      const matches = document.headings.filter(item => wiki ? item.title.toLowerCase() === id.toLowerCase() : item.slug === id)
      const match = matches.length === 1 ? anchorTargets.get(matches[0]!) : undefined
      if (match) {
        // A wiki fragment addresses literal heading text and cannot distinguish duplicate titles.
        // Use a Markdown fragment when duplicate titles have disambiguated Markdown anchors.
        const href = (match.file === part.output ? '' : encodedPath(relativeFrom(part, match.file))) + '#' + encodeURIComponent(match.slug)
        return href
      }
      issues.push({ path: part.source.path, kind: 'anchor', detail: raw })
    }
    const file = relativeFrom(part, target)
    return (wiki ? file : encodedPath(file)) + (at >= 0 ? '#' + fragment : '')
  }

  for (const part of parts) {
    const { source } = part
    const selected = outputs.get(part.output) ?? { chunks: [], sources: [] }
    outputs.set(part.output, selected)
    selected.sources.push(source.path)
    if (source.metadata.length) {
      if (!selected.chunks.length && (mode === 'merge' || part.start === source.metadata.length)) {
        selected.chunks.push(source.metadata.join('\n') + '\n')
      } else if (mode === 'merge') {
        issues.push({ path: source.path, kind: 'metadata', detail: 'Additional front matter preserved as a YAML block.' })
        const metadata = source.metadata.slice(1, -1).join('\n')
        const fence = '\x60'.repeat(Math.max(3, ...Array.from(metadata.matchAll(/\x60+/g), item => item[0].length + 1)))
        selected.chunks.push(fence + 'yaml\n' + metadata + '\n' + fence)
      }
    }
    const needed = new Set<string>()
    const number = docs.indexOf(source) + 1
    const footnoteIds = (value: string) => value.replace(/(?<!\\)\[\^([^\]\s]+)\]/g, (raw, key: string) => {
      const id = normalizeLabel(key)
      if (!source.notes.has(id)) {
        if (!needed.has(id)) issues.push({ path: source.path, kind: 'footnote', detail: 'Missing definition ' + raw })
        needed.add(id)
        return raw
      }
      needed.add(id)
      return mode === 'merge' ? '[^' + number + '-' + id + ']' : raw
    })
    const updateLinks = (value: string) => value.replace(linkPattern, (_, prefix: string, href: string) => {
      const bracketed = href.startsWith('<') && href.endsWith('>')
      const inner = bracketed ? href.slice(1, -1) : href
      const next = relocate(part, inner)
      if (next !== inner) changes++
      return prefix + (bracketed ? '<' + next + '>' : next)
    }).replace(wikiPattern, (_, prefix: string, href: string, alias: string | undefined, suffix: string) => {
      const next = relocate(part, href, true)
      if (next === href) return prefix + href + (alias ?? '') + suffix
      changes++
      if (href.includes('#') && next.includes('#') && prefix === '[[' && !issues.some(issue => issue.path === source.path && issue.detail === href))
        return '[' + (alias?.slice(1) || href) + '](' + next + ')'
      return prefix + next + (alias ?? '') + suffix
    })
    const transform = (raw: string) => {
      const reference = /^( {0,3}\[[^\]]+\]:\s+)(<[^<>]+>|\S+)(.*)$/.exec(raw)
      if (reference && !notePattern.test(raw)) {
        const [, prefix, href, suffix] = reference
        const angled = href!.startsWith('<') && href!.endsWith('>')
        const inner = angled ? href!.slice(1, -1) : href!
        const next = relocate(part, inner)
        if (next !== inner) changes++
        const label = /^\s*\[([^\]]+)\]/.exec(prefix!)?.[1]
        const name = label ? normalizeLabel(label) : ''
        const namespaced = mode === 'merge' && source.references.has(name)
          ? prefix!.replace('[' + label + ']', '[' + number + '-' + name + ']') : prefix
        return namespaced + (angled ? '<' + next + '>' : next) + suffix
      }
      return prose(raw, value => {
        for (const item of value.matchAll(/<[a-z][^<>]*\s(?:src|href)\s*=\s*["']([^"']+)["']/gi)) {
          if (!/^(?:[a-z][a-z\d+.+-]*:|\/\/)/i.test(item[1]!))
            issues.push({ path: source.path, kind: 'link', detail: item[1]! })
        }
        const refs = mode === 'merge' ? value.replace(/(?<![\\[\]])(!?\[([^\[\]\n]+)\])(?:\[([^\]\n]*)\])?(?![\[(\]])/g,
          (matched, label: string, plain: string, ref?: string) => {
            const key = normalizeLabel(ref || plain)
            return source.references.has(key) ? label + '[' + number + '-' + key + ']' : matched
          }) : value
        return updateLinks(footnoteIds(refs))
      })
    }
    const noteLines = new Set([...source.notes.values()].flatMap(note => note.lines.map((_, offset) => note.index + offset)))
    const referenceLines = new Set([...source.references.values()].map(ref => ref.index))
    const result = source.lines.slice(part.start, part.end).map((raw, index) => {
      const line = part.start + index
      if (mode === 'split' && (noteLines.has(line) || referenceLines.has(line))) return ''
      if (!noteLines.has(line) && source.protectedLines.has(line)) return raw
      return transform(raw)
    })
    if (mode === 'split') {
      // Each chapter carries the definitions it needs, including nested notes.
      const attached: string[] = []
      for (const id of needed) {
        const note = source.notes.get(id)
        if (note) attached.push(note.lines.map(transform).join('\n'))
      }
      attached.push(...[...source.references.values()].map(ref => transform(ref.line)))
      if (attached.length) result.push('', ...attached)
    }
    selected.chunks.push(result.join('\n').replace(/^\n+|\n+$/g, ''))
  }
  return {
    outputs: [...outputs].map(([output, content]) => ({ path: output, sources: content.sources, text: content.chunks.filter(Boolean).join('\n\n') + '\n' })),
    issues: [...new Map(issues.map(issue => [JSON.stringify(issue), issue])).values()],
    linkChanges: changes,
  }
}
