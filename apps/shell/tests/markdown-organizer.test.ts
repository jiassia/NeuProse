import { mkdirSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, expect, it } from 'vitest'
import { createHomeMarkdownOrganizer } from '../src/main/home-markdown-organizer'
import { organizeMarkdown } from '../src/main/markdown-organizer'

const cleanup: string[] = []
afterEach(() => { while (cleanup.length) rmSync(cleanup.pop()!, { recursive: true, force: true }) })

it('rebases links and isolates duplicate heading anchors, footnotes, and reference definitions when merging', () => {
  const { outputs, issues } = organizeMarkdown([
    { path: 'a/alpha.md', text: [
      '# Shared', '[same](#shared) [other](../b/beta.md#shared) ![a](figure.png) [source][report] [^n]',
      '[report]: ref.md', '[^n]: Alpha', '\x60\x60\x60md', '[literal](figure.png) [^n]', '\x60\x60\x60',
    ].join('\n') },
    { path: 'b/beta.md', text: '# Shared\n[local](#shared) ![b](figure.png) [report] [^n]\n[report]: ref.md\n[^n]: Beta' },
  ], { mode: 'merge', directory: 'drafts', name: 'result.md', level: 2 })
  expect(outputs[0]?.path).toBe('drafts/result.md')
  expect(outputs[0]?.text).toContain('[same](#shared) [other](#shared-1) ![a](../a/figure.png) [source][1-report] [^1-n]')
  expect(outputs[0]?.text).toContain('[local](#shared-1) ![b](../b/figure.png) [report][2-report] [^2-n]')
  expect(outputs[0]?.text).toContain('[1-report]: ../a/ref.md')
  expect(outputs[0]?.text).toContain('[2-report]: ../b/ref.md')
  expect(outputs[0]?.text).toContain('[^1-n]: Alpha')
  expect(outputs[0]?.text).toContain('[^2-n]: Beta')
  expect(outputs[0]?.text).toContain('[literal](figure.png) [^n]')
  expect(issues.some(issue => issue.kind === 'reference')).toBe(true)
})

it('creates chapters with cross-links and footnotes, ignores fenced headings, and flags unresolved anchors', () => {
  const { outputs, issues } = organizeMarkdown([{ path: 'draft.md',
    text: '# Title\n\n## First\n\n[Second](#second) [^one] [^unknown]\n\n~~~md\n## Not a chapter\n~~~\n\n' +
      '## Second\n\n[[#First|First chapter]] [missing](#old-title)\n\n[^one]: Source note\n    continued note\n',
  }], { mode: 'split', directory: 'chapters', name: '', level: 2 })
  expect(outputs.map(output => output.path)).toEqual(['chapters/00-preface.md', 'chapters/01-first.md', 'chapters/02-second.md'])
  expect(outputs[1]?.text).toContain('[Second](02-second.md#second)')
  expect(outputs[1]?.text).toContain('[^one]: Source note\n    continued note')
  expect(outputs[1]?.text).toContain('## Not a chapter')
  expect(outputs[2]?.text).toContain('[First chapter](01-first.md#first)')
  expect(outputs[2]?.text).toContain('[missing](../draft.md#old-title)')
  expect(issues.map(issue => issue.kind)).toEqual(['footnote', 'anchor'])
})

it('checks changed sources on save, refuses collisions, and undoes only its generated files', async () => {
  const root = mkdtempSync(join(realpathSync(tmpdir()), 'neuprose-organizer-'))
  cleanup.push(root)
  mkdirSync(join(root, 'chapters'))
  const original = join(root, 'draft.md')
  writeFileSync(original, '## First\n\nOriginal\n\n## Second\n\nText')
  const action = createHomeMarkdownOrganizer(path => path === root)
  const input = { root, files: ['draft.md'], mode: 'split' as const, directory: 'chapters', name: '', level: 2 }
  const cancel = () => false
  const first = await action({ stage: 'preview', input }, cancel)
  if (first.status !== 'preview') throw new Error('Expected a preview.')
  writeFileSync(original, '## First\n\nRevised\n\n## Second\n\nText')
  const stale = await action({ stage: 'save', input, token: first.preview.token }, cancel)
  expect(stale.status).toBe('preview')
  expect(readdirSync(join(root, 'chapters'))).toEqual([])
  if (stale.status !== 'preview') throw new Error('Expected a fresh preview.')
  const collision = join(root, 'chapters/02-second.md')
  writeFileSync(collision, 'pre-existing')
  const unavailable = await action({ stage: 'save', input, token: stale.preview.token }, cancel)
  expect(unavailable).toMatchObject({ status: 'preview', preview: { canSave: false } })
  expect(readFileSync(collision, 'utf8')).toBe('pre-existing')
  rmSync(collision)
  const created = await action({ stage: 'save', input, token: stale.preview.token }, cancel)
  expect(created.status).toBe('saved')
  if (created.status !== 'saved') throw new Error('Expected a completed save.')
  const firstOutput = join(root, created.paths[0]!)
  const output = readFileSync(firstOutput, 'utf8')
  writeFileSync(firstOutput, output + '\nNew local writing.')
  await expect(action({ stage: 'undo', token: created.token }, cancel)).rejects.toThrow('changed or was removed')
  writeFileSync(firstOutput, output)
  await expect(action({ stage: 'undo', token: created.token }, cancel)).resolves.toEqual({ status: 'undone' })
  expect(readdirSync(join(root, 'chapters'))).toEqual([])
  expect(readFileSync(original, 'utf8')).toContain('Revised')
})
