#!/usr/bin/env node

import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { spawnSync } from 'node:child_process'

const HAN = /[\u3400-\u9fff]/

const git = spawnSync('git', ['ls-files'], { encoding: 'utf8' })
if (git.status !== 0) {
  const err = git.stderr || ''
  if (/not a git repository/i.test(err)) {

    console.log('check-english-comments: skipped (not a git repository)')
    process.exit(0)
  }
  console.error(err)
  process.exit(git.status ?? 1)
}
const root = spawnSync('git', ['rev-parse', '--show-toplevel'], { encoding: 'utf8' }).stdout.trim()

const violations = []
for (const file of git.stdout.trim().split('\n')) {
  const isCode = /\.(ts|tsx|mjs|cjs|js|rs)$/.test(file)
  const isHashCode = /\.(py|sh)$/.test(file)
  const isDoc =
    /\.(md|html?)$/.test(file) && !file.includes('/ai/prompts/') && !file.includes('/i18n/')
  if (!isCode && !isHashCode && !isDoc) continue
  const lines = readFileSync(join(root, file), 'utf8').split('\n')
  lines.forEach((line, index) => {
    const text = isDoc
      ? line
      : isHashCode
        ? line.match(/(?:^|[^'"])#(.*)$/)?.[1]
        : (line.match(/(?:^|[^:'"])\/\/(.*)$/) ??
            line.match(/^\s*\*(.*)$/) ??
            line.match(/\/\*(.*)$/))?.[1]
    if (text !== undefined && HAN.test(text) && !line.includes('lang-switcher')) {
      violations.push(`  ${file}:${index + 1}: ${line.trim()}`)
    }
  })
}

if (violations.length > 0) {
  console.error(
    `Chinese text found in code comments or docs:\n${violations.join('\n')}\n` +
      'Comments and documentation must be English-only. Move CJK text into ' +
      'string literals or rewrite the comment in English.',
  )
  process.exit(1)
}
console.log('check-english-comments: OK')
