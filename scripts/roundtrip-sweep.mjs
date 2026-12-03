#!/usr/bin/env node

import { spawnSync } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'

const root = join(dirname(fileURLToPath(import.meta.url)), '..')
const seeds = Number(process.argv[2] ?? 200)
if (!Number.isInteger(seeds) || seeds < 1) {
  console.error(
    `usage: node scripts/roundtrip-sweep.mjs <seeds> (got ${process.argv[2] ?? 'nothing'})`,
  )
  process.exit(2)
}
console.log(`round-trip sweep: ${seeds} seeds`)
const result = spawnSync('npx', ['vitest', 'run', 'apps/docs/tests/roundtrip-fuzz.test.ts'], {
  cwd: root,
  stdio: 'inherit',
  env: { ...process.env, FUZZ_SEEDS: String(seeds) },
})
process.exit(result.status ?? 1)
