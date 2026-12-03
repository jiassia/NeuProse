#!/usr/bin/env node
const { runCli } = require('../dist/neuprose.cjs')

const exit = (code) => process.stdout.write('', () => process.exit(code))
runCli(process.argv.slice(2)).then(exit, (error) => {
  process.stderr.write(
    `neuprose: ${error instanceof Error ? (error.stack ?? error.message) : String(error)}\n`,
  )
  exit(3)
})
