'use strict'

const { existsSync, statSync } = require('node:fs')
const { join, delimiter, win32 } = require('node:path')
const { spawnSync } = require('node:child_process')

const COMMANDS = Object.freeze({
  doctor: ['cli', 'doctor', '--json'],
  prepare: ['cli', 'prepare'],
  next: ['cli', 'run', 'next'],
  status: ['cli', 'run', 'status'],
  dispatch: ['cli', 'run', 'dispatch'],
  record: ['cli', 'run', 'record'],
  reset: ['cli', 'run', 'reset'],
  hints: ['cli', 'run', 'hints'],
  finalize: ['cli', 'run', 'finalize'],
  'worker-prompt': ['script', 'build_page_worker_prompt.py'],
  'prepare-qa-pptx': ['script', 'postprocess_manifest_arrows.py'],
  'page-qa': ['script', 'run_image2ppt_qa.py'],
  'final-qa': ['script', 'run_final_image2ppt_qa.py'],
  page: ['cli', 'page'],
  image: ['cli', 'image'],
  formula: ['cli', 'formula'],
})

function runtimePaths(root = __dirname) {
  return {
    root,
    python: join(root, 'python', 'python.exe'),
    skillRoot: join(root, 'upstream'),
    cli: join(root, 'upstream', 'cli', 'image2ppt', 'cli.py'),
    scripts: join(root, 'upstream', 'scripts'),
  }
}

function buildCommand(operation, args = [], root = __dirname) {
  const spec = COMMANDS[operation]
  if (!spec) throw new Error(`Unsupported Image2PPT operation: ${operation}`)
  if (!Array.isArray(args) || args.some((arg) => typeof arg !== 'string')) {
    throw new TypeError('Image2PPT arguments must be an array of strings')
  }
  const paths = runtimePaths(root)
  const entry = spec[0] === 'cli' ? paths.cli : join(paths.scripts, spec[1])
  return { file: paths.python, args: [entry, ...(spec[0] === 'cli' ? spec.slice(1) : []), ...args] }
}

function makeEnvironment(baseEnv = process.env, root = __dirname) {
  const env = { ...baseEnv }
  const pathKeys = Object.keys(env).filter((key) => key.toLowerCase() === 'path')
  if (process.platform === 'win32') {
    const systemRootKey = Object.keys(env).find((key) => key.toLowerCase() === 'systemroot')
    const systemRoot = (systemRootKey && env[systemRootKey]) || process.env.SystemRoot || 'C:\\Windows'
    const powershellDir = join(systemRoot, 'System32', 'WindowsPowerShell', 'v1.0')

    const inheritedPaths = [...new Set(pathKeys.map((key) => env[key]).filter(Boolean))]
    for (const key of pathKeys) delete env[key]
    const normalizePath = (entry) => win32.normalize(entry).replace(/[\\/]+$/, '').toLowerCase()
    const normalizedPowerShell = normalizePath(powershellDir)
    const hasPowerShell = inheritedPaths.some((value) => value.split(delimiter)
      .some((entry) => normalizePath(entry) === normalizedPowerShell))
    if (!hasPowerShell) {
      try {
        if (statSync(powershellDir, { throwIfNoEntry: false })?.isDirectory()) inheritedPaths.push(powershellDir)
      } catch {

      }
    }
    env.PATH = [join(root, 'python'), ...inheritedPaths].join(delimiter)
  } else {
    const pathKey = pathKeys[0] || 'PATH'
    env[pathKey] = [join(root, 'python'), env[pathKey] || ''].filter(Boolean).join(delimiter)
  }
  env.PYTHONUTF8 = '1'
  env.PYTHONIOENCODING = 'utf-8'
  env.PYTHONDONTWRITEBYTECODE = '1'
  return env
}

function main(argv = process.argv.slice(2)) {
  const [operation, ...args] = argv
  if (!operation || operation === '--help' || operation === '-h') {
    process.stdout.write(`Image2PPT operations: ${Object.keys(COMMANDS).join(', ')}\n`)
    return operation ? 0 : 2
  }
  try {
    const command = buildCommand(operation, args)
    if (!existsSync(command.file) || !existsSync(command.args[0])) {
      throw new Error('Bundled Image2PPT runtime is incomplete; see README.md')
    }
    const child = spawnSync(command.file, command.args, {
      env: makeEnvironment(),
      stdio: 'inherit',
      windowsHide: true,
    })
    if (child.error) throw child.error
    return child.status === null ? 1 : child.status
  } catch (error) {
    process.stderr.write(`${error.message}\n`)
    return 2
  }
}

module.exports = { COMMANDS, runtimePaths, buildCommand, makeEnvironment, main }
if (require.main === module) process.exitCode = main()
