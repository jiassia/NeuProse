import { build } from 'esbuild'
import { readFile } from 'node:fs/promises'
import { dirname, join, relative, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const here = dirname(fileURLToPath(import.meta.url))
const { version } = JSON.parse(await readFile(join(here, 'package.json'), 'utf8'))

export const CLI_VERSION_ENV = 'NEUPROSE_APP_VERSION'
export const CLI_BUNDLE = join(here, 'dist/neuprose.cjs')
export const CLI_VERSION_BANNER_PREFIX = 'const __cliAppVersion = '

export function resolveCliVersion(env, packageVersion) {
  const injected = typeof env[CLI_VERSION_ENV] === 'string' ? env[CLI_VERSION_ENV].trim() : ''
  return injected || packageVersion
}

export function cliVersionBanner(cliVersion) {
  return `${CLI_VERSION_BANNER_PREFIX}${JSON.stringify(cliVersion)};`
}

export function readBundledCliVersion(bundleText) {
  const line = bundleText.split('\n').find((row) => row.startsWith(CLI_VERSION_BANNER_PREFIX))
  if (!line) return null
  try {
    const value = JSON.parse(line.slice(CLI_VERSION_BANNER_PREFIX.length).replace(/;\s*$/, ''))
    return typeof value === 'string' ? value : null
  } catch {
    return null
  }
}

const rawText = {
  name: 'raw-text',
  setup(b) {
    b.onResolve({ filter: /\?raw$/ }, (args) => ({
      path: relative(here, resolve(args.resolveDir, args.path.replace(/\?raw$/, ''))),
      namespace: 'raw-text',
    }))
    b.onLoad({ filter: /.*/, namespace: 'raw-text' }, async (args) => ({
      contents: await readFile(resolve(here, args.path), 'utf8'),
      loader: 'text',
    }))
  },
}

export function findElectronRequires(bundleText) {
  const modules = []
  let current = '(unknown module)'
  for (const line of bundleText.split('\n')) {
    const header = /^\s*\/\/ ((?:\.\.\/|src\/|node_modules\/)\S+)$/.exec(line)
    if (header) current = header[1]
    else if (/\brequire\((["'])electron\1\)/.test(line) && !modules.includes(current)) {
      modules.push(current)
    }
  }
  return modules
}

async function bundle() {
  const cliVersion = resolveCliVersion(process.env, version)
  await build({
    entryPoints: [join(here, 'src/cli.ts')],
    outfile: CLI_BUNDLE,
    bundle: true,
    platform: 'node',
    target: 'node22',
    format: 'cjs',
    logLevel: 'info',

    define: {
      'import.meta.url': '__cliImportMetaUrl',
      __NEUPROSE_VERSION__: JSON.stringify(cliVersion),
    },
    banner: {
      js: [
        "const __cliImportMetaUrl = require('node:url').pathToFileURL(__filename).href;",
        cliVersionBanner(cliVersion),
      ].join('\n'),
    },
    jsx: 'automatic',

    external: ['electron', 'jsdom', 'mermaid', '@rhwp/core'],
    loader: {
      '.css': 'empty',
      '.ttf': 'empty',
      '.woff': 'empty',
      '.woff2': 'empty',
      '.svg': 'empty',
      '.png': 'empty',
    },
    plugins: [rawText],
  })
  const offenders = findElectronRequires(await readFile(CLI_BUNDLE, 'utf8'))
  if (offenders.length > 0) {
    throw new Error(
      `CLI bundle requires "electron" (unavailable under ELECTRON_RUN_AS_NODE) via:\n` +
        offenders.map((module) => `  ${module}`).join('\n') +
        '\nImport from an electron-free subpath instead of the package barrel.',
    )
  }
}

if (process.argv[1] && pathToFileURL(process.argv[1]).href === import.meta.url) await bundle()
