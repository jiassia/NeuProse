const { Buffer } = require('node:buffer')
const { execFileSync } = require('node:child_process')
const { createHash } = require('node:crypto')
const { closeSync, copyFileSync, createReadStream, existsSync, lstatSync, mkdirSync, openSync, readFileSync, readdirSync, readSync, rmSync, statSync } = require('node:fs')
const { basename, dirname, isAbsolute, join } = require('node:path')
const { getPath7za } = require('app-builder-lib/out/toolsets/7zip')
const installerToolDir = join(__dirname, '../../node_modules/.neuprose-installer')

async function prepareWindowsInstallerDecoder() {
  if (process.platform !== 'win32') throw new Error('Build the Windows installer on a Windows host.')
  const binary = await getPath7za()
  mkdirSync(installerToolDir, { recursive: true })
  copyFileSync(binary, join(installerToolDir, '7za.exe'))
  for (const name of ['LICENSE.txt', 'COPYING']) {
    copyFileSync(join(dirname(binary), '..', name), join(installerToolDir, name))
  }
  copyFileSync(join(__dirname, 'build/installer-7zip-source.txt'), join(installerToolDir, 'SOURCE.txt'))
}

const { productVersionOutput, readProductVersion } = require('../../tools/product-version.mjs')
const { desktopReleaseConfig } = require('./build/product-release-config.cjs')
const { auditPackagedPayload, excludeDevelopmentPayload } = require('./build/packaged-payload.cjs')
const researchDemo = require('./build/research-demo.json')
const desktopRelease = desktopReleaseConfig(readProductVersion().version, process.env)
const releaseTitle = productVersionOutput(['--release-title'])

function normalizeHttpsBaseUrl(name, value) {
  if (!value || !value.trim()) return null
  try {
    const url = new URL(value.trim())
    if (url.protocol !== 'https:' || url.username || url.password || url.search || url.hash) {
      throw new Error('invalid')
    }
    return `${url.origin}${url.pathname.replace(/\/+$/, '')}`
  } catch {
    throw new Error(`${name} must be an HTTPS base URL without credentials, query, or fragment`)
  }
}

const fontCdnUrl = normalizeHttpsBaseUrl(
  'NEUPROSE_FONT_CDN_URL',
  process.env.NEUPROSE_FONT_CDN_URL,
)

const includeMacX64 = process.env.NEUPROSE_MAC_X64 === '1'
const macArch = process.env.NEUPROSE_MAC_ARCH
if (macArch && macArch !== 'arm64' && macArch !== 'x64') {
  throw new Error('NEUPROSE_MAC_ARCH must be arm64 or x64')
}
const macArchitectures = macArch ? [macArch] : includeMacX64 ? ['arm64', 'x64'] : ['arm64']

const winArm64 = process.env.NEUPROSE_WIN_ARM64 === '1'
const windowsElectronZip = process.env.NEUPROSE_WIN_ELECTRON_ZIP
const electronVersion = require('electron/package.json').version

if (winArm64 && !process.env.ELECTRON_BUILDER_7Z_FILTER) {
  process.env.ELECTRON_BUILDER_7Z_FILTER = 'BCJ'
}
const winArch = winArm64 ? 'arm64' : 'x64'
const winSidecarTarget = winArm64 ? 'aarch64-pc-windows-msvc' : 'x86_64-pc-windows-gnu'

const winSidecarCandidates = [
  `../sheets/native/xlsx-engine/target/${winSidecarTarget}/release/xlsx-sidecar.exe`,
  ...(process.platform === 'win32' && (process.arch === 'arm64') === winArm64
    ? ['../sheets/native/xlsx-engine/target/release/xlsx-sidecar.exe']
    : []),
]
const WIN_SIDECAR =
  winSidecarCandidates.find((rel) => existsSync(join(__dirname, rel))) ?? winSidecarCandidates[0]

const linuxArm64 = process.env.NEUPROSE_LINUX_ARM64 === '1'
const linuxSidecarTarget = linuxArm64 ? 'aarch64-unknown-linux-gnu' : 'x86_64-unknown-linux-gnu'

const linuxSidecarCandidates = [
  `../sheets/native/xlsx-engine/target/${linuxSidecarTarget}/release/xlsx-sidecar`,
  ...(process.platform === 'linux' && (process.arch === 'arm64') === linuxArm64
    ? ['../sheets/native/xlsx-engine/target/release/xlsx-sidecar']
    : []),
]
const LINUX_SIDECAR =
  linuxSidecarCandidates.find((rel) => existsSync(join(__dirname, rel))) ??
  linuxSidecarCandidates[0]

function assertExtraResourceSources() {
  for (const rel of [
    '../../node_modules/electron/dist/LICENSES.chromium.html',
    '../../node_modules/@embedpdf/pdfium/dist/pdfium.wasm',
    '../pdf/node_modules/harfbuzzjs/hb-subset.wasm',
    '../../node_modules/@rhwp/core/rhwp_bg.wasm',
  ]) {
    if (!existsSync(join(__dirname, rel))) {
      throw new Error(
        `electron-builder extraResources source missing: ${rel} (npm hoisting changed?)`,
      )
    }
  }
}

function assertLinuxSidecarArch(sidecarPath, wantArm64) {
  const fd = openSync(sidecarPath, 'r')
  try {
    const header = Buffer.alloc(20)
    if (
      readSync(fd, header, 0, 20, 0) < 20 ||
      header.subarray(0, 4).toString('latin1') !== '\x7fELF'
    ) {
      throw new Error(`not an ELF binary: ${sidecarPath}`)
    }
    const machine = header.readUInt16LE(18)
    const got = machine === 0xb7 ? 'aarch64' : machine === 0x3e ? 'x86_64' : `e_machine=${machine}`
    const want = wantArm64 ? 'aarch64' : 'x86_64'
    if (got !== want) {
      throw new Error(
        `linux sidecar is ${got} but this package ships ${want}: ${sidecarPath} — ` +
          (wantArm64
            ? 'cross-build it (cargo zigbuild --target aarch64-unknown-linux-gnu) or build natively on an arm64 host'
            : 'rebuild it for x64'),
      )
    }
  } finally {
    closeSync(fd)
  }
}

const VISION_OCR_HELPER = '../../packages/pdf2docx/ocr-helper/vision-ocr'

function compileVisionOcr({ universalOnly } = { universalOnly: false }) {
  const src = join(__dirname, `${VISION_OCR_HELPER}.swift`)
  const out = join(__dirname, VISION_OCR_HELPER)
  try {
    try {
      const slices = ['arm64', 'x86_64'].map((arch) => {
        const slice = `${out}.${arch}`
        execFileSync('swiftc', ['-O', src, '-target', `${arch}-apple-macos12`, '-o', slice], {
          stdio: 'inherit',
        })
        return slice
      })
      execFileSync('lipo', ['-create', ...slices, '-output', out], { stdio: 'inherit' })
      for (const slice of slices) rmSync(slice, { force: true })
    } catch (err) {
      if (universalOnly) throw err

      execFileSync('swiftc', ['-O', src, '-o', out], { stdio: 'inherit' })
    }
  } catch (err) {
    throw new Error(`vision-ocr helper compile failed: ${err}`, { cause: err })
  }
}

const WIN_OCR_HELPER = '../../packages/pdf2docx/ocr-helper/win-ocr.exe'
const WIN_LATEX_SANDBOX = '../latex/native/win-sandbox/out/NeuProseLatexSandbox.exe'

function ensurePlatformHelpers() {
  if (process.platform === 'darwin' && !existsSync(join(__dirname, VISION_OCR_HELPER))) {
    compileVisionOcr()
  }
  if (process.platform === 'win32' && !existsSync(join(__dirname, WIN_OCR_HELPER))) {
    try {
      execFileSync(
        process.execPath,
        [join(__dirname, '../../packages/pdf2docx/ocr-helper/build-win.mjs')],
        { stdio: 'inherit' },
      )
    } catch (err) {
      throw new Error(`win-ocr helper compile failed: ${err}`, { cause: err })
    }
  }
}

function ensureWindowsLatexSandbox() {
  if (winArm64) return
  const helper = join(__dirname, WIN_LATEX_SANDBOX)
  const sourceRoot = join(__dirname, '../latex/native/win-sandbox')
  const buildScript = join(sourceRoot, 'build.ps1')
  const stale =
    !existsSync(helper) ||
    [buildScript, join(sourceRoot, 'Program.cs')].some(
      (source) => statSync(source).mtimeMs > statSync(helper).mtimeMs,
    )
  if (process.platform === 'win32' && stale) {
    execFileSync(
      'powershell.exe',
      [
        '-NoProfile',
        '-NonInteractive',
        '-ExecutionPolicy',
        'Bypass',
        '-File',
        buildScript,
      ],
      { stdio: 'inherit' },
    )
  }
  if (!existsSync(helper) || (process.platform !== 'win32' && stale)) {
    throw new Error('The Windows x64 LaTeX sandbox helper must be built before packaging.')
  }
}

function assertUniversalVisionOcr() {
  const helper = join(__dirname, VISION_OCR_HELPER)
  const wanted = ['x86_64', 'arm64']
  const archsOf = () =>
    existsSync(helper)
      ? execFileSync('lipo', ['-archs', helper], { encoding: 'utf8' }).trim().split(/\s+/)
      : []
  if (!wanted.every((w) => archsOf().includes(w))) {
    rmSync(helper, { force: true })
    compileVisionOcr({ universalOnly: true })
  }
  const archs = archsOf()
  for (const want of wanted) {
    if (!archs.includes(want)) {
      throw new Error(
        `vision-ocr helper is [${archs.join(', ')}] but both mac arch packages ship it`,
      )
    }
  }
}

function assertUniversalSidecar() {
  const sidecar = join(__dirname, '../sheets/native/xlsx-engine/target/release/xlsx-sidecar')
  if (!existsSync(sidecar)) {
    throw new Error(
      `mac extraResources source missing: ${sidecar} (run "npm run native:build:universal -w @neuprose/sheets" first)`,
    )
  }
  const archs = execFileSync('lipo', ['-archs', sidecar], { encoding: 'utf8' }).trim().split(/\s+/)
  for (const want of ['x86_64', 'arm64']) {
    if (!archs.includes(want)) {
      throw new Error(
        `xlsx-sidecar is [${archs.join(', ')}] but both mac arch packages ship it — ` +
          'run "npm run native:build:universal -w @neuprose/sheets" before packaging mac',
      )
    }
  }
}

function assertModuleTreesPresent() {
  for (const rel of [
    ...MODULES.flatMap((module) => [
      `../${module}/out/renderer/index.html`,
      `../${module}/out/preload/index.js`,
    ]),
    '../../packages/cli/dist/neuprose.cjs',
    '../../packages/cli/dist/node_modules/jsdom',
  ]) {
    if (!existsSync(join(__dirname, rel))) {
      throw new Error(
        `electron-builder extraResources source missing: ${rel} (run npm run build:all first)`,
      )
    }
  }
}

const CLI_BUNDLE_REL = '../../packages/cli/dist/neuprose.cjs'
const CLI_BUILD_REL = '../../packages/cli/build.mjs'
const CLI_VERSION_ENV = 'NEUPROSE_APP_VERSION'
const CLI_VERSION_BANNER = /^const __cliAppVersion = ("(?:[^"\\]|\\.)*");$/m

function bundledCliVersion(bundlePath) {
  const baked = CLI_VERSION_BANNER.exec(readFileSync(bundlePath, 'utf-8'))
  if (!baked) return null
  try {
    return JSON.parse(baked[1])
  } catch {
    return null
  }
}

function ensureCliBundleCarriesAppVersion() {
  const bundlePath = join(__dirname, CLI_BUNDLE_REL)
  const appVersion = desktopRelease.version
  if (bundledCliVersion(bundlePath) === appVersion) return
  execFileSync(process.execPath, [join(__dirname, CLI_BUILD_REL)], {
    stdio: 'inherit',
    env: { ...process.env, [CLI_VERSION_ENV]: appVersion },
  })
  const baked = bundledCliVersion(bundlePath)
  if (baked !== appVersion) {
    throw new Error(
      `packaged neuprose CLI reports ${baked ?? 'no version'} but the app ships ${appVersion} ` +
        `(rebuild it with ${CLI_VERSION_ENV}=${appVersion})`,
    )
  }
}

const NOTICE_PATH = join(__dirname, 'build/THIRD-PARTY-NOTICES.txt')
const PDFIUM_NOTICE_TERMS = ['@embedpdf/pdfium', 'Copyright 2014 PDFium Authors', 'Apache License']

function hasValidThirdPartyNotice() {
  if (!existsSync(NOTICE_PATH)) return false
  try {
    const text = readFileSync(NOTICE_PATH, 'utf8')
    return PDFIUM_NOTICE_TERMS.every((term) => text.includes(term))
  } catch {
    return false
  }
}

function ensureThirdPartyNotices() {
  if (!hasValidThirdPartyNotice()) {
    execFileSync(process.execPath, [join(__dirname, '../../tools/gen-third-party-notices.mjs')], {
      stdio: 'inherit',
    })
  }
  if (!hasValidThirdPartyNotice()) {
    throw new Error('third-party notice missing PDFium redistribution terms')
  }
}

/** @type {import('electron-builder').Configuration} */

const WIN_OPEN_WITH_ONLY_EXTS = new Set(['txt', 'json', 'doc', 'dot'])
const FILE_ASSOCIATIONS = [
  {
    ext: 'docx',
    name: 'Word Document',
    description: 'Word Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  },
  {

    ext: 'doc',
    name: 'Word 97-2003 Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/msword',
  },
  {

    ext: 'dot',
    name: 'Word 97-2003 Template',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/msword',
  },
  {
    ext: 'xlsx',
    name: 'Excel Workbook',
    description: 'Excel Workbook',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  },
  {
    ext: 'xlsm',
    name: 'Excel Macro-Enabled Workbook',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
  },
  {
    ext: 'pptx',
    name: 'PowerPoint Presentation',
    description: 'PowerPoint Presentation',
    role: 'Editor',
    icon: 'pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  },
  {
    ext: 'xls',
    name: 'Excel 97-2003 Workbook',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.ms-excel',
  },
  {
    ext: 'csv',
    name: 'CSV Document',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'text/csv',
  },
  {

    ext: 'tsv',
    name: 'TSV Document',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'text/tab-separated-values',
  },
  {

    ext: 'ods',
    name: 'OpenDocument Spreadsheet',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.oasis.opendocument.spreadsheet',
  },
  {
    ext: 'ots',
    name: 'OpenDocument Spreadsheet Template',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.oasis.opendocument.spreadsheet-template',
  },
  {

    ext: 'odt',
    name: 'OpenDocument Text',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/vnd.oasis.opendocument.text',
  },
  {
    ext: 'ott',
    name: 'OpenDocument Text Template',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/vnd.oasis.opendocument.text-template',
  },
  {

    ext: 'hwpx',
    name: 'Hancom HWPX Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/hwp+zip',
  },
  {

    ext: 'hwp',
    name: 'Hancom HWP Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/x-hwp',
  },
  {

    ext: 'odp',
    name: 'OpenDocument Presentation',
    role: 'Editor',
    icon: 'pptx',
    mimeType: 'application/vnd.oasis.opendocument.presentation',
  },
  {
    ext: 'otp',
    name: 'OpenDocument Presentation Template',
    role: 'Editor',
    icon: 'pptx',
    mimeType: 'application/vnd.oasis.opendocument.presentation-template',
  },
  {
    ext: 'pdf',
    name: 'PDF Document',
    role: 'Editor',
    icon: 'pdf',
    mimeType: 'application/pdf',
  },
  {
    ext: 'tex',
    name: 'LaTeX Document',
    role: 'Editor',
    icon: 'md',
    mimeType: 'application/x-tex',
  },
  {
    ext: 'md',
    name: 'Markdown Document',
    role: 'Editor',
    icon: 'md',
    mimeType: 'text/markdown',
  },
  {
    ext: 'markdown',
    name: 'Markdown Document',
    role: 'Editor',
    icon: 'md',
    mimeType: 'text/markdown',
  },
  {
    ext: 'txt',
    name: 'Text Document',
    description: 'Text Document',
    role: 'Editor',
    icon: 'txt',
    mimeType: 'text/plain',
  },
  {
    ext: 'json',
    name: 'JSON Document',
    description: 'JSON Document',
    role: 'Editor',
    icon: 'json',
    mimeType: 'application/json',
  },
]

/**
 * Files inside bundled node_modules that only serve development: source maps, type declarations,
 * build caches, changelogs and test/CI folders. The runtime never loads them, but each one costs an
 * NSIS extract + Defender scan on install and a delete on upgrade (~14k of the ~29k Agent runtime
 * files). LICENSE, README and docs folders stay: they are legal notices or read at runtime.
 */
const NODE_MODULES_DEV_ONLY = [
  '!**/*.map',
  '!**/*.d.ts',
  '!**/*.d.mts',
  '!**/*.d.cts',
  '!**/*.tsbuildinfo',
  '!**/*.flow',
  '!**/*.pdb',
  '!**/{CHANGELOG,HISTORY}{,.*}',
  '!**/{test,tests,__tests__,benchmark,benchmarks,.github}/**',
  '!**/*.{test,spec}.{js,cjs,mjs,ts,tsx,cts,mts}',
  '!**/json-schema-traverse/spec/**',
]

const MODULES = ['docs', 'sheets', 'slides', 'pdf', 'markdown', 'latex']
const excludeForeignPtyPrebuilds = process.platform === 'win32'
  ? [`!node-pty/prebuilds/win32-${winArm64 ? 'x64' : 'arm64'}/**`]
  : []

const sdkProfile = require('../../tools/runtime/product-profile.json')
// The document SDK profile disables Office skills and loads without the DSH web,
// inspector or voice profiles. Keep package entry points and license metadata.
const windowsSdkPayloadFilters = process.platform === 'win32' && !winArm64 &&
  sdkProfile.sdkProfile === 'sdk' && !sdkProfile.allowPlugins.includes('skill-office') ? [
  '!@deepseek-ai/libreoffice-kit-win32-x64/{bin,program}/**',
  '!@deepseek-ai/dsh-experimental-inspector/lib/devtools/**',
  '!@deepseek-ai/dsh-client-ui-sidebar-documentpreview/lib/{client.pdf,client.excel}.js',
  '!@deepseek-ai/dsh-web-frontend/dist/**',
  '!sherpa-onnx-win-x64/**/*.{dll,node,exe}',
  '!node-pty/third_party/**',
] : []

const CHROMIUM_LICENSE_RESOURCE = {
  from: '../../node_modules/electron/dist/LICENSES.chromium.html',
  to: 'LICENSES.chromium.html',
}
const HWP_WASM_RESOURCE = {
  from: '../../node_modules/@rhwp/core/rhwp_bg.wasm',
  to: 'wasm/rhwp_bg.wasm',
}

/**
 * Chromium UI locales for the supported interface languages; other locales fall back to en-US.
 */
const ELECTRON_LANGUAGES = ['en-US', 'zh-CN', 'zh-TW']
// Directory builds are portable distributions. Installer smoke fixtures stay out of them.
const includeDemo = !process.argv.includes('--dir')
const DEMO_RESOURCE = {
  from: `resources/${researchDemo.directory}`,
  to: researchDemo.directory,
  filter: Object.values(researchDemo.files),
}
const SOURCE_DEMO_DIRECTORY = join(__dirname, DEMO_RESOURCE.from)
const CLI_SKILL_RESOURCES = [
  { from: '../../skills/neuprose/SKILL.md', to: 'cli/skills/neuprose/SKILL.md' },
  { from: '../../packages/cli/skills/neuprose-ppt/SKILL.md', to: 'cli/skills/neuprose-ppt/SKILL.md' },
]

function assertResearchDemoResources(directory, reference) {
  const folder = lstatSync(directory, { throwIfNoEntry: false })
  if (!folder?.isDirectory() || folder.isSymbolicLink())
    throw new Error(`Research demo resource directory is missing or invalid: ${directory}`)
  const actual = readdirSync(directory).sort()
  const expected = [...DEMO_RESOURCE.filter].sort()
  if (actual.length !== expected.length || actual.some((name, index) => name !== expected[index]))
    throw new Error(`Research demo resources differ from the six expected files: ${directory}`)
  let total = 0
  for (const name of expected) {
    const path = join(directory, name)
    const info = lstatSync(path)
    if (!info.isFile() || info.isSymbolicLink() || info.size === 0)
      throw new Error(`Research demo resource is invalid: ${path}`)
    total += info.size
    if (reference && !readFileSync(path).equals(readFileSync(join(reference, name))))
      throw new Error(`Packaged research demo resource changed: ${path}`)
  }
  if (total > researchDemo.maxBytes) throw new Error('Research demo resources exceed 8 MB.')
}

const config = {
  appId: 'com.neuprose.app',
  productName: 'Neuprose',
  releaseInfo: { releaseName: releaseTitle },
  electronLanguages: ELECTRON_LANGUAGES,

  electronVersion,
  ...(windowsElectronZip ? { electronDist: windowsElectronZip } : {}),
  directories: {
    output: process.env.BUILD_DIR || 'release',
  },
  files: ['out/**', '!**/garbage/**', ...excludeDevelopmentPayload],
  // Node worker threads load their entry and its lazy parser chunks from disk.
  asarUnpack: ['out/main/extract-worker-*.js', 'out/main/chunks/**'],
  extraResources: [
    ...(includeDemo ? [DEMO_RESOURCE] : []),

    {
      from: '../../tools/runtime',
      to: 'agent-runtime',
      filter: [
        'node.exe',
        'node',
        'host.mjs',
        'carrier.mjs',
        'provider-compat.mjs',
        'deepseek-account.mjs',
        'product-profile.json',
        'owned-process-driver.ps1',
        'manifest.json',
        'package.json',
        'package-lock.json',
        'NOTICE',
        'LICENSE*',
        'skills/**/*',
        'release-lock/**/*',
        '!**/.cache/**',
        '!**/garbage/**',
        ...excludeDevelopmentPayload,
      ],
    },

    {
      from: '../../tools/runtime/node_modules',
      to: 'agent-runtime/node_modules',
      filter: [
        '**/*', '!**/.cache/**', '!**/garbage/**',
        ...NODE_MODULES_DEV_ONLY, ...excludeDevelopmentPayload,
        ...excludeForeignPtyPrebuilds, ...windowsSdkPayloadFilters,
      ],
    },
    {
      from: 'build/THIRD-PARTY-NOTICES.txt',
      to: 'THIRD-PARTY-NOTICES.txt',
    },
    // The shell's main bundle already contains the editor main processes.
    ...MODULES.map((module) => ({
      from: `../${module}/out`,
      to: `modules/${module}`,
      filter: ['renderer/**/*', 'preload/**/*', ...excludeDevelopmentPayload],
    })),

    {
      from: '../../node_modules/@embedpdf/pdfium/dist/pdfium.wasm',
      to: 'wasm/pdfium.wasm',
    },
    {
      from: '../pdf/node_modules/harfbuzzjs/hb-subset.wasm',
      to: 'wasm/hb-subset.wasm',
    },

    {
      from: '../../packages/pdf2docx/ocr-helper/vision-ocr',
      to: 'ocr/vision-ocr',
    },
    {
      from: '../../packages/pdf2docx/ocr-helper/win-ocr.exe',
      to: 'ocr/win-ocr.exe',
    },

    {
      from: '../../packages/cli/dist/neuprose.cjs',
      to: 'cli/neuprose.cjs',
    },
    {
      from: '../../packages/cli/bin/neuprose',
      to: 'cli/neuprose',
    },
    {
      from: '../../packages/cli/bin/neuprose.cmd',
      to: 'cli/neuprose.cmd',
    },

    {
      from: '../../packages/cli/package.json',
      to: 'cli/package.json',
    },
    ...CLI_SKILL_RESOURCES,

    {
      from: '../../packages/cli/dist/node_modules',
      to: 'cli/node_modules',
      filter: ['**/*', ...NODE_MODULES_DEV_ONLY, ...excludeDevelopmentPayload],
    },
  ],

  npmRebuild: false,
  mac: {
    fileAssociations: FILE_ASSOCIATIONS,

    target: [
      { target: 'dmg', arch: macArchitectures },
      { target: 'zip', arch: macArchitectures },
    ],
    artifactName: 'Neuprose-${version}-mac-${arch}.${ext}',
    category: 'public.app-category.productivity',
    hardenedRuntime: true,
    gatekeeperAssess: false,
    entitlements: 'build/entitlements.mac.plist',
    entitlementsInherit: 'build/entitlements.mac.plist',
    // The official Node binary is signed upstream and its packaged bytes are hash-pinned.
    signIgnore: ['/agent-runtime/node$'],

    extendInfo: {
      NSMicrophoneUsageDescription:
        'Neuprose records your narration when you record a slide show.',
    },
    notarize: true,
    extraResources: [
      CHROMIUM_LICENSE_RESOURCE,
      HWP_WASM_RESOURCE,
      {
        from: '../sheets/native/xlsx-engine/target/release/xlsx-sidecar',
        to: 'native/xlsx-sidecar',
      },
    ],
  },
  win: {
    target: [
      {
        target: 'nsis',
        arch: [winArch],
      },
    ],
    ...(winArm64 ? { publish: [{ provider: 'github', owner: 'jiassia', repo: 'NeuProse', vPrefixedTagName: true, releaseType: 'release', channel: 'latest-arm64' }] } : {}),
    fileAssociations: FILE_ASSOCIATIONS.filter((a) => !WIN_OPEN_WITH_ONLY_EXTS.has(a.ext)).map(
      (a) => ({ ...a, name: `Neuprose.${a.ext}`, description: a.description || a.name }),
    ),
    extraResources: [
      {
        from: installerToolDir,
        to: 'installer-licenses/7zip',
        filter: ['LICENSE.txt', 'COPYING', 'SOURCE.txt'],
      },
      {
        from: '../../tools/image2ppt-runtime',
        to: 'image2ppt-runtime',
        filter: [
          'index.cjs', 'README.md', 'requirements.lock.txt', 'sitecustomize.py',
          'upstream/**/*', 'python/**/*', '!**/*.pyc', ...excludeDevelopmentPayload,
        ],
      },
      {
        from: WIN_SIDECAR,
        to: 'native/xlsx-sidecar.exe',
      },
      ...(winArm64
        ? []
        : [{ from: WIN_LATEX_SANDBOX, to: 'latex/win-sandbox/NeuProseLatexSandbox.exe' }]),
      {
        from: 'build/shell-new',
        to: 'shell-new',
        filter: ['*.docx', '*.xlsx', '*.pptx'],
      },
    ],
  },

  linux: {
    fileAssociations: FILE_ASSOCIATIONS,

    target: [
      { target: 'AppImage', arch: [linuxArm64 ? 'arm64' : 'x64'] },
      { target: 'deb', arch: [linuxArm64 ? 'arm64' : 'x64'] },
      { target: 'rpm', arch: [linuxArm64 ? 'arm64' : 'x64'] },
    ],

    maintainer: 'Neuprose Contributors',
    vendor: 'Neuprose',
    category: 'Office',

    icon: 'build/icons',

    executableName: 'neuprose',

    syncDesktopName: true,
    extraResources: [
      CHROMIUM_LICENSE_RESOURCE,
      HWP_WASM_RESOURCE,
      {
        from: LINUX_SIDECAR,
        to: 'native/xlsx-sidecar',
      },

      {
        from: 'build/shell-new',
        to: 'shell-new',
        filter: ['*.docx', '*.xlsx', '*.pptx'],
      },
    ],
  },

  deb: {
    artifactName: 'neuprose_${version}_${arch}.deb',
    packageName: 'neuprose',

    afterInstall: 'build/linux-after-install.sh',
    afterRemove: 'build/linux-after-remove.sh',
  },

  rpm: {
    artifactName: 'neuprose-${version}.${arch}.rpm',
    packageName: 'neuprose',
    publish: null,
    afterInstall: 'build/linux-after-install.sh',
    afterRemove: 'build/linux-after-remove.sh',

    fpm: ['--rpm-rpmbuild-define=_build_id_links none'],
  },
  // Point the updater at the release that contains the locally verified installer and blockmap.
  publish: [{ provider: 'github', owner: 'jiassia', repo: 'NeuProse', vPrefixedTagName: true, releaseType: 'release' }],
  nsis: {
    installerLanguages: ELECTRON_LANGUAGES,
    oneClick: false,
    perMachine: false,
    allowToChangeInstallationDirectory: true,
    // Add/Remove Programs title is a display label; DisplayVersion and payload names stay SemVer.
    uninstallDisplayName: `Neuprose ${desktopRelease.publicVersion}`,
    // URL-safe and identical to the name latest.yml references, so the GitHub asset matches.
    artifactName: winArm64 ? 'Neuprose-Setup-${version}-arm64.${ext}' : 'Neuprose-Setup-${version}.${ext}',
  },
  beforePack: async (context) => {
    const targetArch =
      typeof context.arch === 'number'
        ? ['ia32', 'x64', 'armv7l', 'arm64', 'universal'][context.arch]
        : context.arch || (context.electronPlatformName === 'win32' ? winArch : process.arch)
    if (windowsElectronZip) {
      const filename = `electron-v${electronVersion}-win32-${targetArch}.zip`
      if (
        context.electronPlatformName !== 'win32' ||
        !isAbsolute(windowsElectronZip) ||
        basename(windowsElectronZip) !== filename ||
        !lstatSync(windowsElectronZip, { throwIfNoEntry: false })?.isFile()
      ) {
        throw new Error(`NEUPROSE_WIN_ELECTRON_ZIP must be the absolute path to ${filename} for a Windows build`)
      }
      const expected = require('electron/checksums.json')[filename]
      const hash = createHash('sha256')
      for await (const chunk of createReadStream(windowsElectronZip)) hash.update(chunk)
      if (hash.digest('hex') !== expected) throw new Error(`Electron archive SHA-256 mismatch: ${filename}`)
    }
    desktopReleaseConfig(desktopRelease.version, process.env, {
      version: context.packager.appInfo.version,
      releaseName: context.packager.config.releaseInfo?.releaseName,
      expectedReleaseName: releaseTitle,
      publish: context.packager.config.publish,
      platformPublish: context.packager.platformSpecificBuildOptions?.publish,
    })
    ensurePlatformHelpers()
    if (context.electronPlatformName === 'win32') {
      ensureWindowsLatexSandbox()
      await prepareWindowsInstallerDecoder()
    }
    assertExtraResourceSources()
    if (includeDemo) assertResearchDemoResources(SOURCE_DEMO_DIRECTORY)
    ensureThirdPartyNotices()
    assertModuleTreesPresent()
    ensureCliBundleCarriesAppVersion()
    require('../../tools/check-agent-runtime.cjs').verifyAgentRuntimeResources({
      root: join(__dirname, '../../tools/runtime'),
      platform: context.electronPlatformName,
      arch: targetArch,
      sourceRoot: join(__dirname, '../..'),
    })
    if (!existsSync(join(__dirname, '../../skills/neuprose-ppt/SKILL.md'))) {
      throw new Error('Agent runtime package: builtin neuprose-ppt Skill is missing')
    }
    if (!existsSync(join(__dirname, '../../skills/neuprose/SKILL.md'))) {
      throw new Error('Agent runtime package: builtin neuprose Skill is missing')
    }
    if (context.electronPlatformName === 'darwin' && macArchitectures.length > 1) {
      assertUniversalSidecar()
      assertUniversalVisionOcr()
    }
    if (context.electronPlatformName === 'win32' && !existsSync(join(__dirname, WIN_SIDECAR))) {
      throw new Error(
        `win extraResources source missing: ${winSidecarCandidates.join(' or ')} ` +
          `(run "npm run native:build -w @neuprose/sheets", or cargo build --target ${winSidecarTarget})`,
      )
    }
    if (context.electronPlatformName === 'linux') {
      const sidecar = join(__dirname, LINUX_SIDECAR)
      if (!existsSync(sidecar)) {

        const hint = linuxArm64
          ? 'cross-build with "cargo zigbuild --release --target aarch64-unknown-linux-gnu", ' +
            'or build natively on an arm64 Linux host'
          : 'run "npm run native:build -w @neuprose/sheets" on an x64 Linux host, ' +
            'or cross-build with "cargo zigbuild --release --target x86_64-unknown-linux-gnu"'
        throw new Error(
          `linux extraResources source missing: ${linuxSidecarCandidates.join(' or ')} (${hint})`,
        )
      }
      assertLinuxSidecarArch(sidecar, linuxArm64)
    }
  },
  afterPack: async (context) => {
    const targetArch =
      typeof context.arch === 'number'
        ? ['ia32', 'x64', 'armv7l', 'arm64', 'universal'][context.arch]
        : context.arch || (context.electronPlatformName === 'win32' ? winArch : process.arch)
    const resourcesDir = context.packager.getResourcesDir(context.appOutDir)
    if (includeDemo) assertResearchDemoResources(join(resourcesDir, DEMO_RESOURCE.to), SOURCE_DEMO_DIRECTORY)
    for (const { from, to } of CLI_SKILL_RESOURCES) {
      const installed = join(resourcesDir, to)
      const source = join(__dirname, from)
      if (!existsSync(installed) || !readFileSync(installed).equals(readFileSync(source)))
        throw new Error(`Packaged CLI Skill is missing or changed: ${to}`)
    }
    if (context.electronPlatformName === 'win32') {
      for (const required of [
        join(context.appOutDir, 'LICENSES.chromium.html'),
        join(resourcesDir, 'cli/node_modules/@rhwp/core/rhwp_bg.wasm'),
      ]) {
        if (!existsSync(required)) throw new Error(`Required Windows package resource missing: ${required}`)
      }
    }
    require('../../tools/check-agent-runtime.cjs').verifyAgentRuntimeResources({
      root: join(resourcesDir, 'agent-runtime'),
      platform: context.electronPlatformName,
      arch: targetArch,
    })
    auditPackagedPayload(context.appOutDir, resourcesDir)
  },
  dmg: {
    sign: true,
  },
  afterAllArtifactBuild: 'build/notarize-dmg.js',
}

const winSignMode = process.env.NEUPROSE_WIN_SIGN_MODE
if (winSignMode) {
  if (winSignMode !== 'test' && winSignMode !== 'production') {
    throw new Error(`NEUPROSE_WIN_SIGN_MODE must be "test" or "production", got "${winSignMode}"`)
  }
  const signHook = join(__dirname, '../../scripts/win-sign.cjs')
  if (!existsSync(signHook)) throw new Error('Windows signing requested but scripts/win-sign.cjs is missing; refusing to create an unsigned substitute.')
  config.win.signtoolOptions = {

    signingHashAlgorithms: ['sha256'],
    sign: (configuration) => {
      execFileSync(
        process.execPath,
        [signHook, winSignMode, configuration.path],
        { stdio: 'inherit' },
      )
      return Promise.resolve()
    },
  }
}

const extraMetadata = {}
if (fontCdnUrl) extraMetadata.neuproseFontCdn = { baseUrl: fontCdnUrl }
if (Object.keys(extraMetadata).length) config.extraMetadata = extraMetadata

module.exports = config
