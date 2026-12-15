// Compile pinned electron-builder templates against synthetic files, never execute an installer.
// Windows: node apps/shell/build/verify-nsis-template.cjs
// Optional explicit tools: NP_TEST_MAKENSIS, NP_TEST_NSIS_PLUGINS, NP_TEST_7ZA (existing offline cache).
const assert = require('node:assert/strict')
const { spawnSync } = require('node:child_process')
const { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } = require('node:fs')
const { tmpdir } = require('node:os')
const { basename, dirname, join, resolve } = require('node:path')
const { load: parse } = require('js-yaml')
const { compute7zCompressArgs } = require('app-builder-lib/out/targets/archive')
const { configureDifferentialAwareArchiveOptions } = require('app-builder-lib/out/targets/differentialUpdateInfoBuilder')
const { NsisScriptGenerator } = require('app-builder-lib/out/targets/nsis/nsisScriptGenerator')

const cache = join(process.env.LOCALAPPDATA || '', 'electron-builder', 'Cache')
const cachedTool = (cachePrefix, ...parts) => {
  if (!existsSync(cache)) return undefined
  for (const entry of readdirSync(cache).filter(name => name.startsWith(cachePrefix)).sort().reverse()) {
    const dir = join(cache, entry)
    for (const inner of readdirSync(dir)) {
      const found = join(dir, inner, ...parts)
      if (existsSync(found)) return found
    }
  }
}
const compiler = process.env.NP_TEST_MAKENSIS || cachedTool('nsis-3.', 'makensis.exe')
const plugins = process.env.NP_TEST_NSIS_PLUGINS || cachedTool('nsis-resources-', 'plugins', 'x86-unicode')
const sevenZip = process.env.NP_TEST_7ZA || cachedTool('7zip@', 'bin', '7za.exe')
assert.equal(process.platform, 'win32', 'Use an existing Windows NSIS compiler.')
assert(compiler && plugins && sevenZip, 'Missing local tools. Provide NP_TEST_MAKENSIS, NP_TEST_NSIS_PLUGINS and NP_TEST_7ZA or an existing electron-builder cache. No downloads are attempted.')

const templates = join(dirname(require.resolve('app-builder-lib/package.json')), 'templates', 'nsis')
const fixture = mkdtempSync(join(tmpdir(), 'np-nsis-template-'))
try {
  const archives = join(fixture, 'payload input')
  mkdirSync(join(archives, 'resources'), { recursive: true })
  const uninstaller = join(fixture, 'synthetic-embedded-uninstaller.exe')
  const syntheticAsar = Buffer.from('Synthetic installer payload')
  writeFileSync(join(archives, 'resources', 'app.asar'), syntheticAsar)
  const makePayload = (arch) => {
    const payload = join(fixture, 'synthetic-payload-' + arch + '.7z')
    if (existsSync(payload)) return payload
    const previous = process.env.ELECTRON_BUILDER_7Z_FILTER
    try {
      if (arch === 'ARM64') process.env.ELECTRON_BUILDER_7Z_FILTER = 'BCJ'
      else delete process.env.ELECTRON_BUILDER_7Z_FILTER
      const flags = compute7zCompressArgs('7z', configureDifferentialAwareArchiveOptions({ withoutDir: true }))
      const pack = spawnSync(sevenZip, [...flags, payload, '.'], { cwd:archives, encoding:'utf8', timeout:30_000, windowsHide:true })
      assert.equal(pack.status,0, String(pack.error || '') + pack.stdout + pack.stderr)
    } finally {
      if (previous === undefined) delete process.env.ELECTRON_BUILDER_7Z_FILTER
      else process.env.ELECTRON_BUILDER_7Z_FILTER = previous
    }
    const expanded = join(fixture, 'expanded-' + arch)
    mkdirSync(expanded)
    const unpack = spawnSync(sevenZip, ['x','-y','-bd','-o' + expanded,'--',payload], { encoding:'utf8', timeout:30_000, windowsHide:true })
    assert.equal(unpack.status,0, String(unpack.error || '') + unpack.stdout + unpack.stderr)
    assert.deepEqual(readFileSync(join(expanded,'resources','app.asar')), syntheticAsar)
    return payload
  }
  writeFileSync(uninstaller, 'This stub is never executed.')
  const header = new NsisScriptGenerator()
  header.addIncludeDir(join(templates, 'include'))
  header.include(join(templates, 'include', 'StdUtils.nsh'))
  header.addPluginDir('x86-unicode', plugins)
  header.flags(['updated', 'force-run', 'keep-shortcuts', 'no-desktop-shortcut', 'delete-app-data', 'allusers', 'currentuser'])
  header.macro('addLangs', ['!insertmacro MUI_LANGUAGE "English"'])
  header.include(join(templates, 'include', 'FileAssociation.nsh'))
  const translations = ['messages.yml','assistedMessages.yml'].flatMap(name =>
    Object.entries(parse(readFileSync(join(templates,name),'utf8'))).map(([id, language]) =>
      'LangString ' + id + ' 1033 "' + language.en.replace(/\n/g,'$\\r$\\n') + '"'
    )
  )
  const custom = join(__dirname, 'installer.nsh')
  const project = 'NeuProse-Nsis-Synthetic'
  const value = (key,v) => '!define ' + key + (v === null ? '' : ' "' + v + '"')
  for (const [name, arch, extra] of [
    ['assisted-x64','64',{}],
    ['assisted-arm64','ARM64',{}],
    ['uninstaller','64',{ BUILD_UNINSTALLER:null }],
    ['unsupported-zip','64',{ ZIP_COMPRESSION:null }],
  ]) {
    const definitions = {
      NEUPROSE_INSTALLER_DECODER: sevenZip,
      APP_ID:'org.invalid.neuprose.nsis.synthetic',
      APP_GUID:'6052C1F5-86F8-45FC-BA60-E7C86F607319',
      UNINSTALL_APP_KEY:'6052C1F5-86F8-45FC-BA60-E7C86F607319',
      PRODUCT_NAME:project, PRODUCT_FILENAME:project, APP_FILENAME:project,
      APP_DESCRIPTION:'Only compile this stub; never execute it.',
      APP_PACKAGE_NAME:project, VERSION:'0.0.0', SHORTCUT_NAME:project,
      UNINSTALL_DISPLAY_NAME:project, APP_INSTALLER_STORE_FILE:project + '\\installer.exe',
      MULTIUSER_INSTALLMODE_ALLOW_ELEVATION:null, INSTALL_MODE_PER_ALL_USERS_REQUIRED:null,
      allowToChangeInstallationDirectory:null, COMPRESSION_METHOD:'7z',
      ['APP_' + arch]:makePayload(arch), ['APP_' + arch + '_UNPACKED_SIZE']:'2', UNINSTALLER_OUT_FILE:uninstaller,
      ...extra,
    }
    const script = [
      'Unicode true',
      'OutFile "' + join(fixture, name + '-never-run.exe') + '"',
      ...Object.entries(definitions).map(([k,v]) => value(k,v)),
      header.build(),
      '!include "' + custom + '"',
      ...translations,
      readFileSync(join(templates,'installer.nsi'),'utf8'),
    ].join('\n')
    const input = join(fixture, name + '.nsi')
    writeFileSync(input, '\ufeff' + script, 'utf8')
    const result = spawnSync(compiler, ['/V3','/WX','/NOCD',input], { cwd:templates, encoding:'utf8', timeout:30_000, windowsHide:true })
    if (result.error) throw result.error
    if (name === 'unsupported-zip') {
      assert.notEqual(result.status, 0, 'Zip cannot bypass the installer transaction.')
      assert.match(result.stdout + result.stderr, /Transactional replacement requires the embedded 7z target/)
    } else {
      assert.equal(result.status,0, result.stdout + result.stderr)
    }
    console.log(name + ': ' + (name === 'unsupported-zip' ? 'refused as expected' : 'compiled (not executed); fixture 7z reads back'))
  }
} finally {
  if (dirname(resolve(fixture)) === resolve(tmpdir()) && /^np-nsis-template-[a-z0-9]+$/i.test(basename(fixture))) {
    rmSync(fixture, { recursive: true, force: true })
  }
}
