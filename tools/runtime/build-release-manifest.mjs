import fs from 'node:fs'
import { createRequire } from 'node:module'
import { dirname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

const directory = dirname(fileURLToPath(import.meta.url))
const repository = resolve(directory, '../..')
const require = createRequire(import.meta.url)
const {
  sha256,
  treeHash,
  directoryFiles,
  skillSourceFiles,
  builtinSkillVersion,
  compilerContracts,
} = require('../agent-release-lock.cjs')
const manifestPath = join(directory, 'manifest.json')
const previous = fs.existsSync(manifestPath)
  ? JSON.parse(fs.readFileSync(manifestPath, 'utf8'))
  : {}
const packageJson = JSON.parse(fs.readFileSync(join(directory, 'package.json'), 'utf8'))
const binary = process.platform === 'win32' ? 'node.exe' : 'node'
const verifiedVersion = process.argv.find((arg) => arg.startsWith('--verified-node='))?.split('=')[1]
const nodeArchiveSha256 = process.argv.find((arg) => arg.startsWith('--node-archive='))?.split('=')[1]
const names = [
  binary,
  'host.mjs',
  'carrier.mjs',
  'provider-compat.mjs',
  'deepseek-account.mjs',
  'product-profile.json',
  'owned-process-driver.ps1',
  'package.json',
  'package-lock.json',
  'NOTICE',
  'LICENSE-Node.txt',
]
const hash = (path) => sha256(fs.readFileSync(path))
const inside = (root, path) => {
  const scope = relative(root, path)
  return scope === '' || (!isAbsolute(scope) && scope !== '..' && !scope.startsWith(`..${sep}`))
}
function sourcePath(name) {
  const path = resolve(repository, name)
  if (!inside(repository, path) || !inside(repository, fs.realpathSync(path)))
    throw new Error('Release source escapes the fixed workspace')
  return path
}
const files = Object.fromEntries(names.map((name) => [name, hash(join(directory, name))]))
const node = {
  version: verifiedVersion ?? previous.node?.version,
  platform: process.platform,
  arch: process.arch,
  sha256: files[binary],
}
if (!node.version || !node.platform || !node.arch)
  throw new Error('A fixed Node release must be prepared first')
let verifiedOfficialNodeHash =
  Boolean(verifiedVersion) ||
  (previous.origin?.verifiedOfficialNodeHash === true && previous.node?.sha256 === node.sha256)
if (process.argv.includes('--verify-node-origin')) {
  if (process.platform !== 'win32') throw new Error('Use prepare-runtime.mjs to verify the Unix Node archive.')
  const response = await fetch(`https://nodejs.org/dist/v${node.version}/SHASUMS256.txt`)
  if (!response.ok) throw new Error(`Official Node checksum HTTP ${response.status}`)
  const checksums = await response.text()
  const expected = checksums
    .split('\n')
    .find((line) => line.endsWith(` win-${node.arch}/node.exe`))
    ?.split(/\s+/)[0]
  if (expected !== node.sha256) throw new Error('Node official distribution checksum mismatch')
  fs.writeFileSync(join(directory, 'SHASUMS256.txt'), checksums)
  verifiedOfficialNodeHash = true
}

const previousManaged = {}
for (const entry of [
  previous.releaseLock?.compiler,
  ...Object.values(previous.releaseLock?.skills ?? {}),
])
  if (entry?.path && entry.files)
    for (const [name, digest] of Object.entries(entry.files))
      previousManaged[`${entry.path}/${name}`] = digest
for (const entry of Object.values(previous.releaseLock?.schemas ?? {}))
  if (entry?.path) previousManaged[entry.path] = entry.sha256
const expectedManaged = new Set()
function resourcePath(name) {
  const path = resolve(directory, name)
  const scope = relative(directory, path)
  if (
    isAbsolute(scope) ||
    scope === '..' ||
    scope.startsWith(`..${sep}`) ||
    (!name.startsWith('release-lock/') && !name.startsWith('skills/'))
  )
    throw new Error('Refused generated release resource outside its fixed directories')
  let ancestor = path
  while (!fs.existsSync(ancestor)) ancestor = dirname(ancestor)
  if (!inside(directory, fs.realpathSync(ancestor)))
    throw new Error('Generated release resource has an escaping link')
  return path
}
function writeManaged(name, bytes) {
  const path = resourcePath(name)
  expectedManaged.add(name)
  if (fs.existsSync(path)) {
    const current = hash(path)
    if (current === sha256(bytes)) return
    if (previousManaged[name] !== current)
      throw new Error(`Unmanaged or locally changed release resource: ${name}`)
  }
  fs.mkdirSync(dirname(path), { recursive: true })
  const temporary = `${path}.neuprose-tmp`
  fs.writeFileSync(temporary, bytes)
  fs.renameSync(temporary, path)
}
const profile = JSON.parse(fs.readFileSync(join(directory, 'product-profile.json'), 'utf8'))
const releaseLock = {
  schemaVersion: 1,
  profile: {
    path: 'product-profile.json',
    schemaVersion: profile.schemaVersion,
    version: profile.version,
    sha256: files['product-profile.json'],
  },
  skills: {},
}
for (const name of ['neuprose-ppt', 'neuprose']) {
  const source = sourcePath(`skills/${name}`)
  const tree = skillSourceFiles(source)
  const path = `skills/${name}`
  for (const file of Object.keys(tree))
    writeManaged(`${path}/${file}`, fs.readFileSync(join(source, file)))
  const text = fs.readFileSync(join(source, 'SKILL.md'), 'utf8')
  const version = builtinSkillVersion(text, tree)
  releaseLock.skills[name] = { path, version, files: tree, sha256: treeHash(tree) }
}
const compilerRoot = sourcePath('packages/pipelines')
const compilerFiles = { 'package.json': hash(join(compilerRoot, 'package.json')) }
for (const [name, digest] of Object.entries(directoryFiles(join(compilerRoot, 'src/slides'))))
  compilerFiles[`src/slides/${name}`] = digest
const compilerPath = 'release-lock/compiler'
for (const name of Object.keys(compilerFiles))
  writeManaged(`${compilerPath}/${name}`, fs.readFileSync(join(compilerRoot, name)))
const compilerPackage = JSON.parse(fs.readFileSync(join(compilerRoot, 'package.json'), 'utf8'))
const contracts = compilerContracts(
  fs.readFileSync(join(compilerRoot, 'src/slides/scene-contract.ts'), 'utf8'),
  fs.readFileSync(join(compilerRoot, 'src/slides/scene-native.ts'), 'utf8'),
)
releaseLock.protocol = contracts.protocol
releaseLock.compiler = {
  path: compilerPath,
  sourceDirectory: 'packages/pipelines/src/slides',
  packagePath: 'packages/pipelines/package.json',
  packageName: compilerPackage.name,
  packageVersion: compilerPackage.version,
  entry: 'src/slides/scene-native.ts',
  version: contracts.version,
  files: compilerFiles,
  sha256: treeHash(compilerFiles),
}
releaseLock.schemas = {}
for (const [name, schema] of Object.entries({
  scene: contracts.scene,
  contentLedger: contracts.contentLedger,
})) {
  const path = `release-lock/schemas/${name === 'scene' ? 'ppt-scene' : 'content-ledger'}.schema.json`
  const bytes = Buffer.from(JSON.stringify(schema, null, 2) + '\n')
  writeManaged(path, bytes)
  releaseLock.schemas[name] = {
    path,
    version: schema.properties.schemaVersion.const,
    id: schema.$id,
    draft: schema.$schema,
    sha256: sha256(bytes),
  }
}

for (const [name, digest] of Object.entries(previousManaged)) {
  if (expectedManaged.has(name)) continue
  const path = resourcePath(name)
  if (fs.existsSync(path)) {
    if (hash(path) !== digest)
      throw new Error(`Preserved locally changed old release resource: ${name}`)
    fs.unlinkSync(path)
  }
}
const manifest = {
  schemaVersion: 2,
  node,
  runtime: { version: packageJson.dependencies['@deepseek-ai/dsh'] },
  sdk: { version: packageJson.dependencies['@deepseek-ai/dsh-sdk-client'] },
  files,
  releaseLock,
  origin: {
    ...previous.origin,
    verifiedOfficialNodeHash,
    ...(nodeArchiveSha256 ? { nodeArchiveSha256 } : {}),
  },
  releaseQualification: previous.releaseQualification ?? {
    securityUpdates: 'not-qualified',
    windowsCleanMachine: 'not-run',
  },
}
const temporary = `${manifestPath}.neuprose-tmp`
fs.writeFileSync(temporary, JSON.stringify(manifest, null, 2) + '\n')
fs.renameSync(temporary, manifestPath)
console.log(
  JSON.stringify({
    manifest: 'tools/runtime/manifest.json',
    files: names.length,
    compilerVersion: releaseLock.compiler.version,
    profileVersion: profile.version,
    sceneVersion: releaseLock.schemas.scene.version,
    contentLedgerVersion: releaseLock.schemas.contentLedger.version,
    builtinSkills: Object.keys(releaseLock.skills),
    verifiedOfficialNodeHash,
  }),
)
