const { createRequire } = require('node:module')
const { existsSync, lstatSync, readdirSync, readFileSync, readlinkSync, realpathSync, statSync } = require('node:fs')
const path = require('node:path')

const blocked = /(?:^|\/)(?:\.git|\.env(?:\.[^/]+)?|credentials\.json|api[-_]?keys\.json|QA-only|id_(?:rsa|ed25519)|.+\.(?:p12|pfx))(?:\/|$)/i
const projectDevelopment = /(?:^|\/)(?:\.github|\.agents|\.codex|\.cache|\.task|__tests__|test-results|playwright-report|coverage|fixtures|tests?|e2e|\u6d4b\u8bd5|\u601d\u8def)(?:\/|$)|\.(?:test|spec)\.[cm]?[jt]sx?$/i
const dependencyDevelopment = /(?:^|\/)(?:\.cache|\.github|__tests__|tests?|benchmarks?)(?:\/|$)|\.(?:test|spec)\.[cm]?[jt]sx?$/i
const secret = /-----BEGIN (?:OPENSSH |RSA |EC |DSA |ENCRYPTED )?PRIVATE KEY-----\r?\n[A-Za-z0-9+/=]{24,}|\b(?:gh[pousr]_[A-Za-z0-9]{36}|github_pat_[A-Za-z0-9_]{70,}|sk-(?:proj-|svcacct-)?[A-Za-z0-9_-]{32,})\b/
const code = /\.(?:m?js|cjs|json|yaml|yml|map|txt)$/i
const keyLike = /\.(?:pem|key|p8)$/i
const runtimeCopies = /(?:^|\/)(?:agent-runtime|cli)\/node_modules\//

function rejectPrivateMaterial() {
  throw new Error('Unexpected private or development material in packaged application; upload blocked')
}

function auditEntry(name, read) {
  const own = !/(?:^|\/)node_modules\//.test(name)
  if (blocked.test(name) || secret.test(name) ||
      (own && projectDevelopment.test(name)) ||
      (runtimeCopies.test(name) && dependencyDevelopment.test(name))) rejectPrivateMaterial()
  if (read && (keyLike.test(name) || (own && code.test(name))) && secret.test(read())) rejectPrivateMaterial()
}

function auditDemo(repo, resources, version) {
  const config = path.join(repo, 'apps/shell/build/research-demo.json')
  if (!existsSync(config) && Number(version.split('.')[0]) < 2) return null
  const { directory, maxBytes, files } = JSON.parse(readFileSync(config, 'utf8'))
  if (directory !== 'demo-research-workspace' || maxBytes !== 8_000_000)
    throw new Error('Unexpected research demo configuration')
  const names = Object.values(files).sort()
  if (names.length !== 6 || new Set(names).size !== names.length ||
      names.some(name => typeof name !== 'string' || !/^[\w.-]+$/.test(name) || name === '.' || name === '..'))
    throw new Error('Unexpected research demo file list')
  const source = path.join(repo, 'apps/shell/resources', directory)
  const packaged = path.join(resources, directory)
  if (!lstatSync(packaged).isDirectory() || readdirSync(packaged).sort().join('\0') !== names.join('\0'))
    throw new Error('Missing or unexpected packaged research demo files')
  let bytes = 0
  for (const name of names) {
    const file = path.join(packaged, name)
    const stat = lstatSync(file)
    if (!stat.isFile() || !stat.size) throw new Error('Expected regular, nonempty demo files')
    bytes += stat.size
    if (bytes > maxBytes) throw new Error('The packaged research demo exceeds 8 MB')
    if (!readFileSync(file).equals(readFileSync(path.join(source, name))))
      throw new Error('The packaged research demo differs from the selected source')
  }
  return { files: names.length, bytes }
}

function checkPayload(root, resources, { repo = process.cwd(), version, format } = {}) {
  if (!version) throw new Error('The expected product version is required')
  const fromRepo = createRequire(path.join(repo, 'package.json'))
  const { extractFile, listPackage, statFile } = fromRepo('@electron/asar')
  const archive = path.join(resources, 'app.asar')
  for (const raw of listPackage(archive)) {
    const entry = raw.replace(/^[\\/]+/, '')
    const info = statFile(archive, entry, false)
    const read = info.files || info.link ? null : () => extractFile(archive, entry).toString('utf8')
    auditEntry(entry.split(path.sep).join('/'), read)
  }

  const canonicalRoot = realpathSync(root)
  function auditTree(dir) {
    for (const entry of readdirSync(dir, { withFileTypes: true })) {
      const full = path.join(dir, entry.name)
      const name = path.relative(root, full).split(path.sep).join('/')
      auditEntry(name, entry.isFile() ? () => readFileSync(full, 'utf8') : null)
      if (entry.isSymbolicLink() && format?.startsWith('mac-')) {
        const applications = format === 'mac-dmg' && name === 'Applications' && readlinkSync(full) === '/Applications'
        if (applications) continue
        const target = path.relative(canonicalRoot, realpathSync(full))
        if (target === '..' || target.startsWith('..' + path.sep) || path.isAbsolute(target))
          throw new Error('Symbolic link points outside the packaged application')
      }
      if (entry.isDirectory()) auditTree(full)
    }
  }
  auditTree(root)

  if (JSON.parse(extractFile(archive, 'package.json')).version !== version)
    throw new Error('Wrong embedded product version')
  for (const editor of ['docs', 'sheets', 'slides', 'pdf', 'markdown', 'latex']) {
    for (const entry of ['renderer/index.html', 'preload/index.js']) {
      const item = statSync(path.join(resources, 'modules', editor, entry))
      if (!item.isFile() || !item.size) throw new Error('Missing editor payload')
    }
  }
  if (format === 'win-dir' && !existsSync(path.join(resources, 'demo-research-workspace'))) {
    return { version, demo: null }
  }
  return { version, demo: auditDemo(repo, resources, version) }
}

module.exports = { checkPayload }

if (require.main === module) {
  const [root, resources, format] = process.argv.slice(2)
  console.log(JSON.stringify(checkPayload(root, resources, { version: process.env.PRODUCT_VERSION, format })))
}
