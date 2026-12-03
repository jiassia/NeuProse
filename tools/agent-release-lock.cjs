const { createHash } = require('node:crypto')
const { readFileSync, readdirSync, realpathSync } = require('node:fs')
const { isAbsolute, join, relative, resolve, sep } = require('node:path')

const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex')
const ordered = (entries) =>
  entries.sort(([left], [right]) => (left < right ? -1 : left > right ? 1 : 0))
const treeHash = (files) => sha256(JSON.stringify(ordered(Object.entries(files))))
function builtinSkillVersion(text, files) {
  const frontmatter = text.split(/^---\s*$/m)[1] ?? ''
  return (
    /^[ \t]+version:[ \t]*['"]?([^'"\r\n]+)/m.exec(frontmatter)?.[1]?.trim() ??
    `sha256:${treeHash(files)}`
  )
}
function inside(root, path) {
  const value = relative(root, path)
  return value === '' || (!isAbsolute(value) && value !== '..' && !value.startsWith(`..${sep}`))
}
const isBaiduyunUploadTemp = (name) => name.endsWith('.baiduyun.uploading.cfg')

function directoryFiles(directory, { ignoreSkillUploadTemps = false } = {}) {
  const base = realpathSync(directory)
  const files = {}
  const visit = (folder) => {
    for (const entry of readdirSync(folder, { withFileTypes: true })) {
      const path = join(folder, entry.name)
      if (entry.isSymbolicLink())
        throw new Error('Release input contains a link or escaping resource')

      if (ignoreSkillUploadTemps && entry.isFile() && isBaiduyunUploadTemp(entry.name)) continue
      if (!inside(base, realpathSync(path)))
        throw new Error('Release input contains a link or escaping resource')
      if (entry.isDirectory()) visit(path)
      else if (entry.isFile())
        files[relative(base, path).split(sep).join('/')] = sha256(readFileSync(path))
    }
  }
  visit(base)
  return Object.fromEntries(ordered(Object.entries(files)))
}

function skillSourceFiles(directory) {
  return directoryFiles(directory, { ignoreSkillUploadTemps: true })
}

function comparableSkillSourceFiles(files) {
  return Object.fromEntries(Object.entries(files).filter(([name]) => !isBaiduyunUploadTemp(name)))
}

function compilerContracts(sceneContractSource, compilerSource) {
  const ts = require('typescript')
  const parse = (source) =>
    ts.createSourceFile('release-input.ts', source, ts.ScriptTarget.Latest, true)
  const value = (node, source) => {
    if (ts.isAsExpression(node) || ts.isParenthesizedExpression(node))
      return value(node.expression, source)
    if (ts.isStringLiteral(node) || ts.isNoSubstitutionTemplateLiteral(node)) return node.text
    if (ts.isNumericLiteral(node)) return Number(node.text.replaceAll('_', ''))
    if (node.kind === ts.SyntaxKind.TrueKeyword) return true
    if (node.kind === ts.SyntaxKind.FalseKeyword) return false
    if (node.kind === ts.SyntaxKind.NullKeyword) return null
    if (ts.isArrayLiteralExpression(node)) return node.elements.map((item) => value(item, source))
    if (ts.isObjectLiteralExpression(node)) {
      const output = {}
      for (const property of node.properties) {
        if (
          !ts.isPropertyAssignment(property) ||
          !property.name ||
          ts.isComputedPropertyName(property.name)
        )
          throw new Error('Release schema must contain static JSON property assignments')
        const name =
          ts.isIdentifier(property.name) || ts.isStringLiteral(property.name)
            ? property.name.text
            : property.name.getText(source)
        if (Object.hasOwn(output, name)) throw new Error('Release schema contains a duplicate key')
        output[name] = value(property.initializer, source)
      }
      return output
    }
    if (
      ts.isCallExpression(node) &&
      node.expression.getText(source) === 'Object.freeze' &&
      node.arguments.length === 1
    )
      return value(node.arguments[0], source)
    throw new Error('Release schema/compiler version is not a static literal')
  }
  const binding = (sourceText, name) => {
    const source = parse(sourceText)
    let found
    const visit = (node) => {
      if (
        ts.isVariableDeclaration(node) &&
        ts.isIdentifier(node.name) &&
        node.name.text === name &&
        node.initializer
      )
        found = value(node.initializer, source)
      ts.forEachChild(node, visit)
    }
    visit(source)
    if (found === undefined) throw new Error(`Production release binding is missing: ${name}`)
    return found
  }
  const scene = binding(sceneContractSource, 'sceneSchema')
  const contentLedger = binding(sceneContractSource, 'ledgerSchema')
  const version = binding(compilerSource, 'SCENE_COMPILER_VERSION')
  const capabilities = binding(compilerSource, 'SCENE_COMPILER_CAPABILITIES')
  if (capabilities.scene !== scene.properties?.schemaVersion?.const)
    throw new Error('Production compiler and scene schema versions differ')
  return { scene, contentLedger, version, protocol: capabilities.protocol }
}

function verifyReleaseLock({ root, manifest, sourceRoot, verifiedFiles = {} }) {
  const fail = (message) => {
    throw new Error(`Agent runtime package: ${message}`)
  }
  const lock = manifest.releaseLock
  const resolvedSourceRoot = sourceRoot ? realpathSync(sourceRoot) : undefined
  const sourcePath = (name) => {
    const path = resolve(resolvedSourceRoot, name)
    if (!inside(resolvedSourceRoot, path) || !inside(resolvedSourceRoot, realpathSync(path)))
      fail('release-lock source escapes the source workspace')
    return path
  }
  if (manifest.schemaVersion !== 2 || lock?.schemaVersion !== 1)
    fail('complete product release lock is missing')
  const checked = (path, expected) => {
    const absolute = resolve(root, path)
    if (!inside(root, absolute) || !inside(root, realpathSync(absolute)))
      fail('release-lock resource escapes runtime')
    if (
      typeof expected !== 'string' ||
      !/^[a-f0-9]{64}$/.test(expected) ||
      sha256(readFileSync(absolute)) !== expected
    )
      fail(`release-lock hash mismatch: ${path}`)
    verifiedFiles[path] = expected
    return absolute
  }
  if (lock.profile?.path !== 'product-profile.json') fail('fixed product profile path is missing')
  const profile = JSON.parse(readFileSync(checked(lock.profile.path, lock.profile.sha256), 'utf8'))
  if (
    profile.schemaVersion !== 1 ||
    profile.id !== 'neuprose-document-sdk' ||
    profile.schemaVersion !== lock.profile.schemaVersion ||
    profile.version !== lock.profile.version
  )
    fail('product profile version differs from release lock')
  const verifyTree = (path, entry) => {
    if (entry.path !== path || !entry.files || treeHash(entry.files) !== entry.sha256)
      fail(`invalid release tree lock: ${path}`)
    const actual = directoryFiles(join(root, path))
    if (treeHash(actual) !== entry.sha256) fail(`release tree drift: ${path}`)
    for (const [name, digest] of Object.entries(entry.files)) checked(`${path}/${name}`, digest)
  }
  for (const name of ['neuprose-ppt', 'neuprose']) {
    const skill = lock.skills?.[name]
    if (!skill) fail(`builtin Skill lock is missing: ${name}`)
    verifyTree(`skills/${name}`, skill)
    if (!skill.files['SKILL.md']) fail(`builtin Skill entry is missing: ${name}`)
    if (
      skill.version !==
      builtinSkillVersion(readFileSync(join(root, skill.path, 'SKILL.md'), 'utf8'), skill.files)
    )
      fail(`builtin Skill version differs from release lock: ${name}`)

    if (
      sourceRoot &&
      treeHash(skillSourceFiles(sourcePath(`skills/${name}`))) !==
        treeHash(comparableSkillSourceFiles(skill.files))
    )
      fail(`builtin Skill source drift: ${name}`)
  }
  if (
    lock.compiler?.sourceDirectory !== 'packages/pipelines/src/slides' ||
    lock.compiler?.packagePath !== 'packages/pipelines/package.json' ||
    lock.compiler?.entry !== 'src/slides/scene-native.ts'
  )
    fail('fixed native compiler source lock is missing')
  verifyTree('release-lock/compiler', lock.compiler)
  const packageJson = JSON.parse(
    readFileSync(join(root, lock.compiler.path, 'package.json'), 'utf8'),
  )
  const contractSource = readFileSync(
    join(root, lock.compiler.path, 'src/slides/scene-contract.ts'),
    'utf8',
  )
  const compilerSource = readFileSync(join(root, lock.compiler.path, lock.compiler.entry), 'utf8')
  const contracts = compilerContracts(contractSource, compilerSource)
  if (
    packageJson.name !== lock.compiler.packageName ||
    packageJson.version !== lock.compiler.packageVersion ||
    contracts.version !== lock.compiler.version ||
    contracts.protocol !== lock.protocol
  )
    fail('native compiler version differs from release lock')
  if (sourceRoot) {
    const current = { 'package.json': sha256(readFileSync(sourcePath(lock.compiler.packagePath))) }
    for (const [name, digest] of Object.entries(
      directoryFiles(sourcePath(lock.compiler.sourceDirectory)),
    ))
      current[`src/slides/${name}`] = digest
    if (treeHash(current) !== lock.compiler.sha256) fail('native compiler source drift')
  }
  for (const [name, actual] of Object.entries({
    scene: contracts.scene,
    contentLedger: contracts.contentLedger,
  })) {
    const entry = lock.schemas?.[name]
    const expectedPath = `release-lock/schemas/${name === 'scene' ? 'ppt-scene' : 'content-ledger'}.schema.json`
    if (entry?.path !== expectedPath) fail(`production schema lock is missing: ${name}`)
    const schema = JSON.parse(readFileSync(checked(entry.path, entry.sha256), 'utf8'))
    if (
      schema.$schema !== entry.draft ||
      schema.$id !== entry.id ||
      schema.properties?.schemaVersion?.const !== entry.version ||
      JSON.stringify(schema) !== JSON.stringify(actual)
    )
      fail(`production schema version/content drift: ${name}`)
  }
  return lock
}

module.exports = {
  sha256,
  treeHash,
  directoryFiles,
  skillSourceFiles,
  builtinSkillVersion,
  compilerContracts,
  verifyReleaseLock,
}
