const { readdirSync } = require('node:fs')
const { join } = require('node:path')
const { listPackage } = require('@electron/asar')

const developmentFolders = [
  '.agents', '.build', '.cache', '.codex', '.git', '.github', '.idea', '.pytest_cache',
  '.ssh', '.vscode', '__pycache__', '__tests__', 'coverage', 'e2e', 'fixtures',
  'integration-home', 'playwright-report', 'QA-only', 'test', 'test-results', 'tests', '思路',
]
const bannedFolders = new Set(developmentFolders.map((name) => name.toLowerCase()))
const developmentFiles = [
  '.env', '.env.*', '.gitattributes', '.gitignore', '.npmrc', '*.tsbuildinfo',
  'api-keys.json', 'credentials.json', 'id_rsa', 'id_ed25519',
  '*.{test,spec}.{js,cjs,mjs,ts,tsx,cts,mts,jsx}',
]

const excludeDevelopmentPayload = [
  ...developmentFolders.flatMap((name) => [`!**/${name}`, `!**/${name}/**`]),
  ...developmentFiles.map((name) => `!**/${name}`),
]

function developmentEntry(path) {
  const parts = path.replace(/\\/g, '/').split('/').filter(Boolean)
  const name = parts.at(-1) ?? ''
  return parts.some((part) => bannedFolders.has(part.toLowerCase())) ||
    /^(?:\.env(?:\..*)?|\.gitattributes|\.gitignore|\.npmrc|api-keys\.json|credentials\.json|id_rsa|id_ed25519)$/i.test(name) ||
    /(?:\.tsbuildinfo|\.(?:test|spec)\.[cm]?[jt]sx?)$/i.test(name)
}

function auditPackagedPayload(appDirectory, resourcesDirectory) {
  const assertEntry = (name) => {
    if (developmentEntry(name)) throw new Error(`Development file in desktop package: ${name}`)
  }
  for (const entry of listPackage(join(resourcesDirectory, 'app.asar'))) assertEntry(entry)
  const remaining = ['']
  while (remaining.length) {
    const directory = remaining.pop()
    for (const entry of readdirSync(join(appDirectory, directory), { withFileTypes: true })) {
      const file = join(directory, entry.name)
      assertEntry(file)
      if (entry.isDirectory()) remaining.push(file)
    }
  }
}

module.exports = { auditPackagedPayload, developmentEntry, excludeDevelopmentPayload }
