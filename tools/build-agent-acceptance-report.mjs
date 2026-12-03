import { createHash } from 'node:crypto'
import { existsSync, readFileSync, writeFileSync, mkdirSync } from 'node:fs'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const sourcePath = 'idea/Neuprose_Design_V3/06_验收场景与交付要求.md'
const outputPath = resolve(root, 'docs/agent-ppt-implementation/acceptance-results.json')
const bytes = readFileSync(resolve(root, sourcePath))
const existing = existsSync(outputPath) ? JSON.parse(readFileSync(outputPath, 'utf8')) : undefined
const previous = new Map((existing?.scenarios ?? []).map((row) => [row.id, row]))
const supporting = [
  {
    ids: ['B09', 'B13', 'B17', 'B19', 'E01', 'E07', 'E09', 'F19'],
    path: 'docs/agent-ppt-implementation/evidence/channels-tests.json',
    level: 'integration-verified-local-transport-and-mock-host',
  },
  {
    ids: ['D03', 'D04', 'D05', 'E10'],
    path: 'docs/agent-ppt-implementation/evidence/channels-runtime-package-check.json',
    level: 'fixed-runtime-resources-verified',
  },
  {
    ids: [
      'A06',
      'B11',
      'B14',
      'B21',
      'F02',
      'F03',
      'F06',
      'F09',
      'F11',
      'F12',
      'F16',
      'F17',
      'F18',
      'F21',
      'F22',
      'F23',
      'F24',
    ],
    path: 'docs/agent-ppt-implementation/conversation-skills-tests.json',
    level: 'integration-verified-local-storage-and-filesystem',
  },
  {
    ids: ['A03', 'A05', 'B06', 'B07', 'B08', 'B09', 'E03', 'E09', 'F07', 'F15'],
    path: 'docs/agent-ppt-implementation/workspace-authorities-evidence.md',
    level: 'mock-verified-IPC-and-native-engine-integration',
  },
  {
    ids: ['C01', 'C08', 'C15', 'E19', 'E20', 'E23'],
    path: 'docs/agent-ppt-implementation/slides-authority-evidence.md',
    level: 'native-engine-integration-verified-with-mock-Electron',
  },
  {
    ids: ['E05', 'E13', 'E15', 'E16', 'E17', 'E18', 'E19', 'E20', 'E21'],
    path: 'docs/agent-ppt-implementation/ppt-lifecycle-evidence.md',
    level: 'mock-verified-lifecycle',
  },
  {
    ids: ['B14', 'B15', 'D06', 'E04', 'E10'],
    path: 'docs/agent-ppt-implementation/external-mcp.md',
    level: 'local-MCP-integration-and-fault-injection',
  },
]

const scenarios = []
for (const [index, line] of bytes.toString('utf8').split(/\r?\n/).entries()) {
  if (!/^\|\s*[A-F]\d{2}\s*\|/.test(line)) continue
  const cells = line
    .split('|')
    .slice(1, -1)
    .map((cell) => cell.trim())
  if (cells.length !== 4) throw new Error(`Unexpected acceptance table at line ${index + 1}`)
  const [id, priority, givenWhen, expected] = cells
  const old = previous.get(id)
  scenarios.push({
    id,
    priority,
    givenWhen,
    expected,
    sourceLine: index + 1,
    applicationStatus: old?.applicationStatus ?? 'not-run',
    verificationLevel: old?.verificationLevel ?? 'not-run',
    lastRun: old?.lastRun ?? null,
    applicationEvidence: old?.applicationEvidence ?? [],
    observations: old?.observations ?? [],
    remainingAssertions: old?.remainingAssertions ?? [expected],
    ...(old?.independentCoverageReview
      ? { independentCoverageReview: old.independentCoverageReview }
      : {}),
    ...(old?.combinedScenarioProof ? { combinedScenarioProof: old.combinedScenarioProof } : {}),
    supportingEvidence: supporting
      .filter((entry) => entry.ids.includes(id) && existsSync(resolve(root, entry.path)))
      .map(({ path, level }) => ({ path, level, provesEntireScenario: false })),
  })
}
const expectedIds = Object.entries({ A: 10, B: 21, C: 16, D: 11, E: 24, F: 30 }).flatMap(
  ([prefix, count]) =>
    Array.from({ length: count }, (_, i) => `${prefix}${String(i + 1).padStart(2, '0')}`),
)
if (
  scenarios.length !== 112 ||
  JSON.stringify(scenarios.map((row) => row.id)) !== JSON.stringify(expectedIds)
) {
  throw new Error(
    'V3 acceptance report must contain the 112 original unique scenario IDs in source order',
  )
}
const counts = {}
for (const row of scenarios)
  counts[row.applicationStatus] = (counts[row.applicationStatus] ?? 0) + 1
const report = {
  schemaVersion: 1,
  generatedAt: new Date().toISOString(),
  source: {
    path: sourcePath,
    sha256: createHash('sha256').update(bytes).digest('hex'),
    scenarioCount: 112,
  },
  applicationVersion: JSON.parse(readFileSync(resolve(root, 'apps/shell/package.json'), 'utf8'))
    .version,
  policy: {
    passedRequiresAllAssertions: true,
    mockEvidenceIsApplicationPass: false,
    designTestsAreApplicationPass: false,
    notRunCountsAsPass: false,
    supportingEvidenceIsFullScenarioProof: false,
    note: 'Supporting evidence covers component behavior only. Application status changes require an actual recorded execution of every assertion in the scenario.',
  },
  summary: {
    total: scenarios.length,
    byApplicationStatus: counts,
    byPriority: Object.fromEntries(
      ['P0', 'P1'].map((priority) => [
        priority,
        scenarios.filter((row) => row.priority === priority).length,
      ]),
    ),
  },
  scenarios,
}
mkdirSync(dirname(outputPath), { recursive: true })
writeFileSync(outputPath, JSON.stringify(report, null, 2) + '\n')
process.stdout.write(JSON.stringify({ outputPath, summary: report.summary }) + '\n')
