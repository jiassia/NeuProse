import { createHash } from 'node:crypto'
import { existsSync, readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { release } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(join(root, 'package.json'))
const readJson = (path) => JSON.parse(readFileSync(join(root, path), 'utf8'))
const packageVersion = (name) => require(`${name}/package.json`).version
const manifestPath = 'tools/runtime/manifest.json'
const manifest = readJson(manifestPath)
const manifestHash = createHash('sha256')
  .update(readFileSync(join(root, manifestPath)))
  .digest('hex')
const proofPath = 'docs/agent-ppt-implementation/evidence/channels-runtime-package-check.json'
const proof = existsSync(join(root, proofPath)) ? readJson(proofPath) : undefined
const proofInputsUnchanged =
  proof?.resourceStats &&
  Object.entries(proof.resourceStats).every(([name, expected]) => {
    const path = join(root, 'tools/runtime', name)
    if (!existsSync(path)) return false
    const current = statSync(path)
    return current.size === expected.size && current.mtimeMs === expected.mtimeMs
  })
let sourceLockCurrent = false
let sourceLockError = null
try {
  const { verifyReleaseLock } = require('./tools/agent-release-lock.cjs')
  verifyReleaseLock({ root: join(root, 'tools/runtime'), manifest, sourceRoot: root })
  sourceLockCurrent = true
} catch (error) {
  sourceLockError = String(error.message ?? error)
}
const resourceStatus =
  proof?.status === 'verified' &&
  proof.manifestSha256 === manifestHash &&
  proofInputsUnchanged &&
  sourceLockCurrent
    ? 'passed'
    : 'not-run-or-stale'
const buildInputs = ['shell', 'docs', 'slides', 'sheets', 'markdown', 'pdf'].map((kind) => {
  const path = `apps/${kind}/out/${kind === 'shell' ? 'main' : 'preload'}/index.js`
  const exists = existsSync(join(root, path))
  return {
    module: kind,
    path,
    exists,
    containsAgentBridge:
      exists && readFileSync(join(root, path), 'utf8').includes('neuprose:runtime:invoke'),
    lastModified: exists ? statSync(join(root, path)).mtime.toISOString() : null,
  }
})
const rendererBuildInputs = ['shell', 'docs', 'slides', 'sheets', 'markdown', 'pdf'].map((kind) => {
  const path = `apps/${kind}/out/renderer/index.html`
  const exists = existsSync(join(root, path))
  return {
    module: kind,
    path,
    exists,
    lastModified: exists ? statSync(join(root, path)).mtime.toISOString() : null,
  }
})
const evidenceDir = join(root, 'docs/agent-ppt-implementation/evidence')
const evidenceNames = readdirSync(evidenceDir).sort(
  (left, right) =>
    statSync(join(evidenceDir, right)).mtimeMs - statSync(join(evidenceDir, left)).mtimeMs,
)
const lastBuildTime = Math.max(
  ...buildInputs.map((input) => (input.lastModified ? Date.parse(input.lastModified) : 0)),
  ...rendererBuildInputs.map((input) => (input.lastModified ? Date.parse(input.lastModified) : 0)),
)
function executionSummary(path, execution) {
  const packagedAsar =
    execution.launchMode === 'packaged' && execution.executablePath
      ? resolve(root, dirname(execution.executablePath), 'resources/app.asar')
      : null
  const artifactBuildTime =
    packagedAsar && existsSync(packagedAsar) ? statSync(packagedAsar).mtimeMs : null
  const currentBuild =
    Date.parse(execution.startedAt) >= lastBuildTime &&
    (execution.launchMode !== 'packaged' ||
      (artifactBuildTime !== null && artifactBuildTime >= lastBuildTime))
  return {
    status: currentBuild ? execution.status : 'stale',
    recordedStatus: execution.status,
    evidencePath: path,
    verificationLevel: execution.verificationLevel,
    launchMode: execution.launchMode ?? null,
    executablePath: execution.executablePath ?? null,
    artifactBuildTime:
      artifactBuildTime === null ? null : new Date(artifactBuildTime).toISOString(),
    startedAt: execution.startedAt,
    currentBuild,
    ...(Array.isArray(execution.selectedScenarios)
      ? { selectedScenarios: execution.selectedScenarios }
      : {}),
    ...(execution.mediaCapabilities ? { mediaCapabilities: execution.mediaCapabilities } : {}),
  }
}
function latestExecution(pattern, predicate = () => true) {
  for (const name of evidenceNames) {
    if (!pattern.test(name)) continue
    const path = `docs/agent-ppt-implementation/evidence/${name}`
    const execution = readJson(path)
    if (!predicate(execution)) continue
    return executionSummary(path, execution)
  }
  return { status: 'not-run', evidencePath: null, currentBuild: false }
}
const smokePattern = /^electron-v3-smoke-[a-f0-9-]+\.json$/
const developmentSmoke = latestExecution(smokePattern, (run) => run.launchMode === 'development')
const packagedSmoke = latestExecution(smokePattern, (run) => run.launchMode === 'packaged')
const scriptedPattern = /^electron-v3-scripted-[a-f0-9-]+\.json$/
const developmentScriptedProvider = latestExecution(
  scriptedPattern,
  (run) => run.launchMode === 'development',
)
const packagedScriptedProvider = latestExecution(
  scriptedPattern,
  (run) => run.launchMode === 'packaged',
)
const liveProvider = latestExecution(/^live-provider-[a-f0-9-]+\.json$/)
const liveProviderExecutions = evidenceNames
  .filter((name) => /^live-provider-[a-f0-9-]+\.json$/.test(name))
  .map((name) => {
    const path = `docs/agent-ppt-implementation/evidence/${name}`
    return executionSummary(path, readJson(path))
  })
const nativeModuleCoveragePath =
  'docs/agent-ppt-implementation/evidence/real-provider-module-coverage.json'
const nativeModuleCoverage = existsSync(join(root, nativeModuleCoveragePath))
  ? readJson(nativeModuleCoveragePath)
  : null
const realProviderNativeModules = {
  evidencePath: nativeModuleCoverage ? nativeModuleCoveragePath : null,
  modules: (nativeModuleCoverage?.modules ?? []).map((module) => ({
    module: module.module,
    recordedStatus: module.nativeFlowStatus,
    overallRunnerStatus: module.overallRunnerStatus,
    evidencePath: module.evidencePath,
    assertionPointers: module.steps.map((step) => step.jsonPointer),
    currentBuild: executionSummary(module.evidencePath, readJson(module.evidencePath)).currentBuild,
    normalCloseVerified: module.normalCloseVerified,
    credentialCleanup: module.credentialCleanup,
  })),
  provesAllFiveModules: ['docs', 'slides', 'sheets', 'markdown', 'pdf'].every((kind) =>
    nativeModuleCoverage?.modules.some(
      (module) => module.module === kind && module.nativeFlowStatus === 'passed',
    ),
  ),
  provesCompleteApplicationScenarios: false,
}
const conversationMenu = latestExecution(/^electron-v3-conversations-[a-f0-9-]+\.json$/)
const checkpointRestoration = latestExecution(/^electron-v3-checkpoint-restore-[a-f0-9-]+\.json$/)
const checkpointPublicationFailure = latestExecution(
  /^electron-v3-checkpoint-unknown-[a-f0-9-]+\.json$/,
)
const checkpointBeforeRuntimeAck = latestExecution(
  /^electron-v3-checkpoint-ack-window-restore-[a-f0-9-]+\.json$/,
)
const checkpointBlobOnlyBeforeRuntimeAck = latestExecution(
  /^electron-v3-checkpoint-ack-window-unknown-[a-f0-9-]+\.json$/,
)
const checkpointCommittedReceiptOnly = latestExecution(
  /^electron-v3-checkpoint-ack-window-receipt-only-[a-f0-9-]+\.json$/,
)
const nativeSelectionBoundary = latestExecution(/^electron-v3-native-A02-[a-f0-9-]+\.json$/)
const nativeRevisionConflict = latestExecution(/^electron-v3-native-A03-[a-f0-9-]+\.json$/)
const globalSkillsDirectory = latestExecution(/^global-skills-directory-application\.json$/)
const fixedSdkSubtaskName = evidenceNames.find((name) =>
  /^subtask-live-integration-[a-f0-9-]+\.json$/.test(name),
)
const fixedSdkSubtaskPath = fixedSdkSubtaskName
  ? `docs/agent-ppt-implementation/evidence/${fixedSdkSubtaskName}`
  : null
const fixedSdkSubtask = fixedSdkSubtaskPath ? readJson(fixedSdkSubtaskPath) : null
const mathReviewPath =
  'docs/agent-ppt-implementation/evidence/c16-independent-acceptance-review.json'
const mathReview = existsSync(join(root, mathReviewPath)) ? readJson(mathReviewPath) : null
const matrix = {
  schemaVersion: 1,
  generatedAt: new Date().toISOString(),
  overallReleaseStatus: 'not-qualified',
  host: {
    platform: process.platform,
    arch: process.arch,
    developerNode: process.version,
    osRelease: release(),
  },
  versions: {
    shell: readJson('apps/shell/package.json').version,
    electron: packageVersion('electron'),
    playwright: packageVersion('@playwright/test'),
    typescript: packageVersion('typescript'),
    bundledNode: manifest.node.version,
    dshRuntime: manifest.runtime.version,
    dshSdk: manifest.sdk.version,
    applicationProtocol: manifest.releaseLock?.protocol ?? null,
    productProfile: manifest.releaseLock?.profile?.version ?? null,
    nativeCompiler: manifest.releaseLock?.compiler?.version ?? null,
    sceneSchema: manifest.releaseLock?.schemas?.scene?.version ?? null,
    contentLedgerSchema: manifest.releaseLock?.schemas?.contentLedger?.version ?? null,
    builtinSkills: Object.fromEntries(
      Object.entries(manifest.releaseLock?.skills ?? {}).map(([name, entry]) => [
        name,
        entry.version,
      ]),
    ),
  },
  runtimeResources: {
    status: resourceStatus,
    sourceLockCurrent,
    sourceLockError,
    evidencePath: proofPath,
    manifestPath,
    manifestSha256: manifestHash,
    fixedTarget: { platform: manifest.node.platform, arch: manifest.node.arch },
    officialNodeHashChecked: manifest.origin?.verifiedOfficialNodeHash === true,
    releaseLock: {
      schemaVersion: manifest.releaseLock?.schemaVersion ?? null,
      profile: manifest.releaseLock?.profile ?? null,
      compiler: manifest.releaseLock?.compiler
        ? {
            version: manifest.releaseLock.compiler.version,
            packageVersion: manifest.releaseLock.compiler.packageVersion,
            sha256: manifest.releaseLock.compiler.sha256,
          }
        : null,
      skills: Object.fromEntries(
        Object.entries(manifest.releaseLock?.skills ?? {}).map(([name, entry]) => [
          name,
          { version: entry.version, sha256: entry.sha256 },
        ]),
      ),
      schemas: manifest.releaseLock?.schemas ?? null,
    },
    provesCleanMachineStartup: false,
    provesSecurityUpdateQualification: false,
  },
  qualifications: {
    securityUpdates: manifest.releaseQualification?.securityUpdates ?? 'not-qualified',
    windowsCleanMachine: manifest.releaseQualification?.windowsCleanMachine ?? 'not-run',
    noGlobalNodeInstalledMachine: 'not-run',
    installationUpdateUninstall: 'not-run',
    applicationQuitAndWorkerTreeCleanup: 'not-run',
    PowerPointWpsRoundTrip: 'not-run',
  },
  buildInputs,
  rendererBuildInputs,
  electronSmoke: {
    ...developmentSmoke,
    modelServiceVerified: false,
  },
  applicationExecutions: {
    developmentSmoke,
    packagedSmoke,
    developmentScriptedProvider,
    packagedScriptedProvider,
    liveProvider,
    liveProviderExecutions,
    realProviderNativeModules,
    conversationMenu,
    checkpointRestoration,
    checkpointPublicationFailure,
    checkpointBeforeRuntimeAck,
    checkpointBlobOnlyBeforeRuntimeAck,
    checkpointCommittedReceiptOnly,
    nativeSelectionBoundary,
    nativeRevisionConflict,
    globalSkillsDirectory,
    fixedSdkSubtaskStreamUsage: fixedSdkSubtask
      ? {
          recordedStatus: fixedSdkSubtask.status,
          evidencePath: fixedSdkSubtaskPath,
          startedAt: fixedSdkSubtask.startedAt,
          actualLocalRequests: fixedSdkSubtask.requests,
          closeConfirmed: fixedSdkSubtask.close?.confirmed === true,
          profileCleanup: fixedSdkSubtask.profileCleanup,
          qualification:
            'Actual fixed SDK and local synthetic provider proof. Product UI, paid provider and packaged build acceptance remain separate.',
        }
      : { recordedStatus: 'not-run', evidencePath: null },
    nativeMathPowerPointRoundTrip: mathReview
      ? {
          recordedStatus: mathReview.status,
          evidencePath: mathReviewPath,
          reviewedAt: mathReview.reviewedAt,
          qualification:
            'Historical application and PowerPoint 16 proof; final packaged release freshness and WPS remain separate.',
          scope: mathReview.scope,
        }
      : { recordedStatus: 'not-run', evidencePath: null },
  },
  targets: [
    {
      platform: 'win32',
      arch: 'x64',
      fixedRuntimeResources: resourceStatus,
      packagedArtifact: packagedSmoke.status,
      packagedRuntimeWithLocalProvider: packagedScriptedProvider.status,
      artifactOutputDirectory: 'docs/agent-ppt-implementation/artifacts/windows-x64',
      note: 'Build into a new isolated output directory after the final all-module build. Preserve apps/shell/release.',
    },
    {
      platform: 'win32',
      arch: 'arm64',
      fixedRuntimeResources: 'missing-matching-artifact',
      packagedArtifact: 'not-run',
    },
    {
      platform: 'darwin',
      arch: 'arm64',
      fixedRuntimeResources: 'missing-matching-artifact',
      packagedArtifact: 'not-run',
    },
    {
      platform: 'darwin',
      arch: 'x64',
      fixedRuntimeResources: 'missing-matching-artifact',
      packagedArtifact: 'not-run',
    },
    {
      platform: 'linux',
      arch: 'x64',
      fixedRuntimeResources: 'missing-matching-artifact',
      packagedArtifact: 'not-run',
    },
  ],
  boundaries: [
    'Developer Node does not execute the dsh production host.',
    'Resource integrity and an actual bundled Node probe do not establish a clean-machine installation.',
    'A no-provider Electron smoke does not establish paid model or image service operation.',
    'Component tests do not establish all 112 complete application scenarios.',
  ],
}
const output = join(root, 'docs/agent-ppt-implementation/release-matrix.json')
writeFileSync(output, JSON.stringify(matrix, null, 2) + '\n')
process.stdout.write(
  JSON.stringify({
    output,
    resourceStatus,
    currentBridgeBuilds: buildInputs.filter((input) => input.containsAgentBridge).length,
    smokeStatus: matrix.electronSmoke.status,
  }) + '\n',
)
