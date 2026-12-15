import { createHash, randomUUID } from 'node:crypto'
import { mkdir, open, readFile } from 'node:fs/promises'
import { existsSync, readFileSync, renameSync, rmSync, statSync } from 'node:fs'
import { basename, dirname, join } from 'node:path'
import { RuntimeError } from '../../../../packages/agent-runtime/src/types'
import { reserveNativeDocumentSave } from '../../../../packages/electron-utils/src/agent-native-save-main'
import {
  commitSaved,
  createBlankPptx,
  deleteElement,
  insertBlankSlide,
  matchesElementRef,
  openPptx,
  reserveTemplateSlides,
  savePptx,
  setSlideNotes,
  setSlideSize,
  slideDurableId,
  type OpenedPptx,
} from '@neuprose/pptx-engine'
import {
  auditCjkOrphanWraps,
  auditSlideFindings,
  bindSceneSourceAliases,
  bindRequiredSceneText,
  compileSceneNative,
  SceneRenderTreeCache,
  freezeSourceCrop,
  parseScene,
  REQUIRED_SCENE_TEXT_CORRECTION_DETAIL,
  SCENE_COMPILER_CAPABILITIES,
  SCENE_COMPILER_VERSION,
  type NativePresentationFingerprint,
  type PresentationContext,
  type PresentationDraft,
  type PresentationLifecycleHost,
  type PresentationControlStore,
  type PresentationCheck,
  type PresentationLifecycle,
  type PresentationToolInputMap,
  type SceneNativeDeps,
  type SceneNativeResult,
  type ResolvedSceneAsset,
  type TrustedLedger,
} from '@neuprose/pipelines/slides'
import { buildRenderSlide } from '@neuprose/pptx-render'
import { makeMediaResolver, markMetaDirty, pushHistory, scheduleDeckBroadcast, type Session } from './session-state'
import { slidesAuthorityRevision } from './agent-workspace'
import { syncAttachedPaths } from './slides-main'
import { recordSlidesNativeDiskBaseline } from './native-save-baseline'

const sha = (value: string | Uint8Array) => createHash('sha256').update(value).digest('hex')
const canonical = (value: unknown): string =>
  Array.isArray(value)
    ? `[${value.map(canonical).join(',')}]`
    : value !== null && typeof value === 'object'
      ? `{${Object.keys(value)
          .sort()
          .map(
            (key) => `${JSON.stringify(key)}:${canonical((value as Record<string, unknown>)[key])}`,
          )
          .join(',')}}`
      : JSON.stringify(value)
export const NATIVE_PRESENTATION_CAPABILITY_HASH = sha(
  JSON.stringify({
    compiler: SCENE_COMPILER_CAPABILITIES,
    lifecycleHost: 'native-main/2.0',
    partialCompile: true,
    partialPublish: true,
    modifyScene: false,
  }),
)

export interface AuthorizedPresentationDestination {

  path: string
  expectedHash: string | null

  assertExclusive(): void
}
export interface NativePresentationHostOptions {
  store: PresentationControlStore
  maxRepairRounds?: number
  artifactDirectory: string
  authorize: PresentationLifecycleHost['authorize']
  verifyPlan: PresentationLifecycleHost['verifyPlan']
  resolveTarget(context: PresentationContext, workspaceId: string): Session
  createTarget(
    context: PresentationContext,
    draftId: string,
  ): Promise<{ workspaceId: string; session: Session }>
  resolveDestination(
    context: PresentationContext,
    resourceId: string,
  ): AuthorizedPresentationDestination
  compilerDeps?: (context: PresentationContext, scene?: unknown) => SceneNativeDeps

  onCompiledNative?: (event: {
    rootTaskId: string
    draftId: string
    nativeRef: string
    result: SceneNativeResult
  }) => void

  currentFontManifestHash?: (nativeRef: string) => string

  currentAssetDependencyHash?: (rootTaskId: string) => string

  pageDependencyHash?: (
    context: PresentationContext,
    scene: SceneNativeResult['scene'],
    slideId: string,
  ) => string

  renderChecks?: (
    context: PresentationContext,
    result: SceneNativeResult,
    slideIds: readonly string[],
  ) => Promise<readonly PresentationCheck[]>
}
interface NativeRecord {
  nativeRef: string
  rootTaskId: string
  draftId: string
  targetWorkspaceId: string
  targetRevision: string
  published: boolean
  artifactHash: string
  fingerprint: NativePresentationFingerprint
  nativeAssetManifestHash?: string
  assetDependencyHash?: string
  slideIds: string[]
  slideMap: Record<string, string>
  deckId?: string
  compiledIds: string[]
  pendingSlideIds: string[]
  scene?: SceneNativeResult['scene']
  pageDependencyHashes?: Readonly<Record<string, string>>
  assetPlacements?: Readonly<Record<string, EffectiveAssetPlacement | null>>
  checks: SceneNativeResult['checks']
  objectMap: SceneNativeResult['objectMap']
  diagnostics: SceneNativeResult['diagnostics']
}

interface EffectiveAssetPlacement {
  srcRect: { l: number; t: number; r: number; b: number }
  rotation: number
  flipH: boolean
  flipV: boolean
  opacity: number
}

function effectivePageHash(
  scene: SceneNativeResult['scene'],
  slideId: string,
  externalDependencyHash?: string,
  assetPlacements?: Readonly<Record<string, EffectiveAssetPlacement | null>>,
): string {
  const page = scene.slides.find((slide) => slide.id === slideId)!
  const ids = new Map(page.elements.map((element, index) => [element.id, index]))
  const elements = page.elements.map((element) => {
    const { id: _id, sourceIds: _sources, claimIds: _claims, role: _role, ...actual } = element
    if (element.type === 'chart') {
      const {
        dataRef: _dataRef,
        axisJustification: _justification,
        ...chart
      } = actual as typeof element
      const dataset = scene.datasets.find((dataset) => dataset.id === element.dataRef)!
      return {
        ...chart,
        fontFamily: element.fontFamily ?? scene.tokens.fontFamily,
        fontSizePt: element.fontSizePt ?? scene.tokens.bodyPt,
        color: scene.tokens.foreground,
        accent: scene.tokens.accent,
        data: { categories: dataset.categories, series: dataset.series, unit: dataset.unit },
      }
    }
    if (element.type === 'table') {
      const {
        color: _color,
        fill: _fill,
        headerColor: _headerColor,
        headerFill: _headerFill,
        ...table
      } = actual as typeof element
      return {
        ...table,
        fontFamily: scene.tokens.fontFamily,
        rowStyles: element.rows.map((_, row) => ({
          color:
            (row < element.headerRows ? element.headerColor : undefined) ??
            element.color ??
            scene.tokens.foreground,
          fill: (row < element.headerRows ? element.headerFill : undefined) ?? element.fill ?? null,
        })),
      }
    }
    if (element.type === 'equation') return { ...actual, fontFamily: scene.tokens.fontFamily }
    if (element.type === 'image') {
      const { assetRef: _assetRef, ...image } = actual as typeof element
      const asset = scene.assets.find((asset) => asset.id === element.assetRef)!
      return {
        ...image,
        asset: {
          sha256: asset.sha256,
          kind: asset.kind,
          preserveOriginal: asset.preserveOriginal,
          placement: asset.preserveOriginal ? (assetPlacements?.[asset.id] ?? null) : null,
        },
      }
    }
    if (element.type === 'connector')
      return {
        ...actual,
        fromId: ids.get(element.fromId),
        toId: ids.get(element.toId),
      }
    if (element.type === 'text' && element.containerId)
      return { ...actual, containerId: ids.get(element.containerId) }
    return actual
  })
  const animations = page.animations?.map((animation: NonNullable<typeof page.animations>[number] & { targetId?: string }) => ({
    ...animation,
    elementId: ids.get(animation.elementId) ?? animation.elementId,
    ...(animation.targetId !== undefined ? { targetId: ids.get(animation.targetId) ?? animation.targetId } : {}),
  }))
  const { transition } = page as typeof page & { transition?: unknown }
  return sha(
    canonical({
      canvas: scene.canvas,
      background: scene.tokens.background,
      elements,
      ...(animations !== undefined ? { animations } : {}),
      ...(transition !== undefined ? { transition } : {}),
      notes: {
        text: page.notes.text,
        sources: page.notes.sourceIds
          .map((id) => scene.sources.find((source) => source.id === id)!)
          .map((source) => [source.label, source.locator]),
      },
      ...(externalDependencyHash ? { externalDependencyHash } : {}),
    }),
  )
}

function freezeOpened(opened: OpenedPptx): OpenedPptx {
  const archive = Object.assign(
    Object.create(Object.getPrototypeOf(opened.archive)),
    opened.archive,
    {
      entries: new Map([...opened.archive.entries].map(([path, bytes]) => [path, bytes.slice()])),
    },
  ) as OpenedPptx['archive']
  return { deck: structuredClone(opened.deck), archive }
}

function manifest(opened: OpenedPptx, pattern: RegExp): string {
  return sha(
    JSON.stringify(
      [...opened.archive.entries]
        .filter(([path]) => pattern.test(path))
        .sort(([a], [b]) => a.localeCompare(b))
        .map(([path, bytes]) => [path, sha(bytes)]),
    ),
  )
}
function fingerprint(
  opened: OpenedPptx,
  bytes: Uint8Array,
  fontHash?: string,
): NativePresentationFingerprint {
  return {
    nativeArtifactHash: sha(bytes),
    assetManifestHash: manifest(opened, /^ppt\/(?:media|embeddings)\//),
    fontManifestHash: fontHash ?? manifest(opened, /^ppt\/(?:fonts|theme)\//),
    compilerVersion: SCENE_COMPILER_VERSION,
    rendererVersion: 'pptx-render/native-tree/2.0',
    capabilityHash: NATIVE_PRESENTATION_CAPABILITY_HASH,
  }
}
function fileHash(path: string): string | null {
  if (!existsSync(path)) return null
  if (!statSync(path).isFile()) throw new Error('SAVE_CONFLICT: destination is not a regular file')
  return sha(readFileSync(path))
}
function sameIds(a: readonly string[], b: readonly string[]): boolean {
  return a.length === b.length && a.every((id, i) => id === b[i])
}
const CJK_COLON_WRAP_MESSAGE = 'Automatic wrapping split a CJK phrase after a colon.'

export async function repairCjkColonPhraseWraps(
  compiled: SceneNativeResult,
  ledger: TrustedLedger,
  deps: SceneNativeDeps,
  targetSlideIds: ReadonlySet<string>,
): Promise<SceneNativeResult> {
  const candidates = new Map<string, { elementIds: Set<string>; errorCount: number }>()
  for (const page of compiled.renderTrees) {
    if (!targetSlideIds.has(page.slideId)) continue
    const findings = auditCjkOrphanWraps(page.tree).filter((finding) =>
      finding.message.startsWith(CJK_COLON_WRAP_MESSAGE),
    )
    if (!findings.length) continue

    const nativeSlide = compiled.opened.deck.slides.find(
      (slide) => slideDurableId(slide) === compiled.slideMap[page.slideId],
    )
    const elementIds = new Set<string>()
    for (const finding of findings) {

      const native = nativeSlide?.elements.find((element) => element.id === finding.el)
      const mapping = compiled.objectMap.find(
        (item) =>
          item.slideId === page.slideId &&
          (item.nativeId === finding.el || (native && matchesElementRef(native, item.nativeId))),
      )
      if (mapping) elementIds.add(mapping.semanticId)
    }
    if (elementIds.size) {
      candidates.set(page.slideId, {
        elementIds,
        errorCount: auditSlideFindings(page.tree).filter((finding) => finding.level === 'error').length,
      })
    }
  }
  if (!candidates.size) return compiled

  const patchedScene = structuredClone(compiled.scene)
  const modifiedSlideIds = new Set<string>()
  for (const page of patchedScene.slides) {
    const targets = candidates.get(page.id)
    if (!targets) continue
    for (const element of page.elements) {
      if (!targets.elementIds.has(element.id) || element.type !== 'text' || !Array.isArray(element.runs))
        continue
      const text = element.runs.map((run) => run.text).join('')
      if (text.includes('\n')) continue
      const colon = /[：:]\s*(?=[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}])/u.exec(text)
      if (!colon) continue

      const breakAt = colon.index + 1
      const resumeAt = colon.index + colon[0].length
      let end = 0

      element.runs = element.runs.flatMap((run) => {
        const start = end
        end += run.text.length
        if (end < breakAt || start >= resumeAt) return [run]
        const before = run.text.slice(0, Math.max(0, breakAt - start))
        const newline = start < breakAt && end >= breakAt ? '\n' : ''
        const after = run.text.slice(resumeAt - start)
        const patchedText = before + newline + after
        return patchedText ? [{ ...run, text: patchedText }] : []
      })
      modifiedSlideIds.add(page.id)
    }
  }
  if (!modifiedSlideIds.size) return compiled

  let candidate: SceneNativeResult
  try {
    candidate = await compileSceneNative(patchedScene, ledger, deps)
  } catch (error) {
    if (deps.signal?.aborted) throw error
    return compiled
  }
  const candidateTrees = new Map(candidate.renderTrees.map((page) => [page.slideId, page.tree]))
  for (const slideId of modifiedSlideIds) {
    const tree = candidateTrees.get(slideId)
    if (
      !tree ||
      auditSlideFindings(tree).filter((finding) => finding.level === 'error').length >
        candidates.get(slideId)!.errorCount ||
      auditCjkOrphanWraps(tree).some((finding) => finding.message.startsWith(CJK_COLON_WRAP_MESSAGE))
    ) {
      return compiled
    }
  }
  return candidate
}

async function writeStagedFile(path: string, bytes: Uint8Array): Promise<void> {
  const handle = await open(path, 'wx', 0o600)
  try {
    await handle.writeFile(bytes)
    await handle.sync()
  } finally {
    await handle.close()
  }
}

export function createNativePresentationHost(
  options: NativePresentationHostOptions,
): PresentationLifecycleHost & { releaseRun(runId: string): void } {
  if (
    options.maxRepairRounds !== undefined &&
    (!Number.isSafeInteger(options.maxRepairRounds) || options.maxRepairRounds < 0)
  )
    throw new RuntimeError(
      'INVALID_ARGUMENT',
      'Host maxRepairRounds must be a nonnegative safe integer',
    )
  const compiledCache = new Map<string, SceneNativeResult>()
  const renderTreeCaches = new Map<string, SceneRenderTreeCache>()
  const stopped = new Set<string>()
  const temporaryFiles = new Map<string, Set<string>>()
  const saveReservations = new Map<string, Set<() => void>>()
  const bindAssetDependencies = (
    value: NativePresentationFingerprint,
    dependencyHash?: string,
  ) => ({
    ...value,
    assetManifestHash:
      dependencyHash === undefined
        ? value.assetManifestHash
        : sha(JSON.stringify([value.assetManifestHash, dependencyHash])),
  })
  const currentFingerprint = (native: NativeRecord) =>
    bindAssetDependencies(
      {
        ...native.fingerprint,
        assetManifestHash: native.nativeAssetManifestHash ?? native.fingerprint.assetManifestHash,
        ...(options.currentFontManifestHash
          ? { fontManifestHash: options.currentFontManifestHash(native.nativeRef) }
          : {}),
      },
      options.currentAssetDependencyHash?.(native.rootTaskId),
    )
  const assertAssetDependencies = (native: NativeRecord) => {
    if (
      options.currentAssetDependencyHash &&
      options.currentAssetDependencyHash(native.rootTaskId) !== native.assetDependencyHash
    )
      throw new Error('QA_STALE: reference asset dependencies changed before native commit')
  }
  const artifactPath = (ref: string) => {
    if (!/^[a-f0-9-]{36}$/.test(ref))
      throw new Error('UNKNOWN_RESOURCE: invalid native artifact identity')
    return join(options.artifactDirectory, `${ref}.pptx`)
  }
  const authorize = (context: PresentationContext, action: string, draft?: PresentationDraft) => {
    options.authorize(context, action, draft)
    if (stopped.has(context.runId) && action !== 'fence')
      throw new Error('WRITE_EPOCH_REVOKED: presentation run stopped')
  }
  const record = (ref: string): NativeRecord => {
    const value = options.store.get<NativeRecord>('native-artifacts', ref)
    if (!value) throw new Error('UNKNOWN_RESOURCE: native presentation artifact is unavailable')
    return value
  }
  const load = async (ref: string) => {
    const native = record(ref)
    if (native.fingerprint.capabilityHash !== NATIVE_PRESENTATION_CAPABILITY_HASH)
      throw new Error(
        'CAPABILITY_CHANGED: staged native artifacts require verification with the current compiler host',
      )
    const bytes = new Uint8Array(await readFile(artifactPath(ref)))
    if (sha(bytes) !== native.artifactHash)
      throw new Error('QA_STALE: staged native artifact changed')
    return { native, bytes }
  }
  const persist = async (native: NativeRecord, bytes: Uint8Array) => {
    await mkdir(options.artifactDirectory, { recursive: true })
    await writeStagedFile(artifactPath(native.nativeRef), bytes)
    options.store.transaction(() => options.store.put('native-artifacts', native.nativeRef, native))
  }

  const host: PresentationLifecycleHost & { releaseRun(runId: string): void } = {
    store: options.store,
    maxRepairRounds: options.maxRepairRounds,
    currentPageDependencyHashes(context, draft) {
      const native = record(draft.nativeRef)
      if (!native.scene) return {}
      const scene = native.scene
      return Object.fromEntries(
        native.compiledIds.map((slideId) => [
          slideId,
          effectivePageHash(
            scene,
            slideId,
            options.pageDependencyHash?.(context, scene, slideId),
            native.assetPlacements,
          ),
        ]),
      )
    },
    authorize,
    verifyPlan: options.verifyPlan,
    async createNativeDraft(context, input) {
      authorize(context, 'createNativeDraft')
      const target =
        input.mode === 'new'
          ? await options.createTarget(context, input.draftId)
          : {
              workspaceId: input.targetWorkspaceId!,
              session: options.resolveTarget(context, input.targetWorkspaceId!),
            }
      authorize(context, 'createNativeDraft')
      const targetRevision = slidesAuthorityRevision(target.session)
      if (input.mode === 'modify' && targetRevision !== input.baseRevision)
        throw new Error('REVISION_CONFLICT: target changed before draft creation')
      const opened =
        input.mode === 'new'
          ? await openPptx(await createBlankPptx())
          : freezeOpened(target.session.opened)
      const bytes = await savePptx(opened)
      await openPptx(bytes)
      const nativeRef = randomUUID()
      const nativeFingerprint = fingerprint(opened, bytes)
      const assetDependencyHash = options.currentAssetDependencyHash?.(context.rootTaskId)
      await persist(
        {
          nativeRef,
          rootTaskId: context.rootTaskId,
          draftId: input.draftId,
          targetWorkspaceId: target.workspaceId,
          targetRevision,
          published: false,
          artifactHash: sha(bytes),
          fingerprint: bindAssetDependencies(nativeFingerprint, assetDependencyHash),
          nativeAssetManifestHash: nativeFingerprint.assetManifestHash,
          assetDependencyHash,
          slideIds: [...input.plan.orderedSlideIds],
          slideMap: {},
          compiledIds: [],
          pendingSlideIds: [],
          objectMap: [],
          diagnostics: [],
          checks: {
            nativeReadback: 'passed',
            serializedReopen: 'passed',
            relationships: 'passed',
            notes: 'passed',
            pixelRender: 'not-run',
            visualReview: 'not-run',
            fontMeasurement: 'heuristic',
            preservedParts: 'not-applicable',
          },
        },
        bytes,
      )
      return { nativeRef, targetWorkspaceId: target.workspaceId }
    },
    async compile(context, input) {
      return (await host.prepareCompile!(context, input)).execute()
    },
    async prepareCompile(context, input) {
      const assetDependencyHash = options.currentAssetDependencyHash?.(context.rootTaskId)
      authorize(context, 'compile', input.draft)
      const previous = await load(input.draft.nativeRef)
      if (
        previous.native.rootTaskId !== context.rootTaskId ||
        previous.native.draftId !== input.draft.draftId
      )
        throw new Error('CAPABILITY_DENIED: native draft belongs to another task')
      if (input.draft.mode === 'modify')
        throw new Error(
          'CAPABILITY_UNSUPPORTED: existing presentations require native patch proposals; full-scene replacement is forbidden',
        )
      const target = options.resolveTarget(context, input.draft.targetWorkspaceId)
      if (slidesAuthorityRevision(target) !== previous.native.targetRevision)
        throw new Error(
          'REVISION_CONFLICT: live presentation changed after the native draft snapshot',
        )
      const scene = parseScene(input.scene, input.plan.ledger as unknown as TrustedLedger)
      const selected = new Set(input.targetSlideIds)
      if (
        !selected.size ||
        selected.size !== input.targetSlideIds.length ||
        input.targetSlideIds.some((id) => !input.plan.orderedSlideIds.includes(id))
      )
        throw new Error('DATA_INVALID: compile targets differ from the fixed plan')
      if (previous.native.scene) {
        if (scene.deckId !== previous.native.deckId)
          throw new Error('CAPABILITY_DENIED: scene belongs to another generation')
        for (const page of scene.slides) {
          const oldPage = previous.native.scene.slides.find((entry) => entry.id === page.id)
          if (!selected.has(page.id) && canonical(page) !== canonical(oldPage))
            throw new Error(
              'RANGE_DENIED: scene changes a page outside the requested compilation scope',
            )
        }
      }
      const configuredDeps = options.compilerDeps?.(context, input.scene) ?? {}
      let baseBytes: Uint8Array = previous.bytes
      let slideMap = previous.native.slideMap
      if (!previous.native.scene) {
        const template = configuredDeps.templateBytes
        const reserved = await openPptx(template ?? await createBlankPptx())
        if (template) {
          if (!reserveTemplateSlides(reserved, scene.slides.length))
            throw new Error('NATIVE_COMPILE_FAILED: cannot reserve template page slots')
        } else {
          setSlideSize(
            reserved,
            Math.round(scene.canvas.width * 12700),
            Math.round(scene.canvas.height * 12700),
          )
          while (reserved.deck.slides.length < scene.slides.length) {
            if (!insertBlankSlide(reserved, reserved.deck.slides.length - 1))
              throw new Error('NATIVE_COMPILE_FAILED: cannot reserve generated page slots')
          }
        }
        baseBytes = await savePptx(reserved)
        slideMap = Object.fromEntries(
          scene.slides.map((page, index) => [
            page.id,
            slideDurableId(reserved.deck.slides[index]!),
          ]),
        )
      }
      const usedAssets = new Set(
        scene.slides.filter((page) => selected.has(page.id)).flatMap((page) =>
          page.elements.flatMap((element) => (element.type === 'image' ? [element.assetRef] : [])),
        ),
      )
      const previousAssets = new Map(previous.native.scene?.assets.map((asset) => [asset.id, asset]))
      const resolvedAssets = new Map<string, ResolvedSceneAsset>()
      const assetPlacements: Record<string, EffectiveAssetPlacement | null> = {}
      for (const asset of scene.assets) {
        if (!usedAssets.has(asset.id)) {

          const prior = previousAssets.get(asset.id)
          if (prior && prior.resourceId === asset.resourceId && prior.sha256 === asset.sha256)
            assetPlacements[asset.id] = previous.native.assetPlacements?.[asset.id] ?? null
          continue
        }
        let resolved = resolvedAssets.get(asset.resourceId)
        if (!resolved) {
          if (!configuredDeps.resolveAsset)
            throw new RuntimeError(
              'CAPABILITY_UNSUPPORTED',
              'Authorized image resolver is unavailable',
            )
          const supplied = await configuredDeps.resolveAsset(asset.resourceId)
          resolved = {
            bytes: supplied.bytes.slice(),
            mime: supplied.mime,
            ...(supplied.cropSource ? { cropSource: freezeSourceCrop(supplied.cropSource) } : {}),
          }
          resolvedAssets.set(asset.resourceId, resolved)
        }
        if (sha(resolved.bytes) !== asset.sha256)
          throw new RuntimeError(
            'DATA_INVALID',
            `Authorized source image bytes changed: ${asset.id}`,
          )
        const crop = asset.preserveOriginal ? resolved.cropSource : undefined
        if (
          crop?.tile ||
          (crop?.fillRect && Object.values(crop.fillRect).some((value) => value !== 0))
        )
          throw new RuntimeError(
            'CAPABILITY_UNSUPPORTED',
            'Original tiled or inset image placement is not supported by the native compiler',
          )
        const rect = crop?.srcRect ?? { l: 0, t: 0, r: 0, b: 0 }
        assetPlacements[asset.id] = crop
          ? {
              srcRect: {
                l: Math.round(rect.l * 100000),
                t: Math.round(rect.t * 100000),
                r: Math.round(rect.r * 100000),
                b: Math.round(rect.b * 100000),
              },
              rotation: Math.round(crop.rotationDegrees * 60000),
              flipH: crop.flipH,
              flipV: crop.flipV,
              opacity: Math.round((crop.opacity ?? 1) * 100000),
            }
          : null
      }
      const priorCompiled = new Set(previous.native.compiledIds)
      const proposedHashes = Object.fromEntries(
        scene.slides.map((page) => [
          page.id,
          effectivePageHash(
            scene,
            page.id,
            options.pageDependencyHash?.(context, scene, page.id),
            selected.has(page.id) || priorCompiled.has(page.id)
              ? assetPlacements
              : undefined,
          ),
        ]),
      )
      if (previous.native.scene) {
        for (const page of scene.slides) {
          const oldHash =
            previous.native.pageDependencyHashes?.[page.id] ??
            effectivePageHash(
              previous.native.scene,
              page.id,
              options.pageDependencyHash?.(context, previous.native.scene, page.id),
              priorCompiled.has(page.id) ? previous.native.assetPlacements : undefined,
            )
          if (!selected.has(page.id) && proposedHashes[page.id] !== oldHash)
            throw new Error(
              `RANGE_DENIED: effective shared dependencies changed unselected page ${page.id}`,
            )
        }
      }
      let renderTreeCache = renderTreeCaches.get(context.rootTaskId)
      if (!renderTreeCache) {
        renderTreeCache = new SceneRenderTreeCache()
        renderTreeCaches.set(context.rootTaskId, renderTreeCache)
      }
      const deps: SceneNativeDeps = {
        ...configuredDeps,
        renderTreeCache,
        renderMediaResolver: makeMediaResolver,
        ...(configuredDeps.resolveAsset
          ? {
              resolveAsset: async (resourceId: string) => {
                const resolved = resolvedAssets.get(resourceId)
                if (!resolved)
                  throw new RuntimeError(
                    'CAPABILITY_DENIED',
                    'Image is outside the validated page input snapshot',
                  )
                return resolved
              },
            }
          : {}),
        base: {
          bytes: baseBytes,
          slideMap,
          deckId: scene.deckId,
          artifactHash: sha(baseBytes),
          generationId: input.draft.draftId,
          hostRevision: previous.native.targetRevision,
          authorizedSlideIds: [...input.plan.orderedSlideIds],
        },
        targetSlideIds: [...input.targetSlideIds],
      }
      const ledger = input.plan.ledger as unknown as TrustedLedger
      const compiled = await repairCjkColonPhraseWraps(
        await compileSceneNative(input.scene, ledger, deps),
        ledger,
        deps,
        selected,
      )
      authorize(context, 'compile', input.draft)
      if (
        options.resolveTarget(context, input.draft.targetWorkspaceId) !== target ||
        slidesAuthorityRevision(target) !== previous.native.targetRevision
      )
        throw new Error('REVISION_CONFLICT: live presentation changed during native compilation')
      if (
        !sameIds(
          compiled.scene.slides.map((slide) => slide.id),
          input.plan.orderedSlideIds,
        )
      )
        throw new Error('DATA_INVALID: native page order differs from the fixed plan')
      if (options.currentAssetDependencyHash?.(context.rootTaskId) !== assetDependencyHash)
        throw new Error('QA_STALE: reference asset dependencies changed during native compilation')
      const nativeFingerprint = fingerprint(compiled.opened, compiled.bytes, deps.fontManifestHash)
      const pageDependencyHashes = {
        ...previous.native.pageDependencyHashes,
        ...Object.fromEntries(input.targetSlideIds.map((id) => [id, proposedHashes[id]!])),
      }
      return {
        pageDependencyHashes,
        async execute() {
          authorize(context, 'compile', input.draft)
          if (
            options.resolveTarget(context, input.draft.targetWorkspaceId) !== target ||
            slidesAuthorityRevision(target) !== previous.native.targetRevision
          )
            throw new Error(
              'REVISION_CONFLICT: live presentation changed after compilation preflight',
            )
          assertAssetDependencies({ ...previous.native, assetDependencyHash })
          for (const page of scene.slides) {
            const current = effectivePageHash(
              scene,
              page.id,
              options.pageDependencyHash?.(context, scene, page.id),
              assetPlacements,
            )
            if (current !== proposedHashes[page.id])
              throw new Error('QA_STALE: page dependencies changed after compilation preflight')
          }
          const nativeRef = randomUUID()
          const native: NativeRecord = {
            ...previous.native,
            nativeRef,
            published: false,
            artifactHash: compiled.artifactHash,
            fingerprint: bindAssetDependencies(nativeFingerprint, assetDependencyHash),
            nativeAssetManifestHash: nativeFingerprint.assetManifestHash,
            assetDependencyHash,
            slideIds: [...input.plan.orderedSlideIds],
            slideMap: compiled.slideMap,
            deckId: scene.deckId,
            compiledIds: input.plan.orderedSlideIds.filter(
              (id) =>
                previous.native.compiledIds.includes(id) || compiled.compiledSlideIds.includes(id),
            ),
            pendingSlideIds: input.plan.orderedSlideIds.filter(
              (id) =>
                previous.native.pendingSlideIds.includes(id) ||
                compiled.compiledSlideIds.includes(id),
            ),
            scene: compiled.scene,
            pageDependencyHashes,
            assetPlacements,
            checks: compiled.checks,
            objectMap: [
              ...previous.native.objectMap.filter((item) => !selected.has(item.slideId)),
              ...compiled.objectMap,
            ],
            diagnostics: [
              ...previous.native.diagnostics.filter(
                (item) => item.slideId && !selected.has(item.slideId),
              ),
              ...compiled.diagnostics,
            ],
          }
          await persist(native, compiled.bytes)
          const cached = {
            ...compiled,
            objectMap: native.objectMap,
            diagnostics: native.diagnostics,
          }
          compiledCache.set(nativeRef, cached)
          try {
            options.onCompiledNative?.({
              rootTaskId: context.rootTaskId,
              draftId: input.draft.draftId,
              nativeRef,
              result: cached,
            })
          } catch {

          }
          return {
            nativeRef,
            fingerprint: native.fingerprint,
            orderedSlideIds: native.slideIds,
            compiledSlideIds: compiled.compiledSlideIds,
            pageDependencyHashes,
            objectMap: native.objectMap.map((item) => ({
              slideId: item.slideId,
              semanticId: item.semanticId,
              nativeId: item.nativeId,
            })),
            warnings: native.diagnostics,
          }
        },
      }
    },
    async fingerprint(nativeRef) {
      const native = await load(nativeRef)
      return {
        ...currentFingerprint(native.native),
        nativeArtifactHash: sha(native.bytes),
        ...(options.currentFontManifestHash
          ? { fontManifestHash: options.currentFontManifestHash(nativeRef) }
          : {}),
      }
    },
    async verify(context, input) {
      authorize(context, 'verify', input.draft)
      const current = await load(input.draft.nativeRef)
      const covered =
        input.scope.kind === 'deck' ? [...current.native.slideIds] : [...input.scope.slideIds]
      if (covered.some((id) => !current.native.compiledIds.includes(id)))
        throw new Error('NOT_COMPILED: requested pages do not all have native compiled content')

      const reopened = await openPptx(current.bytes)
      const checks: PresentationCheck[] = [
        {
          id: 'native-readback',
          status: current.native.checks.nativeReadback,
          coveredSlideIds: covered,
        },
        {
          id: 'serialized-reopen',
          status:
            reopened.deck.slides.length === current.native.slideIds.length ? 'passed' : 'failed',
          coveredSlideIds: covered,
        },
        {
          id: 'relationships',
          status: current.native.checks.relationships,
          coveredSlideIds: covered,
        },
        { id: 'notes', status: current.native.checks.notes, coveredSlideIds: covered },
        {
          id: 'preserved-parts',
          status: current.native.checks.preservedParts,
          coveredSlideIds: covered,
        },
        {
          id: 'pixel-render',
          status: 'not-run',
          coveredSlideIds: covered,
          detail: 'No pixel-render callback was configured',
        },
        {
          id: 'visual-review',
          status: 'not-run',
          coveredSlideIds: covered,
          detail: 'No visual-review callback was configured',
        },
        {
          id: 'font-availability',
          status: 'not-run',
          coveredSlideIds: covered,
          detail:
            'Text metrics alone do not verify installed font coverage; a host font check is required',
        },
      ]
      let compiled = compiledCache.get(input.draft.nativeRef)
      if (!compiled && current.native.scene) {
        const scene = current.native.scene
        compiled = {
          stageOnly: true,
          scene,
          opened: reopened,
          bytes: current.bytes,
          artifactHash: current.native.artifactHash,
          sceneHash: sha(canonical(scene)),
          objectMap: current.native.objectMap,
          compiledSlideIds: current.native.compiledIds,
          slideMap: current.native.slideMap,
          diagnostics: current.native.diagnostics,
          checks: current.native.checks,
          renderTrees: reopened.deck.slides.map((slide, index) => ({
            slideId: current.native.slideIds[index]!,
            tree: buildRenderSlide(slide, reopened.deck.size, {
              fitWidthPx: (scene.canvas.width * 4) / 3,
              metrics: options.compilerDeps?.(context, current.native.scene).metrics,
              slideNo: index + 1,
              defaultEaLang: 'sc',
            }),
          })),
        }
        compiledCache.set(input.draft.nativeRef, compiled)
      }
      if (options.renderChecks && compiled) {
        const extra = await options.renderChecks(context, compiled, covered)
        for (const check of extra) {
          const index = checks.findIndex((entry) => entry.id === check.id)
          if (index >= 0) checks[index] = check
          else checks.push(check)
        }
      }
      authorize(context, 'verify', input.draft)
      return {
        checks,
        coveredSlideIds: covered,
        orderedSlideIds: [...current.native.slideIds],
        unresolvedRequirementIds: [],
        repairPageObservations: covered.map((slideId) => ({
          slideId,
          checks: checks
            .filter(
              (check) =>
                check.coveredSlideIds.includes(slideId) &&
                (check.status === 'passed' || check.coveredSlideIds.length === 1),
            )
            .map((check) => ({ id: check.id, status: check.status })),
        })),
      }
    },
    async preparePublish(context, input) {
      authorize(context, 'preparePublish', input.draft)
      if (input.draft.mode === 'modify')
        throw new Error(
          'CAPABILITY_UNSUPPORTED: existing presentation publication requires a native patch commit',
        )
      const staged = await load(input.draft.nativeRef)
      if (
        !input.slideIds.length ||
        new Set(input.slideIds).size !== input.slideIds.length ||
        input.slideIds.some((id) => !staged.native.compiledIds.includes(id))
      )
        throw new Error('NOT_COMPILED: preview targets must be compiled generated pages')
      if (
        staged.native.pendingSlideIds.some(
          (id) => input.draft.visibleSlideIds.includes(id) && !input.slideIds.includes(id),
        )
      )
        throw new Error(
          'QA_REQUIRED: changed visible pages require current checks before publication',
        )
      const visibleIds = staged.native.slideIds.filter(
        (id) => input.draft.visibleSlideIds.includes(id) || input.slideIds.includes(id),
      )
      const pendingSlideIds = staged.native.pendingSlideIds.filter(
        (id) => !input.slideIds.includes(id),
      )
      const immutable = await openPptx(staged.bytes)

      for (const [index, slideId] of staged.native.slideIds.entries())
        if (!visibleIds.includes(slideId)) {
          const slide = immutable.deck.slides[index]!
          const generated = staged.native.objectMap.filter((item) => item.slideId === slideId)
          for (const element of [...slide.elements])
            if (
              generated.some((item) => matchesElementRef(element, item.nativeId)) &&
              !deleteElement(immutable, slide, element.id)
            )
              throw new Error('NATIVE_COMPILE_FAILED: cannot prepare a generation placeholder')
          setSlideNotes(immutable, index, '')
        }
      const target = options.resolveTarget(context, input.draft.targetWorkspaceId)
      return {
        fingerprint: () => currentFingerprint(staged.native),
        commit() {
          authorize(context, 'publish', input.draft)
          assertAssetDependencies(staged.native)
          if (
            options.currentFontManifestHash &&
            options.currentFontManifestHash(input.draft.nativeRef) !==
              staged.native.fingerprint.fontManifestHash
          )
            throw new Error('QA_STALE: font dependencies changed before native publication')
          if (
            options.resolveTarget(context, input.draft.targetWorkspaceId) !== target ||
            slidesAuthorityRevision(target) !== staged.native.targetRevision
          )
            throw new Error(
              'REVISION_CONFLICT: live presentation changed while generation was pending',
            )
          pushHistory(target)
          target.opened = immutable
          markMetaDirty(target)
          const targetRevision = slidesAuthorityRevision(target)
          target.presentationPublication = {
            draftId: input.draft.draftId,
            nativeRef: staged.native.nativeRef,
            draftRevision: input.draft.revision,
            publicationRevision: targetRevision,
          }
          options.store.put('native-artifacts', staged.native.nativeRef, {
            ...staged.native,
            targetRevision,
            pendingSlideIds,
            published: sameIds(visibleIds, staged.native.slideIds) && pendingSlideIds.length === 0,
          })
          scheduleDeckBroadcast(target, true)
          return { commitId: randomUUID(), targetRevision }
        },
      }
    },
    async prepareSave(context, input) {
      authorize(context, 'prepareSave', input.draft)
      const staged = await load(input.draft.nativeRef)
      const target = options.resolveTarget(context, input.draft.targetWorkspaceId)
      const targetPath = target.path
      const grant = options.resolveDestination(context, input.destinationResourceId)
      grant.assertExclusive()
      if (fileHash(grant.path) !== grant.expectedHash)
        throw new Error('SAVE_CONFLICT: destination changed since authorization')
      const temporary = join(dirname(grant.path), `.${basename(grant.path)}.${randomUUID()}.tmp`)
      const release = reserveNativeDocumentSave(
        grant.path,
        `presentation:${context.runId}:${randomUUID()}`,
      )
      const reservationsForRun = saveReservations.get(context.runId) ?? new Set<() => void>()
      const releaseReservation = () => {
        release()
        reservationsForRun.delete(releaseReservation)
      }
      reservationsForRun.add(releaseReservation)
      saveReservations.set(context.runId, reservationsForRun)
      const temporaryForRun = temporaryFiles.get(context.runId) ?? new Set<string>()
      temporaryForRun.add(temporary)
      temporaryFiles.set(context.runId, temporaryForRun)
      try {
        await writeStagedFile(temporary, staged.bytes)
        const reopen = await openPptx(new Uint8Array(await readFile(temporary)))
        if (reopen.deck.slides.length !== staged.native.slideIds.length)
          throw new Error('SAVE_FAILED: serialized deck page count changed')
        authorize(context, 'prepareSave', input.draft)
      } catch (error) {
        temporaryForRun.delete(temporary)
        try {
          rmSync(temporary, { force: true })
        } finally {
          releaseReservation()
        }
        throw error
      }
      return {
        commit() {
          try {
            authorize(context, 'save', input.draft)
            assertAssetDependencies(staged.native)
            if (
              options.currentFontManifestHash &&
              options.currentFontManifestHash(input.draft.nativeRef) !==
                staged.native.fingerprint.fontManifestHash
            )
              throw new Error('QA_STALE: font dependencies changed before file replacement')
            if (options.resolveTarget(context, input.draft.targetWorkspaceId) !== target)
              throw new Error('DOCUMENT_CLOSED: save target authority was replaced')
            if (target.path !== targetPath)
              throw new Error(
                'SAVE_CONFLICT: presentation location changed during save preparation',
              )
            grant.assertExclusive()
            if (fileHash(grant.path) !== grant.expectedHash)
              throw new Error('SAVE_CONFLICT: destination changed before replacement')
            renameSync(temporary, grant.path)
            const fileHashAfter = fileHash(grant.path)
            if (fileHashAfter !== staged.native.artifactHash)
              throw new Error('SAVE_CONFLICT: destination changed during replacement')
            const live = target
            recordSlidesNativeDiskBaseline(live, grant.path, staged.bytes)
            const stillDirty =
              !staged.native.published ||
              slidesAuthorityRevision(live) !== staged.native.targetRevision
            const savedRevision = staged.native.published
              ? staged.native.targetRevision
              : `native:${staged.native.artifactHash}`
            live.path = grant.path
            if (!stillDirty) {
              commitSaved(live.opened)
              live.metaDirty = false
              options.store.put('native-artifacts', staged.native.nativeRef, {
                ...staged.native,
                targetRevision: slidesAuthorityRevision(live),
              })
            }
            syncAttachedPaths(live, grant.path)
            if (stillDirty) {
              const current = options.store.get<PresentationDraft>('drafts', input.draft.draftId)
              if (current?.revision === input.draft.revision)
                options.store.put('drafts', current.draftId, {
                  ...current,
                  revision: current.revision + 1,
                  state: 'partial',
                  subject: undefined,
                  readyReceiptId: undefined,
                })
            }
            return {
              fileHash: fileHashAfter!,
              reopenedSuccessfully: true as const,
              savedRevision,
              stillDirty,
            }
          } finally {
            temporaryForRun.delete(temporary)
            try {
              rmSync(temporary, { force: true })
            } finally {
              releaseReservation()
            }
          }
        },
      }
    },
    async fence(context) {
      options.authorize(context, 'fence')

      stopped.add(context.runId)
      for (const release of saveReservations.get(context.runId) ?? []) release()
      saveReservations.delete(context.runId)
      for (const temporary of temporaryFiles.get(context.runId) ?? [])
        rmSync(temporary, { force: true })
      temporaryFiles.delete(context.runId)
    },
    releaseRun(runId) {
      renderTreeCaches.delete(runId)
      for (const release of saveReservations.get(runId) ?? []) release()
      saveReservations.delete(runId)
      for (const native of options.store.list<NativeRecord>('native-artifacts'))
        if (native.rootTaskId === runId) {
          compiledCache.delete(native.nativeRef)
        }
      for (const temporary of temporaryFiles.get(runId) ?? []) rmSync(temporary, { force: true })
      temporaryFiles.delete(runId)
    },
  }
  return host
}

function scenePatchFormatMessage(reason: string, content: unknown): string {
  const typeName = (value: unknown) =>
    value === null ? 'null' : Array.isArray(value) ? 'array' : typeof value
  const quoted = (value: string, limit: number): string => {
    let excerpt = value.slice(0, limit)
    if (excerpt === value && JSON.stringify(excerpt).length <= limit) return JSON.stringify(excerpt)
    while (JSON.stringify(`${excerpt}[truncated]`).length > limit) excerpt = excerpt.slice(0, -1)
    return JSON.stringify(`${excerpt}[truncated]`)
  }
  const object =
    content !== null && typeof content === 'object' && !Array.isArray(content)
      ? (content as Record<string, unknown>)
      : undefined
  const version = object?.schemaVersion
  const keys = object ? Object.keys(object) : []
  const message =
    `${reason} expectedVersion="neuprose-scene-patch/1.0"; allowedKeys=["schemaVersion","slides"]; ` +
    'read ppt_get_contract kind="scene-patch"; ' +
    `actualVersion=${typeof version === 'string' ? quoted(version, 96) : `type:${typeName(version)}`}; ` +
    `actualKeys=[${keys
      .slice(0, 6)
      .map((key) => quoted(key, 24))
      .join(',')}]${keys.length > 6 ? '[truncated]' : ''}; ` +
    `contentType=${typeName(content)}`
  return message.length <= 512 ? message : `${message.slice(0, 501)}[truncated]`
}

function scenePatchRangeMessage(
  reason: string,
  targetSlideIds: readonly string[],
  slides: readonly unknown[],
  orderedSlideIds: readonly string[],
): string {
  const trusted = new Set(orderedSlideIds)
  const targets = new Set(targetSlideIds)
  const seen = new Set<string>()
  const unexpected = new Set<string>()
  const duplicates = new Set<string>()
  let unknownPages = 0
  for (const value of slides) {
    if (!value || typeof value !== 'object' || Array.isArray(value)) continue
    const id = (value as { id?: unknown }).id
    if (typeof id !== 'string') continue
    if (!trusted.has(id)) {
      unknownPages++
      continue
    }
    if (!targets.has(id)) unexpected.add(id)
    if (seen.has(id)) duplicates.add(id)
    seen.add(id)
  }
  const missing = new Set(targetSlideIds.filter((id) => trusted.has(id) && !seen.has(id)))
  const seenTargets = new Set<string>()
  const duplicateTargets = new Set<string>()
  let unknownTargets = 0
  for (const id of targetSlideIds) {
    if (!trusted.has(id)) {
      unknownTargets++
      continue
    }
    if (seenTargets.has(id)) duplicateTargets.add(id)
    seenTargets.add(id)
  }
  const list = (ids: Set<string>) => {
    const shown = [...ids].slice(0, 2).map((id) =>
      JSON.stringify(id.length > 32 ? `${id.slice(0, 32)}[truncated]` : id),
    )
    return `[${shown.join(',')}]${ids.size > shown.length ? `(+${ids.size - shown.length} more)` : ''}`
  }
  const details = [
    ...(unexpected.size ? [`unexpectedPageIds=${list(unexpected)}`] : []),
    ...(missing.size ? [`missingPageIds=${list(missing)}`] : []),
    ...(duplicates.size ? [`duplicatePageIds=${list(duplicates)}`] : []),
    ...(duplicateTargets.size ? [`duplicateTargetIds=${list(duplicateTargets)}`] : []),
    ...(unknownPages ? [`unknownPageIdCount=${unknownPages}`] : []),
    ...(unknownTargets ? [`unknownTargetIdCount=${unknownTargets}`] : []),
  ].join('; ')
  const prefix = `${reason}. `
  const guidance = ' Resubmit a scene-patch whose slides match targetSlideIds exactly.'
  const budget = 512 - prefix.length - guidance.length
  const bounded = details.length <= budget ? details : `${details.slice(0, budget - 11)}[truncated]`
  return `${prefix}${bounded}${guidance}`
}

export function readNativePresentationPatchCandidate(
  lifecycle: PresentationLifecycle,
  store: PresentationControlStore,
  input: PresentationToolInputMap['ppt_patch_scene'],
  context: PresentationContext,
): {
  draft: PresentationDraft
  scene: SceneNativeResult['scene']
  textCorrections: ReturnType<typeof bindRequiredSceneText>['corrections']
} {
    const draft = lifecycle.getDraft(context, input.draftId)
    if (
      !/^(0|[1-9][0-9]{0,14})$/.test(input.expectedDraftRevision) ||
      draft.revision !== Number(input.expectedDraftRevision)
    )
      throw new RuntimeError('REVISION_CONFLICT', 'The generation draft changed before patching')
    if (draft.mode !== 'new')
      throw new RuntimeError(
        'CAPABILITY_UNSUPPORTED',
        'Arbitrary existing presentations require native operations',
      )
    const native = store.get<NativeRecord>('native-artifacts', draft.nativeRef)
    if (
      !native ||
      native.rootTaskId !== context.rootTaskId ||
      native.draftId !== draft.draftId
    )
      throw new RuntimeError('CAPABILITY_DENIED', 'No generated native artifact belongs to this draft')
    let baseScene: SceneNativeResult['scene']
    if (native.scene) {
      if (input.baseSceneResourceId)
        throw new RuntimeError('INVALID_ARGUMENT', 'Omit baseSceneResourceId after the first compilation; patches use the current compiled Scene')
      baseScene = native.scene
    } else {
      if (draft.revision !== 0 || draft.subject || draft.compiledSlideIds.length)
        throw new RuntimeError('CAPABILITY_DENIED', 'The current compiled Scene is unavailable for this draft')
      if (!input.baseSceneResourceId)
        throw new RuntimeError(
          'NOT_COMPILED',
          'Before the first compilation, retry ppt_patch_scene with baseSceneResourceId set to the resourceId returned by draft_put_json(kind=scene); alternatively store the complete corrected Scene and validate it again.',
        )
      const candidate = lifecycle.readJson(context, input.baseSceneResourceId)
      if (candidate.kind !== 'scene')
        throw new RuntimeError('INVALID_RESOURCE_KIND', 'baseSceneResourceId must identify a complete Scene resource')
      const content = candidate.content
      if (
        !content || typeof content !== 'object' || Array.isArray(content) ||
        !Array.isArray(content.slides) ||
        content.slides.some((page) => !page || typeof page !== 'object' || Array.isArray(page) || typeof page.id !== 'string')
      )
        throw new RuntimeError('INVALID_SCENE', 'The base Scene needs a slides array with stable page IDs before a page patch can be merged')
      baseScene = content as unknown as SceneNativeResult['scene']
    }
    const resource = lifecycle.readJson(context, input.patchResourceId)
    if (
      resource.kind !== 'scene-patch' ||
      !resource.content ||
      typeof resource.content !== 'object' ||
      Array.isArray(resource.content)
    )
      throw new RuntimeError(
        'INVALID_ARGUMENT',
        scenePatchFormatMessage('Expected a scene-patch resource.', resource.content),
        'may-have-occurred',
      )
    const patch = resource.content as { [key: string]: unknown }
    if (
      patch.schemaVersion !== 'neuprose-scene-patch/1.0' ||
      Object.keys(patch).some((key) => key !== 'schemaVersion' && key !== 'slides') ||
      !Array.isArray(patch.slides)
    )
      throw new RuntimeError(
        'INVALID_ARGUMENT',
        scenePatchFormatMessage(
          'Patch must contain only schemaVersion and replacement slides.',
          patch,
        ),
        'may-have-occurred',
      )
    const targets = new Set(input.targetSlideIds)
    const replacements = new Map<string, SceneNativeResult['scene']['slides'][number]>()
    for (const value of patch.slides) {
      if (
        !value ||
        typeof value !== 'object' ||
        Array.isArray(value) ||
        typeof (value as { id?: unknown }).id !== 'string'
      )
        throw new RuntimeError('INVALID_ARGUMENT', 'Each replacement page requires its stable slide ID')
      const page = value as SceneNativeResult['scene']['slides'][number]
      if (!targets.has(page.id) || replacements.has(page.id))
        throw new RuntimeError('RANGE_DENIED', scenePatchRangeMessage(
          'Replacement pages must match the exact requested targets',
          input.targetSlideIds, patch.slides, draft.orderedSlideIds,
        ))
      replacements.set(page.id, page)
    }
    if (
      !targets.size ||
      targets.size !== input.targetSlideIds.length ||
      replacements.size !== targets.size ||
      input.targetSlideIds.some((id) => !draft.orderedSlideIds.includes(id))
    )
      throw new RuntimeError('RANGE_DENIED', scenePatchRangeMessage(
        'Patch targets must match the exact generated page set',
        input.targetSlideIds, patch.slides, draft.orderedSlideIds,
      ))
    const plan = lifecycle.getPlan(context, draft.planId)
    const ledger = plan.ledger as unknown as TrustedLedger
    const bound = bindRequiredSceneText(
      bindSceneSourceAliases({
        ...baseScene,
        slides: baseScene.slides.map((page) => replacements.get(page.id) ?? page),
      }, ledger),
      ledger,
    )
    const merged = parseScene(
      bound.content,
      ledger,
    )
    return { draft, scene: merged, textCorrections: bound.corrections }
}

export function createNativePresentationPatchCallback(
  lifecycle: PresentationLifecycle,
  store: PresentationControlStore,
): (
  input: PresentationToolInputMap['ppt_patch_scene'],
  context: PresentationContext,
) => Promise<unknown> {
  return async (input, context) => {
    const { draft, scene: merged, textCorrections } =
      readNativePresentationPatchCandidate(lifecycle, store, input, context)
    const proposal = await lifecycle.putJson(
      { ...context, operationKey: `${context.operationKey}:patched-scene` },
      'scene',
      merged as unknown as Parameters<PresentationLifecycle['putJson']>[2],
    )
    const result = await lifecycle.compile(
      { ...context, operationKey: `${context.operationKey}:compile-patch` },
      draft.draftId,
      draft.revision,
      proposal.resourceId,
      input.targetSlideIds,
    )
    return {
      ...result,
      sceneResourceId: proposal.resourceId,
      textCorrections,
      ...(textCorrections.length ? {
        textCorrectionDetail: REQUIRED_SCENE_TEXT_CORRECTION_DETAIL,
      } : {}),
    }
  }
}
