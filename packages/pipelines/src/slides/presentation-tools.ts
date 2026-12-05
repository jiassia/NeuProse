import {
  PresentationLifecycle,
  PresentationLifecycleError,
  type PresentationContext,
  type PresentationDraft,
  type PresentationJson,
  type RegisteredPresentationPlan,
} from './presentation-lifecycle'
import {
  describeRequiredElements,
  ledgerHash,
  parseScene,
  SceneValidationError,
  type TrustedLedger,
} from './scene-contract'

export interface PresentationRuntimeContext {
  readonly runId: string
  readonly sessionId: string
  readonly signal: AbortSignal
  readonly operationKey?: string
  readonly toolCallId?: string
}
export interface PresentationToolDefinition<C extends PresentationRuntimeContext> {
  readonly name: PresentationToolName
  readonly description: string
  readonly inputSchema: Record<string, unknown>
  readonly effect: 'read' | 'write'
  execute(input: Record<string, unknown>, context: C): Promise<unknown>
}
type InspectLayer = 'draft-native' | 'live-native' | 'saved-file'
export interface PresentationToolInputMap {
  draft_put_json: {
    kind: 'plan-proposal' | 'ledger-proposal' | 'scene' | 'scene-patch' | 'object-plan' | 'review'
    content: Record<string, PresentationJson>
    draftId?: string
  }
  models_capabilities: { workspaceId: string }
  office_get_context: { workspaceId: string }
  office_read: { sourceResourceId: string; range: { offset?: number; limit?: number } }
  office_find: { query: string; sourceResourceIds: string[] }
  assets_resolve: { resourceIds: string[] }
  image_generate:
    | {
        planId: string
        slideId?: string
        purpose: 'mockup'
        specification: {
          prompt: string
          auditMockup?: boolean

          referenceImageResourceIds?: string[]
        }
      }
    | {
        planId: string
        slideId?: string
        purpose: 'asset'
        specification: {
          prompt: string
          referenceImageResourceIds?: string[]
          transparent?: boolean
          aspectRatio?: string
        }
      }
  image_describe: { imageResourceId: string; planId: string; slideId: string }
  ppt_register_plan: { proposalResourceId: string }
  ppt_create_draft: { planId: string; mode: 'new' | 'modify'; targetWorkspaceId?: string }
  ppt_validate_scene: { draftId: string; sceneResourceId: string }
  ppt_measure_layout:
    | { draftId: string; sceneResourceId: string; targetSlideIds?: string[] }
    | {
        draftId: string
        expectedDraftRevision: string
        patchResourceId: string
        targetSlideIds: string[]
        baseSceneResourceId?: string
      }
  ppt_compile_scene: {
    draftId: string
    sceneResourceId: string
    targetSlideIds: string[]
    expectedDraftRevision: string
  }
  ppt_render: { draftId: string; expectedDraftRevision: string; slideIds: string[] }
  ppt_inspect: { resourceId: string; slideIds: string[]; layer: InspectLayer }
  ppt_check: {
    draftId: string
    expectedDraftRevision: string
    scope: { kind: 'deck' } | { kind: 'pages'; slideIds: string[] }
  }
  ppt_patch_scene: {
    draftId: string
    expectedDraftRevision: string
    patchResourceId: string
    targetSlideIds: string[]

    baseSceneResourceId?: string
  }
  ppt_publish_draft: {
    draftId: string
    expectedDraftRevision: string
    slideIds: string[]
    validationReceiptId: string
  }
  ppt_finalize: { draftId: string; expectedDraftRevision: string; attestationId: string }
  office_save: { workspaceId: string; expectedRevision: string; destinationResourceId: string }
  ppt_read_notes: { resourceId: string; slideIds: string[]; layer: InspectLayer; targetMinutes?: number }
}
export type PresentationToolName = keyof PresentationToolInputMap

export const REQUIRED_SCENE_TEXT_CORRECTION_DETAIL =
  'The host replaced all text runs in the listed required elements with the trusted exact wording; any extra content inside those elements was removed. Keep each required wording unchanged. Put supplemental content in a separate native text element with its own unique ID, binding sourceIds and claimIds as appropriate. Re-measure the affected layout using sceneResourceId returned by ppt_patch_scene or resourceId returned by draft_put_json; compile any further changes as needed, then render and rerun QA.'

const OMIT_SCENE_PATCH_DRAFT_ID = "Omit draftId when calling draft_put_json with kind='scene-patch'."

export type PresentationCallbackName =
  | 'models_capabilities'
  | 'office_get_context'
  | 'office_read'
  | 'office_find'
  | 'assets_resolve'
  | 'image_generate'
  | 'image_describe'
  | 'ppt_validate_scene'
  | 'ppt_measure_layout'
  | 'ppt_render'
  | 'ppt_inspect'
  | 'ppt_patch_scene'
  | 'ppt_read_notes'
export type PresentationToolCallbacks<C extends PresentationRuntimeContext> = {
  [K in PresentationCallbackName]: (
    input: PresentationToolInputMap[K],
    context: PresentationContext,
    runtime: C,
  ) => Promise<unknown>
}
export interface PresentationToolsetOptions<C extends PresentationRuntimeContext> {
  readonly lifecycle: PresentationLifecycle

  progressiveNativeCompile?(runId: string): boolean

  bindContext(
    runtime: C,
    tool: PresentationToolName,
    input: Readonly<Record<string, unknown>>,
  ): PresentationContext

  authorize(
    context: PresentationContext,
    tool: PresentationToolName,
    input: Readonly<Record<string, unknown>>,
    runtime: C,
  ): void
  readonly callbacks?: Partial<PresentationToolCallbacks<C>>

  resolveTarget?(
    context: PresentationContext,
    workspaceId: string,
    runtime: C,
    expectedRevision?: string,
    destinationResourceId?: string,
  ): Promise<{ draftId: string; revision: number; baseRevision?: string }>
}

type Schema = Record<string, unknown>
const identity: Schema = {
  type: 'string',
  minLength: 1,
  maxLength: 128,
  pattern: '^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$',
}
const revision: Schema = {
  type: 'string',
  minLength: 1,
  maxLength: 16,
  pattern: '^(0|[1-9][0-9]{0,14})$',
}
const ids: Schema = {
  type: 'array',
  items: identity,
  minItems: 1,
  maxItems: 200,
  uniqueItems: true,
}
const object: Schema = { type: 'object', additionalProperties: true }
const enumeration = (...values: string[]): Schema => ({ type: 'string', enum: values })
const exact = (properties: Record<string, Schema>, optional: string[] = []): Schema => ({
  type: 'object',
  properties,
  required: Object.keys(properties).filter((key) => !optional.includes(key)),
  additionalProperties: false,
})
const commonDraft = { draftId: identity, expectedDraftRevision: revision }
const inspect = {
  resourceId: {
    ...identity,
    description:
      'For live-native, use an authorized workspaceId or a draftId belonging to this task, never a documentId. For draft-native, use the host draftId or nativeRef. For saved-file, use office_get_context.destinationResourceId.',
  },
  slideIds: {
    ...ids,
    description:
      'Use the actual slide IDs returned for the selected layer: native stable slide IDs or the draft plan semantic slide IDs, as applicable. Do not guess IDs from page numbers.',
  },
  layer: {
    ...enumeration('draft-native', 'live-native', 'saved-file'),
    description:
      'draft-native reads an isolated host draft; live-native reads the authorized current native workspace or task draft target; saved-file reads the approved saved artifact identified by the context destinationResourceId.',
  },
}
const schemas: Record<PresentationToolName, Schema> = {
  draft_put_json: exact(
    {
      kind: enumeration(
        'plan-proposal',
        'ledger-proposal',
        'scene',
        'scene-patch',
        'object-plan',
        'review',
      ),
      content: object,
      draftId: {
        ...identity,
        description:
          'For kind=scene, identify the draft returned by ppt_create_draft. May be omitted only when this task has exactly one active draft. Do not use for other resource kinds.',
      },
    },
    ['draftId'],
  ),
  models_capabilities: exact({ workspaceId: identity }),
  office_get_context: exact({ workspaceId: identity }),
  office_read: exact({
    sourceResourceId: identity,
    range: {
      ...exact(
        {
          offset: {
            type: 'integer',
            minimum: 0,
            maximum: Number.MAX_SAFE_INTEGER,
            default: 0,
            description:
              'Zero-based UTF-16 code-unit offset in the authorized source; defaults to 0.',
          },
          limit: {
            type: 'integer',
            minimum: 1,
            maximum: 128000,
            default: 32000,
            description: 'Maximum UTF-16 code units to return; defaults to 32000.',
          },
        },
        ['offset', 'limit'],
      ),
      description:
        'UTF-16 paging range. Only offset and limit are accepted; kind, start and count are not aliases.',
    },
  }),
  office_find: exact({
    query: { type: 'string', minLength: 1, maxLength: 10000 },
    sourceResourceIds: ids,
  }),
  assets_resolve: exact({ resourceIds: ids }),
  image_generate: exact(
    {
      planId: {
        ...identity,
        description:
          'Use the actual planId returned by ppt_register_plan. Reuse this same registered plan when interpreting the generated image.',
      },
      slideId: {
        ...identity,
        description:
          "Required for purpose=mockup: use this page's actual stable slide ID from the registered plan, and reuse it in image_describe. For purpose=asset, this optional ID only associates independent imagery with a planned page.",
      },
      purpose: {
        ...enumeration('mockup', 'asset'),
        description:
          'mockup generates a full-page layout reference. It counts toward page reference coverage only after image_describe host-registers it for the same planId and slideId. asset generates an independent illustration or background and does not count toward page reference coverage.',
      },
      specification: {
        ...exact(
          {
            prompt: {
              type: 'string',
              minLength: 1,
              maxLength: 16000,
              pattern: '\\S',
              description: 'Nonempty image instructions. The host selects the configured model route.',
            },
            referenceImageResourceIds: {
              ...ids,
              maxItems: 4,
              description:
                'Up to four actual resource IDs from this task and plan (for purpose=mockup: style-anchor representative slides or task assets to lock deck visual consistency; for purpose=asset: confirmed preview pages or task images). The host verifies and sends their actual image bytes.',
            },
            auditMockup: {
              type: 'boolean',
              description: 'Mockup only. Describe and aesthetically audit the actual page as soon as it is generated. Use in parallel page calls to avoid a separate vision turn.',
            },
            transparent: {
              type: 'boolean',
              description:
                'Only for purpose=asset. Request an independent image with a transparent background; provider support varies.',
            },
            aspectRatio: {
              ...enumeration('1:1', '4:3', '16:9', '9:16', '3:4', '2:3', '3:2', 'auto'),
              description: 'Only for purpose=asset. If omitted, use the plan canvas ratio.',
            },
          },
          ['referenceImageResourceIds', 'auditMockup', 'transparent', 'aspectRatio'],
        ),
        description:
          'Mockups accept prompt and optional auditMockup and style-anchor referenceImageResourceIds (transparent/aspectRatio are host-locked to the plan canvas). Independent assets may also use transparent and aspectRatio. Do NOT put prompt or referenceImageResourceIds at the top level; both belong inside specification. Never substitute a textual description for actual image references.',
      },
    },
    ['slideId'],
  ),
  image_describe: exact({
    imageResourceId: {
      ...identity,
      description:
        'Use the actual authorized image resource ID. To register a generated PPT page reference, use the resourceId from image_generate with purpose=mockup.',
    },
    planId: {
      ...identity,
      description: 'Use the same registered planId as the page mockup generation call.',
    },
    slideId: {
      ...identity,
      description: 'Use the same actual planned page ID as the page mockup generation call.',
    },
  }),
  ppt_register_plan: exact({ proposalResourceId: identity }),
  ppt_create_draft: exact(
    { planId: identity, mode: enumeration('new', 'modify'), targetWorkspaceId: identity },
    ['targetWorkspaceId'],
  ),
  ppt_validate_scene: exact({ draftId: identity, sceneResourceId: identity }),
  ppt_measure_layout: exact(
    {
      draftId: identity,
      sceneResourceId: identity,
      expectedDraftRevision: revision,
      patchResourceId: identity,
      targetSlideIds: ids,
      baseSceneResourceId: {
        ...identity,
        description: 'Only for a patch against an uncompiled draft: the complete provisional Scene.',
      },
    },
    ['sceneResourceId', 'expectedDraftRevision', 'patchResourceId', 'targetSlideIds', 'baseSceneResourceId'],
  ),
  ppt_compile_scene: exact({ ...commonDraft, sceneResourceId: identity, targetSlideIds: ids }),
  ppt_render: exact({ ...commonDraft, slideIds: ids }),
  ppt_inspect: exact(inspect),
  ppt_check: exact({
    ...commonDraft,
    scope: {
      oneOf: [
        exact({ kind: { const: 'deck' } }),
        exact({ kind: { const: 'pages' }, slideIds: ids }),
      ],
    },
  }),
  ppt_patch_scene: exact(
    {
      ...commonDraft,
      patchResourceId: identity,
      targetSlideIds: ids,
      baseSceneResourceId: {
        ...identity,
        description: 'Before the first compilation, pass the resourceId of the complete Scene being repaired. Omit for an already-compiled draft.',
      },
    },
    ['baseSceneResourceId'],
  ),
  ppt_publish_draft: exact({
    ...commonDraft,
    slideIds: ids,
    validationReceiptId: {
      ...identity,
      description:
        'For draft mode=new, use ppt_check.receiptResourceId, not attestationId. For draft mode=modify, use ppt_finalize.receiptId. These proof identifiers are not interchangeable.',
    },
  }),
  ppt_finalize: exact({ ...commonDraft, attestationId: identity }),
  office_save: exact({
    workspaceId: identity,
    expectedRevision: {
      type: 'string', minLength: 1, maxLength: 128,
      description: 'After publishing, call office_get_context immediately before saving and copy its current native revision exactly. This is not the draft revision or Scene hash.',
    },
    destinationResourceId: identity,
  }),
  ppt_read_notes: exact({ ...inspect, targetMinutes: { type: 'number', minimum: 1 / 60, maximum: 1440 } }, ['targetMinutes']),
}
const descriptions: Record<PresentationToolName, string> = {
  draft_put_json:
    'Store a bounded JSON proposal in this task and return its real provisional resource identity. For kind=scene, create the draft first and provide its draftId when the task has more than one active draft. The presentation host binds ledgerRef, sources, claims and datasets from that draft’s verified plan; these four root fields may be omitted and any supplied values are replaced. Keep page, object, text and claim references accurate: the complete Scene still undergoes contract and trusted-content validation. For exact-text objects, keep their trusted wording unchanged and put supplemental content in a separate native text element with its own unique ID and appropriate sourceIds/claimIds; otherwise the host replaces all runs in the required object with the trusted wording. Use the returned scene resource for validation, measurement and compilation.',
  models_capabilities:
    'Read configured text, vision, image and native tool capabilities without billable probes.',
  office_get_context: 'Read the authorized live document context and native revision.',
  office_read: 'Read an authorized source snapshot or live range; preserve its provenance.',
  office_find: 'Search explicitly authorized source resources.',
  assets_resolve: 'Resolve authorized assets and their actual identity, MIME, size and hashes.',
  image_generate:
    'Generate a budgeted full-page reference with purpose=mockup and the actual planId/slideId, or independent imagery with purpose=asset. For multi-page decks, anchor consistent visual style across slides by passing approved representative page resource IDs in specification.referenceImageResourceIds (up to four same-task/same-plan resources). Constrain mockups, including decoration and chart palettes, to this plan, its designSpec, current native capabilities and authorized independent assets; do not invent unplanned assets or assume glow, arc, gradient-curve or multicolor single-series bar support. Explicitly requested authorized independent image assets remain valid. Native tables support body color/fill, headerColor/headerFill and borderColor with positive borderWidthPt defaulting to 1 pt; do not invent arbitrary per-row styles or border presets. Optional table.verticalAlign sets all cell text to top, middle or bottom; omitted keeps the top default. For bar charts only, categoryAxisReversed changes display order without reordering source data. Select optional titles, axis titles and dataLabels from actual requirements and the reference rather than adding extra labels. Correct incompatible or low-aesthetic mockups within existing image budgets and describe/register the actual replacement before using it. Only host-registered mockups count toward page reference coverage. For parallel mockups use specification.auditMockup=true to chain image_describe after generation for each page; otherwise describe each returned resource in parallel. Optional transparent and aspectRatio apply only to assets. Model routing remains host-controlled.',
  image_describe:
    'Use the configured vision provider to interpret and aesthetically review an authorized image. Returns purpose, aestheticReview (when inspecting pre-approval mockups: straight-on framing, text legibility, contrast, whitespace, anti-slop quality and style consistency) and the trusted host referenceRegistered status. If aestheticReview.passed is false, refine the prompt using regenerateHint and regenerate within budget. Interpretation success alone does not establish page reference coverage; only referenceRegistered=true does. Independent assets do not count as page mockups.',
  ppt_register_plan:
    'Ask the host to ground a plan proposal and fix its ledger and required QA policy. Before registration, choose the exact text intended to appear: for a Markdown heading, normally register its visible heading text as an exact source substring (for example, source "## 三阶段演进路线" and claim text "三阶段演进路线"). If the user explicitly requires literal Markdown markers, include and preserve those exact characters. The host does not silently remove markers or rewrite required text. Before registration, represent each header or data row with its own claim and explicit tableRow:{tableId,rowIndex}, using the actual office_get_context.sourceTables record and an exact admitted row excerpt. Rows of the same source table on the same page share the returned native table elementId. Omitting tableRow fixes an exact-text requirement. For cards or badges pairing a large hero KPI/quarter label with a smaller caption (for example "62%" + "端到端周期缩短", or "Q2" + "视觉引擎升级"), split them into SEPARATE atomic claims rather than joining them into one string so 1:1 typographic hierarchy stays clean without overlapping or duplicated text. If that representation is wrong, store a new plan-proposal with draft_put_json, register it again, create its draft and rebuild the complete Scene from the new trustedPlan; old plan references and QA do not automatically apply. Re-measure affected pages after changes. A new plan does not retire old drafts or guarantee same-run completion.',
  ppt_create_draft:
    'Create an isolated native draft for a registered plan. Use mode="new" to create the deck draft for a plan (including replacing the current presentation or continuing after an editable sample preview). Before creating the full draft, use slides_read when available to inspect the approved native sample’s editable content and placement. Reconstruct the corresponding planned page as editable Scene objects with the approved hierarchy and composition as closely as supported; do not assume the sample transfers automatically, and respect the trusted plan and any later user changes. Use mode="modify" only after a target workspace draft already exists for this task. Reuse the existing draft when correcting a Scene for the same registered plan; validation failure alone does not require another draft.',
  ppt_validate_scene:
    'Validate a task scene resource against the immutable host ledger and native capabilities. An exact-text requirement must be a text element at the returned requirements.elementId; requirementId is not elementId. For type failures, compare expectedType and actualType and correct the identified element; a type failure is not a font diagnosis. Never turn an exact-text fact ID into a table or change only the Scene ledger mirror to select tableRow. A different representation requires a newly registered plan and a complete Scene rebuilt from its trustedPlan.',
  ppt_measure_layout:
    'After a successful ppt_patch_scene, pass its returned merged sceneResourceId with draftId and optional targetSlideIds; do not pass a scene-patch resource as sceneResourceId because it is not a complete Scene. ' +
    'Before committing a page repair, instead pass draftId, expectedDraftRevision, patchResourceId and targetSlideIds (and baseSceneResourceId only for an uncompiled draft). The host merges and measures the actual candidate without changing the draft or using a repair round. Inspect each finding and its sceneElementRefs for both involved Scene element IDs; correct unintended overlaps before applying that same patch at the same revision. Candidate measurements are not a compiled draft, pixel render or visual QA pass. ' +
    'Precompile measurement also reports advisory cjk_orphan_wrap warnings for short CJK tails caused by automatic wrapping; widen the textbox or choose an intentional phrase break where allowed. These warnings are not a render QA gate. ' +
    'Measure layout with actual fonts before native compilation. A completed call is not a QA pass: inspect fontCheck.status, glyphCheck.status, glyphCheck.complete and every page finding. If glyphCheck fails, its replacements list contains installed families verified against every affected character and style; follow its next instruction before compiling. A required font must not be silently replaced. For a font not required by the user or template, use the verified replacementFamily to update supported Scene tokens and text font fields. An actual resolvedFamily returned by host font QA identifies the underlying face, which may have an alias; use the tested replacementFamily as the Scene value. Read the current chart contract for chart.fontSizePt/fontFamily; omitted chart typography defaults use Scene body tokens. Verify actual table and chart fonts, record the choice, then remeasure, recompile, render and rerun QA. A substitution does not certify the original family. A missing required font must remain a reported limitation; never silently replace it.',
  ppt_compile_scene:
    'Compile exactly the requested stable pages into the isolated native draft. For the initial native deck, compile the first page alone so its real preview appears; then compile remaining pages in sequential groups of at most 8 in plan order, using the preceding returned draft revision for each group. A state=needs-sequential-compile response is a no-op: no page was compiled or validated. Follow its next instruction with fresh calls and keep all deferredSlideIds pending until compiled. Multi-page shared-style changes and later repairs are allowed. Only a complete kind=scene resource is accepted; send scene-patch resources through ppt_patch_scene instead. Use the actual repaired candidate sceneResourceId after validation. If one field fails, correct that candidate while preserving its other layout repairs; do not fall back to the old failed Scene and claim the repairs were applied. For a complete kind=scene candidate, compare the returned subject.sceneHash with the candidate resource sha256 and the failed QA subject.sceneHash. A scene-patch wrapper sha256 is not the merged Scene hash: track its actual patchResourceId, returned draftId/revision, native readback and new QA subject instead. Recompiling the same sceneHash under a new draft revision does not establish a repair; a changed Scene hash alone is not visual QA passed.',
  ppt_render:
    'Render requested native draft pages at the expected revision and inspect every returned check. If glyph-coverage fails, follow fontRepair: use only a verified replacement when the original family is not required, revise the complete Scene and remeasure it. A failed visual-review in checks is real QA feedback that can start a repair cycle; successful pixel rendering alone is not QA passed. Reuse the existing draft for actual Scene changes, then validate, measure, compile, render and run ppt_check for a current proof within existing budgets.',
  ppt_inspect:
    'Read actual native objects from the specified authorized draft, live document or saved file.',
  ppt_check:
    'Run host QA and issue a version-bound page or deck attestation. A completed call can return failed QA. Inspect status, every requiredCheckIds entry and unresolvedRequirementIds; image-guided policy currently requires 13 checks. Repair actionable failures within the existing host and task budgets using a local patch or new Scene, then obtain fresh validation, measurement, compilation, render and QA evidence. Do not end with a failure summary while a supported repair remains within budget. Never downgrade required checks or count precompile schema corrections as completed QA repair rounds.',
  ppt_patch_scene:
    'A successful patch already compiles its target pages and returns the merged sceneResourceId when the host can verify its identity and hash. Check textCorrections: the host replaces all runs of each listed exact-text object, including appended prose, with its trusted wording. Keep the required wording unchanged and add any supplemental content in a separate native text object with its own unique ID and appropriate sourceIds/claimIds. Use the returned sceneResourceId for remeasurement, not patchResourceId; then render and rerun QA at the returned revision without recompiling an unchanged scene. ' +
    'Before committing a repair, call ppt_measure_layout with this patchResourceId, targetSlideIds, draftId and expectedDraftRevision to inspect the uncommitted candidate and fix unintended geometry findings without using a repair round. ' +
    'Apply a bounded scene proposal to named draft pages while preserving all other pages. Read the public scene-patch contract with ppt_get_contract kind=scene-patch before storing the proposal. Use its exact wrapper: schemaVersion=neuprose-scene-patch/1.0 and slides containing complete repaired SceneSlide objects whose IDs match targetSlideIds exactly (one slide for a single-slide repair; extra slides cause RANGE_DENIED); do not pass a full Scene or bare partial elements as the patch content. Before the first compilation, also pass baseSceneResourceId from draft_put_json(kind=scene): the host merges and validates the complete candidate, compiles only the requested pages, and returns the merged sceneResourceId for compiling remaining pages. Omit baseSceneResourceId once the draft has a compiled Scene. Each QA repair round requires an actual change followed by fresh QA evidence; the default is two rounds per page after initial failed QA, subject to existing host and global task budgets. Remeasure and recheck every page affected by shared font or theme changes; unchanged retries and precompile schema corrections are not QA repair rounds.',
  ppt_publish_draft:
    'Publish verified native draft pages through the live authority and return its commit receipt. For mode=new, validationReceiptId must be ppt_check.receiptResourceId, not attestationId; this places a preview in the live editor (draft.state="preview") and is NOT final completion or saving—always follow with ppt_finalize (using the passed whole-deck attestationId) and office_save when saving is requested. For mode=modify, pass ppt_finalize.receiptId.',
  ppt_finalize:
    'Mark the exact draft revision ready only with a current whole-deck host attestation whose status=passed and whose requiredCheckIds all have passed checks for every planned page. Required even after ppt_publish_draft(mode=new) preview commits before finishing or calling office_save. Never finalize a failed proof, even when scope=deck and its revision is current. Repair supported failures in the existing draft within existing budgets, then validate, measure, compile, render and run ppt_check to obtain a new current proof. Schema or font corrections made before the first visual QA feedback do not constitute a visual QA repair round.',
  office_save:
    'Save an authorized immutable revision to an authorized destination resource and return a save receipt. After publishing, immediately call office_get_context and copy its latest native revision exactly into expectedRevision; do not use the draft revision or Scene hash.',
  ppt_read_notes: 'Read native speaker notes and their page mapping. Set targetMinutes to estimate delivery time for the requested slides, identify missing scripts and find a candidate for shortening.',
}
const writes = new Set<PresentationToolName>([
  'draft_put_json',
  'image_generate',
  'ppt_register_plan',
  'ppt_create_draft',
  'ppt_compile_scene',
  'ppt_check',
  'ppt_patch_scene',
  'ppt_publish_draft',
  'ppt_finalize',
  'office_save',
])
function fail(code: string, message: string): never {
  throw new PresentationLifecycleError(code, message)
}
function missing(name: string): never {
  return fail('CAPABILITY_MISSING', `The host has not installed the ${name} capability`)
}

function jsonCopy(input: unknown, omitUndefined = false): unknown {
  let nodes = 0,
    bytes = 0
  const seen = new Set<object>()
  const visit = (value: unknown, depth: number): unknown => {
    if (depth > 32 || ++nodes > 200000)
      fail('INVALID_ARGUMENT', 'JSON nesting/node budget exceeded')
    if (value === null || typeof value === 'boolean') return value
    if (typeof value === 'string') {
      bytes += Buffer.byteLength(value)
      if (bytes > 8_000_000) fail('INVALID_ARGUMENT', 'JSON byte budget exceeded')
      return value
    }
    if (typeof value === 'number') {
      if (!Number.isFinite(value)) fail('INVALID_ARGUMENT', 'Numbers must be finite')
      return value
    }
    if (typeof value !== 'object') fail('INVALID_ARGUMENT', 'Only JSON data is accepted')
    if (seen.has(value)) fail('INVALID_ARGUMENT', 'Cyclic JSON is not accepted')
    seen.add(value)
    let result: unknown
    if (Array.isArray(value)) {
      if (Object.getPrototypeOf(value) !== Array.prototype)
        fail('INVALID_ARGUMENT', 'Non-JSON array')
      const out: unknown[] = []
      for (let i = 0; i < value.length; i++) {
        const property = Object.getOwnPropertyDescriptor(value, String(i))
        if (!property || !('value' in property))
          fail('INVALID_ARGUMENT', 'Sparse arrays and accessors are not JSON')
        out.push(visit(property.value, depth + 1))
      }
      if (Object.keys(value).some((key) => !/^\d+$/.test(key) || Number(key) >= value.length))
        fail('INVALID_ARGUMENT', 'Non-JSON array property')
      result = out
    } else {
      if (
        Object.getPrototypeOf(value) !== Object.prototype &&
        Object.getPrototypeOf(value) !== null
      )
        fail('INVALID_ARGUMENT', 'Non-JSON object')
      const out: Record<string, unknown> = Object.create(null)
      for (const key of Object.keys(value)) {
        bytes += Buffer.byteLength(key)
        const property = Object.getOwnPropertyDescriptor(value, key)
        if (!property || !('value' in property)) fail('INVALID_ARGUMENT', 'Accessors are not JSON')
        if (omitUndefined && property.value === undefined) continue
        out[key] = visit(property.value, depth + 1)
      }
      result = out
    }
    seen.delete(value)
    return result
  }
  const result = visit(input, 0)
  if (Buffer.byteLength(JSON.stringify(result)) > 8_000_000)
    fail('INVALID_ARGUMENT', 'JSON byte budget exceeded')
  return result
}
function validate(input: unknown, schema: Schema, path = '$'): void {
  if (schema.oneOf) {
    let matches = 0
    for (const variant of schema.oneOf as Schema[]) {
      try {
        validate(input, variant, path)
        matches++
      } catch (error) {
        if (!(error instanceof PresentationLifecycleError)) throw error
      }
    }
    if (matches !== 1) fail('INVALID_ARGUMENT', `${path}: invalid scope variant`)
    return
  }
  if ('const' in schema && input !== schema.const)
    fail('INVALID_ARGUMENT', `${path}: invalid literal`)
  if (schema.enum && !(schema.enum as unknown[]).includes(input))
    fail('INVALID_ARGUMENT', `${path}: invalid enum`)
  const type = input === null ? 'null' : Array.isArray(input) ? 'array' : typeof input
  if (
    schema.type &&
    schema.type !== type &&
    !(schema.type === 'integer' && typeof input === 'number' && Number.isSafeInteger(input))
  )
    fail('INVALID_ARGUMENT', `${path}: expected ${String(schema.type)}`)
  if (typeof input === 'number') {
    if (typeof schema.minimum === 'number' && input < schema.minimum)
      fail('INVALID_ARGUMENT', `${path}: value is below minimum`)
    if (typeof schema.maximum === 'number' && input > schema.maximum)
      fail('INVALID_ARGUMENT', `${path}: value exceeds maximum`)
  }
  if (typeof input === 'string') {
    if (typeof schema.minLength === 'number' && input.length < schema.minLength)
      fail('INVALID_ARGUMENT', `${path}: empty string`)
    if (typeof schema.maxLength === 'number' && input.length > schema.maxLength)
      fail('INVALID_ARGUMENT', `${path}: string exceeds limit`)
    if (schema.pattern && !new RegExp(String(schema.pattern)).test(input))
      fail('INVALID_ARGUMENT', `${path}: invalid identity/revision`)
  }
  if (Array.isArray(input)) {
    if (typeof schema.minItems === 'number' && input.length < schema.minItems)
      fail('INVALID_ARGUMENT', `${path}: empty selection`)
    if (typeof schema.maxItems === 'number' && input.length > schema.maxItems)
      fail('INVALID_ARGUMENT', `${path}: selection exceeds limit`)
    if (schema.uniqueItems && new Set(input).size !== input.length)
      fail('INVALID_ARGUMENT', `${path}: duplicate identities`)
    if (schema.items)
      input.forEach((value, index) => validate(value, schema.items as Schema, `${path}[${index}]`))
  }
  if (input && typeof input === 'object' && !Array.isArray(input)) {
    const obj = input as Record<string, unknown>,
      properties = (schema.properties ?? {}) as Record<string, Schema>
    for (const key of (schema.required ?? []) as string[])
      if (!Object.hasOwn(obj, key)) fail('INVALID_ARGUMENT', `${path}: missing ${key}`)
    for (const [key, value] of Object.entries(obj)) {
      if (Object.hasOwn(properties, key)) validate(value, properties[key], `${path}.${key}`)
      else if (schema.additionalProperties === false)
        fail('INVALID_ARGUMENT', `${path}: unknown field ${key}`)
    }
  }
}
function numberRevision(value: string): number {
  const parsed = Number(value)
  if (!Number.isSafeInteger(parsed) || parsed < 0)
    fail('INVALID_ARGUMENT', 'Invalid draft revision')
  return parsed
}
function planRef(plan: RegisteredPresentationPlan) {
  return {
    planId: plan.planId,
    planHash: plan.planHash,
    ledgerId: plan.ledgerId,
    ledgerRevision: plan.ledgerRevision,
    ledgerHash: plan.ledgerHash,
    policyHash: plan.policyHash,
    capabilityHash: plan.capabilityHash,
  }
}

export function createPresentationToolset<C extends PresentationRuntimeContext>(
  options: PresentationToolsetOptions<C>,
): PresentationToolDefinition<C>[] {
  const lifecycle = options.lifecycle
  const projectDraft = (ctx: PresentationContext, draft: PresentationDraft) => {
    const getter = (
      lifecycle as PresentationLifecycle & {
        getPlan?: (context: PresentationContext, id: string) => RegisteredPresentationPlan
      }
    ).getPlan
    if (!getter) missing('plan_read')
    return {
      draftId: draft.draftId,
      revision: String(draft.revision),
      state: draft.state,
      targetWorkspaceId: draft.targetWorkspaceId,
      plan: planRef(getter.call(lifecycle, ctx, draft.planId)),
      mode: draft.mode,
      ...(draft.baseRevision ? { baseRevision: draft.baseRevision } : {}),
      orderedSlideIds: [...draft.orderedSlideIds],
      visibleSlideIds: [...draft.visibleSlideIds],
    }
  }
  const callback = async <K extends PresentationCallbackName>(
    name: K,
    input: PresentationToolInputMap[K],
    ctx: PresentationContext,
    runtime: C,
  ): Promise<unknown> => {
    const fn = options.callbacks?.[name]
    if (!fn) missing(name)
    if ('planId' in input) lifecycle.getPlan(ctx, input.planId)
    if ('sceneResourceId' in input) {
      const resource = lifecycle.readJson(ctx, input.sceneResourceId)
      if (resource.kind !== 'scene')
        fail(
          'INVALID_RESOURCE_KIND',
          'Layout and validation require a complete scene proposal resource, not a scene-patch. After ppt_patch_scene, use its returned merged sceneResourceId.',
        )
    }
    if ('draftId' in input) {
      const draft = lifecycle.getDraft(ctx, input.draftId)
      if (
        'expectedDraftRevision' in input &&
        draft.revision !== numberRevision(input.expectedDraftRevision)
      )
        fail('REVISION_CONFLICT', 'The native draft revision changed')
      if ('slideIds' in input && input.slideIds.some((id) => !draft.orderedSlideIds.includes(id)))
        fail('INVALID_SCOPE', 'Requested pages must belong to the fixed draft plan')
      if (name === 'ppt_measure_layout' && 'sceneResourceId' in input &&
          'targetSlideIds' in input && input.targetSlideIds?.some((id) => !draft.orderedSlideIds.includes(id)))
        fail('INVALID_SCOPE', 'Requested pages must belong to the fixed draft plan')
    }
    const result = await fn(input, ctx, runtime)
    if (runtime.signal.aborted)
      fail('TASK_STOPPING', 'Task was cancelled while the host capability was running')
    return jsonCopy(result, true)
  }
  return (Object.keys(schemas) as PresentationToolName[]).map((name) => ({
    name,
    description: descriptions[name],
    inputSchema: structuredClone(schemas[name]),
    effect: writes.has(name) ? 'write' : 'read',
    async execute(raw: Record<string, unknown>, runtime: C): Promise<unknown> {
      const input = jsonCopy(raw) as Record<string, unknown>
      validate(input, schemas[name])
      if (name === 'ppt_measure_layout') {
        const hasScene = Object.hasOwn(input, 'sceneResourceId')
        const hasPatch = Object.hasOwn(input, 'patchResourceId')
        const hasRevision = Object.hasOwn(input, 'expectedDraftRevision')
        const hasTargets = Object.hasOwn(input, 'targetSlideIds')
        const hasBase = Object.hasOwn(input, 'baseSceneResourceId')
        if (
          (hasScene && (hasPatch || hasRevision || hasBase)) ||
          (!hasScene && (!hasPatch || !hasRevision || !hasTargets))
        )
          fail(
            'INVALID_ARGUMENT',
            'Measure either a complete sceneResourceId (optionally with targetSlideIds) or a patchResourceId with expectedDraftRevision and targetSlideIds; baseSceneResourceId is only accepted with a patch.',
          )
      }
      if (name === 'draft_put_json' && input.kind !== 'scene' && Object.hasOwn(input, 'draftId'))
        fail(
          'INVALID_ARGUMENT',
          '$.draftId is only accepted for kind=scene' +
            (input.kind === 'scene-patch' ? `. ${OMIT_SCENE_PATCH_DRAFT_ID}` : ''),
        )
      if (
        name === 'image_generate' &&
        input.purpose === 'mockup' &&
        Object.keys(input.specification as Record<string, unknown>).some(
          (key) => key !== 'prompt' && key !== 'referenceImageResourceIds' && key !== 'auditMockup',
        )
      )
        fail(
          'INVALID_ARGUMENT',
          '$.specification: mockups accept prompt, optional referenceImageResourceIds, and optional auditMockup only',
        )
      if (runtime.signal.aborted) fail('TASK_STOPPING', 'Task admission is closed')
      const ctx = Object.freeze({ ...options.bindContext(runtime, name, input) })
      if (
        !ctx.operationKey ||
        !ctx.runId ||
        ctx.runId !== runtime.runId ||
        !ctx.taskId ||
        !ctx.rootTaskId ||
        !ctx.authorizationBindingId ||
        !['root-coordinator', 'subagent'].includes(ctx.actor)
      )
        fail('INVALID_CONTEXT', 'A trusted runtime task binding is required')
      options.authorize(ctx, name, input, runtime)
      if (lifecycle.cancellationState(ctx.rootTaskId))
        fail('TASK_STOPPING', 'Task admission is closed')
      const data = input as unknown as PresentationToolInputMap[typeof name]
      switch (name) {
        case 'draft_put_json': {
          const p = data as PresentationToolInputMap['draft_put_json']
          if (p.kind !== 'scene') {
            return lifecycle.putJson(ctx, p.kind, p.content)
          }
          const contentKeys = Object.keys(p.content)
          if (contentKeys.length === 0) {
            fail('INVALID_ARGUMENT', '$.content requires at least 1 property')
          }
          let draft: PresentationDraft
          if (p.draftId) {
            draft = lifecycle.getDraft(ctx, p.draftId)
            if (draft.state === 'cancelled') {
              fail('DRAFT_REQUIRED', 'The selected draft is no longer active')
            }
          } else {
            const activeDrafts = lifecycle.listActiveDrafts(ctx)
            if (activeDrafts.length !== 1) {
              fail(
                'DRAFT_REQUIRED',
                'Create a draft first; if multiple drafts are active, specify its draftId',
              )
            }
            draft = activeDrafts[0]!
          }
          const plan = lifecycle.getPlan(ctx, draft.planId)
          const ledger = plan.ledger as unknown as TrustedLedger
          if (
            draft.plan.planId !== plan.planId ||
            draft.plan.planHash !== plan.planHash ||
            draft.plan.ledgerHash !== plan.ledgerHash ||
            draft.plan.policyHash !== plan.policyHash ||
            draft.plan.ledgerId !== plan.ledgerId ||
            draft.plan.ledgerRevision !== plan.ledgerRevision ||
            !ledger ||
            typeof ledger !== 'object' ||
            ledger.ledgerId !== plan.ledgerId ||
            ledger.revision !== plan.ledgerRevision ||
            ledgerHash(ledger) !== plan.ledgerHash
          ) {
            fail('RESOURCE_CORRUPT', 'Draft and verified plan no longer have the same ledger')
          }
          const boundContent: Record<string, PresentationJson> = {
            ...p.content,
            ledgerRef: {
              id: plan.ledgerId,
              revision: plan.ledgerRevision,
              sha256: plan.ledgerHash,
            },
            sources: structuredClone(ledger.sources) as unknown as PresentationJson,
            claims: structuredClone(ledger.claims) as unknown as PresentationJson,
            datasets: structuredClone(ledger.datasets) as unknown as PresentationJson,
          }
          const stored = await lifecycle.putJson(ctx, p.kind, boundContent)
          return {
            ...stored,
            sceneBinding: {
              draftId: draft.draftId,
              planId: plan.planId,
              ledgerId: plan.ledgerId,
              ledgerRevision: plan.ledgerRevision,
              ledgerHash: plan.ledgerHash,
              hostBoundFields: ['ledgerRef', 'sources', 'claims', 'datasets'],
              detail:
                'The host replaced these root fields with the verified plan. Page and object content remains subject to Scene validation.',
            },
          }
        }
        case 'ppt_register_plan': {
          const p = data as PresentationToolInputMap['ppt_register_plan']
          return planRef(await lifecycle.registerPlan(ctx, p.proposalResourceId))
        }
        case 'ppt_validate_scene': {
          const p = data as PresentationToolInputMap['ppt_validate_scene']
          const draft = lifecycle.getDraft(ctx, p.draftId),
            plan = lifecycle.getPlan(ctx, draft.planId),
            resource = lifecycle.readJson(ctx, p.sceneResourceId)
          if (resource.kind !== 'scene')
            fail(
              'INVALID_RESOURCE_KIND',
              'Scene validation requires a complete scene proposal resource, not a scene-patch. After ppt_patch_scene, use its returned merged sceneResourceId.',
            )
          let scene: ReturnType<typeof parseScene>
          try {
            scene = parseScene(resource.content, plan.ledger as unknown as TrustedLedger)
          } catch (error) {
            if (
              error instanceof SceneValidationError &&
              error.message.includes('Required native object missing')
            ) {
              const base = draft.compiledSlideIds.length === 0
                ? 'For this uncompiled draft, set baseSceneResourceId to the original sceneResourceId in both calls.'
                : 'For a compiled draft, omit baseSceneResourceId; patches use the current compiled Scene.'
              error.message +=
                ' Do not rerun ppt_validate_scene with the old sceneResourceId. ' +
                "Save complete repaired pages with draft_put_json({ kind: 'scene-patch', content: ... }). " +
                `${OMIT_SCENE_PATCH_DRAFT_ID} Then call ppt_measure_layout followed by ppt_patch_scene ` +
                `with the returned resourceId as patchResourceId, plus draftId, expectedDraftRevision and targetSlideIds. ${base} ` +
                "Alternatively, store a corrected complete Scene with draft_put_json({ kind: 'scene', content: ... }) and validate its new sceneResourceId."
            }
            throw error
          }
          const compilerValidation = options.callbacks?.ppt_validate_scene
            ? await callback('ppt_validate_scene', p, ctx, runtime)
            : {
                status: 'not-run',
                reason: 'The host has not installed native compiler capability validation',
              }
          return {
            valid: true,
            validationScope: 'scene-contract',
            schemaVersion: '2.0',
            sceneHash: resource.sha256,
            ledgerHash: plan.ledgerHash,
            slideIds: scene.slides.map((slide) => slide.id),
            compilerValidation,
          }
        }
        case 'ppt_create_draft': {
          const p = data as PresentationToolInputMap['ppt_create_draft']
          let baseRevision: string | undefined
          if (p.mode === 'modify') {
            if (!p.targetWorkspaceId)
              fail('INVALID_ARGUMENT', 'Modify mode requires targetWorkspaceId')
            if (!options.resolveTarget) missing('resolve_target')
            const target = await options.resolveTarget(ctx, p.targetWorkspaceId, runtime)
            baseRevision = target.baseRevision
            if (!baseRevision)
              fail('INVALID_CONTEXT', 'Host must bind the current live target revision')
          }
          const result = await lifecycle.createDraft(ctx, p.planId, {
            mode: p.mode,
            ...(p.targetWorkspaceId ? { targetWorkspaceId: p.targetWorkspaceId } : {}),
            ...(baseRevision ? { baseRevision } : {}),
          })
          const projected = projectDraft(ctx, result)
          if (p.mode !== 'new' && result.compiledSlideIds.length === result.orderedSlideIds.length)
            return projected

          const plan = lifecycle.getPlan(ctx, result.planId)
          return {
            ...projected,
            requiredElements: describeRequiredElements(plan.ledger as unknown as TrustedLedger, 160),
            next: 'Build Scene 2.0 from this plan. On each slideId, use every requiredElements entry with its exact elementId (e.g. fact:...) and elementType as elements[].id and elements[].type; do not invent substitute IDs. Every required element with elementType="text" and a fact:... elementId must be a standalone type="text" object in Scene.slides[].elements with exactly that id. An unbound table cell cannot replace it. For exact-text comparisons, build native shape card/column panels and give each required fact text its own non-overlapping slot; never overlay fact text on a table element. Include claimId in claimIds, use exact expectedText (full wording in the trusted plan claims), and respect minFontPt when provided. Store the complete Scene with draft_put_json(kind=scene), then pass the returned resourceId to ppt_validate_scene as sceneResourceId.',
          }
        }
        case 'ppt_compile_scene': {
          const p = data as PresentationToolInputMap['ppt_compile_scene']
          const result = options.progressiveNativeCompile?.(runtime.runId) === true
            ? await lifecycle.compile(
                ctx, p.draftId, numberRevision(p.expectedDraftRevision), p.sceneResourceId,
                p.targetSlideIds, { deferInitialBatch: true },
              )
            : await lifecycle.compile(
                ctx, p.draftId, numberRevision(p.expectedDraftRevision), p.sceneResourceId,
                p.targetSlideIds,
              )
          if (!('draft' in result)) return result
          return {
            ...result,
            draft: projectDraft(ctx, result.draft),
            subject: { ...result.subject, draftRevision: String(result.subject.draftRevision) },
          }
        }
        case 'ppt_check': {
          const p = data as PresentationToolInputMap['ppt_check']
          const result = await lifecycle.check(
            ctx,
            p.draftId,
            numberRevision(p.expectedDraftRevision),
            p.scope,
          )
          return {
            ...result,
            subject: { ...result.subject, draftRevision: String(result.subject.draftRevision) },
          }
        }
        case 'ppt_publish_draft': {
          const p = data as PresentationToolInputMap['ppt_publish_draft']
          const result = await lifecycle.publish(
            ctx,
            p.draftId,
            numberRevision(p.expectedDraftRevision),
            p.slideIds,
            p.validationReceiptId,
          )
          return { ...result, draft: projectDraft(ctx, result.draft) }
        }
        case 'ppt_finalize': {
          const p = data as PresentationToolInputMap['ppt_finalize']
          const result = await lifecycle.finalize(
            ctx,
            p.draftId,
            numberRevision(p.expectedDraftRevision),
            p.attestationId,
          )
          return { ...result, draft: projectDraft(ctx, result.draft) }
        }
        case 'ppt_patch_scene': {
          const p = data as PresentationToolInputMap['ppt_patch_scene']
          const before = lifecycle.getDraft(ctx, p.draftId),
            resource = lifecycle.readJson(ctx, p.patchResourceId)
          if (before.revision !== numberRevision(p.expectedDraftRevision))
            fail('REVISION_CONFLICT', 'The native draft revision changed')
          if (resource.kind !== 'scene-patch')
            fail('INVALID_RESOURCE_KIND', 'Scene patching requires a scene-patch proposal resource')
          if (p.targetSlideIds.some((id) => !before.orderedSlideIds.includes(id)))
            fail('INVALID_SCOPE', 'Patch targets must belong to the fixed deck plan')
          const patchResult = await callback('ppt_patch_scene', p, ctx, runtime)
          const after = lifecycle.getDraft(ctx, p.draftId)
          if (
            after.revision <= before.revision ||
            after.planId !== before.planId ||
            after.targetWorkspaceId !== before.targetWorkspaceId ||
            !after.subject ||
            after.subject.draftRevision !== after.revision ||
            p.targetSlideIds.some((id) => !after.compiledSlideIds.includes(id))
          )
            fail(
              'INVALID_HOST_RESULT',
              'Patch callback must commit a current native compiled revision through the lifecycle',
            )
          const projected = projectDraft(ctx, after)
          if (patchResult && typeof patchResult === 'object' && !Array.isArray(patchResult)) {
            const metadata = patchResult as { sceneResourceId?: unknown; textCorrections?: unknown }
            const initialPatch = before.revision === 0 && !before.subject &&
              before.compiledSlideIds.length === 0 && typeof p.baseSceneResourceId === 'string'
            if (typeof metadata.sceneResourceId === 'string') {
              let mergedScene: ReturnType<PresentationLifecycle['readJson']> | undefined
              try {
                mergedScene = lifecycle.readJson(ctx, metadata.sceneResourceId)
              } catch {

              }
              if (mergedScene?.kind === 'scene' && mergedScene.sha256 === after.subject.sceneHash) {
                let corrections: { requirementId: string; slideId: string; elementId: string }[] | undefined
                try {
                  const ledger = lifecycle.getPlan(ctx, after.planId).ledger
                  const requirements = ledger && typeof ledger === 'object' && !Array.isArray(ledger)
                    ? (ledger as { requirements?: unknown }).requirements
                    : undefined
                  if (Array.isArray(metadata.textCorrections) && Array.isArray(requirements) &&
                    metadata.textCorrections.every((item: unknown) => {
                      if (!item || typeof item !== 'object' || Array.isArray(item)) return false
                      const entry = item as { requirementId?: unknown; slideId?: unknown; elementId?: unknown }
                      if (typeof entry.requirementId !== 'string' || typeof entry.slideId !== 'string' ||
                        typeof entry.elementId !== 'string') return false
                      return requirements.some((req: unknown) => {
                        if (!req || typeof req !== 'object' || Array.isArray(req)) return false
                        const required = req as { kind?: unknown; id?: unknown; slideId?: unknown; elementId?: unknown }
                        return required.kind === 'exact-text' && required.id === entry.requirementId &&
                          required.slideId === entry.slideId && required.elementId === entry.elementId
                      })
                    })) {
                    corrections = metadata.textCorrections.map((item) => ({
                      requirementId: item.requirementId,
                      slideId: item.slideId,
                      elementId: item.elementId,
                    }))
                  }
                } catch {

                }
                return {
                  ...projected,
                  sceneResourceId: metadata.sceneResourceId,
                  ...(corrections ? { textCorrections: corrections } : {}),
                  ...(corrections?.length ? {
                    textCorrectionDetail: REQUIRED_SCENE_TEXT_CORRECTION_DETAIL,
                  } : {}),
                  next: `${initialPatch ? 'The first patch compiled only targetSlideIds. ' : ''}Call ppt_measure_layout with { draftId, sceneResourceId } using the IDs returned here (optionally add targetSlideIds). You can also use this merged sceneResourceId with ppt_compile_scene with the remaining uncompiled page IDs in targetSlideIds at the returned revision. Render and run whole-deck QA before finalizing.`,
                }
              }
            }
          }
          return projected
        }
        case 'office_save': {
          const p = data as PresentationToolInputMap['office_save']
          if (!options.resolveTarget) missing('resolve_target')
          const target = await options.resolveTarget(
            ctx,
            p.workspaceId,
            runtime,
            p.expectedRevision,
            p.destinationResourceId,
          )
          const draft = lifecycle.getDraft(ctx, target.draftId)
          if (draft.targetWorkspaceId !== p.workspaceId || draft.revision !== target.revision)
            fail(
              'REVISION_CONFLICT',
              'Host save target does not match the expected workspace revision',
            )
          return lifecycle.save(ctx, target.draftId, target.revision, p.destinationResourceId)
        }
        default:
          return callback(
            name as PresentationCallbackName,
            data as PresentationToolInputMap[PresentationCallbackName],
            ctx,
            runtime,
          )
      }
    },
  }))
}
