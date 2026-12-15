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
  ppt_register_plan: { proposalResourceId: string; templatePath?: string }
  ppt_create_draft: { planId: string; mode: 'new' | 'modify'; targetWorkspaceId?: string; templatePath?: string }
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
  'The host replaced all text runs in the listed required elements with the trusted exact wording; any extra content inside those elements was removed. Supplemental content belongs in a separate native text element with its own unique ID and applicable sourceIds and claimIds. Re-measure the corrected content if needed using the sceneResourceId returned by ppt_patch_scene or the resourceId returned by draft_put_json. To verify a modified draft visually, render and rerun QA against its new revision.'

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
          'The registered planId returned by ppt_register_plan.',
      },
      slideId: {
        ...identity,
        description:
          'Required for purpose=mockup. The stable slide ID from the registered plan. For purpose=asset, it optionally associates the image with a planned page.',
      },
      purpose: {
        ...enumeration('mockup', 'asset'),
        description:
          'mockup generates a full-page layout reference. Page reference coverage requires host registration for the same planId and slideId. asset generates independent imagery and does not count toward page reference coverage.',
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
                'Up to four authorized image resource IDs from this task and plan. The host verifies and sends their actual image bytes.',
            },
            auditMockup: {
              type: 'boolean',
              description: 'Mockup only. Also requests a vision description and aesthetic audit of the generated image.',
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
          'Put prompt and optional referenceImageResourceIds inside specification. Mockups use the plan canvas and accept auditMockup. Independent assets accept transparent and aspectRatio.',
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
      description: 'The registered plan associated with the image.',
    },
    slideId: {
      ...identity,
      description: 'The stable slide ID in the plan. For a mockup, it must match the slide associated with the image.',
    },
  }),
  ppt_register_plan: exact({ proposalResourceId: identity, templatePath: { type: 'string', minLength: 1, maxLength: 512 } }, ['templatePath']),
  ppt_create_draft: exact(
    { planId: identity, mode: enumeration('new', 'modify'), targetWorkspaceId: identity, templatePath: { type: 'string', minLength: 1, maxLength: 512 } },
    ['targetWorkspaceId', 'templatePath'],
  ),
  ppt_validate_scene: exact({ draftId: identity, sceneResourceId: identity }),
  ppt_measure_layout: exact(
    {
      draftId: identity,
      sceneResourceId: { ...identity, description: 'Complete Scene resource, mutually exclusive with patchResourceId, expectedDraftRevision and baseSceneResourceId.' },
      expectedDraftRevision: { ...revision, description: 'Required for patch candidate measurement.' },
      patchResourceId: { ...identity, description: 'Scene patch resource. Requires expectedDraftRevision and targetSlideIds.' },
      targetSlideIds: { ...ids, description: 'Required for patch candidate measurement, optional for a complete Scene.' },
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
        description: 'The complete base Scene resource for an uncompiled draft. A compiled draft uses its current Scene.',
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
      description: 'The current native workspace revision from office_get_context, distinct from the draft revision and Scene hash.',
    },
    destinationResourceId: identity,
  }),
  ppt_read_notes: exact({ ...inspect, targetMinutes: { type: 'number', minimum: 1 / 60, maximum: 1440 } }, ['targetMinutes']),
}
const descriptions: Record<PresentationToolName, string> = {
  draft_put_json:
    'Store a bounded task-local JSON proposal and return its resourceId. For kind=scene, the host replaces or supplies ledgerRef, sources, claims and datasets from the bound draft’s verified plan. Required text runs may be replaced with trusted wording. Supplemental text belongs in a separate native element with a unique ID and applicable sourceIds and claimIds.',
  models_capabilities:
    'Read configured text, vision, image and native tool capabilities without billable probes.',
  office_get_context: 'Read the authorized live document context and native revision.',
  office_read: 'Read an authorized source snapshot or live range with provenance.',
  office_find: 'Search explicitly authorized source resources.',
  assets_resolve: 'Resolve authorized assets and their actual identity, MIME, size and hashes.',
  image_generate:
    'Generate a budgeted image for a registered plan and return its resource ID. Mockups are full-page layout references. Keep them, including decoration and chart palettes, within the plan designSpec, current native capabilities and authorized independent assets; do not invent unplanned assets or assume multicolor single-series bar support, glow, arcs or gradient curves. Explicitly requested authorized independent image assets remain valid. ' +
    'Native tables support body color/fill, headerColor/headerFill and borderColor with positive borderWidthPt defaulting to 1 pt; do not invent arbitrary per-row styles or border presets. Optional table.verticalAlign sets all cell text to top, middle or bottom; omitted keeps the top default. For bar charts only, categoryAxisReversed reverses display order without reordering source data. Choose chart titles, axis titles and dataLabels from the actual requirements rather than adding extra labels. ' +
    'Model routing and reference image verification are host-controlled. Replacements stay within existing image budgets. If counting a replacement toward page reference coverage, describe/register the actual replacement for the same plan and slide.',
  image_describe:
    'Interpret an authorized image with the configured vision provider. A pre-approval mockup may return aestheticReview and regenerateHint. Interpretation success alone does not establish page reference coverage; only referenceRegistered=true does.',
  ppt_register_plan:
    'Ground a task plan proposal in authorized sources and return the registered planId and trusted ledger, policy and capability identities. For Markdown headings, use the visible heading text as an exact source substring. If the user explicitly requires literal Markdown markers, include those exact characters; the host does not silently remove markers. ' +
    'Represent each header or data row with its own claim, an exact admitted row excerpt and tableRow:{tableId,rowIndex} from the actual office_get_context.sourceTables record. Rows of the same source table on the same page share a native elementId. Omitting tableRow fixes an exact-text requirement. ' +
    'Re-measure affected pages after changes if relying on layout evidence. To change a locked representation, submit a new plan-proposal with draft_put_json and rebuild the complete Scene from the new trustedPlan; old plan references and QA do not automatically apply. Registration does not retire old drafts or guarantee same-run completion.',
  ppt_create_draft:
    'Create an isolated native draft for a registered plan. Mode=new creates a deck draft. Mode=modify requires an authorized targetWorkspaceId and binds its current native revision. Returns draft identity, revision and planned slide IDs, with required elements when applicable. An approved native sample can be inspected via slides_read when available; do not assume the sample transfers automatically. Reuse the existing draft if repairing the same plan; validation failure alone does not require another draft.',
  ppt_validate_scene:
    'Validate a complete Scene against the immutable ledger and report native capability validation when available. Exact text requires a native text element at the returned requirements.elementId with trusted wording and claim bindings; requirementId is not elementId. Compare expectedType and actualType on a type error; a type failure is not a font diagnosis. Never turn an exact-text fact ID into a table or change only the Scene ledger mirror to select tableRow.',
  ppt_measure_layout:
    'Measure a complete Scene or merged patch candidate using actual fonts without committing draft changes or spending a repair round. Returns page findings, sceneElementRefs for involved elements, fontCheck.status, glyphCheck.status and glyphCheck.complete. A completed call is not a QA pass. The advisory cjk_orphan_wrap warnings flag short CJK tails and are not a render QA gate. ' +
    'For a font not required by the user or template, glyphCheck.replacements provides a tested replacementFamily for supported Scene tokens and text font fields. The actual resolvedFamily returned by host font QA identifies the resolved face and may be an alias. Chart typography uses chart.fontSizePt/fontFamily; omitted chart typography defaults use Scene body tokens. Report missing required fonts and never silently replace them.',
  ppt_compile_scene:
    'Compile targetSlideIds into the isolated draft at expectedDraftRevision. Only a complete kind=scene resource is accepted; send scene-patch resources through ppt_patch_scene instead. If compiling a repair, use the actual repaired candidate sceneResourceId after validation. On a field error, correct that candidate while preserving its other layout repairs; do not fall back to the old failed Scene. ' +
    'For a complete kind=scene candidate, compare the returned subject.sceneHash with the candidate resource sha256 and failed QA subject.sceneHash. A scene-patch wrapper sha256 is not the merged Scene hash; its actual patchResourceId, returned draftId/revision, native readback and current QA identify the repair. A changed Scene hash alone is not visual QA passed; the same sceneHash under a new draft revision does not establish a repair. ' +
    'With progressive compilation enabled, needs-sequential-compile is a no-op that returns deferredSlideIds and the accepted batch limit in its guidance.',
  ppt_render:
    'Render the requested native draft pages at expectedDraftRevision. Returns output and checks, with fontRepair details when available. A failed visual-review in checks is real QA feedback; successful pixel rendering alone is not QA passed. Reuse the existing draft for same-plan repairs if needed. An optional QA refresh can run ppt_check for a current proof within existing budgets.',
  ppt_inspect:
    'Read actual native objects from the specified authorized draft, live document or saved file.',
  ppt_check:
    'Run host QA for the requested pages or deck at expectedDraftRevision. A completed call can return failed QA. Returns a revision-bound subject, status, requiredCheckIds and unresolvedRequirementIds. The image-guided policy currently requires 13 checks. Never downgrade required checks. Findings can guide changes when a supported repair remains within budget.',
  ppt_patch_scene:
    'Apply and compile replacements for targetSlideIds at expectedDraftRevision, preserving other pages. Read the public scene-patch contract via ppt_get_contract kind=scene-patch when needed. Use its exact wrapper: schemaVersion=neuprose-scene-patch/1.0 and complete repaired SceneSlide objects whose IDs match targetSlideIds exactly (one slide for a single-slide repair; extra slides cause RANGE_DENIED). For patchResourceId, do not pass a full Scene or bare partial elements. ' +
    'An uncompiled draft requires baseSceneResourceId for the complete base Scene. Returns the new revision and, when verified, the complete merged sceneResourceId and trusted text corrections. A QA repair round requires an actual change followed by fresh QA evidence. The default is two rounds per page after initial failed QA, subject to existing host and global task budgets; precompile schema corrections are not QA repair rounds.',
  ppt_publish_draft:
    'Publish verified draft pages through the authorized live target and return a commit receipt. Mode=new publishes a preview using ppt_check.receiptResourceId. Mode=modify uses ppt_finalize.receiptId. Publication does not save a file.',
  ppt_finalize:
    'Mark the exact draft revision ready using a current whole-deck host attestation with status=passed. Its requiredCheckIds all have passed checks for every planned page. Never finalize a failed proof, even when scope=deck and its revision is current. Returns the finalized draft and receiptId. Corrections before the first visual QA feedback do not constitute a visual QA repair round. If finalizing a repaired revision in the existing draft within existing budgets, run ppt_check to obtain a new current proof for that revision.',
  office_save:
    'Save an authorized ready native revision to an authorized destinationResourceId and return a save receipt. expectedRevision identifies the current live workspace revision.',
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
                'A Scene requires an active draft. draftId may be omitted only when exactly one draft is active.',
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
              'Scene validation requires a complete Scene resource. For a successful ppt_patch_scene, use its returned merged sceneResourceId.',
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
                ? 'For a patch against this uncompiled draft, baseSceneResourceId identifies the complete provisional Scene.'
                : 'A patch against this compiled draft uses its current compiled Scene.'
              error.message +=
                " A corrected complete Scene uses the new resourceId from draft_put_json with kind='scene'. " +
                "For a page replacement, draft_put_json with kind='scene-patch' stores the complete replacement pages " +
                'and returns the patchResourceId for ppt_patch_scene or candidate measurement. ' +
                `${OMIT_SCENE_PATCH_DRAFT_ID} ${base}`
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
            next: 'Scene 2.0 requirements are scoped by slideId. Use each requiredElements entry’s elementId and elementType as elements[].id and elements[].type; do not invent substitute IDs. Exact-text requirements use standalone native text elements with claimId in claimIds, exact wording from the trusted plan claims, and minFontPt when provided. An unbound table cell cannot replace it. For comparisons, give each required fact text its own non-overlapping slot; never overlay fact text on a table element.',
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
                const compileRemaining = after.orderedSlideIds.some((id) => !after.compiledSlideIds.includes(id))
                  ? ' Call ppt_compile_scene with the returned draftId, revision as expectedDraftRevision, and sceneResourceId. Pass the remaining uncompiled page IDs in targetSlideIds.'
                  : ''
                return {
                  ...projected,
                  sceneResourceId: metadata.sceneResourceId,
                  ...(corrections ? { textCorrections: corrections } : {}),
                  ...(corrections?.length ? {
                    textCorrectionDetail: REQUIRED_SCENE_TEXT_CORRECTION_DETAIL,
                  } : {}),
                  next: `${initialPatch ? 'Only targetSlideIds were compiled by this patch. ' : ''}The returned sceneResourceId identifies the complete merged Scene at this draft revision and is accepted by ppt_measure_layout with { draftId, sceneResourceId }.${compileRemaining}`,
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
