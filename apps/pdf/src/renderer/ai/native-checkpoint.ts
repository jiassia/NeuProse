import {
  canonicalNativeFingerprint,
  type AgentNativeCheckpointAdapter,
} from '../../../../../packages/electron-utils/src/agent-workspace-checkpoint-wire'
import { AgentWorkspaceAuthorityError } from '../../../../../packages/electron-utils/src/agent-workspace-wire'
import type { EditSnapshot } from '../edit-state'

export const PDF_NATIVE_CHECKPOINT_VERSION = 'pdf-native-v1'
export const PDF_NATIVE_CHECKPOINT_COMPONENTS = [
  'original-pdf-bytes',
  'native-source-version',
  'edit-state',
  'page-structure-geometry',
  'annotations-drawings',
  'existing-form-values',
  'text-images',
  'outline-metadata',
  'protection-intent',
  'attachments',
  'ocr-redactions',
] as const

export interface PdfNativeCheckpointSnapshot {
  schemaVersion: 1
  source: { sha256: string; bytes: Uint8Array }
  edit: EditSnapshot

  side: Record<string, unknown>
}

function reject(message: string): never {
  throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', message)
}
function plain(value: unknown): value is Record<string, unknown> {
  return (
    !!value &&
    typeof value === 'object' &&
    !Array.isArray(value) &&
    (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null)
  )
}
const pageIndex = (value: unknown): value is number => Number.isInteger(value) && Number(value) >= 0
const noPromise = (value: unknown, action: string) => {
  if (value && typeof (value as { then?: unknown }).then === 'function')
    reject(`PDF native checkpoint ${action} must remain synchronous`)
}

export function validatePdfNativeCheckpoint(
  value: unknown,
): asserts value is PdfNativeCheckpointSnapshot {

  canonicalNativeFingerprint(value)
  if (
    !plain(value) ||
    value.schemaVersion !== 1 ||
    Object.keys(value).length !== 4 ||
    !['schemaVersion', 'source', 'edit', 'side'].every((key) => Object.hasOwn(value, key))
  )
    reject(
      'A PDF native checkpoint requires its exact versioned source, edit-state and side stores',
    )
  const source = value.source
  if (
    !plain(source) ||
    Object.keys(source).length !== 2 ||
    typeof source.sha256 !== 'string' ||
    !/^[a-f0-9]{64}$/i.test(source.sha256) ||
    !ArrayBuffer.isView(source.bytes) ||
    Object.prototype.toString.call(source.bytes) !== '[object Uint8Array]' ||
    !source.bytes.byteLength ||
    source.bytes.byteLength > 512 * 1024 * 1024
  )
    reject('A PDF native checkpoint requires the complete original source bytes and source SHA-256')
  const edit = value.edit
  const arrayBuckets = [
    'markups',
    'annotDeletes',
    'noteEdits',
    'drawings',
    'textEdits',
    'textInserts',
    'imageEdits',
    'blankPages',
  ]
  const buckets = [
    ...arrayBuckets,
    'stampCfg',
    'formEdits',
    'rotations',
    'deleted',
    'order',
    'metadata',
  ]
  if (
    !plain(edit) ||
    Object.keys(edit).length !== buckets.length ||
    buckets.some((key) => !Object.hasOwn(edit, key)) ||
    arrayBuckets.some((key) => !Array.isArray(edit[key])) ||
    !(edit.formEdits instanceof Map) ||
    !(edit.rotations instanceof Map) ||
    !(edit.deleted instanceof Set) ||
    !(edit.order === null || (Array.isArray(edit.order) && edit.order.every(pageIndex)))
  )
    reject('The PDF native checkpoint edit-state is incomplete or has invalid native bucket types')
  if (
    edit.stampCfg !== null &&
    (!plain(edit.stampCfg) ||
      !Object.hasOwn(edit.stampCfg, 'wm') ||
      !Object.hasOwn(edit.stampCfg, 'hf'))
  )
    reject('The PDF native checkpoint stamp configuration is incomplete')
  if (
    edit.metadata !== null &&
    (!plain(edit.metadata) ||
      Object.entries(edit.metadata).some(
        ([key, item]) =>
          !['title', 'author', 'subject', 'keywords'].includes(key) ||
          (item !== undefined && typeof item !== 'string'),
      ))
  )
    reject('The PDF native checkpoint metadata has invalid native fields')
  for (const [page, rotation] of edit.rotations as Map<unknown, unknown>)
    if (
      !pageIndex(page) ||
      typeof rotation !== 'number' ||
      !Number.isInteger(rotation) ||
      rotation % 90 !== 0
    )
      reject('The PDF native checkpoint rotations must use original page indices and quarter turns')
  for (const page of edit.deleted as Set<unknown>)
    if (!pageIndex(page)) reject('The PDF native checkpoint deleted-page indices are invalid')
  for (const [name, field] of edit.formEdits as Map<unknown, unknown>)
    if (
      typeof name !== 'string' ||
      !plain(field) ||
      field.name !== name ||
      !['text', 'checkbox', 'radio', 'choice'].includes(String(field.kind)) ||
      (field.value !== undefined && typeof field.value !== 'string') ||
      (field.checked !== undefined && typeof field.checked !== 'boolean')
    )
      reject('The PDF native checkpoint existing-field value store is invalid')
  if (!plain(value.side))
    reject('The PDF native checkpoint authored side stores must be explicit plain data')
}

export function createPdfNativeCheckpoint<State extends PdfNativeCheckpointSnapshot>(deps: {
  capture(): State
  validate(state: State): void
  restore(state: State): void
  forceDirty(): void

  fingerprint?(state: State): unknown
}): AgentNativeCheckpointAdapter {
  for (const name of ['capture', 'validate', 'restore', 'forceDirty', 'fingerprint'] as const) {
    const callback = deps[name]
    if (name === 'fingerprint' && callback === undefined) continue
    if (
      typeof callback !== 'function' ||
      ['AsyncFunction', 'AsyncGeneratorFunction'].includes(callback.constructor.name)
    )
      reject(`PDF native checkpoint ${name} must use a synchronous native callback`)
  }
  const validate = (value: unknown): State => {
    validatePdfNativeCheckpoint(value)
    noPromise(deps.validate(value as State), 'validation')
    return value as State
  }
  return {
    adapterVersion: PDF_NATIVE_CHECKPOINT_VERSION,
    components: PDF_NATIVE_CHECKPOINT_COMPONENTS,
    capture() {
      const live = deps.capture()
      noPromise(live, 'capture')
      const state = structuredClone(validate(live))
      const fingerprint = deps.fingerprint ? deps.fingerprint(state) : state
      noPromise(fingerprint, 'fingerprint')
      canonicalNativeFingerprint(fingerprint)

      return { state, fingerprint: structuredClone(fingerprint), complete: true }
    },
    validate(value) {
      validate(value)
    },
    restore(value) {
      const state = structuredClone(validate(value))

      noPromise(deps.validate(state), 'validation')
      noPromise(deps.restore(state), 'restore')
      noPromise(deps.forceDirty(), 'dirty acknowledgement')
    },
  }
}
