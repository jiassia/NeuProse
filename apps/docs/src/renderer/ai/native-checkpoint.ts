import { Selection } from '@tiptap/pm/state'
import type { FileActionContext } from '../file-actions'
import { AgentWorkspaceAuthorityError } from '../../../../../packages/electron-utils/src/agent-workspace-wire'
import { docsAuthoredJson } from './selection-fence'

export const DOCS_AUTHOR_KEYS = [
  'section',
  'sections',
  'trailingStartType',
  'pageColor',
  'header',
  'footer',
  'hfVariants',
  'sectionHfEdits',
  'hfLinks',
  'titlePg',
  'evenOddHf',
  'mirrorMargins',
  'pgNumEdit',
  'pendingNumbering',
  'defaultFonts',
  'styleUpserts',
  'comments',
  'watermark',
  'watermarkStyle',
  'watermarkPicture',
  'inkAnnotations',
  'footnotes',
  'endnotes',
  'sources',
  'zoteroDocumentData',
  'themeFonts',
  'themeColors',
  'trackChanges',
  'protection',
  'writeProtection',
  'removePersonalInfo',
] as const
export const DOCS_DIRTY_KEYS = [
  'sectionDirty',
  'sectionsDirty',
  'pageColorDirty',
  'headerDirty',
  'footerDirty',
  'hfVariantsDirty',
  'titlePgDirty',
  'evenOddHfDirty',
  'mirrorMarginsDirty',
  'pgNumDirtySections',
  'numberingDirty',
  'commentsDirty',
  'watermarkDirty',
  'inksDirty',
  'notesDirty',
  'sourcesDirty',
  'zoteroDocumentDataDirty',
  'themeFontsDirty',
  'themeColorsDirty',
  'trackRevisionsDirty',
  'protectionDirty',
  'writeProtectionDirty',
  'removePersonalInfoDirty',
] as const

const DERIVED_KEYS = new Set(['numberingDirty'])
interface DocsNativeCheckpoint {
  body: ReturnType<NonNullable<FileActionContext['editor']>['getJSON']>
  doc: NonNullable<FileActionContext['doc']>
  side: Record<string, unknown>
  dirty: boolean
  selection: unknown
}

export function createDocsNativeCheckpoint(deps: {
  getContext(): FileActionContext
  assertCurrent(): unknown
  canRestore?(): boolean
  commitSync<T>(action: () => T): T
}) {
  const validate = (value: unknown): DocsNativeCheckpoint => {
    if (!value || typeof value !== 'object')
      throw new AgentWorkspaceAuthorityError('INVALID_ARGUMENT', 'Invalid Word native checkpoint')
    const state = value as DocsNativeCheckpoint
    const context = deps.getContext()
    if (
      !context.editor ||
      !state.doc?.parsed?.internal?.originalBytes?.byteLength ||
      state.body?.type !== 'doc' ||
      !state.side ||
      typeof state.side !== 'object'
    )
      throw new AgentWorkspaceAuthorityError(
        'CAPABILITY_UNSUPPORTED',
        'A complete Word native checkpoint requires the original OPC package, PM document and side stores',
      )
    context.editor.schema.nodeFromJSON(state.body).check()
    const expectedKeys = [...DOCS_AUTHOR_KEYS, ...DOCS_DIRTY_KEYS]
    if (
      Object.keys(state.side).length !== expectedKeys.length ||
      expectedKeys.some((key) => !Object.hasOwn(state.side, key))
    )
      throw new AgentWorkspaceAuthorityError(
        'INVALID_ARGUMENT',
        'Word native checkpoint side stores are incomplete',
      )
    for (const key of expectedKeys) {
      if (DERIVED_KEYS.has(key)) continue
      const setter = (context as unknown as Record<string, unknown>)[
        `set${key[0].toUpperCase()}${key.slice(1)}`
      ]
      if (state.side[key] !== undefined && typeof setter !== 'function')
        throw new AgentWorkspaceAuthorityError(
          'CAPABILITY_UNSUPPORTED',
          `Word native checkpoint cannot restore ${key}`,
        )
    }
    return state
  }
  return {
    adapterVersion: 'docs-native-v1',
    components: [
      'prosemirror-document',
      'docstate',
      'sections',
      'header-footer',
      'styles-numbering',
      'comments-revisions',
      'notes',
      'bibliography',
      'watermark',
      'ink',
      'protection',
      'original-opc-package',
    ],
    capture() {
      deps.assertCurrent()
      const context = deps.getContext()
      const side = Object.fromEntries(
        [...DOCS_AUTHOR_KEYS, ...DOCS_DIRTY_KEYS].map((key) => [key, context[key]]),
      )
      const state = structuredClone({
        body: context.editor!.getJSON(),
        doc: context.doc!,
        side,
        dirty: context.dirtyRef.current,
        selection: context.editor!.state.selection.toJSON(),
      })
      validate(state)
      return {
        state,
        complete: true as const,
        fingerprint: {
          body: docsAuthoredJson(state.body),
          side: Object.fromEntries(DOCS_AUTHOR_KEYS.map((key) => [key, state.side[key]])),
          originalPackage: state.doc.parsed.internal.originalBytes,
          encrypted: state.doc.encrypted ?? false,
        },
      }
    },
    validate(value: unknown) {
      if (deps.canRestore?.() === false)
        throw new AgentWorkspaceAuthorityError(
          'CAPABILITY_DENIED',
          'The Word document is not editable for native checkpoint restoration',
        )
      validate(value)
    },
    restore(value: unknown) {
      deps.assertCurrent()
      if (deps.canRestore?.() === false)
        throw new AgentWorkspaceAuthorityError(
          'CAPABILITY_DENIED',
          'The Word document is not editable for native checkpoint restoration',
        )
      const state = structuredClone(validate(value))
      deps.commitSync(() => {
        deps.assertCurrent()
        if (deps.canRestore?.() === false)
          throw new AgentWorkspaceAuthorityError(
            'CAPABILITY_DENIED',
            'Word document protection changed before checkpoint restoration',
          )
        const context = deps.getContext(),
          editor = context.editor!
        const currentIdentity = context.doc!
        context.setDoc({
          ...state.doc,
          filePath: currentIdentity.filePath,
          fileName: currentIdentity.fileName,
        })
        for (const [key, item] of Object.entries(state.side)) {
          if (DERIVED_KEYS.has(key)) continue
          const setterName = `set${key[0].toUpperCase()}${key.slice(1)}`
          const setter = (context as unknown as Record<string, unknown>)[setterName]
          if (typeof setter === 'function') setter(item)
        }
        editor.commands.setContent(state.body, { emitUpdate: true })
        try {
          editor.view.dispatch(
            editor.state.tr.setSelection(Selection.fromJSON(editor.state.doc, state.selection)),
          )
        } catch {

        }

        context.dirtyRef.current = true
      })
    },
  }
}
