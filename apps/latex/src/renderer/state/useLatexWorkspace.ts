import { useMemo, useReducer, useRef, useState } from 'react'
import type { EditorState, Text } from '@codemirror/state'
import type { LatexFileContent, LatexFileEntry, LatexReadOnlyReason, LatexWorkspace } from '../../shared/ipc'

export type Doc = {
  fileId: string
  file: LatexFileEntry | null
  state: EditorState | null
  savedText: string | null
  savedDoc: Text | null
  dirty: boolean
  revision: string
  readOnlyReason: LatexReadOnlyReason
  lineEnding: LatexFileContent['lineEnding']
  hasBom: boolean
  generation: number
  conflict: LatexFileContent | null
  diskError: boolean
}

export function isDirty(doc: Doc): boolean { return doc.dirty }

export function useLatexWorkspace() {
  const [workspace, setWorkspace] = useState<LatexWorkspace | null>(null)
  const workspaceRef = useRef<LatexWorkspace | null>(null)
  const [tabs, setTabs] = useState<string[]>([])
  const tabsRef = useRef<string[]>([])
  const [activeId, setActiveId] = useState<string | null>(null)
  const activeRef = useRef<string | null>(null)
  const docsRef = useRef(new Map<string, Doc>())
  const projectSerial = useRef(0)
  const contentSerial = useRef(0)
  const openSerial = useRef(0)
  const saveSerial = useRef(0)
  const savingRef = useRef(new Map<string, Promise<boolean>>())
  const [, redraw] = useReducer((value: number) => value + 1, 0)
  const entries = useMemo(() => new Map((workspace?.files ?? []).map((file) => [file.id, file])), [workspace])
  const setWorkspaceNow = (next: LatexWorkspace) => { workspaceRef.current = next; setWorkspace(next) }
  const setTabsNow = (next: string[]) => { tabsRef.current = next; setTabs(next) }
  const setActiveNow = (next: string | null) => { activeRef.current = next; setActiveId(next) }
  const publish = () => { window.latexApi.setDirty([...docsRef.current.values()].some(isDirty)); redraw() }
  return { workspace, workspaceRef, tabs, tabsRef, activeId, activeRef, docsRef, entries, projectSerial,
    contentSerial, openSerial, saveSerial, savingRef, redraw, setWorkspaceNow, setTabsNow, setActiveNow, publish }
}
