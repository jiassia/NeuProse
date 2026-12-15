import { useRef, useState } from 'react'
import { autoCompilePreference } from './auto-compile'
import type { Text } from '@codemirror/state'
import type { LatexCompileResult, LatexCompilerStatus } from '../../shared/ipc'
import type { LatexPreviewDocument, LatexPreviewSyncTarget } from '../LatexPreview'

export type DiagnosticSource = { doc: Text } | { revision: string }
export function useLatexBuild() {
  const [compilerStatus, renderCompilerStatus] = useState<LatexCompilerStatus | null>(null)
  const compilerStatusRef = useRef<LatexCompilerStatus | null>(null)
  const compilerWaiters = useRef(new Set<() => void>())
  const setCompilerStatus = (status: LatexCompilerStatus) => {
    compilerStatusRef.current = status
    renderCompilerStatus(status)
    if (status.state !== 'preparing' && status.state !== 'ready-to-prepare') {
      for (const wake of compilerWaiters.current) wake()
      compilerWaiters.current.clear()
    }
  }
  const [compilerSetup, setCompilerSetup] = useState(false)
  const compilerSetupRef = useRef(false)
  const [autoCompile, setAutoCompile] = useState(() => autoCompilePreference(localStorage.getItem('latex.autoCompile')))
  const [compiling, renderCompiling] = useState(false)
  const [compileResult, renderCompileResult] = useState<LatexCompileResult | null>(null)
  const [previewDocument, setPreviewDocument] = useState<LatexPreviewDocument | null>(null)
  const previewDocumentRef = useRef<LatexPreviewDocument | null>(null)
  const displayedBuildId = useRef<string | null>(null)
  const [displayedBuild, setDisplayedBuild] = useState<string | null>(null)
  const [pdfSyncTarget, setPdfSyncTarget] = useState<LatexPreviewSyncTarget | null>(null)
  const syncRequest = useRef(0)
  const [previewOutdated, renderPreviewOutdated] = useState(false)
  const compileSnapshotRef = useRef({ compiling: false, compileSerial: 0, compileResult: null as LatexCompileResult | null,
    diagnosticSources: null as { version: number; rootId: string; files: Map<string, DiagnosticSource> } | null,
    currentJob: null as Promise<void> | null, previewOutdated: false })
  const setCompiling = (value: boolean) => { compileSnapshotRef.current.compiling = value; renderCompiling(value) }
  const setCompileResult = (value: LatexCompileResult | null) => { compileSnapshotRef.current.compileResult = value; renderCompileResult(value) }
  const setPreviewOutdated = (value: boolean) => { compileSnapshotRef.current.previewOutdated = value; renderPreviewOutdated(value) }
  const lastCompileKey = useRef('')
  const compileRef = useRef<(mode: 'manual' | 'auto') => Promise<void>>(async () => {})

  const clearBuild = () => {
    compileSnapshotRef.current.compileSerial++
    syncRequest.current++
    if (compileSnapshotRef.current.compiling) void window.latexApi.cancelCompile().catch(() => {})
    compileSnapshotRef.current.currentJob = null
    compileSnapshotRef.current.diagnosticSources = null
    lastCompileKey.current = ''
    setCompiling(false)
    setCompileResult(null)
    setPreviewDocument(null)
    previewDocumentRef.current = null
    displayedBuildId.current = null
    setDisplayedBuild(null)
    setPdfSyncTarget(null)
    setPreviewOutdated(false)
  }
  return { compilerStatus, setCompilerStatus, compilerStatusRef, compilerWaiters, compilerSetup, setCompilerSetup,
    compilerSetupRef, autoCompile, setAutoCompile, compiling, setCompiling, compileSnapshotRef, compileResult,
    setCompileResult, previewDocument, setPreviewDocument, previewDocumentRef, displayedBuildId, displayedBuild,
    setDisplayedBuild, pdfSyncTarget, setPdfSyncTarget, syncRequest, previewOutdated, setPreviewOutdated,
    lastCompileKey, compileRef, clearBuild }
}
