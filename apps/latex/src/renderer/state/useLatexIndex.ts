import { useEffect, useRef, useState, type RefObject } from 'react'
import type { LatexFileContent, LatexFileEntry, LatexWorkspace } from '../../shared/ipc'
import { indexLatexProject, LatexProjectIndexer, type LatexProjectIndex } from '../language/project-index'
import type { LatexIndexResponse } from '../language/index-worker'
import type { Doc } from './useLatexWorkspace'

type IndexedFile = { fileId: string; relativePath: string; revision: string; text: string }
const bufferRevisions = new WeakMap<NonNullable<Doc['savedDoc']>, string>()
let bufferRevision = 0

export function indexDocRevision(doc: Doc) {
  const text = doc.state?.doc
  if (!text || !doc.dirty) return doc.revision
  let revision = bufferRevisions.get(text)
  if (!revision) {
    revision = `buffer:${++bufferRevision}`
    bufferRevisions.set(text, revision)
  }
  return revision
}
function isIndexable(file: LatexFileEntry): boolean {
  return file.kind === 'text' && /\.(?:tex|ltx|sty|cls|bib)$/i.test(file.relativePath)
}

export function useLatexIndex({ workspaceRef, docsRef, projectSerial, entries }: {
  workspaceRef: RefObject<LatexWorkspace | null>; docsRef: RefObject<Map<string, Doc>>
  projectSerial: RefObject<number>; entries: Map<string, LatexFileEntry>
}) {
  const [indexVersion, setIndexVersion] = useState(0)
  const [indexPartial, setIndexPartial] = useState(false)
  const [indexInputPartial, setIndexInputPartial] = useState(false)
  const [index, setIndex] = useState<LatexProjectIndex>(() => indexLatexProject([]))
  // 随已完成的索引一起发布输入版本，补全不能将旧索引当作最新的未保存内容。
  const indexRevisions = useRef<ReadonlyMap<string, string>>(new Map())
  const indexPaths = useRef<ReadonlyMap<string, string>>(new Map())
  const pendingRevisions = useRef<{ requestId: number; revisions: ReadonlyMap<string, string>; paths: ReadonlyMap<string, string> } | null>(null)
  const indexRef = useRef(new Map<string, IndexedFile>())
  const scanSerial = useRef(0)
  const indexRequest = useRef(0)
  const indexWorker = useRef<Worker | null>(null)
  const fallbackIndexer = useRef<LatexProjectIndexer | null>(null)
  const workerFiles = useRef(new Map<string, IndexedFile>())
  const documentTexts = useRef(new WeakMap<NonNullable<Doc['savedDoc']>, string>())
  const indexTimer = useRef<ReturnType<typeof setTimeout> | null>(null)
  const scheduleIndex = () => {
    indexRequest.current++
    if (indexTimer.current) clearTimeout(indexTimer.current)
    indexTimer.current = setTimeout(() => {
      indexTimer.current = null
      setIndexVersion((v) => v + 1)
    }, 220)
  }
  const cacheIndexFile = (file: IndexedFile): boolean => {
    const previous = indexRef.current.get(file.fileId)
    let chars = 0
    for (const item of indexRef.current.values()) chars += item.text.length
    chars -= previous?.text.length ?? 0
    if (
      file.text.length > 500_000 ||
      chars + file.text.length > 1_000_000 ||
      (!previous && indexRef.current.size >= 128)
    ) {
      indexRef.current.delete(file.fileId)
      return false
    }
    indexRef.current.set(file.fileId, file)
    return true
  }
  const cacheDoc = (doc: Doc, content?: LatexFileContent) => {
    const file = workspaceRef.current?.files.find((item) => item.id === doc.fileId) ?? doc.file
    const text = content?.text ?? doc.savedText
    if (
      file &&
      isIndexable(file) &&
      text !== null &&
      !cacheIndexFile({
        fileId: doc.fileId,
        relativePath: file.relativePath,
        revision: content?.revision ?? doc.revision,
        text,
      })
    )
      setIndexPartial(true)
  }
  const scanProject = (next: LatexWorkspace) => {
    const project = projectSerial.current
    const scan = ++scanSerial.current
    const candidates = next.files.filter(isIndexable)
    const files = candidates.slice(0, 128)
    indexRef.current.clear()
    let cursor = 0
    let bytes = 0
    let partial = candidates.length > files.length
    const worker = async () => {
      while (
        cursor < files.length &&
        bytes < 1_000_000 &&
        project === projectSerial.current &&
        scan === scanSerial.current
      ) {
        const file = files[cursor++]!
        if (docsRef.current.has(file.id)) continue
        if (file.sizeBytes !== undefined && file.sizeBytes > 1_000_000) {
          partial = true
          continue
        }
        try {
          const content = await window.latexApi.readFile(file.id)
          if (project !== projectSerial.current || scan !== scanSerial.current) return
          const size = content.text?.length ?? 0
          if (content.text === null || size > 500_000 || bytes + size > 1_000_000) {
            partial = true
            continue
          }
          if (content.text !== null && !docsRef.current.has(file.id)) {
            if (
              cacheIndexFile({
                fileId: file.id,
                relativePath: file.relativePath,
                revision: content.revision,
                text: content.text,
              })
            )
              bytes += size
            else partial = true
          }
        } catch {
          partial = true
        }
      }
    }
    void Promise.all(Array.from({ length: Math.min(4, files.length) }, worker)).then(() => {
      if (project !== projectSerial.current || scan !== scanSerial.current) return
      if (cursor < files.length) partial = true
      setIndexPartial(partial)
      setIndexVersion((v) => v + 1)
    })
  }
  useEffect(() => {
    try {
      const worker = new Worker(new URL('../language/index-worker.ts', import.meta.url), {
        type: 'module',
      })
      workerFiles.current.clear()
      indexWorker.current = worker
      worker.onmessage = (event: MessageEvent<LatexIndexResponse>) => {
        if (event.data.requestId !== indexRequest.current) return
        if ('index' in event.data) {
          if (pendingRevisions.current?.requestId !== event.data.requestId) return
          indexRevisions.current = pendingRevisions.current.revisions
          indexPaths.current = pendingRevisions.current.paths
          pendingRevisions.current = null
          setIndex(event.data.index)
        }
        else {
          worker.terminate()
          indexWorker.current = null
          workerFiles.current.clear()
          setIndexPartial(true)
          setIndexVersion((v) => v + 1)
        }
      }
      worker.onerror = () => {
        worker.terminate()
        indexWorker.current = null
        workerFiles.current.clear()
        setIndexPartial(true)
        setIndexVersion((v) => v + 1)
      }
      return () => {
        indexWorker.current = null
        workerFiles.current.clear()
        worker.terminate()
      }
    } catch {
      indexWorker.current = null
    }
  }, [])
  useEffect(() => {
    const files: IndexedFile[] = []
    const seen = new Set<string>()
    let chars = 0
    let partial = false
    const add = (file: IndexedFile) => {
      if (
        files.length >= 128 ||
        file.text.length > 500_000 ||
        chars + file.text.length > 1_000_000
      ) {
        partial = true
        return
      }
      files.push(file)
      seen.add(file.fileId)
      chars += file.text.length
    }
    for (const [id, doc] of docsRef.current) {
      const file = entries.get(id) ?? doc.file
      if (!file || !isIndexable(file) || !doc.state) continue
      if (
        doc.state.doc.length > 500_000 ||
        chars + doc.state.doc.length > 1_000_000 ||
        files.length >= 128
      ) {
        partial = true
        seen.add(id)
        continue
      }
      let text = documentTexts.current.get(doc.state.doc)
      if (text === undefined) {
        text = doc.state.doc.toString()
        documentTexts.current.set(doc.state.doc, text)
      }
      add({
        fileId: id,
        relativePath: file.relativePath,
        revision: indexDocRevision(doc),
        text,
      })
    }
    for (const file of indexRef.current.values()) if (!seen.has(file.fileId)) add(file)
    setIndexInputPartial(partial)
    const requestId = ++indexRequest.current
    if (files.some(file => {
      const path = indexPaths.current.get(file.fileId)
      return path !== undefined && path !== file.relativePath
    })) indexRevisions.current = new Map()
    pendingRevisions.current = { requestId, revisions: new Map(files.map(file => [file.fileId, file.revision])),
      paths: new Map(files.map(file => [file.fileId, file.relativePath])) }
    if (indexWorker.current) {
      const previous = workerFiles.current
      const updates = files.map(file => {
        const old = previous.get(file.fileId)
        return old && old.relativePath === file.relativePath && old.revision === file.revision && old.text === file.text
          ? { fileId: file.fileId, relativePath: file.relativePath, revision: file.revision }
          : file
      })
      indexWorker.current.postMessage({ requestId, files: updates })
      workerFiles.current = new Map(files.map(file => [file.fileId, file]))
    }
    else {
      let chars = 0
      const fallback = files
        .filter((file) => {
          if (chars + file.text.length > 50_000) return false
          chars += file.text.length
          return true
        })
        .slice(0, 16)
      if (fallback.length < files.length) setIndexInputPartial(true)
      indexRevisions.current = new Map(fallback.map(file => [file.fileId, file.revision]))
      indexPaths.current = new Map(fallback.map(file => [file.fileId, file.relativePath]))
      pendingRevisions.current = null
      const indexer = fallbackIndexer.current ?? (fallbackIndexer.current = new LatexProjectIndexer())
      setIndex(indexer.index(fallback, { maxDurationMs: 40 }))
    }
  }, [entries, indexVersion])
  const invalidateIndex = () => {
    scanSerial.current++
    indexRequest.current++
    pendingRevisions.current = null
    if (indexTimer.current) clearTimeout(indexTimer.current)
    indexTimer.current = null
  }
  const resetIndex = () => {
    invalidateIndex()
    indexRef.current.clear()
    fallbackIndexer.current?.clear()
    workerFiles.current.clear()
    indexWorker.current?.postMessage({ requestId: indexRequest.current, files: [] })
    documentTexts.current = new WeakMap()
    indexRevisions.current = new Map()
    indexPaths.current = new Map()
    setIndex(indexLatexProject([]))
    setIndexPartial(false)
    setIndexInputPartial(false)
  }
  return { index, indexRef, indexRevisions, indexPaths, indexPartial, indexInputPartial, scheduleIndex, cacheDoc, scanProject, resetIndex, invalidateIndex }
}
