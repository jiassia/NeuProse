import { LatexProjectIndexer, type LatexProjectIndex, type LatexSourceFile } from './project-index'

export type LatexIndexFileUpdate = Omit<LatexSourceFile, 'text'> & { text?: string }

export interface LatexIndexRequest {
  requestId: number
  files: LatexIndexFileUpdate[]
}
export type LatexIndexResponse =
  { requestId: number; index: LatexProjectIndex } | { requestId: number; error: string }

const worker = globalThis as unknown as {
  onmessage: ((event: MessageEvent<LatexIndexRequest>) => void) | null
  postMessage: (response: LatexIndexResponse) => void
}
const indexer = new LatexProjectIndexer()
let filesById = new Map<string, LatexSourceFile>()
worker.onmessage = ({ data }) => {
  try {
    const next = new Map<string, LatexSourceFile>()
    for (const file of data.files) {
      const previous = filesById.get(file.fileId)
      const text = file.text ?? (previous?.revision === file.revision && previous.relativePath === file.relativePath ? previous.text : undefined)
      if (text === undefined || next.has(file.fileId)) throw new Error('Incomplete project index update')
      next.set(file.fileId, { fileId: file.fileId, relativePath: file.relativePath, revision: file.revision, text })
    }
    const index = indexer.index([...next.values()])
    filesById = next
    worker.postMessage({ requestId: data.requestId, index })
  } catch (error) {
    worker.postMessage({
      requestId: data.requestId,
      error: error instanceof Error ? error.message : String(error),
    })
  }
}
