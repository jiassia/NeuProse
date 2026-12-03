import { indexLatexProject, type LatexSourceFile } from '../language/project-index'

const worker = globalThis as unknown as {
  onmessage: ((event: MessageEvent<LatexSourceFile[]>) => void) | null
  postMessage: (response: unknown) => void
}
worker.onmessage = ({ data }) => {
  try {
    worker.postMessage({ index: indexLatexProject(data, {
      maxFiles: 1024, maxDocumentLength: 8_000_000, maxTotalLength: 32_000_000,
      maxEntries: 50_000, maxDurationMs: 5000,
    }) })
  } catch (error) {
    worker.postMessage({ error: error instanceof Error ? error.message : String(error) })
  }
}
