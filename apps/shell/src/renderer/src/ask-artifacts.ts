import { CREATE_DOCUMENT_TOOL, RUN_NEUPROSE_TOOL, type AgentToolCall } from '@neuprose/agent-core'

export type ArtifactStatus = 'building' | 'done' | 'failed'

export interface Artifact {

  callId: string

  name: string
  path?: string
  status: ArtifactStatus

  error?: string
}

const DOC_EXT = /\.(docx|xlsx|pptx|pdf|md|html|csv|png|jpe?g)$/i

function baseName(path: string): string {
  return path.split(/[\\/]/).pop() ?? path
}

export function artifactTarget(call: AgentToolCall): string | null {
  if (call.name === CREATE_DOCUMENT_TOOL) {
    const title = typeof call.input.title === 'string' ? call.input.title.trim() : ''
    const format = call.input.format === 'md' ? 'md' : 'docx'
    return `${title || 'Untitled'}.${format}`
  }
  if (call.name !== RUN_NEUPROSE_TOOL || !Array.isArray(call.input.args)) return null
  const args = call.input.args as unknown[]
  const at = args.indexOf('--out')
  const out = at >= 0 ? args[at + 1] : undefined
  if (typeof out !== 'string' || !out) return null

  return DOC_EXT.test(out) ? out : null
}

export function artifactFromCall(call: AgentToolCall, outDir?: string | null): Artifact | null {
  const target = artifactTarget(call)
  if (!target) return null
  if (outDir && call.name === RUN_NEUPROSE_TOOL && !isInside(outDir, target)) return null
  return { callId: call.id, name: baseName(target), status: 'building' }
}

function isInside(dir: string, path: string): boolean {
  const root = dir.replace(/[\\/]+$/, '')
  return path.startsWith(`${root}/`) || path.startsWith(`${root}\\`)
}

export function settleArtifact(
  artifacts: readonly Artifact[],
  call: AgentToolCall,
  execution: { output: string; isError?: boolean },
): Artifact[] {
  const index = artifacts.findIndex((a) => a.callId === call.id)
  if (index < 0) return [...artifacts]
  const current = artifacts[index]!

  const path = /^\s*(?:output_path|path): (.+)$/m.exec(execution.output)?.[1]?.trim() ?? undefined
  const next: Artifact = execution.isError
    ? {
        ...current,
        status: 'failed',
        error:
          /^summary: (.+)$/m.exec(execution.output)?.[1]?.trim() ??
          execution.output.split('\n')[0]?.slice(0, 160),
      }
    : { ...current, status: 'done', ...(path ? { path, name: baseName(path) } : {}) }
  const out = [...artifacts]
  out[index] = next
  return out
}

export function retryInstruction(artifact: Artifact): string {
  return artifact.error
    ? `Build ${artifact.name} again; the previous attempt failed with: ${artifact.error}`
    : `Build ${artifact.name} again.`
}
