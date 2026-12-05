import { relative, sep } from 'node:path'
import { statSync } from 'node:fs'
import { RuntimeError, type RuntimeToolDefinition } from '../../../../packages/agent-runtime/src/types'
import { createAccessPolicy } from './agent-access-policy'

/** The chooser resolves file names, but opening it never extracts document contents. */
export function selectedProjectPaths(directory: string, selected: string[]): string[] {
  if (selected.length > 20) throw new RuntimeError('PAYLOAD_LIMIT', 'Select up to 20 files.')
  const policy = createAccessPolicy({ authorizedRoots: () => [directory] })
  return [...new Set(selected.map(file => {
    const actual = policy.check(file, 'read').path
    const path = relative(directory, actual).split(sep).join('/')
    if (!statSync(actual).isFile() || path.split('/').some(part =>
      part.startsWith('.') || part.startsWith('~$') || part === 'node_modules'))
      throw new RuntimeError('INVALID_ARGUMENT', 'Select a visible project file.')
    return path
  }))].sort()
}

export function selectedSourceReader(reader: RuntimeToolDefinition, paths: string[]): RuntimeToolDefinition {
  const allowed = new Set(paths)
  const schema = reader.inputSchema as { properties: Record<string, unknown> }
  return {
    ...reader, name: 'folder_read_selected',
    description: 'Read one file from the selected sources. Use the exact relative path in the schema. ' + reader.description,
    inputSchema: { ...reader.inputSchema, properties: { ...schema.properties, path: { type: 'string', enum: [...allowed] } } },
    execute(input, context) {
      if (typeof input.path !== 'string' || !allowed.has(input.path))
        throw new RuntimeError('CAPABILITY_DENIED', 'This file is outside the selected source list.')
      return reader.execute(input, context)
    },
  }
}
