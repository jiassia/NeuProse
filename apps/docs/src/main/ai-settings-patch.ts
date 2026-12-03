import type { AiSettings } from '@neuprose/ai-provider'

const SETTINGS_FIELDS = {
  provider: true,
  providers: true,
  completion: true,
  inlineCompletion: true,
  customEndpoints: true,
  customEndpoint: true,
  modelLimits: true,
  media: true,
  search: true,
  maxOutputTokens: true,
} satisfies Record<keyof AiSettings, true>

const FORBIDDEN_KEYS = new Set(['__proto__', 'prototype', 'constructor'])

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

export function applyAiSettingsPatch(settings: AiSettings, operations: unknown): AiSettings {
  if (!Array.isArray(operations)) throw new Error('Invalid AI settings patch')

  const updated: Record<string, unknown> = { ...settings }
  for (const operation of operations) {
    if (!isRecord(operation)) throw new Error('Invalid AI settings patch operation')
    if (Object.keys(operation).some((key) => !['path', 'value', 'remove'].includes(key))) {
      throw new Error('Invalid AI settings patch operation')
    }

    const { path, value, remove } = operation
    const hasValue = Object.hasOwn(operation, 'value')
    if (
      (remove !== undefined && remove !== true) ||
      (remove === true) === hasValue ||
      (hasValue && value === undefined) ||
      !Array.isArray(path) ||
      path.length === 0 ||
      path.some((key) => typeof key !== 'string' || key.length === 0 || FORBIDDEN_KEYS.has(key)) ||
      !Object.hasOwn(SETTINGS_FIELDS, path[0])
    ) {
      throw new Error('Invalid AI settings patch operation')
    }

    if (
      (path.length > 1 && (path[0] === 'customEndpoints' || path[0] === 'modelLimits')) ||
      (path.length > 4 &&
        path[0] === 'providers' &&
        path[2] === 'profile' &&
        (path[3] === 'modelProfiles' || path[3] === 'probedProfiles'))
    ) {
      throw new Error('AI settings patch path cannot traverse an array')
    }

    let parent = updated
    let missingParent = false
    for (const key of path.slice(0, -1) as string[]) {
      const child = Object.hasOwn(parent, key) ? parent[key] : undefined
      if (child === undefined) {
        if (remove === true) {
          missingParent = true
          break
        }
        parent[key] = {}
      } else if (isRecord(child)) {

        parent[key] = { ...child }
      } else {
        throw new Error('AI settings patch path is not an object')
      }
      parent = parent[key] as Record<string, unknown>
    }
    if (missingParent) continue

    const key = path[path.length - 1] as string
    if (remove === true) delete parent[key]
    else parent[key] = value
  }
  return updated as unknown as AiSettings
}

function valueAtPath(object: unknown, path: string[]): { exists: boolean; value?: unknown } {
  let value: unknown = object
  for (const key of path) {
    if (!isRecord(value) || !Object.hasOwn(value, key)) return { exists: false }
    value = value[key]
  }
  return { exists: true, value }
}

export function assertAiSettingsPatchResult(
  operations: unknown,
  updated: AiSettings,
  sanitized: AiSettings,
): void {

  for (const operation of operations as { path: string[]; remove?: true }[]) {
    if (operation.remove === true) continue
    const proposed = valueAtPath(updated, operation.path)
    if (!proposed.exists || valueAtPath(sanitized, operation.path).exists) continue
    const value = proposed.value
    const isClear =
      (typeof value === 'string' && value.trim().length === 0) ||
      (Array.isArray(value) && value.length === 0) ||
      (isRecord(value) && Object.keys(value).length === 0)
    if (!isClear) throw new Error('Invalid AI settings patch value')
  }
}
