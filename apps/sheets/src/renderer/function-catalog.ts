import { FunctionType, type IFunctionInfo } from '@univerjs/engine-formula'
import { IDescriptionService } from '@univerjs/sheets-formula'

import { parseSyntaxParams, type ParamInfo } from './function-arguments'
import type { UniverRuntime } from './univer-state'

export interface FunctionSpec {
  readonly name: string
  readonly category: string
  readonly syntax: string
  readonly abstract: string
  readonly description: string
  readonly params: readonly ParamInfo[]
}

export const FUNCTION_CATEGORIES = [
  'Financial',
  'Date & Time',
  'Math',
  'Statistical',
  'Lookup',
  'Database',
  'Text',
  'Logical',
  'Information',
  'Engineering',
  'Cube',
  'Compatibility',
  'Web',
  'Array',
  'Other',
] as const

export type FunctionCategory = (typeof FUNCTION_CATEGORIES)[number]

const CATEGORY_BY_TYPE: Partial<Record<FunctionType, FunctionCategory>> = {
  [FunctionType.Financial]: 'Financial',
  [FunctionType.Date]: 'Date & Time',
  [FunctionType.Math]: 'Math',
  [FunctionType.Statistical]: 'Statistical',
  [FunctionType.Lookup]: 'Lookup',
  [FunctionType.Database]: 'Database',
  [FunctionType.Text]: 'Text',
  [FunctionType.Logical]: 'Logical',
  [FunctionType.Information]: 'Information',
  [FunctionType.Engineering]: 'Engineering',
  [FunctionType.Cube]: 'Cube',
  [FunctionType.Compatibility]: 'Compatibility',
  [FunctionType.Web]: 'Web',
  [FunctionType.Array]: 'Array',
  [FunctionType.User]: 'Other',
}

export function functionSyntax(
  info: Pick<IFunctionInfo, 'functionName' | 'functionParameter'>,
): string {
  const parts = info.functionParameter.map((param) =>
    param.require ? param.name : `[${param.name}]`,
  )
  if (info.functionParameter.some((param) => param.repeat)) parts.push('…')
  return `${info.functionName}(${parts.join(', ')})`
}

export function readLiveFunctionInfos(runtime: UniverRuntime): IFunctionInfo[] {
  return [...runtime.univer.__getInjector().get(IDescriptionService).getDescriptions().values()]
}

export function buildFunctionCatalog(
  live: readonly IFunctionInfo[],
  fallback: readonly Omit<FunctionSpec, 'params'>[] = [],
): FunctionSpec[] {
  const byName = new Map<string, FunctionSpec>()
  for (const info of live) {
    const category = CATEGORY_BY_TYPE[info.functionType]
    if (!category) continue
    const name = info.functionName.toUpperCase()
    byName.set(name, {
      name,
      category,
      syntax: functionSyntax({ ...info, functionName: name }),
      abstract: info.abstract,
      description: info.description,
      params: info.functionParameter.map((param) => ({
        name: param.name,
        detail: param.detail,
        require: param.require === 1,
        repeat: param.repeat === 1,
      })),
    })
  }
  for (const spec of fallback) {
    if (!byName.has(spec.name)) {
      byName.set(spec.name, { ...spec, params: parseSyntaxParams(spec.syntax) })
    }
  }
  return [...byName.values()].sort((a, b) => a.name.localeCompare(b.name))
}
