import { FUNCTION_NAMES_MATH, IFunctionService } from '@univerjs/engine-formula'

import { setSupportedFunctionProbe } from './univer-sync'
import type { UniverRuntime } from './univer-state'

const BUILTIN_SENTINEL = FUNCTION_NAMES_MATH.SUM

export function installSupportedFunctionProbe(runtime: UniverRuntime): { dispose(): void } {
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  setSupportedFunctionProbe({
    ready: () => functionService.hasExecutor(BUILTIN_SENTINEL),
    supports: (name) => functionService.hasExecutor(name),
  })
  return {
    dispose() {
      setSupportedFunctionProbe(null)
    },
  }
}
