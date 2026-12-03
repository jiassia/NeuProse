import { IRenderManagerService } from '@univerjs/engine-render'

import type { UniverRuntime } from './univer-state'

export function installFilterRangeOutlineSuppression(runtime: UniverRuntime): void {
  const service = runtime.univer.__getInjector().get(IRenderManagerService)
  const original = service.registerRenderModule.bind(service)
  const patched: typeof service.registerRenderModule = (type, dep) => {
    const ctor = Array.isArray(dep) ? dep[0] : dep
    const prototype = (ctor as { prototype?: Record<string, unknown> } | undefined)?.prototype
    if (
      prototype &&
      typeof prototype._renderRange === 'function' &&
      typeof prototype._renderButtons === 'function'
    ) {
      prototype._renderRange = () => {}
    }
    return original(type, dep)
  }
  ;(service as { registerRenderModule: typeof service.registerRenderModule }).registerRenderModule =
    patched
}
