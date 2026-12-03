import { createElement } from 'react'
import type { ComponentType, KeyboardEvent as ReactKeyboardEvent, ReactElement } from 'react'
import { ComponentManager } from '@univerjs/ui'

import type { UniverRuntime } from './univer-state'

const MENU_ITEM_INPUT_COMPONENT = 'UI_PLUGIN_SHEETS_MENU_ITEM_INPUT_COMPONENT'

const INSTALL_RETRIES = 20
const INSTALL_RETRY_MS = 500

export function wrapWithEnterActivation(
  Original: ComponentType<Record<string, unknown>>,
): (props: Record<string, unknown>) => ReactElement {
  return function MenuItemInputWithEnter(props: Record<string, unknown>): ReactElement {
    return createElement(
      'div',
      {

        style: { display: 'contents' },
        onKeyDown: (event: ReactKeyboardEvent) => {
          if (event.key !== 'Enter') return
          const row = (event.target as HTMLElement).closest('button')

          if (row) setTimeout(() => row.click(), 0)
        },
      },
      createElement(Original, props),
    )
  }
}

export function installMenuInputEnter(runtime: UniverRuntime): void {
  const componentManager = runtime.univer.__getInjector().get(ComponentManager)
  const attempt = (retries: number): void => {
    const original = componentManager.get(MENU_ITEM_INPUT_COMPONENT) as
      ComponentType<Record<string, unknown>> | undefined
    if (!original) {
      if (retries > 0) setTimeout(() => attempt(retries - 1), INSTALL_RETRY_MS)
      return
    }
    componentManager.register(MENU_ITEM_INPUT_COMPONENT, wrapWithEnterActivation(original))
  }
  attempt(INSTALL_RETRIES)
}
