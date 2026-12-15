// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { defaultAiSettings } from '@neuprose/ai-provider'
import { Home } from '../src/renderer/src/Home'
import { prepareBackground } from '../src/renderer/src/HomeBackground'
import { HOME_CHANNELS } from '../src/shared/home-api'
import { LocaleProvider } from '../src/renderer/src/locale'
import type { RecentEntry } from '../src/shared/home-api'

let root: Root
let container: HTMLDivElement
let viewport: EventTarget & { matches: boolean }
const files: RecentEntry[] = [
  {
    path: '/fixtures/brief.docx',
    name: 'brief.docx',
    ext: 'docx',
    mtimeMs: 1,
    sizeBytes: 10,
    starred: true,
  },
  {
    path: '/fixtures/budget.xlsx',
    name: 'budget.xlsx',
    ext: 'xlsx',
    mtimeMs: 2,
    sizeBytes: 20,
    starred: false,
  },
]
const page = (starred: boolean) =>
  vi.fn(async (query: { ext?: string; limit?: number }) => {
    const entries = files.filter(
      (file) => (!starred || file.starred) && (!query.ext || file.ext === query.ext),
    )
    return {
      entries: query.limit === 0 ? [] : entries,
      total: entries.length,
      totalAll: entries.length,
      offset: 0,
    }
  })

beforeEach(async () => {
  viewport = Object.assign(new EventTarget(), { matches: false })
  vi.stubGlobal('matchMedia', (query: string) =>
    query.includes('max-width') ? viewport : Object.assign(new EventTarget(), { matches: false }),
  )
  HTMLElement.prototype.scrollTo = vi.fn()
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  vi.stubGlobal(
    'fetch',
    vi.fn(() => {
      throw new Error('No network in navigation tests')
    }),
  )
  window.aiOffice = {
    onboardingSeen: async () => true,
    folderRoots: async () => [],
    onFolderChanged: () => () => {},
    recents: page(false),
    starred: page(true),
    starredGroups: async () => [],
    onOpenSettings: () => () => {},
    kbList: async () => [],
    aiGetSettings: async () => defaultAiSettings(),
    onAiSettingsChanged: () => () => {},
  } as unknown as Window['aiOffice']
  container = document.createElement('div')
  document.body.append(container)
  root = createRoot(container)
  await act(async () =>
    root.render(createElement(LocaleProvider, { initial: 'en', children: createElement(Home) })),
  )
})
afterEach(async () => {
  await act(async () => root.unmount())
  container.remove()
  vi.unstubAllGlobals()
})
function nav(label: string): HTMLButtonElement {
  return [...container.querySelectorAll<HTMLButtonElement>('.studio-lib-tabs button')].find(
    (button) => button.querySelector('.nav-label')?.textContent === label,
  )!
}
async function click(button: HTMLButtonElement) {
  expect(button).toBeTruthy()
  await act(async () => button.click())
}
function selected(): string[] {
  return [...container.querySelectorAll('.studio-lib-tabs .active .nav-label')].map(
    (label) => label.textContent!,
  )
}

describe('Home library navigation', () => {
  it('keeps local actions available on every tab without the research workflow', async () => {
    expect(selected()).toEqual(['Home'])
    expect(Object.values(HOME_CHANNELS).some(channel => channel.startsWith('home:research'))).toBe(false)
    expect(container.querySelector('.home-background, [data-testid*="research"], [data-testid="home-quick-presentation"]')).toBeNull()
    for (const label of ['Recent', 'Starred', 'Home']) {
      await click(nav(label))
      expect(container.querySelectorAll('.studio-create-tile')).toHaveLength(label === 'Home' ? 6 : 0)
      for (const action of ['new', 'open-folder', 'open-local', 'quick-agent'])
        expect(container.querySelector(`[data-testid="home-${action}"]`)).not.toBeNull()
    }
  })

  it('rejects oversized files and forged image types before decoding', async () => {
    const decode = vi.fn()
    vi.stubGlobal('createImageBitmap', decode)
    const huge = { size: 13 * 1024 * 1024, arrayBuffer: vi.fn() }
    await expect(prepareBackground(huge as unknown as Blob)).rejects.toThrow('size')
    expect(huge.arrayBuffer).not.toHaveBeenCalled()
    const header = new Uint8Array(32)
    const file = { size: 32, type: 'image/png', arrayBuffer: async () => header.buffer }
    await expect(prepareBackground(file as Blob)).rejects.toThrow('format')
    header.set([137, 80, 78, 71])
    new DataView(header.buffer).setUint32(16, 6000)
    new DataView(header.buffer).setUint32(20, 5000)
    await expect(prepareBackground(file as Blob)).rejects.toThrow('format')
    expect(decode).not.toHaveBeenCalled()
  })

  it('keeps the agent visible on resize and switches docks on narrow screens', async () => {
    const tree = container.querySelector<HTMLButtonElement>('[data-testid="home-tree-toggle"]')!
    const agent = container.querySelector<HTMLButtonElement>('[data-testid="home-agent-toggle"]')!
    await click(tree)
    await click(agent)
    expect(tree.getAttribute('aria-expanded')).toBe('true')
    expect(agent.getAttribute('aria-expanded')).toBe('true')
    await act(async () => {
      viewport.matches = true
      viewport.dispatchEvent(new Event('change'))
    })
    expect(tree.getAttribute('aria-expanded')).toBe('false')
    expect(agent.getAttribute('aria-expanded')).toBe('true')
    await click(tree)
    expect(tree.getAttribute('aria-expanded')).toBe('true')
    expect(agent.getAttribute('aria-expanded')).toBe('false')
  })

  it('uses the same composer from the quick action and the create menu', async () => {
    const agent = container.querySelector<HTMLButtonElement>('[data-testid="home-agent-toggle"]')!
    const input = container.querySelector<HTMLTextAreaElement>('.asp-input')!
    expect(input.closest('[inert]')).not.toBeNull()
    await click(container.querySelector<HTMLButtonElement>('[data-testid="home-new"]')!)
    const commands = document.querySelectorAll<HTMLButtonElement>('.studio-command-menu button')
    await click(commands[commands.length - 1]!)
    expect(agent.getAttribute('aria-expanded')).toBe('true')
    expect(input.closest('[inert]')).toBeNull()
    await click(container.querySelector<HTMLButtonElement>('[data-testid="agent-collapse"]')!)
    expect(agent.getAttribute('aria-expanded')).toBe('false')
    await click(container.querySelector<HTMLButtonElement>('[data-testid="home-quick-agent"]')!)
    expect(container.querySelectorAll('.asp-input')).toHaveLength(1)
    expect(container.querySelector('.asp-input')).toBe(input)
    expect(input.closest('[inert]')).toBeNull()
    expect(fetch).not.toHaveBeenCalled()
  })

  it.each(['Recent', 'Starred'])('selects exactly one library tab after choosing %s', async (to) => {
    await click(nav(to))
    expect(selected()).toEqual([to])
    expect(nav(to).getAttribute('aria-selected')).toBe('true')
    expect(container.querySelector('.content')?.textContent).toContain('brief.docx')
    if (to === 'Starred')
      expect(container.querySelector('.content')?.textContent).not.toContain('budget.xlsx')
    expect(fetch).not.toHaveBeenCalled()
  })

  it('keeps the file-type filter when switching library tabs', async () => {
    const filter = container.querySelector<HTMLButtonElement>('[data-testid="home-filter"]')!
    await click(filter)
    const docs = [...document.querySelectorAll<HTMLButtonElement>('.studio-command-menu button')].find(
      (button) => button.textContent === 'Docs',
    )!
    await click(docs)
    expect(container.querySelector('.content')?.textContent).toContain('brief.docx')
    expect(container.querySelector('.content')?.textContent).not.toContain('budget.xlsx')
    await click(nav('Starred'))
    await click(nav('Recent'))
    expect(selected()).toEqual(['Recent'])
    expect(container.querySelector('[data-testid="home-filter"].is-active')?.textContent).toBe('Docs')
    expect(container.querySelector('.content')?.textContent).not.toContain('budget.xlsx')
    expect(window.aiOffice.recents).toHaveBeenLastCalledWith(
      expect.objectContaining({ ext: 'docx' }),
    )
  })
})
