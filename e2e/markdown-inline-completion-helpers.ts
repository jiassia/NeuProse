import { createServer, type ServerResponse } from 'node:http'
import { mkdir, mkdtemp, realpath, rm, writeFile } from 'node:fs/promises'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { defaultAiSettings, resolveCustomEndpoints } from '@neuprose/ai-provider'
import { expect, type Locator, type Page } from '@playwright/test'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'

export type MarkdownSurface = 'visual' | 'source'
type Reply = { kind: 'complete'; text: string } | { kind: 'hold' } | { kind: 'empty' }

/** A local OpenAI-compatible endpoint that can hold an in-flight response. */
export class CompletionEndpoint {
  readonly requests: Record<string, unknown>[] = []
  readonly held: { response: ServerResponse; closed: boolean }[] = []
  replies: Reply[] = []
  fallback: Reply = { kind: 'empty' }
  private readonly server = createServer(async (request, response) => {
    let body = ''
    for await (const part of request) body += part
    this.requests.push(JSON.parse(body) as Record<string, unknown>)
    const reply = this.replies.shift() ?? this.fallback
    response.on('error', () => {})
    response.writeHead(200, { 'Content-Type': 'text/event-stream' })
    if (reply.kind === 'hold') {
      const held = { response, closed: false }
      this.held.push(held)
      response.on('close', () => { held.closed = true })
      response.flushHeaders()
      return
    }
    if (reply.kind === 'complete') this.send(response, reply.text)
    response.end('data: [DONE]\n\n')
  })

  async listen(): Promise<string> {
    await new Promise<void>((resolve, reject) => {
      this.server.once('error', reject)
      this.server.listen(0, '127.0.0.1', resolve)
    })
    return `http://127.0.0.1:${(this.server.address() as AddressInfo).port}/v1`
  }

  finishHeld(index: number, text: string): boolean {
    const held = this.held[index]
    if (!held) throw new Error(`No held response at index ${index}`)
    if (!held.response.destroyed) {
      this.send(held.response, text)
      held.response.end('data: [DONE]\n\n')
      return true
    }
    return false
  }

  private send(response: ServerResponse, text: string): void {
    response.write('data: ' + JSON.stringify({ choices: [{ index: 0, delta: { content: text } }] }) + '\n\n')
  }

  async close(): Promise<void> {
    this.server.closeAllConnections()
    await new Promise<void>((resolve) => this.server.close(() => resolve()))
  }
}

export interface MarkdownCompletionFixture {
  endpoint: CompletionEndpoint
  launched: LaunchedApp
  page: Page
  source: string
  close(): Promise<void>
}

/** Opens an actual .md file using a separate Electron profile and local provider. */
export async function openMarkdownCompletionFixture(original: string, name: string): Promise<MarkdownCompletionFixture> {
  const home = await mkdtemp(join(tmpdir(), 'np-md-completion-'))
  const profile = join(home, 'profile')
  const source = join(home, 'note.md')
  const endpoint = new CompletionEndpoint()
  let launched: LaunchedApp | undefined
  const close = async () => {
    await endpoint.close()
    try {
      if (launched) await closeAndSaveVideo(launched, name)
    } finally {
      const target = await realpath(home)
      if (dirname(target) !== await realpath(tmpdir()) || !basename(target).startsWith('np-md-completion-')) {
        throw new Error('Unsafe fixture cleanup path')
      }
      await rm(target, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 })
    }
  }
  try {
    const baseUrl = await endpoint.listen()
    const config = defaultAiSettings()
    config.provider = 'custom'
    config.providers.custom = {
      apiKey: 'fixture-only', baseUrl, model: 'chat-fixture', profile: { api: 'openai-compatible' },
    }
    const settings = resolveCustomEndpoints(config)
    settings.completion = {
      enabled: true, provider: 'custom', customEndpointId: settings.customEndpoints![0]!.id,
      model: 'completion-fixture', thinking: 'auto',
    }
    await mkdir(profile)
    await writeFile(join(profile, 'ai-settings.json'), JSON.stringify(settings))
    await writeFile(source, original)
    launched = await launchShell({
      userDataDir: profile, onboardingSeen: true, openFile: source,
      settings: { restoreLastSession: false }, env: { NEUPROSE_AUTH_DIR: join(home, 'auth') },
      videoDir: name,
    })
    const page = await waitForPageWithUrl(launched.app, '://markdown/')
    await expect(page.locator('.doc-editor')).toBeVisible()
    return { endpoint, launched, page, source, close }
  } catch (error) {
    await close()
    throw error
  }
}

export function surfaceLocator(page: Page, surface: MarkdownSurface): Locator {
  return page.locator(surface === 'visual' ? '.doc-editor' : '.source-textarea')
}

export async function switchSurface(page: Page, surface: MarkdownSurface): Promise<Locator> {
  // The module URL becomes available before the editor mounts and binds its shortcuts.
  await expect(page.locator('.doc-editor:visible, .source-textarea:visible').first()).toBeVisible()
  const source = page.locator('.source-textarea')
  if (await source.isVisible() !== (surface === 'source')) await page.keyboard.press('ControlOrMeta+e')
  const editor = surfaceLocator(page, surface)
  await expect(editor).toBeVisible()
  return editor
}

/** Place the caret through the rendered host; all edits still use Chromium input. */
export async function placeCaretAfter(page: Page, surface: MarkdownSurface, text: string): Promise<Locator> {
  const editor = await switchSurface(page, surface)
  if (surface === 'source') {
    await editor.focus()
    await editor.evaluate((node, needle) => {
      const textarea = node as HTMLTextAreaElement
      const start = textarea.value.indexOf(needle)
      if (start < 0) throw new Error(`Cannot find caret target ${needle}`)
      const end = start + needle.length
      textarea.setSelectionRange(end, end)
    }, text)
  } else {
    const block = editor.locator('p, li, h1, h2, h3').filter({ hasText: text }).last()
    await expect(block).toBeVisible()
    await block.click()
    await block.evaluate((element, needle) => {
      const start = (element.textContent ?? '').indexOf(needle)
      if (start < 0) throw new Error(`Cannot find caret target ${needle}`)
      let offset = start + needle.length
      const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT)
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const length = node.textContent?.length ?? 0
        if (offset <= length) {
          window.getSelection()!.collapse(node, offset)
          document.dispatchEvent(new Event('selectionchange'))
          return
        }
        offset -= length
      }
      throw new Error('The cursor position is outside the paragraph')
    }, text)
  }
  return editor
}

export async function visibleDocumentText(page: Page, surface: MarkdownSurface): Promise<string> {
  const editor = surfaceLocator(page, surface)
  if (surface === 'source') return editor.inputValue()
  return editor.evaluate((node) => {
    const copy = node.cloneNode(true) as HTMLElement
    copy.querySelectorAll('.neuprose-inline-completion-ghost').forEach((ghost) => ghost.remove())
    return copy.innerText || copy.textContent || ''
  })
}
