import { readFile } from 'node:fs/promises'
import { expect, test, type Page } from '@playwright/test'
import {
  openMarkdownCompletionFixture, placeCaretAfter, surfaceLocator, switchSurface,
  visibleDocumentText, type MarkdownSurface,
} from './markdown-inline-completion-helpers'

const original = '# Session\n\nMeasured position\n'
const ghostSelector = '.neuprose-inline-completion-ghost'

async function expectText(page: Page, surface: MarkdownSurface, expected: string): Promise<void> {
  await expect.poll(() => visibleDocumentText(page, surface)).toContain(expected)
}

for (const surface of ['visual', 'source'] as const) {
  test(`${surface}: a preview at the bottom of the editor fits above the caret`, async () => {
    const info = test.info()
    const before = Array.from({ length: 45 }, (_, i) => `前文 ${i}`).join('\n\n')
    const after = Array.from({ length: 45 }, (_, i) => `后文 ${i}`).join('\n\n')
    const original = before + '\n\n目标位置，保留后文。\n\n' + after + '\n'
    const fixture = await openMarkdownCompletionFixture(original, `markdown-ghost-bottom-${surface}`)
    const { page, endpoint, source } = fixture
    const candidate = '这是靠近页底的建议。'
    endpoint.fallback = { kind: 'complete', text: candidate }
    try {
      const editor = await placeCaretAfter(page, surface, '目标位置')
      await page.keyboard.insertText('甲')
      const ghost = page.locator(ghostSelector)
      await expect(ghost).toHaveText(candidate)
      const desired = await editor.evaluate((element, mode) => {
        const sourceMode = mode === 'source', textarea = element as HTMLTextAreaElement
        const scroller = sourceMode ? textarea : element.closest<HTMLElement>('.editor-scroll')!
        const style = getComputedStyle(element), box = scroller.getBoundingClientRect()
        const bottom = sourceMode ? box.bottom - parseFloat(style.paddingBottom) : box.bottom
        const line = parseFloat(style.lineHeight)
        const caretTop = sourceMode
          ? box.top + parseFloat(style.paddingTop) + (textarea.value.slice(0, textarea.selectionStart).split('\n').length - 1) * line - textarea.scrollTop
          : getSelection()!.getRangeAt(0).getBoundingClientRect().top
        const top = bottom - line - 2
        scroller.scrollTop += caretTop - top
        return { top, bottom: box.bottom }
      }, surface)
      await expect.poll(() => ghost.evaluate((el, bounds) => {
        const r = el.getBoundingClientRect()
        return r.height > 0 && r.bottom <= bounds.top + 3 && r.bottom < bounds.bottom
      }, desired)).toBe(true)
      await page.screenshot({ path: info.outputPath('页底候选.png') })
      await editor.press('Tab')
      await editor.press('ControlOrMeta+s')
      await expect.poll(() => readFile(source, 'utf8')).toBe(original.replace('目标位置', '目标位置甲' + candidate))
    } finally { await fixture.close() }
  })
  test(`${surface}: a long inline preview stays inside the writing area at its right edge`, async () => {
    const info = test.info()
    const original = '边界稿件\n\n另段保留。\n'
    const fixture = await openMarkdownCompletionFixture(original, `markdown-ghost-bounds-${surface}`)
    const { page, endpoint, source, launched } = fixture
    const candidate = '连续中文排版测试'.repeat(8) + 'UnbrokenIdentifier'.repeat(8)
    endpoint.fallback = { kind: 'complete', text: candidate }
    try {
      const editor = await placeCaretAfter(page, surface, '边界稿件')
      const filler = await editor.evaluate((el, mode) => {
        const block = mode === 'source' ? el : el.querySelector('p')!
        const style = getComputedStyle(block)
        const width = block.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight)
        const ctx = document.createElement('canvas').getContext('2d')!
        ctx.font = style.font
        return '测'.repeat(Math.max(1, Math.floor((width - ctx.measureText('边界稿件').width) / ctx.measureText('测').width) - 2))
      }, surface)
      await page.keyboard.insertText(filler)
      const ghost = page.locator(ghostSelector)
      await expect(ghost).toHaveText(candidate)
      const withinBounds = () => ghost.evaluate((el, mode) => {
        const block = document.querySelector<HTMLElement>(mode === 'source' ? '.source-textarea' : '.doc-editor p')!
        const rect = block.getBoundingClientRect(), style = getComputedStyle(block), box = el.getBoundingClientRect()
        const sx = rect.width / block.offsetWidth
        const left = rect.left + (block.clientLeft + parseFloat(style.paddingLeft)) * sx
        const right = rect.left + (block.clientLeft + block.clientWidth - parseFloat(style.paddingRight)) * sx
        const frame = document.querySelector(mode === 'source' ? '.source-textarea' : '.editor-scroll')!.getBoundingClientRect()
        const text = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()
        if (!text) return false
        const range = document.createRange()
        range.setStart(text, 0)
        range.setEnd(text, 1)
        const glyph = range.getBoundingClientRect()
        return box.width > 0 && box.height > 0 && box.left >= left - 1 && box.right <= right + 1 &&
          box.top >= frame.top - 1 && box.bottom <= frame.bottom + 1 && glyph.left >= left - 1 && glyph.right <= right + 1 &&
          glyph.top >= box.top - 1 && glyph.bottom <= box.bottom + 1 && el.scrollWidth <= el.clientWidth + 1
      }, surface)
      await expect.poll(withinBounds).toBe(true)
      await launched.app.evaluate(({ BrowserWindow }) => {
        const win = BrowserWindow.getAllWindows().find(w => w.isVisible())!
        const [width, height] = win.getSize()
        win.setSize(Math.max(800, width - 164), height)
      })
      // A resize can place the source caret outside its unwrapped, horizontally scrolled line.
      await placeCaretAfter(page, surface, filler)
      await page.keyboard.insertText('字')
      await expect(ghost).toHaveText(candidate)
      await expect.poll(withinBounds).toBe(true)
      await page.screenshot({ path: info.outputPath('预览边界.png') })
      await editor.press('ControlOrMeta+s')
      await expect.poll(() => readFile(source, 'utf8')).toBe(original.replace('边界稿件', '边界稿件' + filler + '字'))
      await editor.press('Tab')
      await editor.press('ControlOrMeta+s')
      await expect.poll(() => readFile(source, 'utf8')).toBe(original.replace('边界稿件', '边界稿件' + filler + '字' + candidate))
    } finally { await fixture.close() }
  })
  test(`${surface}: preview, save, copy, accept, reject and independent history`, async ({}, info) => {
    test.setTimeout(120_000)
    const fixture = await openMarkdownCompletionFixture(original, `markdown-inline-${surface}`)
    const { endpoint, launched, page, source } = fixture
    const candidate = ' continued safely.'
    endpoint.fallback = { kind: 'complete', text: candidate }
    const oldClipboard = await launched.app.evaluate(({ clipboard }) => clipboard.readText())
    try {
      const editor = await placeCaretAfter(page, surface, 'Measured position')
      await page.keyboard.insertText(' X')
      const ghost = page.locator(ghostSelector)
      await expect(ghost).toHaveText(candidate)
      await expect(ghost).toBeInViewport()
      expect(endpoint.requests.at(-1)?.model).toBe('completion-fixture')
      const proseRequest = JSON.stringify(endpoint.requests.at(-1)?.messages)
      expect(proseRequest).toMatch(/markdown/i)
      expect(proseRequest).toContain('Measured position X')
      expect(proseRequest).not.toMatch(/complete the latex document/i)
      await page.screenshot({ path: info.outputPath(`${surface}-preview.png`) })

      await editor.press('ControlOrMeta+s')
      await expect.poll(() => readFile(source, 'utf8')).toBe(original.replace('position', 'position X'))
      await editor.focus()
      await editor.press('ControlOrMeta+a')
      await editor.press('ControlOrMeta+c')
      const copied = await launched.app.evaluate(({ clipboard }) => clipboard.readText())
      expect(copied).toContain('Measured position X')
      expect(copied).not.toContain(candidate)

      await placeCaretAfter(page, surface, 'Measured position X')
      await page.keyboard.insertText(' A')
      await expect(ghost).toHaveText(candidate)
      await editor.press('Escape')
      await expect(ghost).toHaveCount(0)
      await expectText(page, surface, 'Measured position X A')
      await page.keyboard.insertText(' T')
      await expect(ghost).toHaveText(candidate)
      await editor.press('Tab')
      await expect(ghost).toHaveCount(0)
      await expectText(page, surface, 'Measured position X A T' + candidate)

      // Check the adjacent manual edits and the accepted suggestion as separate undo units.
      endpoint.fallback = { kind: 'empty' }
      await page.keyboard.insertText(' B')
      await expectText(page, surface, 'Measured position X A T' + candidate + ' B')
      await editor.press('ControlOrMeta+z')
      await expectText(page, surface, 'Measured position X A T' + candidate)
      expect(await visibleDocumentText(page, surface)).not.toContain(candidate + ' B')
      await editor.press('ControlOrMeta+z')
      await expectText(page, surface, 'Measured position X A T')
      expect(await visibleDocumentText(page, surface)).not.toContain(candidate)
      await editor.press('ControlOrMeta+z')
      expect(await visibleDocumentText(page, surface)).not.toContain(' A T')
      await editor.press('ControlOrMeta+y')
      await expectText(page, surface, 'Measured position X A T')
      await editor.press('ControlOrMeta+y')
      await expectText(page, surface, 'Measured position X A T' + candidate)
      await editor.press('ControlOrMeta+y')
      await expectText(page, surface, 'Measured position X A T' + candidate + ' B')
      await editor.press('ControlOrMeta+s')
      await expect.poll(() => readFile(source, 'utf8')).toBe(
        original.replace('position', 'position X A T' + candidate + ' B'),
      )
    } finally {
      await launched.app.evaluate(({ clipboard }, previous) => clipboard.writeText(previous), oldClipboard)
      await fixture.close()
    }
  })

  test(`${surface}: mode change cancels the old request and preserves the new suggestion`, async () => {
    test.setTimeout(120_000)
    const fixture = await openMarkdownCompletionFixture(original, `markdown-inline-switch-${surface}`)
    const { endpoint, launched, page } = fixture
    const nextSurface = surface === 'visual' ? 'source' : 'visual'
    try {
      // One run leaves transport cancellation intact. The other simulates a
      // non-cooperative transport so the old reply really reaches the app.
      if (surface === 'visual') {
        await launched.app.evaluate(({ ipcMain }) => {
          ipcMain.removeHandler('inline-completion:cancel')
          ipcMain.handle('inline-completion:cancel', () => undefined)
        })
      }
      endpoint.replies.push({ kind: 'hold' }, { kind: 'complete', text: ' fresh suggestion.' })
      await placeCaretAfter(page, surface, 'Measured position')
      await page.keyboard.insertText(' old')
      await expect.poll(() => endpoint.held.length).toBe(1)
      await switchSurface(page, nextSurface)
      if (surface === 'visual') {
        expect(endpoint.held[0]?.closed).toBe(false)
        expect(endpoint.finishHeld(0, ' stale suggestion.')).toBe(true)
      } else {
        await expect.poll(() => endpoint.held[0]?.closed).toBe(true)
        expect(endpoint.finishHeld(0, ' stale suggestion.')).toBe(false)
      }
      await page.waitForTimeout(500)
      await expect(page.locator(ghostSelector)).toHaveCount(0)
      expect(await visibleDocumentText(page, nextSurface)).not.toContain('stale suggestion')
      await placeCaretAfter(page, nextSurface, 'Measured position old')
      await page.keyboard.insertText(' new')
      const ghost = page.locator(ghostSelector)
      await expect(ghost).toHaveText(' fresh suggestion.')
      expect(await visibleDocumentText(page, nextSurface)).not.toContain('stale suggestion')
      await surfaceLocator(page, nextSurface).press('Tab')
      await expectText(page, nextSurface, 'Measured position old new fresh suggestion.')
      endpoint.fallback = { kind: 'complete', text: ' visible suggestion.' }
      await page.keyboard.insertText(' again')
      await expect(ghost).toHaveText(' visible suggestion.')
      await switchSurface(page, surface)
      await expect(ghost).toHaveCount(0)
      await expectText(page, surface, 'Measured position old new fresh suggestion. again')
      expect(await visibleDocumentText(page, surface)).not.toContain('visible suggestion')
    } finally {
      await fixture.close()
    }
  })

  test(`${surface}: composition waits for commit before requesting a suggestion`, async () => {
    test.setTimeout(120_000)
    const fixture = await openMarkdownCompletionFixture(original, `markdown-inline-ime-${surface}`)
    const { endpoint, page } = fixture
    endpoint.fallback = { kind: 'complete', text: ' completed.' }
    try {
      const editor = await placeCaretAfter(page, surface, 'Measured position')
      await editor.evaluate((element) => {
        const events: { type: string; data?: string | null; inputType?: string; trusted: boolean; composing?: boolean }[] = []
        Object.assign(window, { completionImeEvents: events })
        for (const type of ['compositionstart', 'compositionupdate', 'compositionend', 'beforeinput', 'input', 'blur']) {
          element.addEventListener(type, (event) => {
            const input = event as InputEvent
            events.push({ type, data: input.data, inputType: input.inputType, trusted: input.isTrusted, composing: input.isComposing })
          }, true)
        }
      })
      const cdp = await page.context().newCDPSession(page)
      try {
        const before = endpoint.requests.length
        await cdp.send('Input.imeSetComposition', { text: '测', selectionStart: 1, selectionEnd: 1 })
        await cdp.send('Input.imeSetComposition', { text: '测试', selectionStart: 2, selectionEnd: 2 })
        await page.waitForTimeout(900)
        const events = () => page.evaluate(() => (window as unknown as { completionImeEvents: { type: string; data?: string }[] }).completionImeEvents)
        expect(endpoint.requests, JSON.stringify(await events())).toHaveLength(before)
        expect(await events()).toContainEqual(expect.objectContaining({ type: 'compositionstart' }))
        expect(await events()).not.toContainEqual(expect.objectContaining({ type: 'compositionend' }))
        await cdp.send('Input.insertText', { text: '测试' })
        expect(await events()).toContainEqual(expect.objectContaining({ type: 'compositionend', data: '测试' }))
        try {
          await expect.poll(() => endpoint.requests.length, { timeout: 3000 }).toBeGreaterThan(before)
        } catch (error) {
          const state = await editor.evaluate(node => node instanceof HTMLTextAreaElement
            ? { text: node.value, selection: [node.selectionStart, node.selectionEnd], focused: node === document.activeElement }
            : { text: node.textContent, selected: window.getSelection()?.toString(), focused: node === document.activeElement })
          throw new Error(JSON.stringify({ state, events: await events() }), { cause: error })
        }
        expect(JSON.stringify(endpoint.requests.at(-1)?.messages)).toContain('测试')
        await expect(page.locator(ghostSelector)).toHaveText(' completed.')
      } finally {
        await cdp.detach()
      }
    } finally {
      await fixture.close()
    }
  })

  test(`${surface}: scrolling an anchor out of view hides the suggestion without changing the file`, async () => {
    const longDocument = original + '\n' + Array.from({ length: 72 }, (_, i) => `Additional paragraph ${i + 1}.`).join('\n\n') + '\n'
    const fixture = await openMarkdownCompletionFixture(longDocument, `markdown-inline-scroll-${surface}`)
    const { endpoint, page, source } = fixture
    const candidate = ' continued safely.'
    endpoint.fallback = { kind: 'complete', text: candidate }
    try {
      const editor = await placeCaretAfter(page, surface, 'Measured position')
      await page.keyboard.insertText(' X')
      const ghost = page.locator(ghostSelector)
      await expect(ghost).toBeInViewport()
      const scroller = surface === 'source' ? editor : page.locator('.editor-scroll')
      const moved = await scroller.evaluate(node => {
        node.scrollTop = node.scrollHeight
        return node.scrollTop
      })
      expect(moved).toBeGreaterThan(500)
      await expect(ghost).toBeHidden()
      expect(await visibleDocumentText(page, surface)).not.toContain(candidate)
      await scroller.evaluate(node => { node.scrollTop = 0 })
      await expect(ghost).toBeInViewport()
      await editor.press('Tab')
      await editor.press('ControlOrMeta+s')
      await expect.poll(() => readFile(source, 'utf8')).toBe(longDocument.replace('position', 'position X' + candidate))
    } finally {
      await fixture.close()
    }
  })

  test(`${surface}: accepting mid-paragraph keeps the text after the caret`, async () => {
    const withSuffix = original.replace('position', 'position stays visible.')
    const fixture = await openMarkdownCompletionFixture(withSuffix, `markdown-inline-suffix-${surface}`)
    const { endpoint, page, source } = fixture
    endpoint.fallback = { kind: 'complete', text: ' tracked' }
    try {
      const editor = await placeCaretAfter(page, surface, 'Measured position')
      await page.keyboard.insertText(' is')
      const ghost = page.locator(ghostSelector)
      await expect(ghost).toHaveText(' tracked')
      await expect(ghost).toBeInViewport()
      expect(JSON.stringify(endpoint.requests.at(-1)?.messages)).toMatch(/suffix.* stays visible/)
      await editor.press('Tab')
      await editor.press('ControlOrMeta+s')
      await expect.poll(() => readFile(source, 'utf8')).toBe(withSuffix.replace('position', 'position is tracked'))
    } finally {
      await fixture.close()
    }
  })
}

test('source: fenced code reaches the model with its language and an intact closing fence', async () => {
  test.setTimeout(120_000)
  const fenced = '# Context\n\n```python\ndef f(x):\n    return x\n```\n'
  const fixture = await openMarkdownCompletionFixture(fenced, 'markdown-inline-fenced-code')
  const { endpoint, page, source } = fixture
  endpoint.fallback = { kind: 'complete', text: ' + 2' }
  try {
    const editor = await placeCaretAfter(page, 'source', 'return x')
    await page.keyboard.insertText(' + 1')
    await expect(page.locator(ghostSelector)).toHaveText(' + 2')
    const request = JSON.stringify(endpoint.requests.at(-1)?.messages)
    expect(request).toMatch(/markdown/i)
    expect(request).toContain('python')
    expect(request).toContain('return x + 1')
    expect(request).toContain('```')
    expect(request).not.toMatch(/complete the latex document/i)
    await editor.press('Tab')
    await editor.press('ControlOrMeta+s')
    await expect.poll(() => readFile(source, 'utf8')).toBe(fenced.replace('return x', 'return x + 1 + 2'))
  } finally {
    await fixture.close()
  }
})

test('source: nested list, link and math accept additions without damaging their structure', async () => {
  test.setTimeout(120_000)
  const structures = '# Structures\n\n- Parent\n  - Child\n\nLink: [NeuProse](https://example.com)\n\nMath: $x + y$\n'
  const fixture = await openMarkdownCompletionFixture(structures, 'markdown-inline-structures')
  const { endpoint, page, source } = fixture
  try {
    const cases = [
      { caret: 'Child', typed: ' item', candidate: ' added', expected: 'Child item added' },
      { caret: 'NeuProse', typed: ' docs', candidate: ' link', expected: '[NeuProse docs link](https://example.com)' },
      { caret: 'x + y', typed: ' + z', candidate: ' + w', expected: '$x + y + z + w$' },
    ]
    for (const example of cases) {
      endpoint.fallback = { kind: 'complete', text: example.candidate }
      const editor = await placeCaretAfter(page, 'source', example.caret)
      await page.keyboard.insertText(example.typed)
      await expect(page.locator(ghostSelector)).toHaveText(example.candidate)
      expect(JSON.stringify(endpoint.requests.at(-1)?.messages)).toContain(example.caret + example.typed)
      await editor.press('Tab')
      await expect(editor).toHaveValue(new RegExp(example.expected.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')))
    }
    await page.locator('.source-textarea').press('ControlOrMeta+s')
    const expected = structures
      .replace('Child', 'Child item added')
      .replace('[NeuProse]', '[NeuProse docs link]')
      .replace('$x + y$', '$x + y + z + w$')
    await expect.poll(() => readFile(source, 'utf8')).toBe(expected)
  } finally {
    await fixture.close()
  }
})

test('visual: accepting a paragraph suggestion preserves unrelated Markdown source', async () => {
  test.setTimeout(120_000)
  const document = '---\ntitle: Document\n---\n\n# Notes\n\nKeep  **unusual**  spacing.\n\nMeasured position\n\n```python\nprint(1)\n```\n'
  const fixture = await openMarkdownCompletionFixture(document, 'markdown-inline-roundtrip')
  const { endpoint, page, source } = fixture
  endpoint.fallback = { kind: 'complete', text: ' continued.' }
  try {
    const editor = await placeCaretAfter(page, 'visual', 'Measured position')
    await page.keyboard.insertText(' X')
    await expect(page.locator(ghostSelector)).toHaveText(' continued.')
    await editor.press('Tab')
    await editor.press('ControlOrMeta+s')
    await expect.poll(() => readFile(source, 'utf8')).toBe(document.replace('position', 'position X continued.'))
  } finally {
    await fixture.close()
  }
})

test('visual replacement and deletion keep the raw Markdown envelope and unrelated blocks', async () => {
  const document = '\uFEFF---\r\ntitle: 手稿\r\n---\r\n\r\n# 实验记录\r\n\r\nMeasured position\r\n\r\n\r\n\r\n```py\r\nprint(1)\r\n```\r\n\r\n说明[^1]\r\n\r\n[^1]: 原始注释'
  const fixture = await openMarkdownCompletionFixture(document, 'markdown-visual-source-preservation')
  const { page, source } = fixture
  fixture.endpoint.fallback = { kind: 'empty' }
  try {
    const editor = await placeCaretAfter(page, 'visual', 'Measured position')
    for (let i = 0; i < 'position'.length; i++) await editor.press('Shift+ArrowLeft')
    await page.keyboard.insertText('result')
    await editor.press('Backspace')
    await editor.press('ControlOrMeta+s')
    await expect.poll(() => readFile(source, 'utf8')).toBe(document.replace('position', 'resul'))
  } finally { await fixture.close() }
})

test('source: Tab retains native focus navigation when no suggestion exists', async () => {
  test.setTimeout(120_000)
  const fixture = await openMarkdownCompletionFixture(original, 'markdown-inline-native-tab')
  const { endpoint, page } = fixture
  endpoint.fallback = { kind: 'empty' }
  try {
    const editor = await placeCaretAfter(page, 'source', 'Measured position')
    await page.keyboard.insertText(' X')
    await expect.poll(() => endpoint.requests.length).toBeGreaterThan(0)
    await expect(page.locator(ghostSelector)).toHaveCount(0)
    const value = await editor.inputValue()
    await editor.press('Tab')
    await expect(editor).not.toBeFocused()
    await expect(editor).toHaveValue(value)
  } finally {
    await fixture.close()
  }
})

test('visual: Tab keeps the native list indentation when no suggestion exists', async () => {
  test.setTimeout(120_000)
  const fixture = await openMarkdownCompletionFixture('# List\n\n- First\n- Second\n', 'markdown-inline-native-list')
  const { endpoint, page } = fixture
  endpoint.fallback = { kind: 'empty' }
  try {
    const editor = await placeCaretAfter(page, 'visual', 'Second')
    await page.keyboard.insertText(' item')
    await page.waitForTimeout(900)
    await expect(page.locator(ghostSelector)).toHaveCount(0)
    await editor.press('Tab')
    await expect(editor.locator('li > ul > li')).toContainText('Second item')
  } finally {
    await fixture.close()
  }
})
