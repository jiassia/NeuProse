import { test, expect } from '@playwright/test'
import { randomUUID } from 'node:crypto'
import { mkdir, mkdtemp, writeFile } from 'node:fs/promises'
import { join, relative } from 'node:path'
import { freeMcpPort, type LaunchedApp } from './helpers'
import {
  ROOT,
  KINDS,
  PACKAGED_EXECUTABLE,
  fixtures,
  launchIsolated,
  activate,
  editor,
  invoke,
  snapshot,
  agentCliRunner,
  closeAgentIsolated,
  type AgentNormalClose,
} from './agent-v3-helpers'

test('V3 conversation titles remain visible and selectable with a short active title', async () => {
  test.setTimeout(180_000)
  const directory = await mkdtemp(join(ROOT, '.task/agent-v3-conversations-'))
  let launched: LaunchedApp | undefined
  const observations: unknown[] = []
  const report = {
    schemaVersion: 1,
    startedAt: new Date().toISOString(),
    verificationLevel: 'electron-conversation-menu-no-provider',
    launchMode: PACKAGED_EXECUTABLE ? 'packaged' : 'development',
    executablePath: PACKAGED_EXECUTABLE ? relative(ROOT, PACKAGED_EXECUTABLE) : null,
    modelRequestsIssued: false,
    observations,
    status: 'running',
    error: undefined as string | undefined,
    normalClose: undefined as AgentNormalClose | undefined,
  }
  try {
    const runCli = agentCliRunner(directory)
    const files = await fixtures(directory, runCli)
    launched = await launchIsolated(directory, files, await freeMcpPort())
    for (const kind of KINDS) {
      await activate(launched.page, kind)
      const page = await editor(launched.app, kind)
      await expect
        .poll(async () => snapshot(await invoke(page, { type: 'bootstrap' })).document.revision, {
          timeout: 35_000,
        })
        .not.toBe('unknown')
      const initial = snapshot(await invoke(page, { type: 'bootstrap' }))
      const panel = page.getByTestId('agent-runtime-panel')
      if (!(await panel.isVisible())) await page.getByRole('button', { name: 'Open AI assistant', exact: true }).click()
      await expect(panel).toBeVisible()
      const originalId = initial.selectedConversationId!
      const originalTitle = `Original ${kind} conversation`
      const renamed = await invoke(page, {
        type: 'conversations.rename',
        conversationId: originalId,
        title: originalTitle,
      })
      expect(renamed.ok).toBe(true)
      await page.getByTestId('agent-conversation-new').click()
      await expect
        .poll(
          async () => snapshot(await invoke(page, { type: 'bootstrap' })).selectedConversationId,
        )
        .not.toBe(originalId)
      const trigger = page.getByTestId('agent-runtime-panel').locator('.ai-v3-conversation-trigger')
      await expect(trigger).toContainText('新会话')
      await trigger.click()
      const title = page.locator('.ai-v3-conv-item-title').filter({ hasText: originalTitle })
      const geometry = await title.evaluate((element) => {
        const title = element.getBoundingClientRect()
        const menu = element.closest('.ai-v3-conv-menu-popover')!.getBoundingClientRect()
        return {
          title: { x: title.x, y: title.y, width: title.width, height: title.height },
          menu: { x: menu.x, y: menu.y, width: menu.width, height: menu.height },
          actions: [
            ...element.closest('li')!.querySelectorAll('.ai-v3-conv-item-actions button'),
          ].map((button) => {
            const rect = button.getBoundingClientRect()
            return { x: rect.x, right: rect.right, width: rect.width }
          }),
        }
      })
      const screenshot = join(directory, `${kind}-conversation-menu.png`)
      await page.screenshot({ path: screenshot, animations: 'disabled' })
      observations.push({ kind, geometry, screenshot: relative(ROOT, screenshot) })
      await expect(title).toBeVisible()
      expect(geometry.title.width).toBeGreaterThan(40)
      for (const action of geometry.actions) {
        expect(action.x).toBeGreaterThanOrEqual(geometry.menu.x)
        expect(action.right).toBeLessThanOrEqual(geometry.menu.x + geometry.menu.width)
      }
      await title.click()
      await expect(page.locator('.ai-v3-conv-menu-popover')).toHaveCount(0)
      await expect
        .poll(
          async () => snapshot(await invoke(page, { type: 'bootstrap' })).selectedConversationId,
        )
        .toBe(originalId)
      await expect(trigger).toContainText(originalTitle)
      console.log(`V3 conversation menu: ${kind} visible title and actual selection passed`)
    }
    report.status = 'passed'
  } catch (error) {
    report.status = 'failed'
    report.error = error instanceof Error ? error.message : String(error)
    throw error
  } finally {
    let closeError: unknown
    if (launched) {
      try {
        report.normalClose = await closeAgentIsolated(launched)
      } catch (error) {
        closeError = error
        report.status = 'failed'
        report.error = error instanceof Error ? error.message : String(error)
      }
    }
    const evidence = join(ROOT, 'docs/agent-ppt-implementation/evidence')
    await mkdir(evidence, { recursive: true })
    await writeFile(
      join(evidence, `electron-v3-conversations-${randomUUID()}.json`),
      JSON.stringify({ ...report, finishedAt: new Date().toISOString() }, null, 2) + '\n',
    )
    expect(closeError, 'The owned application must close normally').toBeUndefined()
  }
})
