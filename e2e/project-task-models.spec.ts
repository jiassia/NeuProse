import { expect, test } from '@playwright/test'
import { createServer } from 'node:http'
import type { AddressInfo } from 'node:net'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { launchShell, type LaunchedApp } from './helpers'
import { boundedAgentOperation, invoke, snapshot } from './agent-v3-helpers'

async function quitNormally({ app }: LaunchedApp): Promise<void> {
  const child = app.process()
  if (child.exitCode !== null || child.signalCode !== null) {
    expect(child.exitCode, 'Electron exits normally').toBe(0)
    return
  }
  const exited = new Promise<void>(resolve => child.once('exit', () => resolve()))
  await boundedAgentOperation(app.evaluate(({ app: electron, dialog }) => {
    dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false })
    setTimeout(() => electron.quit(), 100)
  }), 'Request application Quit', 5_000)
  // The main process waits for authenticated worker shutdown after its window closes.
  await boundedAgentOperation(exited, 'Application Quit exits its Electron process', 45_000)
  expect(child.exitCode, 'Electron exits normally').toBe(0)
}

test('uses separate writing and planning model IDs in one offline-capable workspace conversation', async ({}, info) => {
  test.setTimeout(210_000)
  const profile = info.outputPath('profile'), folder = info.outputPath('模型任务')
  await Promise.all([mkdir(profile, { recursive: true }), mkdir(folder, { recursive: true })])
  const writer = 'local-writer-v3', planner = 'local-planner-v5'
  const observations: { model: string; prompt: string; hasPriorWriting: boolean; capabilities?: unknown }[] = []
  let alternateRequests = 0
  const server = createServer(async (request, response) => {
    if (request.url?.startsWith('/alternate/') && request.method === 'POST') alternateRequests++
    if (request.method === 'GET' && request.url === '/v1/models') {
      response.setHeader('content-type', 'application/json')
      response.end(JSON.stringify({ data: [writer, planner].map(id => ({ id, object: 'model' })) }))
      return
    }
    if (request.method !== 'POST' || request.url !== '/v1/chat/completions') { response.writeHead(404).end(); return }
    let body = ''
    for await (const chunk of request) body += String(chunk)
    const input = JSON.parse(body) as { model: string; messages: { role: string; content: unknown }[] }
    const last = input.messages.findLastIndex(message => message.role === 'user')
    const prompt = JSON.stringify(input.messages[last]?.content ?? ''), planning = prompt.includes('PLAN_ROUTE')
    const capabilities = input.messages.slice(last + 1).find(message => message.role === 'tool')?.content
    observations.push({ model: input.model, prompt, hasPriorWriting: input.messages.slice(0, last)
      .some(message => message.role === 'assistant' && JSON.stringify(message.content).includes('WRITING_COMPLETE')), capabilities })
    response.writeHead(200, { 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache' })
    const emit = (delta: unknown, finish_reason: string | null = null) => response.write('data: ' + JSON.stringify({
      id: 'fixture-' + observations.length, object: 'chat.completion.chunk', model: input.model, created: 1880000000,
      choices: [{ index: 0, delta, finish_reason }],
    }) + '\n\n')
    emit({ role: 'assistant' })
    if (planning && !capabilities) {
      emit({ tool_calls: [{ index: 0, id: 'inspect-model', type: 'function', function: { name: 'models_capabilities', arguments: '{}' } }] })
      emit({}, 'tool_calls')
    } else {
      emit({ content: planning ? 'PLANNING_COMPLETE' : 'WRITING_COMPLETE' })
      emit({}, 'stop')
      response.write('data: ' + JSON.stringify({ id: 'fixture-' + observations.length,
        object: 'chat.completion.chunk', model: input.model, choices: [],
        usage: planning ? { prompt_tokens: 0 } : { prompt_tokens: 25, completion_tokens: 5, total_tokens: 30 },
      }) + '\n\n')
    }
    response.end('data: [DONE]\n\n')
  })
  await new Promise<void>(resolve => server.listen(0, '127.0.0.1', resolve))
  const endpoint = 'http://127.0.0.1:' + (server.address() as AddressInfo).port + '/v1'
  const settingsFile = join(profile, 'ai-settings.json'), fixtureKey = 'local-fixture-model-private-key'
  await writeFile(settingsFile, JSON.stringify({ provider: 'custom', customEndpoint: 'task-model-test', customEndpoints: [{
    id: 'task-model-test', name: 'Local task test', baseUrl: endpoint, apiKey: fixtureKey, model: writer, models: [writer, planner],
    modelProfiles: [{ id: writer, vision: true }, { id: planner, vision: false }],
  }, { id: 'alternate', name: 'Alternate test connection', baseUrl: endpoint.replace('/v1', '/alternate/v1'),
    model: writer, apiKey: 'alternate-fixture' }], providers: { custom: { baseUrl: endpoint, apiKey: fixtureKey, model: writer } } }))
  const launch = (onboardingSeen = false) => launchShell({ userDataDir: profile, lang: 'en', onboardingSeen,
    videoDir: 'project-task-models' })
  let opened = await launch(true)
  let appClosed = false
  const state = async () => snapshot(await invoke(opened.page, { type: 'bootstrap' }))
  const openProject = async () => {
    await opened.app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] })
    }, folder)
    await opened.page.getByTestId('open-project-folder').click()
    await expect(opened.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('模型任务')
  }
  try {
    await opened.page.getByRole('button', { name: 'Settings', exact: true }).click()
    await opened.page.locator('.set-nav-item').filter({ hasText: 'AI Model' }).click()
    await opened.page.getByLabel('Long-form planning').fill(planner)
    await expect.poll(async () => JSON.parse(await readFile(settingsFile, 'utf8')).customEndpoints?.[0]?.planningModel).toBe(planner)
    await opened.page.locator('.set-close').click()
    await openProject()
    const chat = (await state()).selectedConversationId
    const send = async (model: 'writing' | 'planning', prompt: string, done: string) => {
      const agent = opened.page.locator('.home-agent-companion')
      await agent.getByTestId('agent-task-model').selectOption(model)
      await agent.locator('textarea.ai-v3-textarea').fill(prompt)
      await agent.getByTestId('agent-send').click()
      await expect.poll(async () => (await state()).messages.map(message => message.text).join(' '), { timeout: 45000 }).toContain(done)
    }
    await send('writing', 'WRITE_ROUTE Preserve this chapter heading.', 'WRITING_COMPLETE')
    await expect.poll(async () => (await state()).usage?.find(item => item.models?.some(model => model.id === writer))?.reported.totalTokens).toBe(30)
    await opened.page.context().setOffline(true)
    await expect(opened.page.locator('.tab-offline-status')).toHaveText('Offline')
    await send('planning', 'PLAN_ROUTE Outline the next section in the same conversation.', 'PLANNING_COMPLETE')
    await expect.poll(async () => (await state()).usage?.find(item => item.models?.some(model => model.id === planner))?.modelRequests).toBe(2)
    expect((await state()).selectedConversationId).toBe(chat)
    expect(observations.filter(row => row.prompt.includes('WRITE_ROUTE')).map(row => row.model)).toEqual([writer])
    expect(observations.filter(row => row.prompt.includes('PLAN_ROUTE')).map(row => row.model)).toEqual([planner, planner])
    expect(observations.find(row => row.prompt.includes('PLAN_ROUTE'))?.hasPriorWriting).toBe(true)
    expect(JSON.stringify(observations.at(-1)?.capabilities)).toMatch(/vision[^a-zA-Z]*false/)
    const latest = (await state()).usage?.find(item => item.models?.some(model => model.id === planner))
    expect(latest?.models).toMatchObject([{ id: planner, connection: 'custom', vision: false, requests: 2 }])
    expect(latest).toMatchObject({ reportedRequests: 1, unknownRequests: 1, reported: { inputTokens: 0 } })
    expect(latest?.reported).not.toHaveProperty('totalTokens')
    expect(latest?.reported).not.toHaveProperty('outputTokens')
    expect(JSON.stringify((await state()).usage)).not.toContain(fixtureKey)
    expect(JSON.stringify((await state()).usage)).not.toContain(endpoint)

    const showUsage = async (reply: string, model: string) => {
      const article = opened.page.locator('article.ai-v3-message.assistant').filter({ hasText: reply })
      await article.getByRole('button', { name: '查看本次用量明细' }).click()
      await expect(opened.page.getByTestId('agent-usage-models')).toContainText(model)
    }
    await showUsage('PLANNING_COMPLETE', planner)
    await expect(opened.page.getByTestId('agent-usage-models')).toContainText('Text only')
    await opened.page.screenshot({ path: info.outputPath('规划模型与用量.png') })
    await opened.page.keyboard.press('Escape')
    await showUsage('WRITING_COMPLETE', writer)
    await expect(opened.page.getByTestId('agent-usage-models')).toContainText('Supports images')
    await test.step('Close the writing session normally', async () => {
      await quitNormally(opened)
      appClosed = true
    })
    await test.step('Reopen the project offline and inspect the saved task usage', async () => {
      opened = await launch()
      appClosed = false
      await opened.page.context().setOffline(true)
      await expect(opened.page.locator('.tab-offline-status')).toHaveText('Offline')
      if (!await opened.page.locator('.folder-panel .tree-row.active .tree-name').filter({ hasText: '模型任务' }).count()) {
        await openProject()
      }
      await expect.poll(async () => (await state()).selectedConversationId).toBe(chat)
      await showUsage('PLANNING_COMPLETE', planner)
      await opened.page.screenshot({ path: info.outputPath('离线重开与历史用量.png') })
      const beforeReconnect = observations.length
      await opened.page.context().setOffline(false)
      await expect(opened.page.locator('.tab-offline-status')).toBeHidden()
      await opened.page.keyboard.press('Escape')
      await send('writing', 'WRITE_ROUTE Confirm the restored connection.', 'WRITING_COMPLETE')
      await expect.poll(() => observations.length).toBe(beforeReconnect + 1)
      expect(observations.at(-1)?.prompt).toContain('Confirm the restored connection')
      expect(observations.slice(beforeReconnect).map(row => row.model)).toEqual([writer])
      expect(alternateRequests).toBe(0)
    })
  } finally {
    server.closeAllConnections()
    await new Promise<void>((resolve) => server.close(() => resolve()))
    if (!appClosed) await quitNormally(opened)
  }
})
