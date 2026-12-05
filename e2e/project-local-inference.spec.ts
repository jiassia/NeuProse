import { expect, test } from '@playwright/test'
import { spawn } from 'node:child_process'
import { once } from 'node:events'
import { join } from 'node:path'
import { closeAndSaveVideo, freeMcpPort, launchShell } from './helpers'

test('a configured loopback model runs inference and the same connection reports its shutdown', async ({}, info) => {
  const dir = process.env.NEUPROSE_LOCAL_INFERENCE
  test.skip(!dir, 'Requires a local llama-server binary and model.gguf.')
  test.setTimeout(120000)
  const port = await freeMcpPort(), origin = 'http://127.0.0.1:' + port
  const app = await test.step('open the desktop app', () => launchShell({ onboardingSeen: true, lang: 'zh', userDataDir: info.outputPath('profile'), videoDir: 'local-inference' }), { timeout: 45000 })
  const server = spawn(join(dir!, process.platform === 'win32' ? 'llama-server.exe' : 'llama-server'),
    ['-m', join(dir!, 'model.gguf'), '--host', '127.0.0.1', '--port', String(port), '--alias', 'neuprose-local', '-c', '2048', '-t', '2', '--metrics'],
    { cwd: dir, windowsHide: true, stdio: 'ignore' })
  const closed = once(server, 'exit')
  try {
    await expect.poll(() => fetch(origin + '/health').then(r => r.status).catch(() => 0), { timeout: 30000 }).toBe(200)
    const api = app.page
    const modelList = await test.step('list models on the loopback connection', () => api.evaluate(base => window.aiOffice.getCustomModels(base, 'local-test'), origin + '/v1'), { timeout: 15000 })
    expect(modelList.models).toContain('neuprose-local')
    const ping = () => api.evaluate(base => window.aiOffice.testAiSettings({ provider: 'custom', providers: { custom: {
      model: 'neuprose-local', baseUrl: base, apiKey: 'local-test', maxOutputTokens: 32 } } } as any), origin + '/v1')
    expect(await test.step('generate a real completion', ping, { timeout: 45000 })).toMatchObject({ ok: true })
    const metrics = await (await fetch(origin + '/metrics')).text()
    expect(metrics).toMatch(/llamacpp:tokens_predicted_total\s+[1-9]/)
    server.kill()
    await test.step('wait for the owned inference server to exit', () => closed, { timeout: 10000 })
    expect(await test.step('report the unavailable model', ping, { timeout: 20000 })).toMatchObject({ ok: false })
  } finally {
    if (server.exitCode === null && server.signalCode === null) server.kill()
    await closeAndSaveVideo(app, 'local-inference')
  }
})
