import { expect, test } from '@playwright/test'
import { execFileSync } from 'node:child_process'
import { chmod, mkdir, open, readFile, stat, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { invoke, snapshot } from './agent-v3-helpers'
import { createAgentScriptedProvider } from './agent-v3-scripted-provider'
import { closeAndSaveVideo, launchShell } from './helpers'

const pageSize = 200

function toolResult(result: unknown) {
  if (typeof result !== 'string') throw new Error('The tool did not return JSON text')
  if (result.startsWith('Error:')) return { error: result }
  return JSON.parse(result)
}

test('a large workspace reports six listing pages and reading failures without losing read-only sources', async () => {
  const info = test.info()
  test.setTimeout(150_000)
  const root = info.outputPath('可用材料'), profile = info.outputPath('profile')
  await Promise.all([mkdir(root, { recursive: true }), mkdir(profile, { recursive: true })])
  const names = Array.from({ length: 1103 }, (_, index) => `source-${String(index + 1).padStart(4, '0')}.md`)
  for (let offset = 0; offset < names.length; offset += 100)
    await Promise.all(names.slice(offset, offset + 100).map(name => writeFile(join(root, name), '# Material ' + name)))
  const readOnly = join(root, names[0]), oversized = join(root, 'large.pdf')
  await writeFile(join(root, 'broken.docx'), 'Malformed Word bytes')
  const handle = await open(oversized, 'w')
  try { await handle.truncate(52 * 1024 * 1024) } finally { await handle.close() }
  await chmod(readOnly, 0o444)
  if (process.platform === 'win32')
    expect(execFileSync('attrib.exe', [readOnly], { encoding: 'utf8' }).split(readOnly)[0]).toMatch(/\bR\b/)
  else expect((await stat(readOnly)).mode & 0o222).toBe(0)

  let observed: readonly unknown[] = []
  const provider = createAgentScriptedProvider({ nativePlans: [{
    marker: 'AUDIT_DIRECTORY', goal: 'audit-directory', completionText: 'DIRECTORY_AUDITED',
    tools: [
      ...Array.from({ length: 6 }, (_, index) => ({ name: 'folder_list', input: { offset: index * pageSize, limit: pageSize } })),
      { name: 'folder_read', input: { path: 'broken.docx' } },
      { name: 'folder_read', input: { path: 'large.pdf', page: 1 } },
      { name: 'folder_read', input: { path: names[0] } },
      { name: 'folder_read', input: { path: names.at(-1) } },
    ],
    observeRequest(messages) {
      const tools = messages.filter(message => message.role === 'tool').map(message => message.content)
      if (tools.length > observed.length) observed = tools
    },
  }] })
  const port = await provider.start()
  await writeFile(join(profile, 'ai-settings.json'), JSON.stringify({ provider: 'custom', providers: { custom: {
    model: 'scripted-model', apiKey: 'local-fixture', baseUrl: 'http://127.0.0.1:' + port + '/v1',
  } } }))
  const session = await launchShell({ userDataDir: profile, lang: 'zh', onboardingSeen: true, videoDir: 'workspace-large-sources' })
  try {
    await session.app.evaluate(({ dialog }, directory) => { dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [directory] }) }, root)
    await session.page.getByTestId('open-project-folder').click()
    await expect(session.page.locator('.folder-panel .tree-row.active .tree-name')).toHaveText('可用材料')
    const state = async () => snapshot(await invoke(session.page, { type: 'bootstrap' }))
    const conversationId = (await state()).selectedConversationId!
    expect((await invoke(session.page, { type: 'run.start', conversationId, requestId: 'audit-directory',
      prompt: 'AUDIT_DIRECTORY 分页查看目录，分别尝试读损坏、大型和可用的材料。' })).ok).toBe(true)
    await expect.poll(async () => (await state()).messages.map(message => message.text), { timeout: 100_000 }).toContain('DIRECTORY_AUDITED')

    const results = observed.map(toolResult), pages = results.slice(0, 6)
    expect(pages.map(page => page.items.length)).toEqual([200, 200, 200, 200, 200, 105])
    expect(pages.map(page => page.nextOffset)).toEqual([200, 400, 600, 800, 1000, undefined])
    const listing = pages.flatMap(page => page.items.map((item: { path: string }) => item.path))
    expect(listing.sort()).toEqual([...names, 'broken.docx', 'large.pdf'].sort())
    expect(results[6]).toMatchObject({ error: expect.anything() })
    expect(results[7]).toMatchObject({ error: expect.anything() })
    expect(JSON.stringify(results[7])).toMatch(/limit|budget|50 MB|超出/i)
    expect(results[8]).toMatchObject({ text: '# Material ' + names[0] })
    expect(results[9]).toMatchObject({ text: '# Material ' + names.at(-1) })
    expect(await readFile(readOnly, 'utf8')).toBe('# Material ' + names[0])
    await info.attach('listing-and-failures', { body: JSON.stringify({ pages: pages.map(page => page.items.length),
      offsets: pages.map(page => page.nextOffset ?? null), broken: results[6], oversized: results[7],
      readOnly: results[8], last: results[9] }, null, 2), contentType: 'application/json' })
  } finally {
    await chmod(readOnly, 0o644)
    await closeAndSaveVideo(session, 'workspace-large-sources')
    await provider.close()
  }
})
