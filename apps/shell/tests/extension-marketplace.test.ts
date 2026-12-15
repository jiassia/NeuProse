import { createHash } from 'node:crypto'
import { existsSync, mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import type { IpcMainInvokeEvent } from 'electron'
import JSZip from 'jszip'
import { afterEach, describe, expect, it, vi } from 'vitest'
import catalog from '../../../marketplace/catalog.json'
import type { MarketplaceListing } from '../../../packages/agent-runtime/src/extension-contracts'
import { installAgentExtensionIpc } from '../src/main/agent-extension-service'
import { SkillCatalog } from '../src/main/skill-catalog'
import {
  ExtensionMarketplace,
  MARKETPLACE_CATALOG_URL,
  MARKETPLACE_SUBMIT_URL,
  parseMarketplaceCatalog,
  type MarketplaceFetch,
} from '../src/main/extension-marketplace'

const roots: string[] = []
const disposals: (() => Promise<void>)[] = []
const md = '---\nname: demo\ndescription: Demo skill\n---\n\nReview the current document.\n'
const sha256 = (bytes: string | Buffer) => createHash('sha256').update(bytes).digest('hex')
const url = (ext: string) =>
  `https://raw.githubusercontent.com/example/project/${'1'.repeat(40)}/demo.${ext}`
const skill = (bytes: string | Buffer, format: 'markdown' | 'zip' = 'markdown') => ({
  id: 'demo',
  kind: 'skill',
  name: 'Demo',
  description: 'Demo skill',
  publisher: 'Example',
  official: false,
  version: '1.0.0',
  homepage: 'https://github.com/example/project',
  package: { url: url(format === 'zip' ? 'zip' : 'md'), format, sha256: sha256(bytes) },
})
const withItems = (...items: unknown[]) => ({ schemaVersion: 1, generation: catalog.generation, items })

afterEach(async () => {
  await Promise.all(disposals.splice(0).map((dispose) => dispose()))
  for (const root of roots.splice(0)) rmSync(root, { recursive: true, force: true })
})

function setup(fetch: MarketplaceFetch, authorizeMcp = true) {
  const root = mkdtempSync(join(tmpdir(), 'neuprose-marketplace-'))
  roots.push(root)
  const openExternal = vi.fn(async () => undefined)
  const authorize = vi.fn((command) => command.type !== 'mcp-register' || authorizeMcp)
  const service = installAgentExtensionIpc({
    ipcMain: { handle: () => {}, removeHandler: () => {} },
    userData: root,
    builtinSkillsDirectory: join(root, 'builtin'),
    authorizeSender: (_event, command) => authorize(command),
    marketplace: { fetch, openExternal },
  })
  disposals.push(service.dispose)
  const invoke = (command: unknown) => service.execute({} as IpcMainInvokeEvent, command)
  async function list(refresh = false) {
    const reply = await invoke({ type: 'marketplace-list', refresh })
    if (!reply.ok) throw new Error(reply.error.code)
    return reply.value as MarketplaceListing
  }
  return { root, invoke, list, authorize, openExternal, service }
}

describe('extension marketplace', () => {
  it('validates the shipped catalog, unique IDs, and public package and MCP URLs', () => {
    const shipped = parseMarketplaceCatalog(catalog)
    expect(shipped.map(({ id }) => id).sort()).toEqual([
      'academic-paper-to-slides', 'github', 'hugging-face', 'papers-with-code',
    ])
    for (const entry of shipped) {
      expect(entry.localizations?.zh).toMatchObject({ name: expect.any(String), description: expect.any(String) })
      expect(entry.localizations?.['zh-TW']).toMatchObject({ name: expect.any(String), description: expect.any(String) })
    }
    const pkg = skill(md)
    expect(parseMarketplaceCatalog(withItems(pkg))[0]).not.toHaveProperty('localizations')
    for (const localizations of [{ zh: { name: '示例' } }, { fr: { name: 'Exemple', description: 'Exemple' } }]) {
      expect(() => parseMarketplaceCatalog(withItems({ ...pkg, localizations }))).toThrow('MARKETPLACE_CATALOG_INVALID')
    }
    expect(() => parseMarketplaceCatalog(withItems(pkg, pkg))).toThrow(
      'MARKETPLACE_CATALOG_INVALID',
    )
    expect(() =>
      parseMarketplaceCatalog(
        withItems({
          ...pkg,
          package: { ...pkg.package, url: pkg.package.url.replace('1'.repeat(40), 'main') },
        }),
      ),
    ).toThrow('MARKETPLACE_CATALOG_INVALID')
    for (const endpoint of [
      'http://example.org/mcp',
      'https://127.0.0.1/mcp',
      'https://[::1]/mcp',
      'https://example.org/mcp?token=secret',
    ]) {
      expect(() =>
        parseMarketplaceCatalog(
          withItems({ ...catalog.items.find(({ id }) => id === 'github'), endpoint }),
        ),
      ).toThrow('MARKETPLACE_CATALOG_INVALID')
    }
  })

  it('shares refresh work, retains the last good catalog, and rejects stale install revisions', async () => {
    const fetcher = vi
      .fn<MarketplaceFetch>()
      .mockResolvedValueOnce(Response.json(withItems(skill(md))))
      .mockResolvedValueOnce(Response.json({ schemaVersion: 2 }))
      .mockResolvedValueOnce(Response.json(withItems({ ...skill(md), version: '2.0.0' })))
    const api = setup(fetcher)
    const [first] = await Promise.all([api.list(), api.list()])
    expect(fetcher).toHaveBeenCalledTimes(1)
    expect(first.offline).toBe(false)
    expect(await api.list(true)).toEqual({ ...first, offline: true })
    expect((await api.list(true)).items[0].version).toBe('2.0.0')
    await expect(
      api.invoke({ type: 'marketplace-install', id: 'demo', revision: first.items[0].revision }),
    ).resolves.toMatchObject({ ok: false, error: { code: 'MARKETPLACE_ITEM_CHANGED' } })
  })

  it('retains the bundled generation when an older remote catalog is still online', async () => {
    const fetcher = vi.fn<MarketplaceFetch>()
      .mockResolvedValueOnce(Response.json({ schemaVersion: 1, items: [{ ...skill(md), id: 'document-handoff' }] }))
      .mockResolvedValueOnce(Response.json(withItems(skill(md))))
    const api = setup(fetcher)
    const bundled = await api.list()
    expect(bundled.offline).toBe(true)
    expect(bundled.items.map(({ id }) => id)).toContain('academic-paper-to-slides')
    expect(bundled.items.map(({ id }) => id)).not.toContain('document-handoff')
    expect(await api.list(true)).toMatchObject({ offline: false, items: [{ id: 'demo' }] })
    expect(() => parseMarketplaceCatalog({ ...withItems(skill(md)), generation: -1 })).toThrow('MARKETPLACE_CATALOG_INVALID')
  })

  it('installs the bundled Skill offline and opens only selected catalog links', async () => {
    const api = setup(async () => {
      throw new Error('offline')
    })
    const listing = await api.list()
    const item = listing.items.find((item) => item.kind === 'skill')!
    expect(listing.offline).toBe(true)
    expect(item).toMatchObject({ id: 'academic-paper-to-slides', localizations: {
      zh: { name: '学术论文转演示文稿' }, 'zh-TW': { name: '學術論文轉簡報' },
    } })
    const command = { type: 'marketplace-install', id: item.id, revision: item.revision }
    expect(await api.invoke(command)).toMatchObject({
      ok: true,
      value: { skillId: `imported:market-${item.id}` },
    })
    expect((await api.list()).items.find(({ id }) => id === item.id)?.installed).toBe(true)
    expect(
      api.service.skills.list().some((skill) => skill.skillId === `imported:market-${item.id}`),
    ).toBe(true)
    expect(await api.invoke(command)).toMatchObject({
      ok: false,
      error: { code: 'SKILL_NAME_CONFLICT' },
    })
    const skillId = `imported:market-${item.id}`
    expect((await api.invoke({ type: 'skill-enable', skillId, enabled: false })).ok).toBe(true)
    expect((await api.invoke({ type: 'skill-delete', skillId })).ok).toBe(true)
    expect((await api.invoke(command)).ok).toBe(true)
    expect(api.service.skills.list().find((skill) => skill.skillId === skillId)?.enabled).toBe(true)
    const skills = new SkillCatalog(api.root, fileURLToPath(new URL('../../../skills/', import.meta.url)))
    skills.pinRun('market-academic-guide')
    const read = (id: string) => skills.read('market-academic-guide', id).text
    expect(read(skillId)).toContain('skills_load({"skillId":"builtin:neuprose-ppt"})')
    expect(read('builtin:neuprose-ppt')).toContain('Academic Native')
    skills.releaseRun('market-academic-guide')
    await api.invoke({ type: 'marketplace-open' })
    expect(api.openExternal).toHaveBeenCalledWith(MARKETPLACE_SUBMIT_URL)
    expect((await api.invoke({ type: 'marketplace-open', url: 'https://example.org/' })).ok).toBe(
      false,
    )
  })

  it.each([
    ['hugging-face', 'https://hf.co/mcp'],
    ['papers-with-code', 'https://paperswithcode.co/mcp'],
  ])('installs the public %s endpoint without requiring credentials', async (id, endpoint) => {
    const api = setup(async () => Response.json(catalog))
    const item = (await api.list()).items.find((entry) => entry.id === id)!
    expect(item).toMatchObject({ endpoint, requiresToken: false })
    await expect(api.invoke({ type: 'marketplace-install', id: item.id, revision: item.revision }))
      .resolves.toMatchObject({ ok: true, value: { state: 'disconnected' } })
    expect(api.authorize).toHaveBeenCalledWith(expect.objectContaining({ type: 'mcp-register', config: {
      extensionId: `market-${id}`, version: item.version, enabled: true, transport: { kind: 'http', url: endpoint },
    } }))
  })

  it('downloads a pinned community ZIP and keeps its supporting files', async () => {
    const zip = new JSZip()
    zip.file('skill-folder/SKILL.md', md)
    zip.file('skill-folder/references/style.md', 'Use clear prose.')
    const bytes = await zip.generateAsync({ type: 'nodebuffer' })
    const api = setup(async (address) =>
      address === MARKETPLACE_CATALOG_URL
        ? Response.json(withItems(skill(bytes, 'zip')))
        : new Response(new Uint8Array(bytes)),
    )
    const {
      items: [item],
    } = await api.list()
    expect(
      (await api.invoke({ type: 'marketplace-install', id: item.id, revision: item.revision })).ok,
    ).toBe(true)
    expect(readFileSync(join(api.root, 'skills/market-demo/references/style.md'), 'utf8')).toBe(
      'Use clear prose.',
    )
  })

  it('rejects modified downloads before importing anything', async () => {
    const api = setup(async (address) =>
      address === MARKETPLACE_CATALOG_URL
        ? Response.json(withItems(skill(md)))
        : new Response(`${md}changed`),
    )
    const {
      items: [item],
    } = await api.list()
    expect(
      await api.invoke({ type: 'marketplace-install', id: item.id, revision: item.revision }),
    ).toMatchObject({ ok: false, error: { code: 'MARKETPLACE_CHECKSUM_MISMATCH' } })
    expect(existsSync(join(api.root, 'skills'))).toBe(false)
  })

  it('requires native MCP approval, persists without connecting, and allows reinstall after delete', async () => {
    const fetcher = async () => Response.json(catalog)
    const denied = setup(fetcher, false)
    const accepted = setup(fetcher)
    for (const api of [denied, accepted]) {
      const item = (await api.list()).items.find(({ id }) => id === 'github')!
      expect(item).toMatchObject({ endpoint: 'https://api.githubcopilot.com/mcp/readonly', requiresToken: true })
      const install = { type: 'marketplace-install', id: item.id, revision: item.revision }
      const response = await api.invoke(install)
      expect(api.authorize).toHaveBeenCalledWith(expect.objectContaining({ type: 'mcp-register' }))
      if (api === denied) {
        expect(response).toEqual({ ok: true, value: { cancelled: true } })
        expect(api.service.mcp.list()).toHaveLength(0)
      } else {
        expect(response).toMatchObject({ ok: true, value: { state: 'disconnected' } })
        expect((await api.invoke({ type: 'mcp-delete', extensionId: 'market-github' })).ok).toBe(
          true,
        )
        expect(api.service.mcp.list()).toHaveLength(0)
        expect((await api.invoke(install)).ok).toBe(true)
      }
    }
  })

  it('uses the bundled catalog when the live response is too large', async () => {
    const store = new ExtensionMarketplace(async () => new Response('x'.repeat(1024 * 1024 + 1)))
    expect(await store.list()).toMatchObject({
      offline: true,
      items: expect.arrayContaining([expect.objectContaining({ id: 'github' })]),
    })
  })
})
