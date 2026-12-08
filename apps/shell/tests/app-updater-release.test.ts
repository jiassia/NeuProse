import { expect, it, vi } from 'vitest'
import { fetchGitHubRelease } from '../src/main/app-updater'

it('looks up the short stable tag when the full tag is missing', async () => {
  const fetch = vi.fn()
    .mockResolvedValueOnce(new Response(null, { status: 404 }))
    .mockResolvedValueOnce(Response.json({ body: 'Windows installer', published_at: '2026-12-08' }))

  await expect(fetchGitHubRelease(fetch, '1.1.0')).resolves.toEqual({
    notes: 'Windows installer',
    releaseDate: '2026-12-08',
  })
  expect(fetch.mock.calls.map(([url]) => new URL(url).pathname.split('/').pop())).toEqual(['v1.1.0', 'v1.1'])
})
