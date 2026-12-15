import { readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { resolve } from 'node:path'
import { runInNewContext } from 'node:vm'
import { describe, expect, it } from 'vitest'
import { LAUNCHABLE_EXTS } from '../src/main/launch-paths'

const require = createRequire(new URL('../electron-builder.cjs', import.meta.url))

const configModule = { exports: {} as ReturnType<typeof require> }
runInNewContext(readFileSync(resolve(import.meta.dirname, '../electron-builder.cjs'), 'utf8'), {
  module: configModule,
  __dirname: resolve(import.meta.dirname, '..'),
  process: { platform: 'linux', arch: 'x64', env: {}, argv: [] },
  require: (id: string) =>
    id === 'node:fs' ? { ...require(id), existsSync: () => true } : require(id),
})
const config = configModule.exports
const associations = config.linux.fileAssociations

describe('packaged file associations', () => {

  it('advertises every extension the app launches', () => {
    for (const ext of LAUNCHABLE_EXTS) {
      const association = associations.find(
        (entry: { ext: string }) => entry.ext === ext,
      )
      expect(association, `no file association declared for .${ext}`).toBeTruthy()
    }
  })

  it('gives every association the mimeType the Linux desktop entry needs', () => {
    for (const association of associations) {
      expect(
        association.mimeType,
        `.${association.ext} declares no mimeType — the Linux target drops it`,
      ).toBeTruthy()
    }
  })

  it('gives the legacy Word associations the Word mimeType', () => {
    for (const ext of ['doc', 'dot']) {
      const association = associations.find(
        (entry: { ext: string }) => entry.ext === ext,
      )
      expect(association, `no file association declared for .${ext}`).toBeTruthy()
      expect(
        association.mimeType,
        `.${ext} must declare application/msword for the Linux desktop entry`,
      ).toBe('application/msword')
      expect(association.icon).toBe('docx')
    }
  })

  it('keeps plain text, JSON and legacy .doc/.dot off the Windows default list', () => {
    const winAssociations = [...(config.fileAssociations ?? []), ...config.win.fileAssociations]
    const winExts = winAssociations.map((entry: { ext: string }) => entry.ext)
    expect(new Set(winExts).size).toBe(winExts.length)
    for (const ext of ['txt', 'json', 'doc', 'dot', 'html', 'htm']) {
      expect(winExts, `.${ext} must not become a Windows default opener`).not.toContain(ext)
    }
    for (const ext of ['docx', 'xlsx', 'pptx', 'pdf', 'md']) {
      expect(winExts, `.${ext} missing from the Windows associations`).toContain(ext)
    }
    for (const entry of winAssociations) {
      expect(entry.name).toBe(`Neuprose.${entry.ext}`)
    }
  })

  it('restores the same Windows extensions that the installer registers', () => {
    const installer = readFileSync(resolve(import.meta.dirname, '../build/installer.nsh'), 'utf8')
    const list = installer.split('!macro NeuproseForEachAssociation ACTION')[1].split('!macroend')[0]
    const installerExts = Array.from(
      list.matchAll(/!insertmacro \$\{ACTION\} "([^"]+)"/g),
      (match) => match[1],
    )
    const windowsExts = config.win.fileAssociations.map((entry: { ext: string }) => entry.ext)
    expect(installerExts.sort()).toEqual(windowsExts.sort())
  })
})
