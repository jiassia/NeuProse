import assert from 'node:assert/strict'
import { execFile } from 'node:child_process'
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { test } from 'node:test'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { _electron as electron } from 'playwright-core'

// Run after building the shell, or set NEUPROSE_E2E_EXECUTABLE to a portable build.
test('Windows opens, locks and reopens the same long profile', {
  skip: process.platform !== 'win32', timeout: 150_000,
}, async () => {
  const shell = fileURLToPath(new URL('../apps/shell/', import.meta.url))
  const packaged = process.env.NEUPROSE_E2E_EXECUTABLE
  const executablePath = packaged ? resolve(packaged) : createRequire(join(shell, 'package.json'))('electron')
  const args = packaged ? [] : [shell]
  const root = await mkdtemp(join(tmpdir(), 'np-profile-'))
  const profile = join(root, ...Array(5).fill('独立用户 数据目录'.repeat(6)))
  const env = {
    SystemRoot: process.env.SystemRoot, WINDIR: process.env.WINDIR, PATH: process.env.PATH,
    COMSPEC: process.env.COMSPEC, PATHEXT: process.env.PATHEXT,
    TEMP: root, TMP: root, HOME: root, USERPROFILE: root,
    APPDATA: join(root, 'roaming'), LOCALAPPDATA: join(root, 'local'),
    NEUPROSE_USER_DATA: profile, NEUPROSE_AUTH_DIR: join(root, 'auth'),
    NEUPROSE_NO_SPARE_VIEW: '1', NEUPROSE_AUDIT_LOG: 'off',
  }
  try {
    assert.ok(profile.length > 260)
    await mkdir(profile, { recursive: true })
    await writeFile(join(profile, 'app-settings.json'), JSON.stringify({
      onboardingSeen: true, mcpEnabled: false, restoreLastSession: false, updateAutoCheck: false,
    }))
    for (const first of [true, false]) {
      const instance = await electron.launch({ executablePath, args, env, timeout: 45_000 })
      try {
        await instance.firstWindow()
        const state = () => instance.evaluate(({ app }) => ({
          profile: app.getPath('userData'), locked: app.hasSingleInstanceLock(),
        }))
        assert.deepEqual(await state(), { profile, locked: true })
        if (first) {
          await promisify(execFile)(executablePath, args, { env, windowsHide: true, timeout: 20_000 })
          assert.deepEqual(await state(), { profile, locked: true })
        }
      } finally {
        await instance.close()
      }
    }
  } finally {
    await rm(root, { recursive: true, force: true, maxRetries: 5 })
  }
})
