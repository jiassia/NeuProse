import { execFileSync, spawnSync } from 'node:child_process'
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmdirSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

describe.skipIf(process.platform !== 'win32')('staged Windows payload swaps (private synthetic folders)', () => {
  let root: string
  let plugin: string
  let target: string
  let source: string
  let archive: string
  const exe = 'NeuproseSyntheticReleaseFixture.exe'
  const uninstaller = 'Remove Test.exe'
  const system = process.env.SystemRoot || 'C:\\Windows'
  const tar = join(system, 'System32', 'tar.exe')
  const shell = join(system, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe')
  const text = (path: string) => readFileSync(path, 'utf8')
  const putTree = (path: string, value: string) => {
    mkdirSync(join(path, 'resources'), {recursive: true})
    writeFileSync(join(path, exe), value)
    writeFileSync(join(path, 'resources', 'app.asar'), value)
  }
  const archiveSource = () => execFileSync(tar, ['--format', '7zip', '-cf', archive, '-C', source, '.'])
  const run = (finish = false, registered = target) => {
    const result = spawnSync(shell, ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', join(plugin, 'neuprose-stage.ps1'), ...(finish ? ['-Finish'] : [])], {
      encoding: 'utf8', env: { ...process.env, NP_TX_TARGET: target, NP_TX_REGISTERED: registered, NP_TX_ARCHIVE: archive, NP_TX_EXE: exe, NP_TX_UNINSTALLER: uninstaller }
    })
    if (result.error) throw result.error
    return result
  }
  const inspect = (transaction: string, expected = target) => {
    const script = fileURLToPath(new URL('../build/inspect-windows-recovery.ps1', import.meta.url))
    const result = spawnSync(shell, [
      '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', script,
      '-TransactionPath', transaction, '-ExpectedInstallPath', expected,
      '-ExpectedApplicationExe', exe, '-ExpectedUninstallerExe', uninstaller,
    ], { encoding:'utf8' })
    if (result.error) throw result.error
    return result
  }
  const txRoots = () => readdirSync(root).filter(name => name.startsWith('.npu-'))
  beforeEach(async () => {
    root = mkdtempSync(join(tmpdir(), 'np-transaction-'))
    plugin = join(root, 'fixture plugin')
    target = join(root, 'fixture installed')
    source = join(root, 'fixture incoming')
    archive = join(plugin, 'app.7z')
    mkdirSync(plugin)
    const { getPath7za } = await import('app-builder-lib/out/toolsets/7zip.js')
    copyFileSync(process.env.NP_TEST_7ZA || await getPath7za(), join(plugin, 'neuprose-7za.exe'))
    copyFileSync(fileURLToPath(new URL('../build/neuprose-stage.ps1', import.meta.url)), join(plugin, 'neuprose-stage.ps1'))
    writeFileSync(join(plugin, 'neuprose-uninstall.bin'), 'new uninstaller')
    putTree(target, 'old')
    writeFileSync(join(target, uninstaller), 'old uninstaller')
    putTree(source, 'new')
    writeFileSync(target + '.old-res', 'unrelated backup')
  })
  afterEach(() => {
    if (root && dirname(resolve(root)) === resolve(tmpdir()) && /^np-transaction-[a-z0-9]+$/i.test(basename(root))) rmSync(root, {recursive:true,force:true})
  })
  it('stages a 7z before switching and preserves untracked files in the previous installation', () => {
    archiveSource()
    writeFileSync(join(target,'user-notes.docx'),'personal')
    const swap = run()
    expect(swap.status, swap.stderr).toBe(0)
    expect(text(join(target, exe))).toBe('new')
    expect(text(join(target, uninstaller))).toBe('new uninstaller')
    const [owned] = txRoots()
    expect(text(join(root,owned,'previous',exe))).toBe('old')
    const finish = run(true)
    expect(finish.status, finish.stderr).toBe(0)
    expect(txRoots()).toEqual([owned])
    const record = inspect(join(root,owned))
    expect(record.status,record.stderr).toBe(0)
    expect(JSON.parse(record.stdout)).toMatchObject({
      schemaVersion:1, installState:'target-occupied-do-not-overwrite', bytesChanged:false,
      registryChecked:false, previousIdentityFilesPresent:true,
      recordedMilestones:['previous-parked','payload-committed','registration-checked'],
    })
    expect(text(join(root,owned,'previous','user-notes.docx'))).toBe('personal')
    expect(text(target + '.old-res')).toBe('unrelated backup')
  }, 20_000)
  it('does not touch a live installation if a payload is corrupt', () => {
    writeFileSync(archive, 'not an archive')
    expect(run().status).toBe(2)
    expect(txRoots()).toEqual([])
    expect(text(join(target, exe))).toBe('old')
    expect(text(join(target, uninstaller))).toBe('old uninstaller')
  }, 15_000)
  it('rejects a valid archive missing the expected application file', () => {
    rmSync(join(source, 'resources', 'app.asar'))
    archiveSource()
    expect(run().status).toBe(2)
    expect(text(join(target, exe))).toBe('old')
    expect(txRoots()).toEqual([])
  }, 15_000)
  it('refuses an unregistered, nonempty destination', () => {
    archiveSource()
    expect(run(false, '').status).toBe(2)
    expect(text(join(target, exe))).toBe('old')
  }, 15_000)
  it('accepts a new empty destination and commits only the checked payload', () => {
    target = join(root, 'fresh install')
    mkdirSync(target)
    archiveSource()
    const swap = run(false, '')
    expect(swap.status,swap.stderr).toBe(0)
    expect(text(join(target, exe))).toBe('new')
    expect(run(true, '').status).toBe(0)
  }, 20_000)
  it('on retry never adopts a previous interrupted run or a same-name foreign backup', () => {
    archiveSource()
    const first = run()
    expect(first.status,first.stderr).toBe(0)
    const [older] = txRoots()
    // Simulate losing the NSIS temporary working folder between commit and finish.
    rmSync(join(plugin,'neuprose-txn.json'))
    const second = run()
    expect(second.status, second.stderr).toBe(0)
    expect(run(true).status).toBe(0)
    expect(txRoots()).toHaveLength(2)
    expect(txRoots()).toContain(older)
    expect(text(join(root,older,'previous',exe))).toBe('old')
    expect(JSON.parse(text(join(root,older,'recovery.json'))).target).toBe(target)
    expect(text(target + '.old-res')).toBe('unrelated backup')
  }, 20_000)
  it('restores the untouched old tree when the second rename fails', () => {
    archiveSource()
    const script = join(plugin,'neuprose-stage.ps1')
    const step = '[IO.Directory]::Move($staged,$target)'
    expect(text(script)).toContain(step)
    // Inject only into the temporary copy; the real installer has no fault switches.
    writeFileSync(script,text(script).replace(step, "throw 'simulated second-rename failure'"))
    expect(run().status).toBe(2)
    expect(text(join(target,exe))).toBe('old')
    expect(text(join(target,uninstaller))).toBe('old uninstaller')
    expect(txRoots()).toEqual([])
  }, 15_000)
  it('preserves a recoverable previous tree after interruption between renames; retry fails closed', () => {
    archiveSource()
    const script = join(plugin,'neuprose-stage.ps1')
    const original = text(script)
    const step = '[IO.Directory]::Move($staged,$target)'
    expect(original).toContain(step)
    writeFileSync(script,original.replace(step,'[Environment]::Exit(17)'))
    expect(run().status).toBe(17)
    const [owned] = txRoots()
    expect(existsSync(target)).toBe(false)
    expect(text(join(root,owned,'previous',exe))).toBe('old')
    expect(JSON.parse(text(join(root,owned,'recovery.json')))).toMatchObject({target,upgrade:true,appExe:exe})
    expect(existsSync(join(root,owned,'state-payload-committed.json'))).toBe(false)
    const report = inspect(join(root,owned))
    expect(report.status,report.stderr).toBe(0)
    expect(JSON.parse(report.stdout)).toMatchObject({
      installState:'target-absent-with-previous', previousIdentityFilesPresent:true,
      recordedMilestones:['previous-parked'], bytesChanged:false,
    })
    expect(existsSync(target)).toBe(false)
    writeFileSync(script,original)
    expect(run().status).toBe(2)
    expect(text(join(root,owned,'previous',uninstaller))).toBe('old uninstaller')
  }, 20_000)
  it('rejects a linked target before staging without altering its referent', () => {
    archiveSource()
    const referent = target
    target = join(root,'fixture junction')
    symlinkSync(referent, target, 'junction')
    try {
      expect(run().status).toBe(2)
      expect(txRoots()).toEqual([])
      expect(text(join(referent,exe))).toBe('old')
    } finally {
      // Remove only the known junction entry; never follow it during fixture cleanup.
      rmdirSync(target)
    }
  }, 15_000)
  it('handles space and Chinese characters in the install directory', () => {
    target = join(root, '实验 排版')
    mkdirSync(target)
    archiveSource()
    const swap = run(false, '')
    expect(swap.status, swap.stderr).toBe(0)
    expect(text(join(target,exe))).toBe('new')
    const finish = run(true,'')
    expect(finish.status, finish.stderr).toBe(0)
  }, 20_000)
  it('does not replace a root when the original registry scope points elsewhere', () => {
    archiveSource()
    const other = join(root,'other registered installation')
    putTree(other,'unrelated')
    expect(run(false,other).status).toBe(2)
    expect(text(join(other,exe))).toBe('unrelated')
    expect(text(join(target,exe))).toBe('old')
    expect(txRoots()).toEqual([])
  }, 15_000)
  it('fails closed when a process is still running after staging', () => {
    archiveSource()
    const script = join(plugin,'neuprose-stage.ps1')
    const original = text(script)
    const processName = '[IO.Path]::GetFileNameWithoutExtension($env:NP_TX_EXE)'
    expect(original).toContain(processName)
    // Use this existing test process as a harmless stand-in; never close another process.
    writeFileSync(script,original.replace(processName, "'node'"))
    const swap = run()
    expect(swap.status,swap.stderr).toBe(2)
    expect(swap.stderr).toContain('Save and exit')
    expect(text(join(target,exe))).toBe('old')
    expect(txRoots()).toEqual([])
  }, 15_000)
  it('does not move the incumbent installation if the pre-rename journal cannot be reserved', () => {
    archiveSource()
    const journal = join(plugin,'neuprose-txn.json')
    writeFileSync(journal,'unrelated pre-existing journal')
    expect(run().status).toBe(2)
    expect(text(journal)).toBe('unrelated pre-existing journal')
    expect(text(join(target,exe))).toBe('old')
    expect(txRoots()).toEqual([])
  }, 15_000)
  it('verifies a legacy rollback journal without adopting it for the wrong install path', () => {
    archiveSource()
    expect(run().status).toBe(0)
    const [owned] = txRoots()
    const session = join(root,owned)
    const file = join(session,'recovery.json')
    const { token } = JSON.parse(text(file))
    const journal = JSON.stringify({target,session,token})
    writeFileSync(file,journal)
    const correct = inspect(session)
    expect(correct.status,correct.stderr).toBe(0)
    expect(JSON.parse(correct.stdout)).toMatchObject({ schemaVersion:0, previousIdentityFilesPresent:true,bytesChanged:false })
    const wrong = inspect(session,join(root,'wrong installation'))
    expect(wrong.status).toBe(2)
    expect(text(file)).toBe(journal)
    expect(text(join(session,'previous',exe))).toBe('old')
  }, 20_000)
  it('does not delete a rollback directory if its ownership marker changed', () => {
    archiveSource()
    const swap = run()
    expect(swap.status,swap.stderr).toBe(0)
    const [owned] = txRoots()
    writeFileSync(join(root,owned,'.owner'),'another run')
    expect(run(true).status).toBe(2)
    expect(existsSync(join(root,owned,'previous',exe))).toBe(true)
  }, 20_000)
})
