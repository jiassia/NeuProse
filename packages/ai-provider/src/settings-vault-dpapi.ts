import { spawnSync, type SpawnSyncReturns } from 'node:child_process'
import { win32 } from 'node:path'

import { MAX_AI_SETTINGS_BYTES, MAX_AI_SETTINGS_CIPHERTEXT_BYTES, type SettingsVaultSyncCipher } from './settings-vault'

const MAX_FRAME = Math.ceil(MAX_AI_SETTINGS_CIPHERTEXT_BYTES / 3) * 4
const script = (operation: 'Protect' | 'Unprotect') => Buffer.from(`
$ErrorActionPreference = 'Stop'
try {
  Add-Type -AssemblyName System.Security
  $inputBytes = [Convert]::FromBase64String([Console]::In.ReadToEnd())
  $scope = [System.Security.Cryptography.DataProtectionScope]::CurrentUser
  $purpose = [Text.Encoding]::UTF8.GetBytes('NeuProse AI Settings Vault, version 1')
  $outputBytes = [System.Security.Cryptography.ProtectedData]::${operation}($inputBytes, $purpose, $scope)
  [Console]::Write([Convert]::ToBase64String($outputBytes))
} catch {
  exit 1
}
`, 'utf16le').toString('base64')

const commands = { Protect: script('Protect'), Unprotect: script('Unprotect') }
function windowsDpapi(operation: keyof typeof commands, value: Uint8Array): Uint8Array {
  const root = process.env.SystemRoot
  if (process.platform !== 'win32' || !root || !/^[a-z]:[\\/]/i.test(root)) {
    throw new Error('Windows current-user credential storage is unavailable')
  }
  const systemDirectory = win32.join(root, 'System32')
  const powershellDirectory = win32.join(systemDirectory, 'WindowsPowerShell', 'v1.0')
  const executable = win32.join(powershellDirectory, 'powershell.exe')
  if (!value.length || value.length > (operation === 'Protect'
    ? MAX_AI_SETTINGS_BYTES : MAX_AI_SETTINGS_CIPHERTEXT_BYTES)) {
    throw new Error('AI settings exceed the vault limit')
  }
  const input = Buffer.from(Buffer.from(value.buffer, value.byteOffset, value.byteLength).toString('base64'), 'ascii')
  // Only the static command is sent as an argument. Input/output never pass through a
  // shell, command line, environment variable, temporary file or application log.
  let result: SpawnSyncReturns<string>
  try {
    result = spawnSync(executable,
      ['-NoLogo', '-NoProfile', '-NonInteractive', '-EncodedCommand', commands[operation]],
      { shell: false, windowsHide: true, input, encoding: 'ascii', stdio: ['pipe', 'pipe', 'ignore'],
        cwd: systemDirectory,
        env: { SystemRoot: root, windir: root, PSModulePath: win32.join(powershellDirectory, 'Modules') },
        timeout: 8000, maxBuffer: MAX_FRAME },
    )
  } finally {
    input.fill(0)
  }
  const output = result.stdout
  if (result.error || result.status !== 0 || !output ||
      !/^[A-Za-z0-9+/]+={0,2}$/.test(output) || output.length % 4 !== 0) {
    throw new Error('Windows current-user credential operation failed')
  }
  const decoded = Buffer.from(output, 'base64')
  if (decoded.toString('base64') !== output) throw new Error('Invalid Windows credential response')
  if (decoded.length > (operation === 'Protect'
    ? MAX_AI_SETTINGS_CIPHERTEXT_BYTES : MAX_AI_SETTINGS_BYTES)) {
    decoded.fill(0)
    throw new Error('Invalid Windows credential response')
  }
  return decoded
}

export const windowsDpapiCipher: SettingsVaultSyncCipher = {
  id: 'windows-dpapi-current-user-v1',
  seal: value => windowsDpapi('Protect', value),
  open: value => windowsDpapi('Unprotect', value),
}
