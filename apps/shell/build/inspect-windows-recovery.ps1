# Read-only: inspect one explicitly selected rollback record on Windows PowerShell 5.1.
# Never modifies a directory, runs a program, changes the registry, or chooses a backup.
param(
  [Parameter(Mandatory=$true)][string]$TransactionPath,
  [Parameter(Mandatory=$true)][string]$ExpectedInstallPath,
  [string]$ExpectedApplicationExe = 'Neuprose.exe',
  [string]$ExpectedUninstallerExe = 'Uninstall Neuprose.exe'
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

function LocalDirectory([string]$path) {
  if ($path -notmatch '^[a-z]:[\\/]') { throw 'Use a local, drive-qualified path.' }
  $directory = [IO.DirectoryInfo]::new($path)
  if (!$directory.Parent) { throw 'Do not inspect a volume root.' }
  for ($cursor = $directory; $cursor; $cursor = $cursor.Parent) {
    if ($cursor.Exists -and ($cursor.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
      throw 'A selected path or ancestor is a link. Verification stopped.'
    }
  }
  return $directory
}
function ReadSmallRecord([string]$path,[int]$maxBytes) {
  $file = [IO.FileInfo]::new($path)
  if (!$file.Exists -or ($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Length -gt $maxBytes) {
    throw 'Required metadata is missing, linked or not an expected-size record.'
  }
  [IO.File]::ReadAllText($file.FullName,[Text.Encoding]::UTF8)
}
function CompleteAppTree([string]$path) {
  $root = LocalDirectory $path
  if (!$root.Exists) { return $false }
  $null = LocalDirectory (Join-Path $root.FullName 'resources')
  foreach ($relative in @($ExpectedApplicationExe,'resources\app.asar',$ExpectedUninstallerExe)) {
    $file = [IO.FileInfo]::new((Join-Path $root.FullName $relative))
    if (!$file.Exists -or !$file.Length -or ($file.Attributes -band [IO.FileAttributes]::ReparsePoint)) { return $false }
  }
  return $true
}

try {
  foreach ($name in @($ExpectedApplicationExe,$ExpectedUninstallerExe)) {
    if (!$name -or [IO.Path]::GetFileName($name) -ne $name -or $name -notmatch '\.exe$' -or $name.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ne -1) {
      throw 'An expected executable name is not a simple Windows .exe filename.'
    }
  }
  $tx = LocalDirectory $TransactionPath
  $expected = LocalDirectory $ExpectedInstallPath
  if (!$tx.Exists -or $tx.Name -notmatch '^\.npu-[a-f0-9]{32}$' -or $tx.Parent.FullName -ne $expected.Parent.FullName -or $tx.FullName -eq $expected.FullName) {
    throw 'The selected transaction is not a distinct transaction sibling of the expected install.'
  }
  $owner = ReadSmallRecord (Join-Path $tx.FullName '.owner') 64
  if ($owner -cnotmatch '^[a-f0-9]{32}$' -or $tx.Name -cne ('.npu-' + $owner)) { throw 'Transaction directory and ownership marker do not agree.' }
  $journal = ReadSmallRecord (Join-Path $tx.FullName 'recovery.json') 32768 | ConvertFrom-Json
  if ($journal.token -cne $owner -or (LocalDirectory ([string]$journal.session)).FullName -ne $tx.FullName -or (LocalDirectory ([string]$journal.target)).FullName -ne $expected.FullName) {
    throw 'Journal ownership or exact installation path does not match.'
  }
  $schema = 0
  $prepared = $null
  $recordedOldVersion = $null
  $recordedNewVersion = $null
  if ($journal.PSObject.Properties['schemaVersion']) {
    $schema = $journal.schemaVersion
    if ($schema -ne 1 -or $journal.upgrade -ne $true -or $journal.appExe -ne $ExpectedApplicationExe -or $journal.uninstallerExe -ne $ExpectedUninstallerExe) {
      throw 'Unexpected recovery schema, install kind, or executable identity.'
    }
    $prepared = $journal.preparedUtc
    $recordedOldVersion = $journal.previousVersion
    $recordedNewVersion = $journal.nextVersion
  }
  $previous = Join-Path $tx.FullName 'previous'
  $complete = CompleteAppTree $previous
  $occupied = [IO.File]::Exists($expected.FullName) -or ($expected.Exists -and [IO.Directory]::GetFileSystemEntries($expected.FullName).Length -ne 0)
  $state = if (!$complete) { 'previous-missing-or-incomplete' }
    elseif ($occupied) { 'target-occupied-do-not-overwrite' }
    elseif ($expected.Exists) { 'target-empty-with-previous' }
    else { 'target-absent-with-previous' }
  $milestones = @()
  foreach ($phase in @('previous-parked','payload-committed','registration-checked','previous-restored')) {
    $path = Join-Path $tx.FullName ('state-' + $phase + '.json')
    if ([IO.File]::Exists($path)) {
      try {
        $record = ReadSmallRecord $path 1024 | ConvertFrom-Json
        if ($record.phase -ceq $phase) { $milestones += $phase }
      } catch { }  # Milestones are best-effort diagnostics, never restoration authority.
    }
  }
  [ordered]@{
    verifiedRecord=$true
    registryChecked=$false
    schemaVersion=$schema
    expectedInstallPath=$expected.FullName
    previousPath=$previous
    previousIdentityFilesPresent=$complete
    installState=$state
    preparedUtc=$prepared
    previousVersionRecorded=$recordedOldVersion
    nextVersionRecorded=$recordedNewVersion
    recordedMilestones=$milestones
    bytesChanged=$false
  } | ConvertTo-Json -Compress
  exit 0
} catch {
  [Console]::Error.WriteLine($_.Exception.Message)
  exit 2
}
