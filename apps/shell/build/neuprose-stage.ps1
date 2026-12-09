# Windows PowerShell 5.1. Inputs are supplied by the NSIS process, never via a
# composed shell command. Extraction and validation finish before the old path moves.
param([switch]$Finish)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$stateFile = Join-Path $PSScriptRoot 'neuprose-txn.json'
$session = $null
$previous = $null
$parked = $false
$reserved = $false
$committed = $false
function NoLinkAncestors([string]$path) {
  for ($cursor = [IO.DirectoryInfo]::new($path); $cursor; $cursor = $cursor.Parent) {
    if ($cursor.Exists -and ($cursor.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw "Cannot replace a linked installation directory: $cursor" }
  }
}
function HasLinks([string]$path) {
  $todo = [Collections.Generic.Stack[string]]::new()
  $todo.Push($path)
  while ($todo.Count) {
    foreach ($file in [IO.Directory]::EnumerateFileSystemEntries($todo.Pop())) {
      $attributes = [IO.File]::GetAttributes($file)
      if ($attributes -band [IO.FileAttributes]::ReparsePoint) { return $true }
      if ($attributes -band [IO.FileAttributes]::Directory) { $todo.Push($file) }
    }
  }
  return $false
}
# New snapshots use unique names and flush their small records before returning.
# The directory contents, not the most recent marker, decide recoverability.
function WriteDurableRecord([string]$path, [string]$body) {
  $bytes = [Text.Encoding]::UTF8.GetBytes($body)
  $stream = [IO.FileStream]::new($path,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::Read)
  try {
    $stream.Write($bytes,0,$bytes.Length)
    $stream.Flush($true)
  } finally { $stream.Dispose() }
}
function RecordMilestone([string]$root, [string]$phase) {
  try {
    $record = @{ phase=$phase; utc=[DateTime]::UtcNow.ToString('o') } | ConvertTo-Json -Compress
    WriteDurableRecord (Join-Path $root ('state-' + $phase + '.json')) $record
  } catch {
    # The move has already happened. Don't reverse it or obscure the real error
    # if an optional diagnostic record could not be written (e.g. disk full).
    [Console]::Error.WriteLine("Could not record $phase. Check the installation and previous directories.")
  }
}
function FileVersionOrBlank([string]$file) {
  try { [string]([Diagnostics.FileVersionInfo]::GetVersionInfo($file).FileVersion) }
  catch { '' }
}
function RemoveOwnedTree([string]$path, [string]$parent) {
  $dir = [IO.DirectoryInfo]::new($path)
  if (!$dir.Parent -or $dir.Parent.FullName -ne $parent -or $dir.Name -notmatch '^\.npu-[a-f0-9]{32}$') { throw 'Refusing cleanup outside this transaction.' }
  NoLinkAncestors $dir.FullName
  if ([IO.Directory]::Exists((Join-Path $dir.FullName 'previous'))) { throw 'Never recursively remove an earlier installation; it can contain user files.' }
  if (HasLinks $dir.FullName) { throw "A link exists in the rollback tree. Retained at $path" }
  Remove-Item -LiteralPath $dir.FullName -Recurse -Force -ErrorAction Stop
}
try {
  if ($env:NP_TX_TARGET -notmatch '^[a-z]:[\\/]') { throw 'A local, drive-qualified install path is required.' }
  $target = [IO.DirectoryInfo]::new($env:NP_TX_TARGET).FullName.TrimEnd('\')
  $parent = [IO.Directory]::GetParent($target)
  if (!$parent -or $target -eq [IO.Path]::GetPathRoot($target).TrimEnd('\')) { throw 'Cannot install at a volume root.' }
  NoLinkAncestors $target
  foreach ($name in @($env:NP_TX_EXE,$env:NP_TX_UNINSTALLER)) {
    if (!$name -or [IO.Path]::GetFileName($name) -cne $name) { throw 'Invalid payload filename.' }
  }
  if ($Finish) {
    if (!(Test-Path -LiteralPath $stateFile -PathType Leaf)) { throw 'No verified transaction journal.' }
    $journal = [IO.File]::ReadAllText($stateFile, [Text.Encoding]::UTF8) | ConvertFrom-Json
    if ($journal.target -ne $target -or !(Test-Path -LiteralPath (Join-Path $target $env:NP_TX_UNINSTALLER) -PathType Leaf)) { throw 'Install registration incomplete; keeping rollback tree.' }
    $owned = [IO.DirectoryInfo]::new([string]$journal.session)
    if ($owned.Parent.FullName -ne $parent.FullName -or $owned.Name -notmatch '^\.npu-[a-f0-9]{32}$') { throw 'Invalid cleanup location.' }
    NoLinkAncestors $owned.FullName
    $marker = Get-Content -LiteralPath (Join-Path $owned.FullName '.owner') -Raw
    if ($marker -cne $journal.token) { throw 'Rollback ownership mismatch.' }
    if ([IO.Directory]::Exists((Join-Path $owned.FullName 'previous'))) {
      # Registry identity is not a file-level ownership manifest. The prior
      # directory can include local extensions or documents; retain all of it.
      RecordMilestone $owned.FullName 'registration-checked'
      [Console]::WriteLine("Previous installation retained at: $(Join-Path $owned.FullName 'previous')")
    } else { RemoveOwnedTree $owned.FullName $parent.FullName }
    exit 0
  }
  $registered = $env:NP_TX_REGISTERED
  $upgrading = ![string]::IsNullOrWhiteSpace($registered)
  if ($upgrading) {
    if ([IO.DirectoryInfo]::new($registered).FullName.TrimEnd('\') -ne $target) { throw 'Existing installation is in a different location.' }
    foreach ($rel in @($env:NP_TX_EXE,'resources\app.asar',$env:NP_TX_UNINSTALLER)) {
      if (!(Test-Path -LiteralPath (Join-Path $target $rel) -PathType Leaf)) { throw 'Existing install identity is incomplete; refusing replacement.' }
    }
  } elseif ([IO.Directory]::Exists($target) -and [IO.Directory]::GetFileSystemEntries($target).Length) {
    throw 'Destination is nonempty and is not a registered installation. Select an empty directory.'
  }
  $windows = [Environment]::GetFolderPath([Environment+SpecialFolder]::Windows)
  if (!$windows) { throw 'The system Windows directory could not be resolved.' }
  $tar = Join-Path $windows 'System32\tar.exe'
  # 32-bit NSIS on a 64-bit OS: prefer the native system binary when redirected.
  $nativeTar = Join-Path $windows 'Sysnative\tar.exe'
  if ([IO.File]::Exists($nativeTar)) { $tar = $nativeTar }
  if (![IO.File]::Exists($tar)) { throw 'The Windows system archive reader is unavailable; old files were not moved.' }
  $token = [Guid]::NewGuid().ToString('N')
  $session = Join-Path $parent.FullName ('.npu-' + $token)
  $null = New-Item -Path $session -ItemType Directory -ErrorAction Stop
  $reserved = $true
  [IO.File]::WriteAllText((Join-Path $session '.owner'),$token)
  $staged = Join-Path $session 'next'
  $previous = Join-Path $session 'previous'
  $null = [IO.Directory]::CreateDirectory($staged)
  & $tar '-xf' $env:NP_TX_ARCHIVE '-C' $staged
  if ($LASTEXITCODE -ne 0) { throw "Extraction failed ($LASTEXITCODE); old files were not moved." }
  if (HasLinks $staged) { throw 'Staged payload contains a linked entry; no switching is allowed.' }
  foreach ($rel in @($env:NP_TX_EXE,'resources\app.asar')) {
    $file = [IO.FileInfo]::new((Join-Path $staged $rel))
    if (!$file.Exists -or $file.Length -le 0) { throw "Incomplete staged payload: $rel" }
  }
  [IO.File]::Copy((Join-Path $PSScriptRoot 'neuprose-uninstall.bin'),(Join-Path $staged $env:NP_TX_UNINSTALLER),$false)
  $oldVersion = if ($upgrading) { FileVersionOrBlank (Join-Path $target $env:NP_TX_EXE) } else { '' }
  $journal = [ordered]@{
    schemaVersion=1
    target=$target
    session=$session
    token=$token
    upgrade=$upgrading
    preparedUtc=[DateTime]::UtcNow.ToString('o')
    appExe=$env:NP_TX_EXE
    uninstallerExe=$env:NP_TX_UNINSTALLER
    previousVersion=$oldVersion
    nextVersion=(FileVersionOrBlank (Join-Path $staged $env:NP_TX_EXE))
  } | ConvertTo-Json -Compress
  # Write the durable intent before either rename. An installer temp directory
  # may disappear after a crash; this copy is stored beside the old tree.
  WriteDurableRecord (Join-Path $session 'recovery.json') $journal
  WriteDurableRecord $stateFile $journal
  if ($upgrading) {
    # Preserve a customized installation root's access rules; permission failures
    # happen before the old directory is renamed. Children inherit the new root.
    $oldAcl = [IO.Directory]::GetAccessControl($target, [Security.AccessControl.AccessControlSections]::Access)
    [IO.Directory]::SetAccessControl($staged, $oldAcl)
  }
  if ($upgrading) {
    # Recheck after extraction: a user can reopen the app while we wait, and
    # electron-builder can skip the earlier UI check in an elevated inner process.
    $running = @([Diagnostics.Process]::GetProcessesByName([IO.Path]::GetFileNameWithoutExtension($env:NP_TX_EXE)))
    foreach ($process in $running) { $process.Dispose() }
    if ($running.Count) { throw 'NeuProse is running. Save and exit before retrying the upgrade.' }
    # A locked tree will fail here without ever deleting the running version.
    [IO.Directory]::Move($target,$previous)
    $parked = $true
    RecordMilestone $session 'previous-parked'
  } elseif ([IO.Directory]::Exists($target)) {
    # Nonrecursive; cannot erase something created while the archive was being extracted.
    [IO.Directory]::Delete($target,$false)
  }
  [IO.Directory]::Move($staged,$target)
  $committed = $true
  RecordMilestone $session 'payload-committed'
  exit 0
} catch {
  [Console]::Error.WriteLine($_.Exception.Message)
  if ($parked -and !$committed) {
    try {
      [IO.Directory]::Move($previous,$target)
      $parked = $false
      RecordMilestone $session 'previous-restored'
      [Console]::Error.WriteLine('Restored previous installation.')
    } catch { [Console]::Error.WriteLine("Previous installation retained at: $previous") }
  }
  if (!$Finish -and !$parked -and !$committed -and $reserved -and $session -and [IO.File]::Exists((Join-Path $session '.owner')) -and [IO.File]::ReadAllText((Join-Path $session '.owner')) -ceq $token) {
    try { RemoveOwnedTree $session $parent.FullName } catch { [Console]::Error.WriteLine("Staging retained at: $session") }
  }
  exit 2
}
