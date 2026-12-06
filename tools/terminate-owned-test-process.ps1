param(
  [Parameter(Mandatory=$true)][ValidateRange(1,2147483647)][int]$OwnedProcessId,
  [Parameter(Mandatory=$true)][ValidatePattern('^\d+$')][string]$ExpectedCreationMicros,
  [switch]$DryRun
)
$ErrorActionPreference = 'Stop'
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class NeuproseOwnedProcessNative {
  [StructLayout(LayoutKind.Sequential)] public struct FileTime { public uint Low; public uint High; }
  [DllImport("kernel32.dll", SetLastError=true)] public static extern IntPtr OpenProcess(uint access, bool inherit, int pid);
  [DllImport("kernel32.dll", SetLastError=true)] public static extern bool GetProcessTimes(IntPtr process, out FileTime creation, out FileTime exit, out FileTime kernel, out FileTime user);
  [DllImport("kernel32.dll", SetLastError=true)] public static extern bool GetExitCodeProcess(IntPtr process, out uint code);
  [DllImport("kernel32.dll", SetLastError=true)] public static extern bool TerminateProcess(IntPtr process, uint code);
  [DllImport("kernel32.dll", SetLastError=true)] public static extern uint WaitForSingleObject(IntPtr process, uint milliseconds);
  [DllImport("kernel32.dll", SetLastError=true)] public static extern bool CloseHandle(IntPtr handle);
  public static ulong Value(FileTime time) { return ((ulong)time.High << 32) | time.Low; }
}
'@

$desiredAccess = [uint32]0x00101000
if (-not $DryRun) { $desiredAccess = $desiredAccess -bor [uint32]1 }
$ownedHandle = [NeuproseOwnedProcessNative]::OpenProcess($desiredAccess, $false, $OwnedProcessId)
if ($ownedHandle -eq [IntPtr]::Zero) {
  $failure = [Runtime.InteropServices.Marshal]::GetLastWin32Error()
  if ($failure -eq 87) {
    @{pid=$OwnedProcessId;status='already-exited';attempted=$false} | ConvertTo-Json -Compress
    exit 0
  }
  throw "Unable to open the captured process identity; Win32 error $failure"
}
try {
  $creation = New-Object NeuproseOwnedProcessNative+FileTime
  $exitTime = New-Object NeuproseOwnedProcessNative+FileTime
  $kernel = New-Object NeuproseOwnedProcessNative+FileTime
  $user = New-Object NeuproseOwnedProcessNative+FileTime
  if (-not [NeuproseOwnedProcessNative]::GetProcessTimes($ownedHandle,[ref]$creation,[ref]$exitTime,[ref]$kernel,[ref]$user)) {
    throw 'Unable to verify creation time on the captured native handle'
  }
  $actualMicros = [uint64]([Math]::Floor([decimal][NeuproseOwnedProcessNative]::Value($creation) / 10))
  if ($actualMicros -ne [uint64]::Parse($ExpectedCreationMicros)) {
    @{pid=$OwnedProcessId;status='identity-changed';attempted=$false} | ConvertTo-Json -Compress
    exit 0
  }
  [uint32]$processExitCode = 0
  if (-not [NeuproseOwnedProcessNative]::GetExitCodeProcess($ownedHandle,[ref]$processExitCode)) {
    throw 'Unable to inspect the captured native process handle'
  }
  if ($processExitCode -ne 259) {
    @{pid=$OwnedProcessId;status='already-exited';attempted=$false} | ConvertTo-Json -Compress
  } elseif ($DryRun) {
    @{pid=$OwnedProcessId;status='dry-run';attempted=$false} | ConvertTo-Json -Compress
  } elseif ([NeuproseOwnedProcessNative]::TerminateProcess($ownedHandle,137)) {
    # TerminateProcess returns before outstanding I/O finishes. Wait on the
    # verified handle so PID reuse cannot satisfy the crash assertion.
    $waitResult = [NeuproseOwnedProcessNative]::WaitForSingleObject($ownedHandle,30000)
    @{pid=$OwnedProcessId;status=$(if ($waitResult -eq 0) {'terminated-confirmed'} else {'termination-not-confirmed'});attempted=$true} | ConvertTo-Json -Compress
  } else {
    throw 'Termination of the verified native handle failed'
  }
} finally {
  [void][NeuproseOwnedProcessNative]::CloseHandle($ownedHandle)
}
