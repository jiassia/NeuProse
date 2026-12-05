param([ValidateLength(1,65536)][string]$EncodedRequest, [switch]$Serve)
$ErrorActionPreference = 'Stop'

[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$runtimeRoot = [IO.Path]::GetFullPath($PSScriptRoot)


if (-not ('NeuproseRuntimeProcessNative' -as [type])) {
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class NeuproseRuntimeProcessNative {
  [StructLayout(LayoutKind.Sequential)] public struct FileTime { public uint Low; public uint High; }
  [StructLayout(LayoutKind.Sequential)] public struct ProcessRow { public int Pid; public int ParentPid; }
  [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
  private struct PROCESSENTRY32W {
    public uint dwSize;
    public uint cntUsage;
    public uint th32ProcessID;
    public IntPtr th32DefaultHeapID;
    public uint th32ModuleID;
    public uint cntThreads;
    public uint th32ParentProcessID;
    public int pcPriClassBase;
    public uint dwFlags;
    [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string szExeFile;
  }
  [StructLayout(LayoutKind.Sequential)]
  private struct PROCESS_BASIC_INFORMATION {
    public IntPtr ExitStatus;
    public IntPtr PebBaseAddress;
    public IntPtr AffinityMask;
    public IntPtr BasePriority;
    public IntPtr UniqueProcessId;
    public IntPtr InheritedFromUniqueProcessId;
  }
  [StructLayout(LayoutKind.Sequential)]
  private struct UNICODE_STRING {
    public ushort Length;
    public ushort MaximumLength;
    public IntPtr Buffer;
  }
  [DllImport("kernel32.dll", SetLastError=true)] public static extern IntPtr OpenProcess(uint access, bool inherit, int pid);
  [DllImport("kernel32.dll", SetLastError=true)] public static extern bool GetProcessTimes(IntPtr process, out FileTime creation, out FileTime exit, out FileTime kernel, out FileTime user);
  [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] public static extern bool QueryFullProcessImageName(IntPtr process, uint flags, StringBuilder name, ref uint size);
  [DllImport("kernel32.dll", SetLastError=true)] public static extern uint WaitForSingleObject(IntPtr process, uint milliseconds);
  [DllImport("kernel32.dll", SetLastError=true)] public static extern bool TerminateProcess(IntPtr process, uint code);
  [DllImport("kernel32.dll", SetLastError=true)] public static extern bool CloseHandle(IntPtr handle);
  [DllImport("kernel32.dll", SetLastError=true)] private static extern IntPtr CreateToolhelp32Snapshot(uint flags, uint pid);
  [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] private static extern bool Process32FirstW(IntPtr snapshot, ref PROCESSENTRY32W entry);
  [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] private static extern bool Process32NextW(IntPtr snapshot, ref PROCESSENTRY32W entry);
  [DllImport("ntdll.dll")] private static extern int NtQueryInformationProcess(IntPtr process, int infoClass, IntPtr buffer, uint bufferLength, out uint returnLength);
  [DllImport("shell32.dll", CharSet=CharSet.Unicode, SetLastError=true)] private static extern IntPtr CommandLineToArgvW(string command, out int count);
  [DllImport("kernel32.dll")] private static extern IntPtr LocalFree(IntPtr memory);
  public static ProcessRow[] SelectRelated(int rootPid, int[] candidatePids) {
    IntPtr snapshot = CreateToolhelp32Snapshot(2u, 0u);
    if (snapshot == new IntPtr(-1)) throw new InvalidOperationException("Cannot capture process snapshot");
    try {
      var all = new List<ProcessRow>(512);
      var entry = new PROCESSENTRY32W();
      entry.dwSize = (uint)Marshal.SizeOf(typeof(PROCESSENTRY32W));
      if (Process32FirstW(snapshot, ref entry)) {
        do {
          if (all.Count >= 8192) throw new InvalidOperationException("Process inventory exceeds the ownership inspection bound");
          all.Add(new ProcessRow { Pid = (int)entry.th32ProcessID, ParentPid = (int)entry.th32ParentProcessID });
        } while (Process32NextW(snapshot, ref entry));
      }
      var related = new HashSet<int>();
      related.Add(rootPid);
      if (candidatePids != null) { foreach (var id in candidatePids) related.Add(id); }
      var parents = new HashSet<int>(related);
      foreach (var row in all) { if (row.ParentPid == rootPid) parents.Add(row.Pid); }
      var selected = new List<ProcessRow>();
      foreach (var row in all) {
        if (related.Contains(row.Pid) || parents.Contains(row.ParentPid)) selected.Add(row);
      }
      return selected.ToArray();
    } finally { CloseHandle(snapshot); }
  }
  public static int ParentPid(IntPtr handle) {
    uint size = (uint)Marshal.SizeOf(typeof(PROCESS_BASIC_INFORMATION));
    IntPtr memory = Marshal.AllocHGlobal((int)size);
    try {
      uint returned;
      int status = NtQueryInformationProcess(handle, 0, memory, size, out returned);
      if (status != 0) throw new InvalidOperationException("Cannot query process basic information");
      var info = (PROCESS_BASIC_INFORMATION)Marshal.PtrToStructure(memory, typeof(PROCESS_BASIC_INFORMATION));
      return (int)info.InheritedFromUniqueProcessId.ToInt64();
    } finally { Marshal.FreeHGlobal(memory); }
  }
  public static string CommandLine(IntPtr handle) {
    uint needed = 0;
    int status = NtQueryInformationProcess(handle, 60, IntPtr.Zero, 0u, out needed);
    if (needed == 0u || needed > 1048576u) return null;
    IntPtr memory = Marshal.AllocHGlobal((int)needed);
    try {
      status = NtQueryInformationProcess(handle, 60, memory, needed, out needed);
      if (status != 0) return null;
      var unicode = (UNICODE_STRING)Marshal.PtrToStructure(memory, typeof(UNICODE_STRING));
      if (unicode.Length == 0) return string.Empty;
      if (unicode.Buffer == IntPtr.Zero) return null;
      return Marshal.PtrToStringUni(unicode.Buffer, unicode.Length / 2);
    } finally { Marshal.FreeHGlobal(memory); }
  }
  public static ulong Creation(IntPtr handle) {
    FileTime creation, exit, kernel, user;
    if (!GetProcessTimes(handle,out creation,out exit,out kernel,out user)) throw new InvalidOperationException("Cannot read process creation time");
    return ((ulong)creation.High << 32) | creation.Low;
  }
  public static ulong Micros(ulong ticks) { return ticks / 10; }
  public static string Image(IntPtr handle) {
    uint capacity = 32768; var image = new StringBuilder((int)capacity);
    if (!QueryFullProcessImageName(handle,0,image,ref capacity)) throw new InvalidOperationException("Cannot read process image");
    return image.ToString();
  }
  public static string[] Arguments(string command) {
    int count; var pointer = CommandLineToArgvW(command,out count);
    if (pointer == IntPtr.Zero) throw new InvalidOperationException("Cannot parse the captured process command line");
    try { var result = new List<string>(); for (int index=0;index<count;index++) result.Add(Marshal.PtrToStringUni(Marshal.ReadIntPtr(pointer,index*IntPtr.Size))); return result.ToArray(); }
    finally { LocalFree(pointer); }
  }
}
'@
}

function Same-Arguments($actual, $expected) {
  if (@($actual).Count -ne @($expected).Count) { return $false }
  for ($argumentIndex=0; $argumentIndex -lt @($actual).Count; $argumentIndex++) {
    if ($argumentIndex -in @(0,1,5) -and [string]$expected[$argumentIndex] -match '[\\/]') {
      if ([IO.Path]::GetFullPath([string]$actual[$argumentIndex]) -ine [IO.Path]::GetFullPath([string]$expected[$argumentIndex])) { return $false }
    } elseif ([string]$actual[$argumentIndex] -cne [string]$expected[$argumentIndex]) { return $false }
  }
  return $true
}

function Invoke-OwnershipRequest([string]$EncodedRequest) {
$request = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($EncodedRequest)) | ConvertFrom-Json
if ($request.mode -notin @('inspect','terminate')) { throw 'Unsupported runtime ownership operation' }
if ([IO.Path]::GetFullPath([string]$request.spec.runtimeDirectory) -ine $runtimeRoot) { throw 'The fixed runtime directory does not match the driver' }
if ([int]$request.spec.rootPid -le 0 -or [int]$request.spec.parentPid -le 0 -or [string]$request.spec.nonce -notmatch '^[a-f0-9-]{36}$') { throw 'Invalid runtime launch evidence' }
$fixedNode = Join-Path $runtimeRoot 'node.exe'
$systemConsole = Join-Path $env:SystemRoot 'System32\conhost.exe'
$hostArguments = @($fixedNode,(Join-Path $runtimeRoot 'host.mjs'),'--neuprose-worker',[string]$request.spec.nonce)
$sdkArguments = @($fixedNode,(Join-Path $runtimeRoot 'node_modules\@deepseek-ai\dsh\lib\bin.js'),'--profile','sdk','--patch',(Join-Path ([string]$request.spec.dataDirectory) 'product.patch.json'))
$capturedCandidates = @($request.candidates)
if ($capturedCandidates.Count -gt 2) { throw 'The runtime profile supports only its host and direct SDK process' }
$rootProcessId = [int]$request.spec.rootPid
$candidateIdArray = [int[]]@($capturedCandidates | ForEach-Object { [int]$_.pid })
$selectedRows = @([NeuproseRuntimeProcessNative]::SelectRelated($rootProcessId, $candidateIdArray))
$relatedIds = @($rootProcessId) + $candidateIdArray
$records = New-Object System.Collections.Generic.List[object]
$failures = New-Object System.Collections.Generic.List[object]
$handles = New-Object System.Collections.Generic.List[object]
$terminated = New-Object System.Collections.Generic.List[int]
$consoleIds = New-Object System.Collections.Generic.List[int]

try {

  foreach ($knownProcessId in @($relatedIds | Select-Object -Unique)) {
    if (@($selectedRows | Where-Object { [int]$_.Pid -eq $knownProcessId }).Count) { continue }
    $missingHandle = [NeuproseRuntimeProcessNative]::OpenProcess([uint32]0x00101000,$false,[int]$knownProcessId)
    if ($missingHandle -eq [IntPtr]::Zero) {
      if ([Runtime.InteropServices.Marshal]::GetLastWin32Error() -ne 87) { $failures.Add(@{pid=$knownProcessId;reason='missing-native-identity-unavailable'}) }
      continue
    }
    try { if ([NeuproseRuntimeProcessNative]::WaitForSingleObject($missingHandle,0) -ne 0) { $failures.Add(@{pid=$knownProcessId;reason='live-process-missing-from-inventory'}) } }
    finally { [void][NeuproseRuntimeProcessNative]::CloseHandle($missingHandle) }
  }
  foreach ($processRow in $selectedRows) {
    $selectedProcessId = [int]$processRow.Pid

    $access = [uint32]0x00101000
    if ($request.mode -eq 'terminate' -and @($capturedCandidates | Where-Object { [int]$_.pid -eq $selectedProcessId }).Count) { $access = $access -bor [uint32]1 }
    $nativeHandle = [NeuproseRuntimeProcessNative]::OpenProcess($access,$false,$selectedProcessId)
    if ($nativeHandle -eq [IntPtr]::Zero) {
      $openError = [Runtime.InteropServices.Marshal]::GetLastWin32Error()
      if ($openError -ne 87) { $failures.Add(@{pid=$selectedProcessId;reason='native-handle-unavailable'}) }
      continue
    }
    $handles.Add(@{pid=$selectedProcessId;handle=$nativeHandle})
    try {
      $waitState = [NeuproseRuntimeProcessNative]::WaitForSingleObject($nativeHandle,0)
      if ($waitState -notin @(0,258)) { throw 'Cannot determine native process state' }
      $creationTicks = [NeuproseRuntimeProcessNative]::Creation($nativeHandle)
      $nativeImage = [NeuproseRuntimeProcessNative]::Image($nativeHandle)
      $nativeParentPid = [NeuproseRuntimeProcessNative]::ParentPid($nativeHandle)
      if ($nativeParentPid -ne [int]$processRow.ParentPid) { throw 'Snapshot parent identity changed before native handle capture' }
      $commandLine = [NeuproseRuntimeProcessNative]::CommandLine($nativeHandle)
      if ([string]::IsNullOrWhiteSpace($commandLine)) {
        if ($waitState -eq 0) {

          $priorMatch = @($capturedCandidates | Where-Object { [int]$_.pid -eq $selectedProcessId -and [string]$_.creationFileTime -ceq $creationTicks.ToString() -and [int]$_.parentPid -eq $nativeParentPid -and [IO.Path]::GetFullPath([string]$_.executable) -ieq [IO.Path]::GetFullPath($nativeImage) })
          if ($priorMatch.Count -eq 1) {
            $records.Add(@{pid=$selectedProcessId;parentPid=$nativeParentPid;executable=$nativeImage;arguments=@($priorMatch[0].arguments);creationFileTime=$creationTicks.ToString();running=$false})
          }
          continue
        }
        $cimFallback = @(Get-CimInstance Win32_Process -Filter "ProcessId=$selectedProcessId" -ErrorAction SilentlyContinue)
        if ($cimFallback.Count -eq 1 -and $cimFallback[0].CommandLine) { $commandLine = [string]$cimFallback[0].CommandLine }
      }
      if ([string]::IsNullOrWhiteSpace($commandLine)) { throw 'No command-line identity is available' }
      $arguments = [NeuproseRuntimeProcessNative]::Arguments($commandLine)
      # Windows can start its console host with temporary arguments before it
      # attaches to the console. Read the settled identity from the same handle.
      if ($nativeImage -ieq $systemConsole -and @($arguments).Count -eq 3) {
        foreach ($delay in @(40,120,240)) {
          Start-Sleep -Milliseconds $delay
          $settled = [NeuproseRuntimeProcessNative]::CommandLine($nativeHandle)
          if ([string]::IsNullOrWhiteSpace($settled)) { break }
          $arguments = [NeuproseRuntimeProcessNative]::Arguments($settled)
          if (@($arguments).Count -ne 3) { break }
        }
      }
      $record = @{pid=$selectedProcessId;parentPid=$nativeParentPid;executable=$nativeImage;arguments=@($arguments);creationFileTime=$creationTicks.ToString();running=($waitState -eq 258)}
      $records.Add($record)
      if ($request.mode -eq 'terminate') {
        $consoleArgumentImage = [string]$arguments[0] -replace '^\\\?\?\\',''
        if ($nativeImage -ieq $systemConsole -and @($arguments).Count -eq 2 -and $consoleArgumentImage -ieq $systemConsole -and [string]$arguments[1] -match '^0x[0-9a-f]+$') {
          $consoleParent = @($capturedCandidates | Where-Object { [int]$_.pid -eq $record.parentPid })
          if ($consoleParent.Count -ne 1 -or $creationTicks -lt [uint64]::Parse([string]$consoleParent[0].creationFileTime)) { throw 'System console parent is not authenticated' }
          $consoleIds.Add($selectedProcessId)
          continue
        }
        $expected = @($capturedCandidates | Where-Object { [int]$_.pid -eq $selectedProcessId })
        $roleArguments = $sdkArguments
        if ($selectedProcessId -eq $rootProcessId) { $roleArguments = $hostArguments }
        if ($expected.Count -ne 1 -or [string]$expected[0].creationFileTime -cne $record.creationFileTime -or [int]$expected[0].parentPid -ne $record.parentPid -or [IO.Path]::GetFullPath($nativeImage) -ine $fixedNode -or -not (Same-Arguments $arguments $roleArguments) -or -not (Same-Arguments $arguments @($expected[0].arguments))) { throw 'Captured identity or fixed runtime command changed' }
        if ($selectedProcessId -eq $rootProcessId -and $record.parentPid -ne [int]$request.spec.parentPid) { throw 'Host parent identity changed' }
        if ($selectedProcessId -ne $rootProcessId -and $record.parentPid -ne $rootProcessId) { throw 'Only a direct SDK child can be terminated' }
      }
    } catch { $failures.Add(@{pid=$selectedProcessId;reason=('native-identity-verification-failed: ' + $_.Exception.Message)}) }
  }
  if ($request.mode -eq 'terminate' -and $failures.Count -eq 0) {

    $rootRecord = @($records | Where-Object { $_.pid -eq $rootProcessId })
    foreach ($record in $records) {
      if ([uint64]::Parse($record.creationFileTime) -lt [uint64]::Parse([string]$request.spec.launchedAfterFileTime)) { $failures.Add(@{pid=$record.pid;reason='predates-launch'}) }
      if ($record.pid -ne $rootProcessId -and $rootRecord.Count -eq 1 -and [uint64]::Parse($record.creationFileTime) -lt [uint64]::Parse($rootRecord[0].creationFileTime)) { $failures.Add(@{pid=$record.pid;reason='predates-parent'}) }
    }
    if ($failures.Count -eq 0) {
      foreach ($record in @($records | Sort-Object @{Expression={ if ($_.pid -eq $rootProcessId) {1} else {0} }})) {
        if ($record.pid -in @($consoleIds.ToArray())) { continue }
        $held = @($handles | Where-Object { $_.pid -eq $record.pid })[0]
        if ([NeuproseRuntimeProcessNative]::Creation($held.handle).ToString() -cne $record.creationFileTime) { $failures.Add(@{pid=$record.pid;reason='native-identity-changed'}); break }
        if ([NeuproseRuntimeProcessNative]::WaitForSingleObject($held.handle,0) -eq 0) { continue }
        if (-not [NeuproseRuntimeProcessNative]::TerminateProcess($held.handle,137)) { $failures.Add(@{pid=$record.pid;reason='native-termination-failed'}); break }
        if ([NeuproseRuntimeProcessNative]::WaitForSingleObject($held.handle,5000) -ne 0) { $failures.Add(@{pid=$record.pid;reason='native-exit-not-confirmed'}); break }
        $terminated.Add([int]$record.pid)
      }
    }
  }
  @{processes=@($records.ToArray());failures=@($failures.ToArray());terminated=@($terminated.ToArray());confirmed=($request.mode -eq 'terminate' -and $failures.Count -eq 0)} | ConvertTo-Json -Depth 12 -Compress
} finally {
  foreach ($held in $handles) { [void][NeuproseRuntimeProcessNative]::CloseHandle($held.handle) }
}
}
if ($Serve) {
  for (;;) {
    $line = [Console]::In.ReadLine()
    if ($null -eq $line) { break }
    $line = $line.Trim()
    if (-not $line) { continue }
    try {
      if ($line.Length -gt 65536) { throw 'Request exceeds the ownership helper bound' }
      $reply = Invoke-OwnershipRequest $line
    } catch { $reply = @{error=[string]$_.Exception.Message} | ConvertTo-Json -Compress }
    [Console]::Out.WriteLine(([string]$reply).Trim())
    [Console]::Out.Flush()
  }
} else {
  if (-not $EncodedRequest) { throw 'EncodedRequest is required' }
  Invoke-OwnershipRequest $EncodedRequest
}
