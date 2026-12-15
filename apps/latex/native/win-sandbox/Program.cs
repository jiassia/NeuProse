// Windows AppContainer launcher for the NeuProse LaTeX broker.
// The caller supplies two freshly copied, application-owned trees under a private
// sandbox root. It must validate the toolchain provenance before invoking this file.
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;
using System.Threading;

internal static class Program
{
    const int InvalidRequest = 120, SetupFailed = 121, TimedOut = 122,
        ParentExited = 123, TokenCheckFailed = 124, InternalError = 125,
        StorageLimit = 126, Cancelled = 127;
    const uint CREATE_SUSPENDED = 0x4, CREATE_NO_WINDOW = 0x08000000,
        EXTENDED_STARTUPINFO_PRESENT = 0x00080000, CREATE_UNICODE_ENVIRONMENT = 0x400;
    const uint STARTF_USESTDHANDLES = 0x100;
    const uint JOB_OBJECT_LIMIT_JOB_TIME = 0x4, JOB_OBJECT_LIMIT_ACTIVE_PROCESS = 0x8,
        JOB_OBJECT_LIMIT_PROCESS_MEMORY = 0x100, JOB_OBJECT_LIMIT_JOB_MEMORY = 0x200,
        JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x2000;
    const uint SYNCHRONIZE = 0x00100000, PROCESS_QUERY_LIMITED_INFORMATION = 0x1000;
    const uint TOKEN_QUERY = 0x8, WAIT_OBJECT_0 = 0, WAIT_TIMEOUT = 0x102;
    const uint DUPLICATE_SAME_ACCESS = 2, GENERIC_READ = 0x80000000,
        FILE_SHARE_READ = 1, FILE_SHARE_WRITE = 2, OPEN_EXISTING = 3;
    const uint FILE_FLAG_OPEN_REPARSE_POINT = 0x00200000;
    const uint FILE_FLAG_BACKUP_SEMANTICS = 0x02000000;
    const uint DDD_RAW_TARGET_PATH = 1, DDD_REMOVE_DEFINITION = 2, DDD_EXACT_MATCH_ON_REMOVE = 4, DDD_NO_BROADCAST_SYSTEM = 8;
    static readonly IntPtr INVALID_HANDLE_VALUE = new IntPtr(-1);
    static readonly IntPtr PROC_THREAD_ATTRIBUTE_SECURITY_CAPABILITIES = new IntPtr(0x00020009);
    static readonly IntPtr PROC_THREAD_ATTRIBUTE_HANDLE_LIST = new IntPtr(0x00020002);
    const string MarkerName = ".neuprose-latex-sandbox";
    const string MarkerText = "NeuProse LaTeX sandbox root v1";

    [StructLayout(LayoutKind.Sequential)] struct SECURITY_ATTRIBUTES
    { public int nLength; public IntPtr lpSecurityDescriptor; public int bInheritHandle; }
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] struct STARTUPINFO
    {
        public int cb; public string lpReserved; public string lpDesktop; public string lpTitle;
        public int dwX, dwY, dwXSize, dwYSize, dwXCountChars, dwYCountChars, dwFillAttribute;
        public uint dwFlags; public short wShowWindow, cbReserved2; public IntPtr lpReserved2;
        public IntPtr hStdInput, hStdOutput, hStdError;
    }
    [StructLayout(LayoutKind.Sequential)] struct STARTUPINFOEX
    { public STARTUPINFO StartupInfo; public IntPtr lpAttributeList; }
    [StructLayout(LayoutKind.Sequential)] struct PROCESS_INFORMATION
    { public IntPtr hProcess, hThread; public uint dwProcessId, dwThreadId; }
    [StructLayout(LayoutKind.Sequential)] struct SECURITY_CAPABILITIES
    { public IntPtr AppContainerSid, Capabilities; public uint CapabilityCount, Reserved; }
    [StructLayout(LayoutKind.Sequential)] struct SID_AND_ATTRIBUTES
    { public IntPtr Sid; public uint Attributes; }
    [StructLayout(LayoutKind.Sequential)] struct IO_COUNTERS
    { public ulong ReadOperationCount, WriteOperationCount, OtherOperationCount, ReadTransferCount, WriteTransferCount, OtherTransferCount; }
    [StructLayout(LayoutKind.Sequential)] struct JOBOBJECT_BASIC_LIMIT_INFORMATION
    {
        public long PerProcessUserTimeLimit, PerJobUserTimeLimit; public uint LimitFlags;
        public UIntPtr MinimumWorkingSetSize, MaximumWorkingSetSize; public uint ActiveProcessLimit;
        public UIntPtr Affinity; public uint PriorityClass, SchedulingClass;
    }
    [StructLayout(LayoutKind.Sequential)] struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION
    {
        public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation; public IO_COUNTERS IoInfo;
        public UIntPtr ProcessMemoryLimit, JobMemoryLimit, PeakProcessMemoryUsed, PeakJobMemoryUsed;
    }
    [StructLayout(LayoutKind.Sequential)] struct PROCESS_BASIC_INFORMATION
    {
        public IntPtr Reserved1, PebBaseAddress, Reserved2a, Reserved2b, UniqueProcessId, InheritedFromUniqueProcessId;
    }
    [StructLayout(LayoutKind.Sequential)] struct BY_HANDLE_FILE_INFORMATION
    {
        public uint FileAttributes, CreationTimeLow, CreationTimeHigh, LastAccessTimeLow, LastAccessTimeHigh,
            LastWriteTimeLow, LastWriteTimeHigh, VolumeSerialNumber, FileSizeHigh, FileSizeLow,
            NumberOfLinks, FileIndexHigh, FileIndexLow;
    }
    [DllImport("userenv.dll", CharSet = CharSet.Unicode, PreserveSig = true)]
    static extern int CreateAppContainerProfile(string name, string displayName, string description,
        IntPtr capabilities, uint count, out IntPtr sid);
    [DllImport("userenv.dll", CharSet = CharSet.Unicode, PreserveSig = true)] static extern int DeleteAppContainerProfile(string name);
    [DllImport("kernelbase.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern bool DeriveCapabilitySidsFromName(
        string name, out IntPtr groupSids, out uint groupCount, out IntPtr capabilitySids, out uint capabilityCount);
    [DllImport("kernel32.dll")] static extern uint GetACP();
    [DllImport("kernel32.dll")] static extern IntPtr LocalFree(IntPtr memory);
    [DllImport("kernel32.dll", SetLastError = true)] static extern IntPtr CreateJobObject(IntPtr attributes, string name);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool SetInformationJobObject(IntPtr job, int infoClass, ref JOBOBJECT_EXTENDED_LIMIT_INFORMATION info, uint length);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool AssignProcessToJobObject(IntPtr job, IntPtr process);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool TerminateJobObject(IntPtr job, uint code);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool InitializeProcThreadAttributeList(IntPtr list, int count, int flags, ref IntPtr size);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool UpdateProcThreadAttribute(IntPtr list, uint flags, IntPtr attribute, IntPtr value, IntPtr size, IntPtr previous, IntPtr returnSize);
    [DllImport("kernel32.dll")] static extern void DeleteProcThreadAttributeList(IntPtr list);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern bool CreateProcess(
        string applicationName, StringBuilder commandLine, IntPtr processAttributes, IntPtr threadAttributes,
        bool inheritHandles, uint creationFlags, IntPtr environment, string currentDirectory,
        ref STARTUPINFOEX startupInfo, out PROCESS_INFORMATION processInformation);
    [DllImport("kernel32.dll", SetLastError = true)] static extern uint ResumeThread(IntPtr thread);
    [DllImport("kernel32.dll", SetLastError = true)] static extern uint WaitForMultipleObjects(uint count, IntPtr[] handles, bool waitAll, uint milliseconds);
    [DllImport("kernel32.dll", SetLastError = true)] static extern uint WaitForSingleObject(IntPtr handle, uint milliseconds);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool GetExitCodeProcess(IntPtr process, out uint code);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool TerminateProcess(IntPtr process, uint code);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool CloseHandle(IntPtr handle);
    [DllImport("kernel32.dll")] static extern IntPtr GetCurrentProcess();
    [DllImport("kernel32.dll", SetLastError = true)] static extern IntPtr OpenProcess(uint access, bool inherit, uint processId);
    [DllImport("kernel32.dll")] static extern IntPtr GetStdHandle(int kind);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool DuplicateHandle(IntPtr sourceProcess, IntPtr source, IntPtr targetProcess, out IntPtr target, uint access, bool inherit, uint options);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern uint GetWindowsDirectory(StringBuilder buffer, uint size);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern bool DefineDosDevice(uint flags, string device, string target);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern uint QueryDosDevice(string device, StringBuilder target, int max);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern IntPtr CreateFile(string name, uint access, uint sharing, ref SECURITY_ATTRIBUTES attributes, uint creation, uint flags, IntPtr template);
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool GetFileInformationByHandle(IntPtr file, out BY_HANDLE_FILE_INFORMATION info);
    [DllImport("ntdll.dll")] static extern int NtQueryInformationProcess(IntPtr process, int informationClass, ref PROCESS_BASIC_INFORMATION information, int length, out int returnLength);
    [DllImport("advapi32.dll", SetLastError = true)] static extern bool OpenProcessToken(IntPtr process, uint desiredAccess, out IntPtr token);
    [DllImport("advapi32.dll", SetLastError = true)] static extern bool GetTokenInformation(IntPtr token, int informationClass, IntPtr information, int length, out int returnLength);
    [DllImport("advapi32.dll")] static extern bool EqualSid(IntPtr first, IntPtr second);
    [DllImport("advapi32.dll")] static extern IntPtr FreeSid(IntPtr sid);

    sealed class Request
    {
        public string Root, Work, Toolchain, Engine, Entry, EngineHash, Converter, ConverterHash;
        public string Query, QueryValue, QueryHash;
        public int TimeoutMs, MemoryMb;
    }
    sealed class CancelledException : Exception { }

    static void CheckCancellation(string work)
    { if (File.Exists(ExtendedLocalPath(Path.Combine(work, ".neuprose-cancel")))) throw new CancelledException(); }

    static int Main(string[] args)
    {
        try
        {
            AppContext.SetSwitch("Switch.System.IO.UseLegacyPathHandling", false);
            AppContext.SetSwitch("Switch.System.IO.BlockLongPaths", false);
            Request request = Parse(args);
            Validate(request);
            return Run(request);
        }
        catch (CancelledException) { Error("Build cancelled."); return Cancelled; }
        catch (ArgumentException e) { Error(e.Message); return InvalidRequest; }
        catch (Exception e) { Error(e.GetType().Name + ": " + e.Message); return InternalError; }
    }

    static void Error(string message) { Console.Error.WriteLine("NEUPROSE_SANDBOX: " + message); }
    static Exception Win(string operation)
    { int code = Marshal.GetLastWin32Error(); return new Win32Exception(code, operation + " (Windows error " + code + ")"); }

    static Request Parse(string[] args)
    {
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        var allowed = new HashSet<string>(new string[] { "--sandbox-root", "--work-dir", "--timeout-ms", "--memory-mb" });
        bool querying = args.Length == 14;
        allowed.UnionWith(querying
            ? new string[] { "--query", "--query-value", "--query-sha256" }
            : new string[] { "--toolchain-dir", "--engine", "--engine-sha256", "--converter-sha256", "--entry" });
        if (args.Length != allowed.Count * 2) throw new ArgumentException("Invalid number of named arguments.");
        for (int i = 0; i < args.Length; i += 2)
        {
            if (!allowed.Contains(args[i]) || values.ContainsKey(args[i])) throw new ArgumentException("Unknown or repeated argument.");
            values.Add(args[i], args[i + 1]);
        }
        int timeout, memory;
        if (!Int32.TryParse(values["--timeout-ms"], out timeout) || timeout < 1000 || timeout > 300000)
            throw new ArgumentException("timeout-ms must be between 1000 and 300000.");
        if (!Int32.TryParse(values["--memory-mb"], out memory) || memory < 128 || memory > 4096)
            throw new ArgumentException("memory-mb must be between 128 and 4096.");
        var request = new Request { Root = Full(values["--sandbox-root"]), Work = Full(values["--work-dir"]), TimeoutMs = timeout, MemoryMb = memory };
        if (querying)
        {
            request.Query = values["--query"]; request.QueryValue = values["--query-value"]; request.QueryHash = values["--query-sha256"];
            if ((request.Query != "view" && request.Query != "edit") ||
                String.IsNullOrEmpty(request.QueryValue) || request.QueryValue.Length > 4096)
                throw new ArgumentException("Invalid SyncTeX query.");
            foreach (char ch in request.QueryValue)
                if (Char.IsControl(ch)) throw new ArgumentException("Invalid SyncTeX query value.");
            return request;
        }
        request.Toolchain = Full(values["--toolchain-dir"]); request.Engine = Full(values["--engine"]);
        request.EngineHash = values["--engine-sha256"]; request.ConverterHash = values["--converter-sha256"];
        request.Converter = Path.Combine(request.Toolchain, "bin", "windows", "xdvipdfmx.exe");
        request.Entry = values["--entry"];
        return request;
    }

    static string Full(string path)
    {
        if (String.IsNullOrWhiteSpace(path) || !Path.IsPathRooted(path) || path.StartsWith("\\\\", StringComparison.Ordinal))
            throw new ArgumentException("Paths must be absolute local paths.");
        string full = Path.GetFullPath(path);
        string root = Path.GetPathRoot(full);
        if (full.Length > root.Length) full = full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        if (full.Length < 3 || full.IndexOf(':', 2) >= 0) throw new ArgumentException("Invalid local path.");
        return full;
    }

    static bool Inside(string parent, string child)
    { return child.StartsWith(parent.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase); }

    // Apply only to canonical local paths at the I/O boundary. Some .NET Framework
    // file APIs still use the legacy Windows limit with the AppContext switches set.
    static string ExtendedLocalPath(string path) { return @"\\?\" + path; }

    static void Validate(Request r)
    {
        CheckCancellation(r.Work);
        if (!Directory.Exists(ExtendedLocalPath(r.Root)) || !Directory.Exists(ExtendedLocalPath(r.Work)))
            throw new ArgumentException("Sandbox directories do not exist.");
        if (String.Equals(r.Root, Path.GetPathRoot(r.Root), StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("The sandbox root must be an application-owned subdirectory.");
        string marker = Path.Combine(r.Root, MarkerName);
        if (!File.Exists(ExtendedLocalPath(marker))) throw new ArgumentException("Sandbox root marker is missing or invalid.");
        CheckAncestors(r.Root); CheckAncestors(r.Work); CheckAncestors(marker);
        if (File.ReadAllText(ExtendedLocalPath(marker), Encoding.UTF8).Trim() != MarkerText)
            throw new ArgumentException("Sandbox root marker is missing or invalid.");
        if (!Inside(Path.Combine(r.Root, "builds"), r.Work))
            throw new ArgumentException("The work directory does not match the sandbox layout.");
        if (r.Query != null) return;
        if (!Directory.Exists(ExtendedLocalPath(r.Toolchain)) || !Inside(Path.Combine(r.Root, "toolchains"), r.Toolchain) ||
            !Inside(r.Toolchain, r.Engine) || !String.Equals(Path.GetFileName(r.Engine), "xelatex.exe", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Build, toolchain and engine paths do not match the sandbox layout.");
        if (Inside(r.Work, r.Toolchain) || Inside(r.Toolchain, r.Work)) throw new ArgumentException("The work and toolchain trees must not overlap.");
        string extension = Path.GetExtension(r.Entry ?? "");
        if (String.IsNullOrEmpty(r.Entry) || Path.IsPathRooted(r.Entry) || r.Entry.IndexOf(':') >= 0 ||
            (!String.Equals(extension, ".tex", StringComparison.OrdinalIgnoreCase) && !String.Equals(extension, ".ltx", StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException("entry must be a relative TeX source path.");
        string[] pieces = r.Entry.Split(new char[] { '/', '\\' }, StringSplitOptions.None);
        foreach (string p in pieces)
            if (String.IsNullOrWhiteSpace(p) || p == "." || p == ".." || p.EndsWith(" ") || p.EndsWith(".") || p.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                throw new ArgumentException("entry contains an invalid path segment.");
        string entryPath = Path.GetFullPath(Path.Combine(r.Work, r.Entry));
        if (!Inside(r.Work, entryPath)) throw new ArgumentException("entry is outside the build.");
        if (!String.Equals(r.Engine, Path.Combine(r.Toolchain, "bin", "windows", "xelatex.exe"), StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("The engine must be bin/windows/xelatex.exe in the toolchain.");
        foreach (string suffix in new string[] { ".aux", ".xdv", ".pdf", ".log", ".synctex.gz", ".fls", ".toc", ".out", ".lof", ".lot" })
            if (File.Exists(ExtendedLocalPath(Path.Combine(r.Work, "neuprose-output" + suffix)))) throw new ArgumentException("The build contains a reserved output name.");
        CheckAncestors(r.Toolchain);
    }

    static void ValidateMapped(Request r)
    {
        CheckTree(r.Work, r.Work, false); CheckCancellation(r.Work);
        if (r.Query != null)
        {
            if (!File.Exists(Path.Combine(r.Work, "neuprose-output.pdf")) ||
                !File.Exists(Path.Combine(r.Work, "neuprose-output.synctex.gz")))
                throw new ArgumentException("The SyncTeX query data is missing.");
            VerifyDigest(Path.Combine(r.Work, "neuprose-synctex.exe"), r.QueryHash);
        }
        else
        {
            string entry = Path.GetFullPath(Path.Combine(r.Work, r.Entry));
            if (!Inside(r.Work, entry) || !File.Exists(entry)) throw new ArgumentException("entry does not exist in the build.");
            if (!File.Exists(r.Engine) || !File.Exists(r.Converter)) throw new ArgumentException("The engine and converter must exist in the toolchain.");
            CheckAncestors(r.Engine); CheckAncestors(r.Converter);
            VerifyDigest(r.Engine, r.EngineHash); VerifyDigest(r.Converter, r.ConverterHash);
        }
        CheckCancellation(r.Work);
    }

    static void VerifyDigest(string file, string expected)
    {
        if (expected.Length != 64) throw new ArgumentException("A SHA-256 executable digest is required.");
        foreach (char c in expected) if (!Uri.IsHexDigit(c)) throw new ArgumentException("Invalid SHA-256 executable digest.");
        using (var sha = SHA256.Create()) using (var stream = File.OpenRead(file))
        {
            string actual = BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", "");
            if (!String.Equals(actual, expected, StringComparison.OrdinalIgnoreCase)) throw new ArgumentException("An executable digest does not match.");
        }
    }

    static void CheckAncestors(string path)
    {
        string current = Path.GetFullPath(path);
        while (!String.IsNullOrEmpty(current))
        {
            if ((File.GetAttributes(ExtendedLocalPath(current)) & FileAttributes.ReparsePoint) != 0) throw new ArgumentException("Reparse points are not allowed in sandbox paths.");
            string next = Path.GetDirectoryName(current);
            if (String.IsNullOrEmpty(next) || next == current) break;
            current = next;
        }
    }

    static void CheckTree(string root, string work, bool requireInheritedAcl)
    {
        var pending = new Stack<string>(); pending.Push(root); int checkedFiles = 0;
        while (pending.Count != 0)
        {
            string dir = pending.Pop();
            foreach (string path in Directory.EnumerateFileSystemEntries(dir))
            {
                if ((checkedFiles++ & 127) == 0) CheckCancellation(work);
                FileAttributes attr = File.GetAttributes(path);
                if ((attr & FileAttributes.ReparsePoint) != 0) throw new ArgumentException("Reparse points are not allowed in sandbox trees.");
                if (requireInheritedAcl)
                {
                    FileSystemSecurity acl = (attr & FileAttributes.Directory) != 0
                        ? (FileSystemSecurity)Directory.GetAccessControl(path, AccessControlSections.Access)
                        : File.GetAccessControl(path, AccessControlSections.Access);
                    if (acl.AreAccessRulesProtected || acl.GetAccessRules(true, false, typeof(SecurityIdentifier)).Count != 0)
                        throw new ArgumentException("The toolchain contains a protected or explicit child ACL.");
                }
                if ((attr & FileAttributes.Directory) != 0) { pending.Push(path); continue; }
                SECURITY_ATTRIBUTES sa = new SECURITY_ATTRIBUTES(); sa.nLength = Marshal.SizeOf(typeof(SECURITY_ATTRIBUTES));
                IntPtr file = CreateFile(path, 0, FILE_SHARE_READ | FILE_SHARE_WRITE | 4, ref sa, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, IntPtr.Zero);
                if (file == INVALID_HANDLE_VALUE) throw Win("Cannot inspect sandbox file");
                try { BY_HANDLE_FILE_INFORMATION info; if (!GetFileInformationByHandle(file, out info)) throw Win("Cannot inspect sandbox file links");
                    if (info.NumberOfLinks != 1) throw new ArgumentException("Hard links are not allowed in sandbox trees."); }
                finally { CloseHandle(file); }
            }
        }
    }

    // Monitoring is a best-effort stop, not a hard filesystem quota.
    static bool WorkWithinLimits(string root)
    {
        const long maxBytes = 512L * 1024L * 1024L; const int maxFiles = 20000;
        long bytes = 0; int count = 0;
        var pending = new Stack<string>(); pending.Push(root);
        while (pending.Count != 0)
        {
            string dir = pending.Pop();
            foreach (string path in Directory.EnumerateFileSystemEntries(dir))
            {
                FileAttributes attrs;
                try { attrs = File.GetAttributes(path); }
                catch (FileNotFoundException) { continue; }
                catch (DirectoryNotFoundException) { continue; }
                if ((attrs & FileAttributes.ReparsePoint) != 0) return false;
                if (++count > maxFiles) return false;
                if ((attrs & FileAttributes.Directory) != 0) { pending.Push(path); continue; }
                try { bytes += new FileInfo(path).Length; }
                catch (FileNotFoundException) { continue; }
                catch (DirectoryNotFoundException)
                {
                    // Fontconfig can remove a temporary lock after enumeration.
                    // Skip only if the entry has actually disappeared.
                    try { File.GetAttributes(path); }
                    catch (FileNotFoundException) { continue; }
                    catch (DirectoryNotFoundException) { continue; }
                    throw;
                }
                if (bytes > maxBytes) return false;
            }
        }
        return true;
    }

    static FileSystemAccessRule Access(SecurityIdentifier sid, FileSystemRights rights, AccessControlType type)
    { return new FileSystemAccessRule(sid, rights, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, type); }

    static void FreeSidArray(IntPtr array, uint count)
    {
        if (array == IntPtr.Zero) return;
        for (uint i = 0; i < count; i++)
        {
            IntPtr item = Marshal.ReadIntPtr(array, (int)i * IntPtr.Size);
            if (item != IntPtr.Zero) LocalFree(item);
        }
        LocalFree(array);
    }

    static SecurityIdentifier ToolchainCapability(Request r)
    {
        string digest;
        using (var sha = SHA256.Create())
            digest = BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(r.Toolchain.ToUpperInvariant()))).Replace("-", "").ToLowerInvariant();
        IntPtr groups = IntPtr.Zero, capabilities = IntPtr.Zero; uint groupCount = 0, capabilityCount = 0;
        if (!DeriveCapabilitySidsFromName("neuprose.latex.toolchain." + digest, out groups, out groupCount, out capabilities, out capabilityCount))
            throw Win("Cannot derive toolchain capability");
        try
        {
            if (capabilityCount != 1 || capabilities == IntPtr.Zero) throw new InvalidOperationException("Unexpected toolchain capability result.");
            return new SecurityIdentifier(Marshal.ReadIntPtr(capabilities));
        }
        finally { FreeSidArray(groups, groupCount); FreeSidArray(capabilities, capabilityCount); }
    }

    static void ChangeAcl(string path, FileSystemAccessRule rule, bool add)
    {
        var info = new DirectoryInfo(path); DirectorySecurity acl = info.GetAccessControl(AccessControlSections.Access);
        if (add) acl.AddAccessRule(rule); else acl.RemoveAccessRuleSpecific(rule);
        info.SetAccessControl(acl);
    }

    static string StringHash(string value)
    {
        using (var sha = SHA256.Create())
            return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(value))).Replace("-", "");
    }

    static string ToolchainSealPath(Request r)
    {
        string seals = Path.Combine(r.Root, ".neuprose-toolchain-seals");
        Directory.CreateDirectory(ExtendedLocalPath(seals));
        CheckAncestors(seals);
        return Path.Combine(seals, StringHash(r.Toolchain.ToUpperInvariant()) + ".seal");
    }

    static BY_HANDLE_FILE_INFORMATION FileInformation(string path, bool directory)
    {
        SECURITY_ATTRIBUTES sa = new SECURITY_ATTRIBUTES(); sa.nLength = Marshal.SizeOf(typeof(SECURITY_ATTRIBUTES));
        uint flags = FILE_FLAG_OPEN_REPARSE_POINT | (directory ? FILE_FLAG_BACKUP_SEMANTICS : 0);
        IntPtr file = CreateFile(path, 0, FILE_SHARE_READ | FILE_SHARE_WRITE | 4, ref sa, OPEN_EXISTING, flags, IntPtr.Zero);
        if (file == INVALID_HANDLE_VALUE) throw Win("Cannot inspect snapshot identity");
        try { BY_HANDLE_FILE_INFORMATION info; if (!GetFileInformationByHandle(file, out info)) throw Win("Cannot inspect snapshot identity"); return info; }
        finally { CloseHandle(file); }
    }

    static string ToolchainSeal(Request r, string toolchainPath, SecurityIdentifier toolIdentity)
    {
        BY_HANDLE_FILE_INFORMATION root = FileInformation(toolchainPath, true);
        if ((root.FileAttributes & (uint)FileAttributes.ReparsePoint) != 0) throw new InvalidOperationException("Toolchain root is a reparse point.");
        string sddl = Directory.GetAccessControl(toolchainPath, AccessControlSections.Access).GetSecurityDescriptorSddlForm(AccessControlSections.Access);
        return "NeuProse Latex Toolchain Seal v1\n" + root.VolumeSerialNumber.ToString("X8") + ":" +
            root.FileIndexHigh.ToString("X8") + root.FileIndexLow.ToString("X8") + ":" +
            root.CreationTimeHigh.ToString("X8") + root.CreationTimeLow.ToString("X8") + ":" +
            root.LastWriteTimeHigh.ToString("X8") + root.LastWriteTimeLow.ToString("X8") + "\n" +
            toolIdentity.Value + "\n" + r.EngineHash.ToUpperInvariant() + "\n" + r.ConverterHash.ToUpperInvariant() + "\n" + StringHash(sddl) + "\n";
    }

    static void PrepareToolchain(Request r, Request mounted, SecurityIdentifier toolIdentity)
    {
        string sealPath = ToolchainSealPath(r);
        string seal = ExtendedLocalPath(sealPath);
        if (File.Exists(seal))
        {
            CheckAncestors(sealPath);
            BY_HANDLE_FILE_INFORMATION info = FileInformation(seal, false);
            if (info.NumberOfLinks != 1 || info.FileSizeHigh != 0 || info.FileSizeLow > 4096 ||
                !String.Equals(File.ReadAllText(seal, Encoding.UTF8), ToolchainSeal(r, mounted.Toolchain, toolIdentity), StringComparison.Ordinal))
                throw new InvalidOperationException("The prepared toolchain seal or ACL is invalid; prepare a fresh snapshot.");
            return;
        }

        // The broker publishes a new UUID for each immutable snapshot. Reject
        // protected/explicit child ACLs so the root rules inherit through it.
        CheckTree(mounted.Toolchain, mounted.Work, true); CheckCancellation(mounted.Work);
        FileSystemAccessRule read = Access(toolIdentity, FileSystemRights.ReadAndExecute, AccessControlType.Allow);
        FileSystemAccessRule deny = Access(toolIdentity, FileSystemRights.Write | FileSystemRights.Delete |
            FileSystemRights.DeleteSubdirectoriesAndFiles | FileSystemRights.ChangePermissions | FileSystemRights.TakeOwnership, AccessControlType.Deny);
        // Apply both inheritable rules together; two writes would each traverse
        // the entire snapshot and double the one-time propagation cost.
        var toolDirectory = new DirectoryInfo(mounted.Toolchain);
        DirectorySecurity toolAcl = toolDirectory.GetAccessControl(AccessControlSections.Access);
        toolAcl.AddAccessRule(read); toolAcl.AddAccessRule(deny);
        toolDirectory.SetAccessControl(toolAcl); CheckCancellation(mounted.Work);
        string temporary = seal + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllText(temporary, ToolchainSeal(r, mounted.Toolchain, toolIdentity), new UTF8Encoding(false));
            CheckCancellation(mounted.Work);
            File.Move(temporary, seal);
        }
        finally { if (File.Exists(temporary)) File.Delete(temporary); }
    }

    static Mutex AcquireRootLock(Request r, IntPtr parent)
    {
        string digest;
        using (var sha = SHA256.Create()) digest = BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(r.Root.ToUpperInvariant()))).Replace("-", "");
        var mutex = new Mutex(false, "Local\\NeuProse.Latex.Root." + digest);
        try
        {
            while (true)
            {
                CheckCancellation(r.Work);
                uint result = WaitForMultipleObjects(2, new IntPtr[] { mutex.SafeWaitHandle.DangerousGetHandle(), parent }, false, 200);
                if (result == WAIT_OBJECT_0 || result == 0x80) return mutex;
                if (result == WAIT_OBJECT_0 + 1) throw new InvalidOperationException("Launcher process exited.");
                if (result != WAIT_TIMEOUT) throw Win("Cannot lock sandbox root");
            }
        }
        catch { mutex.Dispose(); throw; }
    }

    sealed class DriveLease : IDisposable
    {
        public string Device, Target, Marker;
        public Mutex Lock;
        public bool Mapped;

        static string CurrentTarget(string device)
        {
            var buffer = new StringBuilder(32768);
            if (QueryDosDevice(device, buffer, buffer.Capacity) == 0) return null;
            return buffer.ToString();
        }

        public static DriveLease Acquire(string root, string mappedPath, string excludedDevice)
        {
            if (!Inside(root, mappedPath)) throw new ArgumentException("A sandbox drive must target an owned subdirectory.");
            string target = "\\??\\" + mappedPath.TrimEnd('\\');
            for (char letter = 'Z'; letter >= 'D'; letter--)
            {
                string device = letter + ":";
                if (String.Equals(device, excludedDevice, StringComparison.OrdinalIgnoreCase)) continue;
                var gate = new Mutex(false, "Local\\NeuProse.Latex.Drive." + letter);
                bool locked = false;
                try { locked = gate.WaitOne(0); } catch (AbandonedMutexException) { locked = true; }
                if (!locked) { gate.Dispose(); continue; }
                string marker = ExtendedLocalPath(Path.Combine(root, ".neuprose-drive-" + letter + ".lease"));
                try
                {
                    if (File.Exists(marker))
                    {
                        if ((File.GetAttributes(marker) & FileAttributes.ReparsePoint) != 0) throw new InvalidOperationException("Invalid drive lease marker.");
                        string previous = File.ReadAllText(marker, Encoding.UTF8);
                        if (!previous.StartsWith("\\??\\", StringComparison.Ordinal) || previous.Length > 32767)
                            throw new InvalidOperationException("Invalid drive lease target.");
                        string previousPath = Full(previous.Substring(4));
                        if (!String.Equals(previousPath, root, StringComparison.OrdinalIgnoreCase) &&
                            !Inside(Path.Combine(root, "builds"), previousPath) && !Inside(Path.Combine(root, "toolchains"), previousPath))
                            throw new InvalidOperationException("Drive lease target is outside the application sandbox.");
                        string old = CurrentTarget(device);
                        if (String.Equals(old, previous, StringComparison.OrdinalIgnoreCase))
                        {
                            if (!DefineDosDevice(DDD_RAW_TARGET_PATH | DDD_REMOVE_DEFINITION | DDD_EXACT_MATCH_ON_REMOVE | DDD_NO_BROADCAST_SYSTEM, device, previous))
                                throw Win("Cannot recover a stale sandbox drive");
                        }
                        File.Delete(marker);
                    }
                    if (CurrentTarget(device) != null) { gate.ReleaseMutex(); gate.Dispose(); continue; }
                    using (var file = new FileStream(marker, FileMode.CreateNew, FileAccess.Write, FileShare.Read))
                    using (var writer = new StreamWriter(file, new UTF8Encoding(false))) { writer.Write(target); writer.Flush(); file.Flush(true); }
                    if (!DefineDosDevice(DDD_RAW_TARGET_PATH | DDD_NO_BROADCAST_SYSTEM, device, target))
                    { File.Delete(marker); throw Win("Cannot map the sandbox drive"); }
                    if (!String.Equals(CurrentTarget(device), target, StringComparison.OrdinalIgnoreCase))
                    {
                        DefineDosDevice(DDD_RAW_TARGET_PATH | DDD_REMOVE_DEFINITION | DDD_EXACT_MATCH_ON_REMOVE | DDD_NO_BROADCAST_SYSTEM, device, target);
                        File.Delete(marker); throw new InvalidOperationException("Sandbox drive mapping was not verified.");
                    }
                    return new DriveLease { Device = device, Target = target, Marker = marker, Lock = gate, Mapped = true };
                }
                catch { gate.ReleaseMutex(); gate.Dispose(); throw; }
            }
            throw new InvalidOperationException("No local drive letter is available for the sandbox.");
        }

        public void Dispose()
        {
            try
            {
                if (Mapped)
                {
                    if (DefineDosDevice(DDD_RAW_TARGET_PATH | DDD_REMOVE_DEFINITION | DDD_EXACT_MATCH_ON_REMOVE | DDD_NO_BROADCAST_SYSTEM, Device, Target))
                        File.Delete(Marker);
                    else throw Win("Sandbox drive cleanup failed; the next build will retry");
                }
            }
            finally { if (Lock != null) { Lock.ReleaseMutex(); Lock.Dispose(); Lock = null; } }
        }
    }

    static Request MapRequest(Request original, DriveLease workLease, DriveLease toolLease)
    {
        string workRoot = workLease.Device + "\\";
        if (toolLease == null)
            return new Request { Root = original.Root, Work = workRoot, TimeoutMs = original.TimeoutMs, MemoryMb = original.MemoryMb,
                Query = original.Query, QueryValue = original.QueryValue, QueryHash = original.QueryHash };
        string toolRoot = toolLease.Device + "\\";
        Func<string, string> mappedTool = delegate(string path) { return toolRoot + path.Substring(original.Toolchain.Length).TrimStart('\\'); };
        return new Request { Root = original.Root, Work = workRoot, Toolchain = toolRoot,
            Engine = mappedTool(original.Engine), Converter = mappedTool(original.Converter), EngineHash = original.EngineHash,
            ConverterHash = original.ConverterHash, Entry = original.Entry, MemoryMb = original.MemoryMb, TimeoutMs = original.TimeoutMs };
    }

    static IntPtr ParentHandle()
    {
        PROCESS_BASIC_INFORMATION info = new PROCESS_BASIC_INFORMATION(); int written;
        int status = NtQueryInformationProcess(GetCurrentProcess(), 0, ref info, Marshal.SizeOf(typeof(PROCESS_BASIC_INFORMATION)), out written);
        if (status != 0 || info.InheritedFromUniqueProcessId == IntPtr.Zero) throw new InvalidOperationException("Cannot identify the launcher process.");
        IntPtr parent = OpenProcess(SYNCHRONIZE | PROCESS_QUERY_LIMITED_INFORMATION, false, unchecked((uint)info.InheritedFromUniqueProcessId.ToInt64()));
        if (parent == IntPtr.Zero) throw Win("Cannot monitor launcher process");
        if (WaitForSingleObject(parent, 0) != WAIT_TIMEOUT) { CloseHandle(parent); throw new InvalidOperationException("Launcher process already exited."); }
        return parent;
    }

    static IntPtr DuplicateStd(int kind)
    {
        IntPtr handle = GetStdHandle(kind), copy;
        if (handle == IntPtr.Zero || handle == INVALID_HANDLE_VALUE || !DuplicateHandle(GetCurrentProcess(), handle, GetCurrentProcess(), out copy, 0, true, DUPLICATE_SAME_ACCESS))
            throw Win("Cannot capture output handle");
        return copy;
    }

    static IntPtr EnvironmentBlock(Request r)
    {
        var windowsBuffer = new StringBuilder(32768);
        uint windowsLength = GetWindowsDirectory(windowsBuffer, (uint)windowsBuffer.Capacity);
        if (windowsLength == 0 || windowsLength >= windowsBuffer.Capacity) throw new InvalidOperationException("Windows system root is unavailable.");
        string systemRoot = windowsBuffer.ToString();
        string tmp = Path.Combine(r.Work, ".neuprose-tmp"); Directory.CreateDirectory(tmp);
        var vars = new SortedDictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        vars["SystemRoot"] = systemRoot; vars["WINDIR"] = systemRoot;
        vars["PATH"] = Path.Combine(systemRoot, "System32");
        vars["TEMP"] = tmp; vars["TMP"] = tmp; vars["TMPDIR"] = tmp; vars["HOME"] = tmp; vars["USERPROFILE"] = tmp;
        vars["APPDATA"] = tmp; vars["LOCALAPPDATA"] = tmp;
        if (r.Query != null) return SerializeEnvironment(vars);

        string fontCache = Path.Combine(tmp, "font-cache"); Directory.CreateDirectory(fontCache);
        string fontsDir = Path.Combine(r.Toolchain, "texmf-dist", "fonts");
        string config = "<?xml version=\"1.0\"?><fontconfig><dir>" +
            System.Security.SecurityElement.Escape(Path.Combine(fontsDir, "opentype").Replace('\\', '/')) +
            "</dir><dir>" + System.Security.SecurityElement.Escape(Path.Combine(fontsDir, "truetype").Replace('\\', '/')) +
            "</dir><dir>" + System.Security.SecurityElement.Escape(Path.Combine(systemRoot, "Fonts").Replace('\\', '/')) +
            "</dir><cachedir>" + System.Security.SecurityElement.Escape(fontCache.Replace('\\', '/')) + "</cachedir></fontconfig>";
        File.WriteAllText(Path.Combine(tmp, "fonts.conf"), config, new UTF8Encoding(false));
        vars["PATH"] = Path.GetDirectoryName(r.Engine) + ";" + vars["PATH"];
        vars["TEXMFROOT"] = r.Toolchain.Replace('\\', '/');
        vars["TEXMFDIST"] = Path.Combine(r.Toolchain, "texmf-dist").Replace('\\', '/');
        vars["TEXMFSYSVAR"] = Path.Combine(r.Toolchain, "texmf-var").Replace('\\', '/');
        vars["TEXMFSYSCONFIG"] = Path.Combine(r.Toolchain, "texmf-config").Replace('\\', '/');
        vars["TEXMFLOCAL"] = Path.Combine(r.Toolchain, "texmf-local").Replace('\\', '/');
        vars["TEXMFHOME"] = Path.Combine(tmp, "texmf-home"); vars["TEXMFVAR"] = Path.Combine(tmp, "texmf-var");
        vars["TEXMFCONFIG"] = Path.Combine(tmp, "texmf-config");
        vars["TEXFORMATS"] = Path.Combine(r.Toolchain, "texmf-var", "web2c", "xetex").Replace('\\', '/');
        vars["TEXMFOUTPUT"] = r.Work; vars["FONTCONFIG_PATH"] = tmp;
        vars["XE_FONTCONFIG_PATH"] = tmp; vars["FONTCONFIG_FILE"] = "fonts.conf";
        vars["FC_CACHEDIR"] = fontCache; vars["XE_FC_CACHEDIR"] = fontCache;
        vars["XDG_CACHE_HOME"] = tmp;
        vars["TEXMFCNF"] = Path.Combine(r.Toolchain, "texmf-dist", "web2c");
        vars["openin_any"] = "p"; vars["openout_any"] = "p"; vars["shell_escape"] = "f";
        return SerializeEnvironment(vars);
    }

    static IntPtr SerializeEnvironment(SortedDictionary<string, string> vars)
    {
        var text = new StringBuilder(); foreach (var item in vars) text.Append(item.Key).Append('=').Append(item.Value).Append('\0');
        text.Append('\0'); byte[] bytes = Encoding.Unicode.GetBytes(text.ToString());
        IntPtr buffer = Marshal.AllocHGlobal(bytes.Length); Marshal.Copy(bytes, 0, buffer, bytes.Length); return buffer;
    }

    static string Quote(string value)
    {
        var result = new StringBuilder("\""); int slashes = 0;
        foreach (char c in value)
        {
            if (c == '\\') { slashes++; continue; }
            if (c == '"') { result.Append('\\', slashes * 2 + 1).Append('"'); slashes = 0; continue; }
            result.Append('\\', slashes).Append(c); slashes = 0;
        }
        result.Append('\\', slashes * 2).Append('"'); return result.ToString();
    }

    static bool CheckToken(IntPtr process, IntPtr sid, IntPtr capabilitySid)
    {
        IntPtr token;
        if (!OpenProcessToken(process, TOKEN_QUERY, out token)) throw Win("Cannot inspect child token");
        try
        {
            int length; IntPtr value = Marshal.AllocHGlobal(4);
            try { if (!GetTokenInformation(token, 29, value, 4, out length) || Marshal.ReadInt32(value) != 1) return false; }
            finally { Marshal.FreeHGlobal(value); }
            GetTokenInformation(token, 30, IntPtr.Zero, 0, out length);
            if (length < 4) return false;
            value = Marshal.AllocHGlobal(length);
            try {
                if (!GetTokenInformation(token, 30, value, length, out length)) return false;
                int count = Marshal.ReadInt32(value);
                if (capabilitySid == IntPtr.Zero)
                {
                    if (count != 0) return false;
                }
                else
                {
                    if (count != 1 || length < IntPtr.Size + Marshal.SizeOf(typeof(SID_AND_ATTRIBUTES))) return false;
                    IntPtr actual = Marshal.ReadIntPtr(value, IntPtr.Size);
                    uint flags = unchecked((uint)Marshal.ReadInt32(value, IntPtr.Size * 2));
                    if (actual == IntPtr.Zero || !EqualSid(actual, capabilitySid) || (flags & 4) == 0) return false;
                }
            }
            finally { Marshal.FreeHGlobal(value); }
            GetTokenInformation(token, 31, IntPtr.Zero, 0, out length);
            if (length < IntPtr.Size) return false;
            value = Marshal.AllocHGlobal(length);
            try { if (!GetTokenInformation(token, 31, value, length, out length)) return false;
                IntPtr actualSid = Marshal.ReadIntPtr(value); return actualSid != IntPtr.Zero && EqualSid(actualSid, sid); }
            finally { Marshal.FreeHGlobal(value); }
        }
        finally { CloseHandle(token); }
    }

    static int RunPhase(Request r, string executable, string arguments, IntPtr environment, ref STARTUPINFOEX si,
        IntPtr job, IntPtr parent, IntPtr sid, IntPtr capabilitySid, Stopwatch elapsed)
    {
        PROCESS_INFORMATION pi = new PROCESS_INFORMATION(); bool jobAssigned = false;
        try
        {
            var command = new StringBuilder(Quote(executable) + " " + arguments);
            if (!CreateProcess(executable, command, IntPtr.Zero, IntPtr.Zero, true,
                CREATE_SUSPENDED | CREATE_NO_WINDOW | EXTENDED_STARTUPINFO_PRESENT | CREATE_UNICODE_ENVIRONMENT,
                environment, r.Work, ref si, out pi)) throw Win("Cannot create isolated process");
            if (!AssignProcessToJobObject(job, pi.hProcess)) throw Win("Cannot assign process to restricted job");
            jobAssigned = true;
            if (!CheckToken(pi.hProcess, sid, capabilitySid)) { Error("Child AppContainer token or capabilities failed verification."); return TokenCheckFailed; }
            if (ResumeThread(pi.hThread) == 0xFFFFFFFF) throw Win("Cannot resume isolated process");
            long lastScan = -1000;
            while (true)
            {
                if (File.Exists(Path.Combine(r.Work, ".neuprose-cancel"))) { Error("Build cancelled."); return Cancelled; }
                long remaining = r.TimeoutMs - elapsed.ElapsedMilliseconds;
                if (remaining <= 0) { Error("Build timed out."); return TimedOut; }
                if (elapsed.ElapsedMilliseconds - lastScan >= 500)
                {
                    if (!WorkWithinLimits(r.Work)) { Error("Build storage monitor limit exceeded."); return StorageLimit; }
                    lastScan = elapsed.ElapsedMilliseconds;
                }
                uint wait = WaitForMultipleObjects(2, new IntPtr[] { pi.hProcess, parent }, false, (uint)Math.Min(200L, remaining));
                if (wait == WAIT_TIMEOUT) continue;
                if (wait == WAIT_OBJECT_0 + 1) { Error("Launcher process exited."); return ParentExited; }
                if (wait != WAIT_OBJECT_0) throw Win("Cannot wait for isolated process");
                break;
            }
            if (File.Exists(Path.Combine(r.Work, ".neuprose-cancel"))) { Error("Build cancelled."); return Cancelled; }
            if (!WorkWithinLimits(r.Work)) { Error("Build storage monitor limit exceeded."); return StorageLimit; }
            uint result; if (!GetExitCodeProcess(pi.hProcess, out result)) throw Win("Cannot get build status");
            if (result > 119) Error("Isolated process exited with Windows status 0x" + result.ToString("X8") + ".");
            return result <= 119 ? (int)result : 119;
        }
        finally
        {
            if (pi.hProcess != IntPtr.Zero)
            {
                if (WaitForSingleObject(pi.hProcess, 0) != WAIT_OBJECT_0)
                {
                    if (jobAssigned) TerminateJobObject(job, SetupFailed); else TerminateProcess(pi.hProcess, SetupFailed);
                    WaitForSingleObject(pi.hProcess, 5000);
                }
                CloseHandle(pi.hProcess);
            }
            if (pi.hThread != IntPtr.Zero) CloseHandle(pi.hThread);
        }
    }

    static bool NeedsCrossReferencePass(string work)
    {
        const int maxLogTail = 64 * 1024;
        string log = Path.Combine(work, "neuprose-output.log");
        if (!File.Exists(log) || (File.GetAttributes(log) & (FileAttributes.Directory | FileAttributes.ReparsePoint)) != 0)
            return false;
        using (var stream = File.OpenRead(log))
        {
            stream.Seek(Math.Max(0, stream.Length - maxLogTail), SeekOrigin.Begin);
            using (var reader = new StreamReader(stream, Encoding.UTF8, false))
            {
                return reader.ReadToEnd().IndexOf("Rerun to get cross-references right.", StringComparison.Ordinal) >= 0;
            }
        }
    }

    static int Run(Request r)
    {
        string profile = "NeuProse.Latex." + Guid.NewGuid().ToString("N");
        IntPtr sid = IntPtr.Zero, capabilitySid = IntPtr.Zero, capabilityEntry = IntPtr.Zero, parent = IntPtr.Zero, job = IntPtr.Zero, attr = IntPtr.Zero,
            capsPtr = IntPtr.Zero, handleList = IntPtr.Zero, environment = IntPtr.Zero,
            stdin = IntPtr.Zero, stdout = IntPtr.Zero, stderr = IntPtr.Zero;
        bool attrInitialized = false, madeProfile = false, workAcl = false;
        bool cleanupFailed = false;
        // 仅调试时记录可信 helper 的分段耗时，且不向隔离子进程传递开关。
        bool measure = Environment.GetEnvironmentVariable("NEUPROSE_LATEX_TIMINGS") == "1";
        var metrics = Stopwatch.StartNew();
        long setupMs = -1, engineMs = -1, converterMs = -1;
        FileSystemAccessRule workRule = null;
        Mutex rootLock = null; DriveLease workDrive = null, toolDrive = null; Request mounted = null;
        try
        {
            parent = ParentHandle(); CheckCancellation(r.Work);
            if (r.Query == null) rootLock = AcquireRootLock(r, parent);
            CheckCancellation(r.Work);
            workDrive = DriveLease.Acquire(r.Root, r.Work, null); CheckCancellation(r.Work);
            if (r.Query == null) toolDrive = DriveLease.Acquire(r.Root, r.Toolchain, workDrive.Device);
            mounted = MapRequest(r, workDrive, toolDrive);
            ValidateMapped(mounted); CheckCancellation(mounted.Work);
            if (r.Query == null)
            {
                SecurityIdentifier toolIdentity = ToolchainCapability(r);
                PrepareToolchain(r, mounted, toolIdentity); CheckCancellation(mounted.Work);
                byte[] sidBytes = new byte[toolIdentity.BinaryLength]; toolIdentity.GetBinaryForm(sidBytes, 0);
                capabilitySid = Marshal.AllocHGlobal(sidBytes.Length); Marshal.Copy(sidBytes, 0, capabilitySid, sidBytes.Length);
                var capability = new SID_AND_ATTRIBUTES(); capability.Sid = capabilitySid; capability.Attributes = 4;
                capabilityEntry = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(SID_AND_ATTRIBUTES))); Marshal.StructureToPtr(capability, capabilityEntry, false);
            }
            int hr = CreateAppContainerProfile(profile, "NeuProse LaTeX build", "Ephemeral LaTeX build", IntPtr.Zero, 0, out sid);
            if (hr != 0 || sid == IntPtr.Zero) { Error("Cannot create AppContainer: HRESULT 0x" + hr.ToString("X8")); return SetupFailed; }
            madeProfile = true; CheckCancellation(r.Work);
            var identity = new SecurityIdentifier(sid);
            workRule = Access(identity, FileSystemRights.Modify | FileSystemRights.ReadAndExecute | FileSystemRights.DeleteSubdirectoriesAndFiles, AccessControlType.Allow);
            CheckCancellation(mounted.Work); ChangeAcl(mounted.Work, workRule, true); workAcl = true;

            job = CreateJobObject(IntPtr.Zero, null); if (job == IntPtr.Zero) throw Win("Cannot create job");
            var limits = new JOBOBJECT_EXTENDED_LIMIT_INFORMATION();
            limits.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_JOB_TIME | JOB_OBJECT_LIMIT_ACTIVE_PROCESS |
                JOB_OBJECT_LIMIT_PROCESS_MEMORY | JOB_OBJECT_LIMIT_JOB_MEMORY | JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
            limits.BasicLimitInformation.PerJobUserTimeLimit = (long)r.TimeoutMs * 10000L;
            limits.BasicLimitInformation.ActiveProcessLimit = 1;
            limits.ProcessMemoryLimit = new UIntPtr((ulong)r.MemoryMb * 1024UL * 1024UL);
            limits.JobMemoryLimit = limits.ProcessMemoryLimit;
            if (!SetInformationJobObject(job, 9, ref limits, (uint)Marshal.SizeOf(typeof(JOBOBJECT_EXTENDED_LIMIT_INFORMATION)))) throw Win("Cannot set job limits");

            stdout = DuplicateStd(-11); stderr = DuplicateStd(-12);
            SECURITY_ATTRIBUTES sa = new SECURITY_ATTRIBUTES(); sa.nLength = Marshal.SizeOf(typeof(SECURITY_ATTRIBUTES)); sa.bInheritHandle = 1;
            stdin = CreateFile("NUL", GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, ref sa, OPEN_EXISTING, 0, IntPtr.Zero);
            if (stdin == INVALID_HANDLE_VALUE) { stdin = IntPtr.Zero; throw Win("Cannot open NUL input"); }
            IntPtr size = IntPtr.Zero; InitializeProcThreadAttributeList(IntPtr.Zero, 2, 0, ref size);
            if (size == IntPtr.Zero) throw Win("Cannot size process attributes");
            attr = Marshal.AllocHGlobal(size);
            if (!InitializeProcThreadAttributeList(attr, 2, 0, ref size)) throw Win("Cannot initialize process attributes");
            attrInitialized = true;
            var caps = new SECURITY_CAPABILITIES(); caps.AppContainerSid = sid; caps.Capabilities = capabilityEntry;
            caps.CapabilityCount = capabilityEntry != IntPtr.Zero ? 1U : 0U;
            capsPtr = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(SECURITY_CAPABILITIES))); Marshal.StructureToPtr(caps, capsPtr, false);
            if (!UpdateProcThreadAttribute(attr, 0, PROC_THREAD_ATTRIBUTE_SECURITY_CAPABILITIES, capsPtr, new IntPtr(Marshal.SizeOf(typeof(SECURITY_CAPABILITIES))), IntPtr.Zero, IntPtr.Zero)) throw Win("Cannot set AppContainer attributes");
            handleList = Marshal.AllocHGlobal(IntPtr.Size * 3); Marshal.WriteIntPtr(handleList, 0, stdin); Marshal.WriteIntPtr(handleList, IntPtr.Size, stdout); Marshal.WriteIntPtr(handleList, IntPtr.Size * 2, stderr);
            if (!UpdateProcThreadAttribute(attr, 0, PROC_THREAD_ATTRIBUTE_HANDLE_LIST, handleList, new IntPtr(IntPtr.Size * 3), IntPtr.Zero, IntPtr.Zero)) throw Win("Cannot restrict inherited handles");
            environment = EnvironmentBlock(mounted);
            var si = new STARTUPINFOEX(); si.StartupInfo.cb = Marshal.SizeOf(typeof(STARTUPINFOEX)); si.StartupInfo.dwFlags = STARTF_USESTDHANDLES;
            si.StartupInfo.hStdInput = stdin; si.StartupInfo.hStdOutput = stdout; si.StartupInfo.hStdError = stderr; si.lpAttributeList = attr;
            setupMs = metrics.ElapsedMilliseconds;
            var elapsed = Stopwatch.StartNew();
            if (mounted.Query != null)
            {
                const string output = "./neuprose-output.pdf";
                string arguments = mounted.Query == "view"
                    ? "view -i " + Quote(mounted.QueryValue) + " -o " + Quote(output)
                    : "edit -o " + Quote(mounted.QueryValue + ":" + output);
                return RunPhase(mounted, Path.Combine(mounted.Work, "neuprose-synctex.exe"), arguments, environment,
                    ref si, job, parent, sid, capabilitySid, elapsed);
            }
            Console.Error.WriteLine("NEUPROSE_SYNCTEX " + workDrive.Device + " " + GetACP());
            string entry = "./" + mounted.Entry.Replace('\\', '/');
            string engineArguments = "-no-pdf -no-shell-escape -no-parse-first-line -no-mktex=tex -no-mktex=tfm -fmt=xelatex -jobname=neuprose-output -interaction=nonstopmode -halt-on-error -file-line-error -synctex=1 -recorder -output-directory=. " + Quote(entry);
            const int maxEnginePasses = 3;
            string xdv = Path.Combine(mounted.Work, "neuprose-output.xdv");
            string synctex = Path.Combine(mounted.Work, "neuprose-output.synctex.gz");
            int result;
            for (int pass = 1; ; pass++)
            {
                result = RunPhase(mounted, mounted.Engine, engineArguments, environment, ref si, job, parent, sid, capabilitySid, elapsed);
                if (result != 0 || pass == maxEnginePasses || !NeedsCrossReferencePass(mounted.Work)) break;
                File.Delete(xdv);
                File.Delete(synctex);
                Console.Error.WriteLine("NEUPROSE_LATEX_RERUN");
            }
            engineMs = elapsed.ElapsedMilliseconds;
            if (result != 0) return result;
            if (!File.Exists(xdv) || (File.GetAttributes(xdv) & FileAttributes.ReparsePoint) != 0)
            { Error("The XeLaTeX phase did not create a regular XDV output."); return SetupFailed; }
            result = RunPhase(mounted, mounted.Converter, "-D \"\" -o neuprose-output.pdf neuprose-output.xdv", environment, ref si, job, parent, sid, capabilitySid, elapsed);
            converterMs = elapsed.ElapsedMilliseconds - engineMs;
            if (result != 0) return result;
            string pdf = Path.Combine(mounted.Work, "neuprose-output.pdf");
            if (!File.Exists(pdf) || (File.GetAttributes(pdf) & FileAttributes.ReparsePoint) != 0)
            { Error("The converter did not create a regular PDF output."); return SetupFailed; }
            return 0;
        }
        catch (CancelledException) { Error("Build cancelled."); return Cancelled; }
        catch (Exception e) { Error("Isolation setup or execution failed: " + e.Message); return SetupFailed; }
        finally
        {
            long cleanupStarted = metrics.ElapsedMilliseconds;
            if (job != IntPtr.Zero) { TerminateJobObject(job, SetupFailed); CloseHandle(job); }
            if (stdin != IntPtr.Zero) CloseHandle(stdin); if (stdout != IntPtr.Zero) CloseHandle(stdout); if (stderr != IntPtr.Zero) CloseHandle(stderr);
            if (attrInitialized) DeleteProcThreadAttributeList(attr); if (attr != IntPtr.Zero) Marshal.FreeHGlobal(attr);
            if (capsPtr != IntPtr.Zero) Marshal.FreeHGlobal(capsPtr); if (handleList != IntPtr.Zero) Marshal.FreeHGlobal(handleList);
            if (capabilityEntry != IntPtr.Zero) Marshal.FreeHGlobal(capabilityEntry); if (capabilitySid != IntPtr.Zero) Marshal.FreeHGlobal(capabilitySid);
            if (environment != IntPtr.Zero) Marshal.FreeHGlobal(environment);
            try { if (workAcl) ChangeAcl(mounted.Work, workRule, false); } catch (Exception e) { cleanupFailed = true; Error("Build ACL cleanup failed: " + e.Message); }
            try { if (toolDrive != null) toolDrive.Dispose(); } catch (Exception e) { cleanupFailed = true; Error("Toolchain drive cleanup failed: " + e.Message); }
            try { if (workDrive != null) workDrive.Dispose(); } catch (Exception e) { cleanupFailed = true; Error("Build drive cleanup failed: " + e.Message); }
            if (sid != IntPtr.Zero) FreeSid(sid);
            if (madeProfile) { int hr = DeleteAppContainerProfile(profile); if (hr != 0) { cleanupFailed = true; Error("AppContainer cleanup failed: HRESULT 0x" + hr.ToString("X8")); } }
            if (rootLock != null) { rootLock.ReleaseMutex(); rootLock.Dispose(); }
            if (parent != IntPtr.Zero) CloseHandle(parent);
            if (measure && r.Query == null)
                Console.Error.WriteLine("NEUPROSE_LATEX_TIMING setup_ms={0} engine_ms={1} converter_ms={2} cleanup_ms={3}",
                    setupMs < 0 ? cleanupStarted : setupMs, engineMs, converterMs, metrics.ElapsedMilliseconds - cleanupStarted);
            if (cleanupFailed) throw new InvalidOperationException("Sandbox cleanup did not finish; build output is not publishable.");
        }
    }
}
