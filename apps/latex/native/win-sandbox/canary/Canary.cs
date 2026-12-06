// Harmless local isolation checks. All paths refer to fixture-owned files.
using System;
using System.Diagnostics;
using System.IO;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Threading;

internal static class Canary
{
    [DllImport("kernel32.dll")] static extern IntPtr GetCurrentProcess();
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
    [DllImport("advapi32.dll", SetLastError = true)] static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);
    [DllImport("advapi32.dll", SetLastError = true)] static extern bool GetTokenInformation(IntPtr token, int info, IntPtr data, int bytes, out int needed);
    static string ContainerSid()
    {
        IntPtr token; int needed;
        if (!OpenProcessToken(GetCurrentProcess(), 8, out token)) throw new InvalidOperationException("No process token.");
        try
        {
            GetTokenInformation(token, 31, IntPtr.Zero, 0, out needed);
            IntPtr data = Marshal.AllocHGlobal(needed);
            try { if (!GetTokenInformation(token, 31, data, needed, out needed)) throw new InvalidOperationException("No AppContainer SID.");
                return new SecurityIdentifier(Marshal.ReadIntPtr(data)).Value; }
            finally { Marshal.FreeHGlobal(data); }
        }
        finally { CloseHandle(token); }
    }
    static bool Denied(Action action)
    {
        try { action(); return false; }
        catch (UnauthorizedAccessException) { return true; }
        catch (System.Security.SecurityException) { return true; }
        catch (IOException) { return true; }
        catch (SocketException) { return true; }
        catch (System.ComponentModel.Win32Exception) { return true; }
    }

    static int Main(string[] args)
    {
        if (String.Equals(Path.GetFileName(Process.GetCurrentProcess().MainModule.FileName), "xdvipdfmx.exe", StringComparison.OrdinalIgnoreCase))
        {
            if (args.Length != 5 || args[0] != "-D" || args[1] != "" || args[2] != "-o" || args[3] != "neuprose-output.pdf" || args[4] != "neuprose-output.xdv") return 5;
            if (File.ReadAllText("neuprose-output.xdv") != "canary xdv") return 4;
            File.WriteAllText("neuprose-output.pdf", "canary pdf");
            return 0;
        }
        // The helper fixes TeX arguments and places the entry last.
        string[] lines = File.ReadAllLines(args[args.Length - 1]);
        if (lines[0] == "wait")
        {
            File.WriteAllText("canary-pid.txt", Process.GetCurrentProcess().Id.ToString());
            Console.WriteLine("CANARY_READY"); Console.Out.Flush(); Thread.Sleep(120000); return 3;
        }
        bool localRead = File.ReadAllText("inside.txt") == "inside";
        File.WriteAllText("written.txt", "written");
        bool outsideDenied = Denied(delegate { File.ReadAllText(lines[0]); });
        bool otherBuildDenied = Denied(delegate { File.ReadAllText(lines[3]); });
        bool otherBuildListDenied = Denied(delegate { Directory.GetDirectories(Path.GetDirectoryName(Path.GetDirectoryName(lines[3]))); });
        string toolchainMutation = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", "..", "mutation.txt"));
        string toolchainExisting = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", "..", "readonly.txt"));
        bool toolchainWriteDenied = Denied(delegate { File.WriteAllText(toolchainMutation, "bad"); }) &&
            Denied(delegate { File.AppendAllText(toolchainExisting, "bad"); }) && Denied(delegate { File.Delete(toolchainExisting); });
        bool networkDenied;
        using (var client = new TcpClient())
        {
            try
            {
                IAsyncResult connect = client.BeginConnect("127.0.0.1", Int32.Parse(lines[2]), null, null);
                networkDenied = !connect.AsyncWaitHandle.WaitOne(1000);
                if (!networkDenied) client.EndConnect(connect);
            }
            catch (SocketException) { networkDenied = true; }
            catch (System.Security.SecurityException) { networkDenied = true; }
        }
        bool childDenied = Denied(delegate { Process.Start(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "cmd.exe"), "/c exit 0"); });
        bool environmentClean = Environment.GetEnvironmentVariable("NEUPROSE_CANARY_SECRET") == null;
        bool systemFontsReadable = !Denied(delegate { using (var f = File.OpenRead(Path.Combine(Environment.GetEnvironmentVariable("SystemRoot"), "Fonts", "simsun.ttc"))) { f.ReadByte(); } });
        File.WriteAllText("container-sid.txt", ContainerSid());
        Console.WriteLine("local=" + localRead + " outsideDenied=" + outsideDenied + " toolchainWriteDenied=" + toolchainWriteDenied +
            " otherBuildDenied=" + otherBuildDenied + " otherBuildListDenied=" + otherBuildListDenied + " networkDenied=" + networkDenied + " childDenied=" + childDenied + " environmentClean=" + environmentClean + " systemFontsReadable=" + systemFontsReadable);
        bool success = localRead && outsideDenied && otherBuildDenied && otherBuildListDenied && toolchainWriteDenied && networkDenied && childDenied && environmentClean;
        if (success) File.WriteAllText("neuprose-output.xdv", "canary xdv");
        return success ? 0 : 2;
    }
}
