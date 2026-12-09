using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Runtime.InteropServices;
using ServiceBase = System.ServiceProcess.ServiceBase;
using System.Text;
using System.Threading;
using Microsoft.Win32.SafeHandles;

namespace RdpWrapKit.Coordinator
{
    internal static class Target
    {
        internal static string Arguments(string[] args)
        {
            var result = new StringBuilder();
            foreach (var arg in args)
            {
                if (result.Length != 0) result.Append(' ');
                result.Append('"');
                int slashes = 0;
                foreach (char c in arg)
                {
                    if (c == '\\') { slashes++; continue; }
                    if (c == '"') result.Append('\\', slashes + 1);
                    result.Append('\\', slashes).Append(c);
                    slashes = 0;
                }
                result.Append('\\', slashes * 2).Append('"');
            }
            return result.ToString();
        }

        static bool DrivePath(string path)
        {
            return path.Length >= 3 && ((path[0] >= 'A' && path[0] <= 'Z') || (path[0] >= 'a' && path[0] <= 'z')) &&
                path[1] == ':' && (path[2] == '\\' || path[2] == '/') && path.IndexOf(':', 2) < 0;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern SafeFileHandle CreateFile(string path, uint access, uint share, IntPtr security,
            uint disposition, uint flags, IntPtr template);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern uint GetFinalPathNameByHandle(SafeFileHandle file, StringBuilder path, uint capacity, uint flags);

        internal static ProcessStartInfo Validate(string path, string[] args)
        {
            if (!DrivePath(path)) throw new ArgumentException("Supply an absolute local drive path.");
            string ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext != ".exe" && ext != ".bat" && ext != ".cmd" && ext != ".lnk" && ext != ".ahk")
                throw new ArgumentException("Select an .exe, .bat, .cmd, .lnk or .ahk file.");
            if (ext != ".exe" && args.Length != 0)
                throw new ArgumentException("Extra arguments require an .exe. Use a preconfigured shortcut for shell targets.");
            path = Path.GetFullPath(path);
            VerifyLocalFile(path);
            return new ProcessStartInfo(path, Arguments(args)) { UseShellExecute = true,
                WorkingDirectory = ext == ".lnk" ? "" : Path.GetDirectoryName(path) };
        }

        internal static void VerifyLocalFile(string path)
        {
            if (!File.Exists(path)) throw new FileNotFoundException("Target file is missing or inaccessible: " + path, path);
            using (var file = CreateFile(path, 0, 7, IntPtr.Zero, 3, 0, IntPtr.Zero))
            {
                if (file.IsInvalid) throw new Win32Exception();
                var resolved = new StringBuilder(32768);
                uint length = GetFinalPathNameByHandle(file, resolved, (uint)resolved.Capacity, 0);
                if (length == 0 && Marshal.GetLastWin32Error() == 3)
                {
                    // Folder-mounted local volumes may lack a DOS drive letter. Network shares have no volume GUID path.
                    length = GetFinalPathNameByHandle(file, resolved, (uint)resolved.Capacity, 1);
                    string guidPath = resolved.ToString();
                    if (length == 0 || length >= resolved.Capacity || !guidPath.StartsWith(@"\\?\Volume{",
                        StringComparison.OrdinalIgnoreCase)) throw new IOException("Cannot verify the local target volume.");
                    return;
                }
                if (length == 0 || length >= resolved.Capacity || !resolved.ToString().StartsWith(@"\\?\", StringComparison.Ordinal))
                    throw new IOException("Cannot resolve target file location.");
                string final = resolved.ToString().Substring(4);
                if (!DrivePath(final) || new DriveInfo(final.Substring(0, 3)).DriveType == DriveType.Network)
                    throw new IOException("Select a file on a local drive.");
            }
        }
    }

    internal static class Program
    {
        const string Help = "Coordinator.exe status\nCoordinator.exe launch [--show-errors] -- <absolute-local-file> [exe arguments...]\n" +
            "Use --show-errors in desktop shortcuts to keep launch errors visible until dismissed.\n" +
            "A coordinated launch waits up to 30 minutes. Press Ctrl+C to cancel. Shell acceptance does not confirm macro initialization or completion.";
        static readonly ManualResetEvent cancelled = new ManualResetEvent(false);

        [DllImport("user32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        static extern int MessageBoxW(IntPtr owner, string text, string caption, uint type);

        static void ReportError(string text, bool showErrors)
        {
            Console.Error.WriteLine(text);
            if (showErrors) MessageBoxW(IntPtr.Zero, text, "RDPWrapKit launch coordinator", 0x10); // MB_OK | MB_ICONERROR
        }

        [STAThread]
        public static int Main(string[] args)
        {
            bool showErrors = args.Length >= 2 && args[0] == "launch" && args[1] == "--show-errors";
            try
            {
                if (args.Length == 1 && (args[0] == "--help" || args[0] == "/?")) { Console.WriteLine(Help); return 0; }
                if (args.Length == 1 && args[0] == "service")
                {
                    using (var service = new CoordinatorService()) ServiceBase.Run(service);
                    return 0;
                }
                if (args.Length == 1 && args[0] == "status")
                {
                    using (var pipe = Connect())
                    {
                        Snapshot s = Exchange(pipe, Protocol.Status);
                        string cpu = double.IsNaN(s.Cpu) ? "unavailable" : s.Cpu.ToString("F1", CultureInfo.InvariantCulture) + "%";
                        Console.WriteLine("Service running. CPU {0}, available RAM {1}/{2} MiB, sample age {3} ms, queue depth {4}. {5}",
                            cpu, s.Available / 1048576, s.Total / 1048576, s.Age, s.Depth, s.Reason);
                    }
                    return 0;
                }
                int separator = showErrors ? 2 : 1;
                if (args.Length < separator + 2 || args[0] != "launch" || args[separator] != "--")
                {
                    ReportError(Help, showErrors);
                    return 2;
                }
                var target = Target.Validate(args[separator + 1], args.Skip(separator + 2).ToArray());
                Console.CancelKeyPress += delegate(object sender, ConsoleCancelEventArgs e) { e.Cancel = true; cancelled.Set(); };
                Launch(target);
                return 0;
            }
            catch (Exception e)
            {
                string message = e.Message;
                if (args.Length > 0 && args[0] == "launch")
                    message += Environment.NewLine + "Launch ended. Shell acceptance does not confirm macro startup. Check the target before trying again.";
                ReportError(message, showErrors);
                return 1;
            }
        }

        static NamedPipeClientStream Connect()
        {
            try { return Endpoint.Connect(); }
            catch (Exception e)
            {
                // The service cannot write beside its binary. Give a local configuration diagnostic even when SCM startup failed.
                CoordinatorService.Configuration();
                throw new IOException("Coordinator unavailable. Check that " + Endpoint.ServiceName + " is running. " + e.Message, e);
            }
        }

        static Snapshot Exchange(NamedPipeClientStream pipe, byte operation)
        {
            Wire.Write(pipe, Protocol.Request(operation));
            var reply = Protocol.Decode(Wire.Read(pipe, Protocol.ReplySize));
            if (operation == Protocol.Status || reply.Expiry != 0) Wire.Write(pipe, Protocol.Request(Protocol.Received));
            return reply;
        }

        static void Launch(ProcessStartInfo target)
        {
            long deadline = Platform.Now() + Admission.MaxWait;
            using (var pipe = Connect())
            {
                Snapshot response = Exchange(pipe, Protocol.Launch);
                string last = null;
                while (response.Expiry == 0)
                {
                    if (response.Position < 1) throw new InvalidDataException("Unexpected launch reply.");
                    string state = "Queue position " + response.Position + ". " + response.Reason;
                    if (state != last) Console.WriteLine(state);
                    last = state;
                    if (cancelled.WaitOne(1000)) throw new OperationCanceledException("Launch cancelled.");
                    if (Platform.Now() >= deadline) throw new TimeoutException("Launch wait expired.");
                    response = Exchange(pipe, Protocol.Poll);
                }
                // Batch scripts and associations can observe the caller-selected alias and its extension.
                Target.VerifyLocalFile(target.FileName);
                if (cancelled.WaitOne(0)) throw new OperationCanceledException("Launch cancelled.");
                long now = Platform.Now();
                if (now >= deadline || !Protocol.ValidGrant(response.Expiry, now)) throw new TimeoutException("Launch permit expired.");
                // The sole dispatch point. Windows honors the target's own manifest, association or shortcut settings.
                try { using (Process.Start(target)) { } }
                catch (Exception e) { throw new IOException("Shell dispatch failed or was cancelled. " + e.Message, e); }
                Console.WriteLine("Shell accepted the request. Macro initialization and completion are unverified.");
            }
        }
    }
}
