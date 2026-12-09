using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Threading;
using RdpWrapKit.Coordinator;

internal static class NativeTests
{
    static bool Administrator()
    {
        using (var identity = WindowsIdentity.GetCurrent())
            return new WindowsPrincipal(identity).IsInRole(WindowsBuiltInRole.Administrator);
    }
    static void Check(bool ok, string name)
    {
        if (!ok) throw new Exception(name);
        Console.WriteLine("PASS " + name);
    }

    public static int Main(string[] args)
    {
        if (args[0] == "record")
        {
            File.WriteAllLines(args[1] + ".partial", new[] { WindowsIdentity.GetCurrent().User.Value,
                Process.GetCurrentProcess().SessionId.ToString(), Environment.CurrentDirectory }.Concat(args.Skip(2)).Concat(new[] {Administrator().ToString()}));
            File.Move(args[1] + ".partial", args[1]);
            return 0;
        }
        if (args[0] == "restricted") return RestrictedClient.Run(typeof(NativeTests).Assembly.Location,args[1]);
        if (args[0] == "alias")
        {
            Check(String.Equals(Target.Validate(args[1],new string[0]).FileName,Path.GetFullPath(args[1]),StringComparison.OrdinalIgnoreCase),
                "validated local shell alias preserves its selected handler");
            return 0;
        }
        if (args[0] == "queued-file")
        {
            string program = typeof(NativeTests).Assembly.Location;
            string cli = Path.Combine(Path.GetDirectoryName(program), "Coordinator.exe");
            File.Copy(program,args[1]);
            using (var process = Process.Start(new ProcessStartInfo(cli, "launch -- \"" + args[1] + "\"") {
                UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true }))
            {
                var first = process.StandardOutput.ReadLineAsync();
                Check(first.Wait(10000) && first.Result.StartsWith("Queue position "),"target accepted before file moves");
                File.Move(args[1],args[1] + ".moved");
                Check(process.WaitForExit(30000) && process.ExitCode != 0 &&
                    process.StandardError.ReadToEnd().Contains("Target file is missing"), "local file rechecked after queue wait");
            }
            return 0;
        }
        if (args[0] == "dispatch" || args[0] == "filtered")
        {
            string program = typeof(NativeTests).Assembly.Location;
            string cli = Path.Combine(Path.GetDirectoryName(program), "Coordinator.exe");
            if (args[0] == "filtered")
            {
                Check(!Administrator(),"filtered client lacks effective administrator membership");
                File.WriteAllText(args[1] + ".preflight",WindowsIdentity.GetCurrent().User.Value);
                using (var status = Process.Start(new ProcessStartInfo(cli,"status") {UseShellExecute = false}))
                    Check(status.WaitForExit(10000) && status.ExitCode == 0,"filtered CLI can query service status");
                // A windowed target exercises ordinary shell dispatch without allocating a new test console.
                program = Path.Combine(Path.GetDirectoryName(program),"WindowedRecorder.exe");
                var control = new ProcessStartInfo(program,"record \"" + args[1] + ".windowed\"") {
                    UseShellExecute = true, WorkingDirectory = Path.GetDirectoryName(program) };
                using (var p = Process.Start(control))
                {
                    if (!p.WaitForExit(10000)) throw new Exception("Direct windowed shell control did not finish.");
                    Console.WriteLine("Direct windowed shell control: " + p.ExitCode.ToString("X8"));
                    Check(p.ExitCode == 0 && File.Exists(args[1] + ".windowed"),"direct filtered shell can dispatch windowed recorder");
                }
            }
            string parameters = "launch -- \"" + program + "\" record \"" + args[1] +
                "\" \"\" \"a b\" \"a\\\"b\" \"ends\\\\\" \"\\\\\\\"\"";
            using (var p = Process.Start(new ProcessStartInfo(cli, parameters) { UseShellExecute = false }))
            {
                if (!p.WaitForExit(60000) || p.ExitCode != 0) return 1;
            }
            for (int i = 0; i < 50 && !File.Exists(args[1]); i++) Thread.Sleep(100);
            var expected = new[] { WindowsIdentity.GetCurrent().User.Value,
                Process.GetCurrentProcess().SessionId.ToString(), Path.GetDirectoryName(program),
                "", "a b", "a\"b", "ends\\", "\\\"", Administrator().ToString() };
            Check(File.ReadAllLines(args[1]).SequenceEqual(expected), "real target preserves SID, session, directory and argv");
            return 0;
        }
        // Also callable under LocalService in session zero when CI has no interactive logon.
        if (args.Length > 1) Console.SetOut(new StreamWriter(args[1]) { AutoFlush = true });
        try
        {
            using (var pipe = Endpoint.Connect())
            {
                var acl = pipe.GetAccessControl();
                var owner = (SecurityIdentifier)acl.GetOwner(typeof(SecurityIdentifier));
                Check(owner.Value == "S-1-5-19", "real pipe LocalService owner");
                var rules = acl.GetAccessRules(true,true,typeof(SecurityIdentifier)).Cast<PipeAccessRule>().ToArray();
                Check(rules.Length == 2 && rules.Any(r => r.IdentityReference.Value == "S-1-5-4" &&
                    r.AccessControlType == AccessControlType.Allow && r.PipeAccessRights == Endpoint.ClientRights),
                    "interactive ACL grants exact restricted rights");
                Wire.Write(pipe, Protocol.Request(Protocol.Status));
                var s = Protocol.Decode(Wire.Read(pipe,Protocol.ReplySize));
                Check(s.Depth == 0 && s.Age >= 0 && s.Total > 0, "authenticated SCM PID and live memory status");
            }
            using (var fake = new NamedPipeServerStream("CoordinatorTest" + Process.GetCurrentProcess().Id,
                        PipeDirection.InOut,1,PipeTransmissionMode.Byte,PipeOptions.Asynchronous))
            using (var client = new NamedPipeClientStream(".", "CoordinatorTest" + Process.GetCurrentProcess().Id,PipeDirection.InOut))
            {
                var pending = fake.BeginWaitForConnection(null,null); client.Connect(2000); fake.EndWaitForConnection(pending);
                bool rejected = false;
                try { Endpoint.Verify(client); } catch (UnauthorizedAccessException) { rejected = true; }
                Check(rejected, "unrelated server rejected");
            }
            using (var malformed = Endpoint.Connect())
            {
                Wire.Write(malformed,new byte[] { 82,75,0,0 });
                Check(Closed(malformed), "invalid protocol handshake disconnected");
            }
            using (var stalled = Endpoint.Connect())
            {
                Wire.Write(stalled,new byte[] { 82 });
                Thread.Sleep(5500);
                Check(Closed(stalled), "partial handshake deadline closes connection");
            }
            var held = new List<NamedPipeClientStream>();
            try
            {
                for (int i = 0; i < Admission.Capacity; i++) held.Add(Endpoint.Connect());
                Check(Depth() == 0, "status reachable with 32 occupied connections");
            }
            finally { foreach (var connection in held) connection.Dispose(); }
            // Keep completed, acknowledged client handles until the pool has served a full cycle.
            held.Clear();
            try
            {
                for (int i = 0; i <= Endpoint.Instances; i++)
                {
                    var complete = Endpoint.Connect();
                    held.Add(complete);
                    Wire.Write(complete, Protocol.Request(Protocol.Status));
                    Protocol.Decode(Wire.Read(complete, Protocol.ReplySize));
                    Wire.Write(complete, Protocol.Request(Protocol.Received));
                }
                Check(Depth() == 0, "fixed server pool reuses acknowledged connections before client handle disposal");
            }
            finally { foreach (var complete in held) complete.Dispose(); }
            for (int i = 0; i < 50; i++)
                using (var early = new NamedPipeClientStream(".", Endpoint.PipeName, Endpoint.ClientRights,
                    PipeOptions.Asynchronous, TokenImpersonationLevel.Identification, HandleInheritability.None))
                    early.Connect(2000);
            Check(Depth() == 0, "service accepts clients after early disconnects");
            string testPipe = "CoordinatorWriteTest" + Process.GetCurrentProcess().Id;
            using (var server = new NamedPipeServerStream(testPipe, PipeDirection.InOut, 1,
                PipeTransmissionMode.Byte, PipeOptions.Asynchronous, 512, 512))
            using (var silent = new NamedPipeClientStream(".",testPipe,PipeDirection.InOut))
            {
                var pending = server.BeginWaitForConnection(null,null); silent.Connect(2000); server.EndWaitForConnection(pending);
                bool timedOut = false;
                try { Wire.Write(server, new byte[65536]); } catch (TimeoutException) { timedOut = true; }
                Check(timedOut, "nonreading client cannot hold a write indefinitely");
            }
            if (Process.GetCurrentProcess().SessionId == 0)
            {
                using (var zero = Endpoint.Connect())
                {
                    Wire.Write(zero,Protocol.Request(Protocol.Launch));
                    bool denied = false;
                    try { Protocol.Decode(Wire.Read(zero, Protocol.ReplySize)); } catch (InvalidOperationException) { denied = true; }
                    Check(denied,"session zero cannot enqueue");
                }
            }
            else
            {
                using (var pending = Endpoint.Connect())
                {
                    Wire.Write(pending,Protocol.Request(Protocol.Launch));
                    var queued = Protocol.Decode(Wire.Read(pending, Protocol.ReplySize));
                    Check(queued.Position == 1,"real interactive client enqueued");
                    using (var duplicate = Endpoint.Connect())
                    {
                        Wire.Write(duplicate,Protocol.Request(Protocol.Launch));
                        bool denied = false;
                        try { Protocol.Decode(Wire.Read(duplicate, Protocol.ReplySize)); } catch (InvalidOperationException) { denied = true; }
                        Check(denied, "kernel identity binds duplicate requests across connections");
                    }
                }
                for (int i = 0; i < 50 && Depth() != 0; i++) Thread.Sleep(100);
                Check(Depth() == 0, "disconnect removes queued request");
            }
            Console.WriteLine("Native checks complete");
            return 0;
        }
        catch (Exception e) { Console.WriteLine(e); return 1; }
    }

    static bool Closed(NamedPipeClientStream pipe)
    {
        try { return pipe.ReadByte() == -1; }
        catch (IOException) { return true; }
    }

    static int Depth()
    {
        using (var pipe = Endpoint.Connect())
        {
            Wire.Write(pipe, Protocol.Request(Protocol.Status));
            return Protocol.Decode(Wire.Read(pipe, Protocol.ReplySize)).Depth;
        }
    }
}
