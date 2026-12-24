using System;
using System.ComponentModel;
using System.IO;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using Microsoft.Win32.SafeHandles;

namespace RdpWrapKit.Coordinator
{
    internal static class Platform
    {
        [DllImport("kernel32.dll", EntryPoint = "GetTickCount64")]
        internal static extern long Now();
        [DllImport("kernel32.dll")]
        static extern ushort GetActiveProcessorGroupCount();
        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool GetSystemTimes(out ulong idle, out ulong kernel, out ulong user);
        [StructLayout(LayoutKind.Sequential)]
        class MemoryStatus
        {
            public uint Length = (uint)Marshal.SizeOf(typeof(MemoryStatus));
            public uint Load;
            public ulong Total, Available, TotalPage, AvailablePage, TotalVirtual, AvailableVirtual, Extended;
        }
        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool GlobalMemoryStatusEx([In, Out] MemoryStatus memory);

        internal sealed class Sampler
        {
            long previousTime = -1;
            ulong previousIdle, previousKernel, previousUser;

            internal void Sample(Admission admission)
            {
                var memory = new MemoryStatus();
                bool memoryOk = GlobalMemoryStatusEx(memory);
                ulong idle, kernel, user;
                bool cpuOk = GetSystemTimes(out idle, out kernel, out user);
                long now = Now();
                string failure = null;
                double busy = double.NaN;
                if (GetActiveProcessorGroupCount() != 1) failure = "Unsupported CPU processor-group coverage";
                else if (!memoryOk || !cpuOk) failure = "Telemetry unavailable";
                else if (previousTime < 0 || now - previousTime > Admission.Stale) failure = "Collecting CPU baseline";
                else busy = Cpu.Busy(previousIdle, previousKernel, previousUser, idle, kernel, user);
                previousTime = cpuOk ? now : -1;
                previousIdle = idle; previousKernel = kernel; previousUser = user;
                admission.Record(busy, (long)memory.Available, (long)memory.Total, failure);
            }
        }
    }

    internal static class Endpoint
    {
        internal const string ServiceName = "RDPWrapKitLaunchCoordinator";
        internal const string PipeName = "RDPWrapKit.LaunchCoordinator.v1";
        internal const int Instances = 40;
        internal const PipeAccessRights ClientRights = PipeAccessRights.ReadData | PipeAccessRights.WriteData |
            PipeAccessRights.ReadAttributes | PipeAccessRights.ReadPermissions | PipeAccessRights.Synchronize;
        static readonly SecurityIdentifier LocalService = new SecurityIdentifier(WellKnownSidType.LocalServiceSid, null);

        [StructLayout(LayoutKind.Sequential)]
        struct SecurityAttributes { internal int Size; internal IntPtr Descriptor; internal int Inherit; }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern SafePipeHandle CreateNamedPipe(string name, uint openMode, uint pipeMode, uint maxInstances,
            uint outBytes, uint inBytes, uint defaultTimeout, ref SecurityAttributes attributes);

        internal static NamedPipeServerStream Listen(bool first)
        {
            var acl = new PipeSecurity();
            acl.SetOwner(LocalService);
            acl.SetAccessRuleProtection(true, false);
            acl.AddAccessRule(new PipeAccessRule(LocalService, PipeAccessRights.FullControl, AccessControlType.Allow));
            acl.AddAccessRule(new PipeAccessRule(new SecurityIdentifier(WellKnownSidType.InteractiveSid, null),
                ClientRights, AccessControlType.Allow));
            var pinned = GCHandle.Alloc(acl.GetSecurityDescriptorBinaryForm(), GCHandleType.Pinned);
            try
            {
                var attributes = new SecurityAttributes { Size = Marshal.SizeOf(typeof(SecurityAttributes)),
                    Descriptor = pinned.AddrOfPinnedObject() };
                const uint duplexOverlapped = 0x40000003, firstInstance = 0x00080000, rejectRemote = 8;
                SafePipeHandle handle = CreateNamedPipe(@"\\.\pipe\" + PipeName,
                    duplexOverlapped | (first ? firstInstance : 0), rejectRemote, Instances, 512, 512, 0, ref attributes);
                if (handle.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot create the coordinator pipe.");
                try { return new NamedPipeServerStream(PipeDirection.InOut, true, false, handle); }
                catch { handle.Dispose(); throw; }
            }
            finally { pinned.Free(); }
        }

        internal static NamedPipeClientStream Connect()
        {
            var pipe = new NamedPipeClientStream(".", PipeName, ClientRights, PipeOptions.Asynchronous,
                TokenImpersonationLevel.Identification, HandleInheritability.None);
            try { pipe.Connect(Wire.Timeout); Verify(pipe); return pipe; }
            catch { pipe.Dispose(); throw; }
        }

        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool CancelIoEx(SafePipeHandle pipe, IntPtr overlapped);

        internal static void Cancel(PipeStream pipe)
        {
            // Each connection handles a single operation at a time.
            if (!CancelIoEx(pipe.SafePipeHandle, IntPtr.Zero) && Marshal.GetLastWin32Error() != 1168)
                throw new Win32Exception();
        }

        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool DisconnectNamedPipe(SafePipeHandle pipe);

        internal static void Disconnect(NamedPipeServerStream pipe)
        {
            if (DisconnectNamedPipe(pipe.SafePipeHandle)) return;
            int error = Marshal.GetLastWin32Error();
            if (error != 233 && error != 536) throw new Win32Exception(error);
        }

        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool GetNamedPipeServerProcessId(SafePipeHandle pipe, out uint pid);

        sealed class ServiceHandle : SafeHandleZeroOrMinusOneIsInvalid
        {
            ServiceHandle() : base(true) { }
            protected override bool ReleaseHandle() { return CloseServiceHandle(handle); }
        }
        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        static extern ServiceHandle OpenSCManager(string machine, string database, uint access);
        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        static extern ServiceHandle OpenService(ServiceHandle scm, string name, uint access);
        [DllImport("advapi32.dll")]
        static extern bool CloseServiceHandle(IntPtr handle);
        [StructLayout(LayoutKind.Sequential)]
        struct ServiceStatus
        {
            internal uint Type, State, Accepted, Win32Exit, ServiceExit, Checkpoint, WaitHint, Pid, Flags;
        }
        [DllImport("advapi32.dll", SetLastError = true)]
        static extern bool QueryServiceStatusEx(ServiceHandle service, int level, out ServiceStatus status, int size, out int needed);

        internal static void Verify(NamedPipeClientStream pipe)
        {
            var owner = pipe.GetAccessControl().GetOwner(typeof(SecurityIdentifier));
            if (!LocalService.Equals(owner)) throw new UnauthorizedAccessException("Coordinator pipe owner mismatch.");
            uint pid;
            if (!GetNamedPipeServerProcessId(pipe.SafePipeHandle, out pid)) throw new Win32Exception();
            using (var scm = OpenSCManager(null, null, 1)) // SC_MANAGER_CONNECT
            {
                if (scm.IsInvalid) throw new Win32Exception();
                using (var service = OpenService(scm, ServiceName, 4)) // SERVICE_QUERY_STATUS
                {
                    if (service.IsInvalid) throw new Win32Exception();
                    ServiceStatus status;
                    int needed;
                    if (!QueryServiceStatusEx(service, 0, out status, Marshal.SizeOf(typeof(ServiceStatus)), out needed))
                        throw new Win32Exception();
                    if (status.Type != 0x10 || status.State != 4 || pid == 0 || status.Pid != pid)
                        throw new UnauthorizedAccessException("Coordinator pipe does not belong to the running service.");
                }
            }
        }

        [DllImport("kernel32.dll")]
        static extern IntPtr GetCurrentThread();
        [DllImport("advapi32.dll", SetLastError = true)]
        static extern bool OpenThreadToken(IntPtr thread, uint access, bool openAsSelf, out SafeFileHandle token);
        [DllImport("advapi32.dll", SetLastError = true)]
        static extern bool GetTokenInformation(SafeFileHandle token, int informationClass, out int value, int size, out int returned);
        [DllImport("advapi32.dll", SetLastError = true, EntryPoint = "GetTokenInformation")]
        static extern bool GetTokenUser(SafeFileHandle token, int informationClass, IntPtr value, int size, out int returned);

        internal static Ticket Identify(NamedPipeServerStream pipe)
        {
            string sid = null;
            int session = -1;
            pipe.RunAsClient(delegate {
                SafeFileHandle token;
                if (!OpenThreadToken(GetCurrentThread(), 8, true, out token)) throw new Win32Exception();
                using (token)
                {
                    int size;
                    // TOKEN_USER begins with a PSID. The SID is at most SECURITY_MAX_SID_SIZE (68) bytes.
                    const int capacity = 128;
                    IntPtr buffer = Marshal.AllocHGlobal(capacity);
                    try
                    {
                        if (!GetTokenUser(token, 1, buffer, capacity, out size) ||
                            !GetTokenInformation(token, 12, out session, sizeof(int), out size)) throw new Win32Exception();
                        sid = new SecurityIdentifier(Marshal.ReadIntPtr(buffer)).Value;
                    }
                    finally { Marshal.FreeHGlobal(buffer); }
                }
            });
            if (string.IsNullOrEmpty(sid) || sid == "S-1-5-7") throw new UnauthorizedAccessException("Anonymous client refused.");
            return new Ticket { Sid = sid, Session = session };
        }
    }
}
