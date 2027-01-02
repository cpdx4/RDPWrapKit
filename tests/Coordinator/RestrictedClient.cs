using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using Microsoft.Win32.SafeHandles;

// The runner keeps its interactive session and user SID. A restricted primary token disables
// the Administrators SID and drops privileges for this child and the targets it launches.
internal static class RestrictedClient
{
    [StructLayout(LayoutKind.Sequential)]
    struct Group { internal IntPtr Sid; internal uint Attributes; }
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct Startup
    {
        internal int Size;
        internal string Reserved, Desktop, Title;
        internal int X, Y, Width, Height, CharsX, CharsY, Fill, Flags;
        internal short Show, ReservedSize;
        internal IntPtr Reserved2, Input, Output, Error;
    }
    [StructLayout(LayoutKind.Sequential)]
    struct Child { internal IntPtr Process, Thread; internal uint Pid, Tid; }
    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool CreateRestrictedToken(IntPtr current, uint flags, uint count, ref Group disable,
        uint privilegeCount, IntPtr privileges, uint sidCount, IntPtr sids, out SafeFileHandle result);
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern bool CreateProcessAsUser(SafeFileHandle token, string executable, StringBuilder command,
        IntPtr procAttributes, IntPtr threadAttributes, bool inherit, uint flags, IntPtr environment, string cwd,
        ref Startup startup, out Child child);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern uint WaitForSingleObject(SafeFileHandle handle, uint timeout);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool GetExitCodeProcess(SafeFileHandle handle, out int code);

    internal static int Run(string executable, string receipt)
    {
        var sid = new SecurityIdentifier(WellKnownSidType.BuiltinAdministratorsSid, null);
        var bytes = new byte[sid.BinaryLength];
        sid.GetBinaryForm(bytes,0);
        var pin = GCHandle.Alloc(bytes, GCHandleType.Pinned);
        try
        {
            var admins = new Group { Sid = pin.AddrOfPinnedObject() };
            using (var current = WindowsIdentity.GetCurrent())
            {
                SafeFileHandle token;
                if (!CreateRestrictedToken(current.Token, 1, 1, ref admins, 0, IntPtr.Zero, 0, IntPtr.Zero, out token))
                    throw new Win32Exception();
                using (token)
                {
                    var start = new Startup { Size = Marshal.SizeOf(typeof(Startup)), Desktop = @"winsta0\default" };
                    Child child;
                    var command = new StringBuilder("\"" + executable + "\" filtered \"" + receipt + "\"");
                    if (!CreateProcessAsUser(token, executable, command, IntPtr.Zero, IntPtr.Zero, false, 0, IntPtr.Zero,
                        null, ref start, out child)) throw new Win32Exception();
                    using (var process = new SafeFileHandle(child.Process,true))
                    using (new SafeFileHandle(child.Thread,true))
                    {
                        int code;
                        if (WaitForSingleObject(process, 90000) != 0 || !GetExitCodeProcess(process, out code))
                            throw new Exception("Restricted client did not finish.");
                        return code;
                    }
                }
            }
        }
        finally { pin.Free(); }
    }
}
