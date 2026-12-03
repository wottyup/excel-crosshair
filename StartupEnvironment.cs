using System;
using System.Diagnostics;
using System.IO;
using System.Drawing;
using System.Runtime.InteropServices;

namespace ExcelCrosshair
{
    internal static class BuildInfo
    {
        internal const string Version = "0.4.1";
    }

    internal sealed class WorksheetStartupGate
    {
        private IntPtr _grid;
        private Size _size;
        private DateTime _stableSince;
        internal bool Observe(IntPtr grid, Rectangle bounds, bool responsive, DateTime now)
        {
            if (grid == IntPtr.Zero || bounds.Width <= 0 || bounds.Height <= 0 || !responsive)
            { _grid = IntPtr.Zero; return false; }
            if (grid != _grid || bounds.Size != _size)
            {
                _grid = grid; _size = bounds.Size; _stableSince = now;
                return false;
            }
            return (now - _stableSince).TotalMilliseconds >= 250;
        }
    }

    internal static class ProcessIntegrity
    {
        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);
        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern bool GetTokenInformation(IntPtr token, int kind, IntPtr data, int length, out int needed);
        [DllImport("advapi32.dll")]
        private static extern IntPtr GetSidSubAuthorityCount(IntPtr sid);
        [DllImport("advapi32.dll")]
        private static extern IntPtr GetSidSubAuthority(IntPtr sid, uint index);
        [DllImport("shell32.dll")]
        private static extern int SHGetKnownFolderPath(ref Guid folder, uint flags, IntPtr token, out IntPtr path);

        internal static int Read(IntPtr process)
        {
            IntPtr token;
            if (!OpenProcessToken(process, 8, out token)) return -1;
            try
            {
                int size;
                GetTokenInformation(token, 25, IntPtr.Zero, 0, out size);
                if (size <= 0) return -1;
                IntPtr data = Marshal.AllocHGlobal(size);
                try
                {
                    if (!GetTokenInformation(token, 25, data, size, out size)) return -1;
                    IntPtr sid = Marshal.ReadIntPtr(data);
                    byte count = Marshal.ReadByte(GetSidSubAuthorityCount(sid));
                    return count == 0 ? -1 : Marshal.ReadInt32(GetSidSubAuthority(sid, (uint)(count - 1)));
                }
                finally { Marshal.FreeHGlobal(data); }
            }
            finally { Native.CloseHandle(token); }
        }

        internal static int Current
        {
            get { using (Process process = Process.GetCurrentProcess()) return Read(process.Handle); }
        }

        internal static string ConnectionIssue(int level)
        {
            return level >= 0 && level < 0x2000
                ? "无法连接 Excel：程序处于低权限隔离。请将便携包解压到普通文件夹后重新打开。"
                : null;
        }

        internal static string LowLogFolder
        {
            get
            {
                Guid folder = new Guid("A520A1A4-1780-4FF6-BD18-167343C5AF16");
                IntPtr path;
                int hr = SHGetKnownFolderPath(ref folder, 0, IntPtr.Zero, out path);
                if (hr < 0) Marshal.ThrowExceptionForHR(hr);
                try { return Path.Combine(Marshal.PtrToStringUni(path), "ExcelCrosshair"); }
                finally { Marshal.FreeCoTaskMem(path); }
            }
        }
    }
}
