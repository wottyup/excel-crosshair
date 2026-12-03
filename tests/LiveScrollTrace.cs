using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelCrosshair
{
    // Passive, bounded capture of a user's actual scrolling. No selection,
    // workbook content, scroll position, focus or window state is changed.
    internal static class LiveScrollTrace
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct Info { public uint Size, Mask; public int Min, Max; public uint Page; public int Position, Track; }
        [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW")]
        private static extern IntPtr ReadInfo(IntPtr window, uint message, IntPtr unused, ref Info info, uint flags, uint timeout, out IntPtr result);
        [DllImport("gdi32.dll")] private static extern IntPtr CreateRectRgn(int l, int t, int r, int b);
        [DllImport("user32.dll")] private static extern int GetWindowRgn(IntPtr window, IntPtr region);
        [DllImport("user32.dll")] private static extern bool GetCursorPos(out Native.Point point);
        private static string Identity()
        {
            Native.Point point; GetCursorPos(out point);
            IntPtr foreground = Native.GetForegroundWindow(), hit = MouseNative.WindowFromPoint(point);
            uint foregroundPid, hitPid;
            Native.GetWindowThreadProcessId(foreground, out foregroundPid); Native.GetWindowThreadProcessId(hit, out hitPid);
            return "foreground=" + foreground + "/" + Native.ClassName(foreground) + "/pid=" + foregroundPid
                + "; cursor=" + point.X + "," + point.Y + "; hit=" + hit + "/" + Native.ClassName(hit) + "/pid=" + hitPid
                + "; hitRoot=" + Native.GetAncestor(hit, 2);
        }
        private static string Bar(IntPtr window)
        {
            Info info = new Info { Size = (uint)Marshal.SizeOf(typeof(Info)), Mask = 0x17 }; IntPtr result;
            bool read = ReadInfo(window, 0xEA, IntPtr.Zero, ref info, 3, 3, out result) != IntPtr.Zero && result != IntPtr.Zero;
            return window + "/visible=" + Native.IsWindowVisible(window) + "/pos=" + (read ? info.Position.ToString() : "timeout") + "/track=" + info.Track;
        }
        internal static int SnapshotScrollBars(IntPtr onlyRoot = default(IntPtr))
        {
            Native.EnumWindows(delegate(IntPtr root, IntPtr unused)
            {
                if (Native.ClassName(root) != "XLMAIN") return true;
                if (onlyRoot != IntPtr.Zero && root != onlyRoot) return true;
                uint pid; Native.GetWindowThreadProcessId(root, out pid);
                Console.WriteLine("[ScrollHost] root=" + root + "; pid=" + pid + "; visible=" + Native.IsWindowVisible(root) + "; minimized=" + Native.IsIconic(root));
                NativeScrollBars selected = NativeScrollBars.Find(root);
                Console.WriteLine("[Selected] H=" + (selected == null ? "none" : selected.Horizontal.ToString()) + "; V=" + (selected == null ? "none" : selected.Vertical.ToString()));
                Native.EnumChildWindows(root, delegate(IntPtr child, IntPtr ignored)
                {
                    string name = Native.ClassName(child);
                    if (name != "NUIScrollbar" && name != "EXCEL7") return true;
                    Native.Rect rect; Native.GetWindowRect(child, out rect);
                    string details = "";
                    if (name == "NUIScrollbar")
                    {
                        Info info = new Info { Size = (uint)Marshal.SizeOf(typeof(Info)), Mask = 0x17 }; IntPtr reply;
                        bool ok = ReadInfo(child, 0xEA, IntPtr.Zero, ref info, 3, 3, out reply) != IntPtr.Zero && reply != IntPtr.Zero;
                        details = "; read=" + ok + "; min=" + info.Min + "; max=" + info.Max + "; page=" + info.Page + "; pos=" + info.Position;
                    }
                    Console.WriteLine("[ScrollControl] hwnd=" + child + "; class=" + name + "; visible=" + Native.IsWindowVisible(child)
                        + "; parent=" + Native.GetAncestor(child, 1) + "; style=" + Native.GetWindowLong(child, -16).ToString("X8")
                        + "; bounds=" + rect.Left + "," + rect.Top + "," + rect.Right + "," + rect.Bottom + details);
                    return true;
                }, IntPtr.Zero);
                return true;
            }, IntPtr.Zero);
            return 0;
        }
        private static IntPtr Overlay(IntPtr root)
        {
            IntPtr found = IntPtr.Zero;
            Native.EnumWindows(delegate(IntPtr candidate, IntPtr unused)
            {
                if (Native.GetWindow(candidate, 4) != root || !Native.IsWindowVisible(candidate)) return true;
                uint pid; Native.GetWindowThreadProcessId(candidate, out pid);
                using (Process process = Process.GetProcessById((int)pid))
                    if (process.ProcessName.StartsWith("excel-crosshair-", StringComparison.Ordinal)) { found = candidate; return false; }
                return true;
            }, IntPtr.Zero);
            return found;
        }
        private static string Pixels(IntPtr overlay)
        {
            if (overlay == IntPtr.Zero) return "none";
            IntPtr region = CreateRectRgn(0, 0, 0, 0);
            try
            {
                if (GetWindowRgn(overlay, region) == 0) return "unavailable";
                using (Region actual = Region.FromHrgn(region))
                using (System.Drawing.Drawing2D.Matrix identity = new System.Drawing.Drawing2D.Matrix())
                {
                    RectangleF[] rectangles = actual.GetRegionScans(identity);
                    string value = "";
                    for (int i = 0; i < Math.Min(rectangles.Length, 8); i++) value += rectangles[i] + " ";
                    return value;
                }
            }
            finally { Native.DeleteObject(region); }
        }
        internal static int Run()
        {
            IntPtr root = IntPtr.Zero; Stopwatch duration = Stopwatch.StartNew();
            Console.WriteLine("[Identity] " + Identity());
            if (Environment.GetEnvironmentVariable("CROSSHAIR_TRACE_IDENTITY_ONLY") == "1") return 0;
            Console.WriteLine("[Trace] Waiting for a visible Excel worksheet; no workbook writes.");
            while (duration.ElapsedMilliseconds < 120000 && root == IntPtr.Zero)
            {
                IntPtr foreground = Native.GetAncestor(Native.GetForegroundWindow(), 2);
                if (Native.IsExcel(foreground)) root = foreground;
                Application.DoEvents(); Thread.Sleep(100);
            }
            if (root == IntPtr.Zero) return 2;
            object dispatch = null, panesObject = null, paneObject = null;
            int wheel = 0;
            try
            {
                IntPtr grid = Native.FindGrid(root); Guid iid = new Guid("00020400-0000-0000-C000-000000000046");
                int hr = Native.AccessibleObjectFromWindow(grid, 0xFFFFFFF0, ref iid, out dispatch);
                if (hr < 0) Marshal.ThrowExceptionForHR(hr);
                Excel.Window window = (Excel.Window)dispatch;
                panesObject = window.Panes; paneObject = ((Excel.Panes)panesObject)[1]; Excel.Pane pane = (Excel.Pane)paneObject;
                NativeScrollBars bars = NativeScrollBars.Find(root);
                Native.EnumChildWindows(root, delegate(IntPtr child, IntPtr unused)
                {
                    string name = Native.ClassName(child);
                    if (name == "EXCEL7" || name == "NUIScrollbar") Console.WriteLine("[Child] hwnd=" + child + "; class=" + name
                        + "; visible=" + Native.IsWindowVisible(child) + "; parent=" + Native.GetAncestor(child, 1));
                    return true;
                }, IntPtr.Zero);
                using (MouseMonitor input = new MouseMonitor(delegate { }, delegate { Interlocked.Increment(ref wheel); }))
                {
                    IntPtr overlay = Overlay(root); input.SetTarget(root, grid, Native.ClientBounds(grid), overlay);
                    string previous = null, com = "not-read"; long nextCom = 0, nextTargets = 0, lastInput = 0;
                    int lastWheel = 0;
                    duration.Restart(); Console.WriteLine("[Trace READY] root=" + root + "; grid=" + grid + "; overlay=" + overlay + "; hook=" + input.Available);
                    while (duration.ElapsedMilliseconds < 120000 && Native.IsWindow(root) && Native.IsWindow(grid))
                    {
                        long now = duration.ElapsedMilliseconds; int observed = Interlocked.CompareExchange(ref wheel, 0, 0);
                        if (observed != lastWheel) { lastWheel = observed; lastInput = now; }
                        if (now >= nextTargets)
                        { overlay = Overlay(root); input.SetTarget(root, grid, Native.ClientBounds(grid), overlay); nextTargets = now + 500; }
                        if (now >= nextCom && (observed > 0 && now - lastInput < 1200 || now < 300))
                        {
                            Stopwatch work = Stopwatch.StartNew();
                            try { com = "row=" + window.ScrollRow + "/col=" + window.ScrollColumn
                                + "/origin=" + pane.PointsToScreenPixelsX(0) + "," + pane.PointsToScreenPixelsY(0); }
                            catch (COMException error) { com = "busy:" + error.HResult.ToString("X8"); }
                            com += "/ms=" + work.ElapsedMilliseconds;
                            nextCom = duration.ElapsedMilliseconds + Math.Max(150, work.ElapsedMilliseconds * 8);
                        }
                        uint pid; MouseNative.GuiInfo gui = new MouseNative.GuiInfo { Size = (uint)Marshal.SizeOf(typeof(MouseNative.GuiInfo)) };
                        MouseNative.GetGUIThreadInfo(Native.GetWindowThreadProcessId(root, out pid), ref gui);
                        string value = "wheel=" + observed + "; shift=" + (MouseNative.GetAsyncKeyState(0x10) < 0) + "; ctrl=" + (MouseNative.GetAsyncKeyState(0x11) < 0)
                            + "; H=" + (bars == null ? "none" : Bar(bars.Horizontal)) + "; V=" + (bars == null ? "none" : Bar(bars.Vertical))
                            + "; caretHwnd=" + gui.Caret + "; caret=" + NativeSelection.From(gui, grid)
                            + "; guiFlags=" + gui.Flags + "; focus=" + Native.ClassName(gui.Focus) + "; COM=" + com + "; pixels=" + Pixels(overlay);
                        value += "; " + Identity();
                        if (value != previous) { Console.WriteLine("[Sample " + now + "] " + value); previous = value; }
                        if (observed >= 8 && now - lastInput > 5000) break;
                        Application.DoEvents(); Thread.Sleep(20);
                    }
                    Console.WriteLine("[Trace END] wheel=" + wheel + "; elapsedMs=" + duration.ElapsedMilliseconds);
                }
                return 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            finally { Native.Release(paneObject); Native.Release(panesObject); Native.Release(dispatch); }
        }
    }
}
