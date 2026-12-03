using System;
using System.Diagnostics;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal static class StartupRecoveryTests
    {
        private delegate IntPtr WindowProc(IntPtr window, uint message, IntPtr wparam, IntPtr lparam);
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct WindowClass
        {
            internal uint Style;
            internal IntPtr Procedure;
            internal int ClassExtra, WindowExtra;
            internal IntPtr Instance, Icon, Cursor, Background;
            internal string Menu, Name;
        }
        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern ushort RegisterClass(ref WindowClass definition);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern bool UnregisterClass(string name, IntPtr instance);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr DefWindowProc(IntPtr window, uint message, IntPtr wparam, IntPtr lparam);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr CreateWindowEx(int exStyle, string name, string caption, int style,
            int x, int y, int width, int height, IntPtr parent, IntPtr menu, IntPtr instance, IntPtr data);
        [DllImport("user32.dll")] private static extern bool DestroyWindow(IntPtr window);
        private static readonly WindowProc DefaultProcedure = DefWindowProc;

        private sealed class Host : NativeWindow, IDisposable
        {
            internal Host(IntPtr parent)
            {
                CreateHandle(new CreateParams { Caption = "Crosshair startup recovery regression", Parent = parent,
                    X = parent == IntPtr.Zero ? -28000 : 0, Y = parent == IntPtr.Zero ? -28000 : 0,
                    Width = 480, Height = 320, Style = parent == IntPtr.Zero ? unchecked((int)0x80000000) : 0x50000000,
                    ExStyle = 0x08000080 });
                Native.ShowWindow(Handle, 4);
            }
            public void Dispose() { if (Handle != IntPtr.Zero) DestroyHandle(); }
        }
        private static void Check(bool condition, string message)
        {
            if (!condition) throw new Exception("FAIL: " + message);
            Console.WriteLine("PASS: " + message);
        }
        private static bool Wait(Func<bool> condition)
        {
            Stopwatch timer = Stopwatch.StartNew();
            while (timer.ElapsedMilliseconds < 3000)
            { if (condition()) return true; Thread.Sleep(3); }
            return false;
        }
        private static Frame FrameFor(IntPtr grid)
        {
            Frame frame = new Frame { Bounds = Native.ClientBounds(grid), Dpi = WindowEvents.Dpi(grid) };
            Rectangle clip = new Rectangle(20, 20, 420, 260);
            frame.PaneClips.Add(clip); frame.Bands.Add(new Band(clip, new Rectangle(100, 80, 70, 20)));
            return frame;
        }
        private static void CheckStartupReadiness()
        {
            DateTime now = DateTime.UtcNow;
            WorksheetStartupGate gate = new WorksheetStartupGate();
            Rectangle bounds = new Rectangle(10, 20, 480, 320);
            IntPtr first = new IntPtr(123), second = new IntPtr(456);
            Check(!gate.Observe(first, bounds, true, now)
                && !gate.Observe(first, bounds, true, now.AddMilliseconds(249))
                && gate.Observe(first, bounds, true, now.AddMilliseconds(250)),
                "initial automation waits for a stable responsive worksheet without a multi-second startup delay");
            Check(!gate.Observe(first, bounds, false, now.AddMilliseconds(260))
                && !gate.Observe(first, bounds, true, now.AddMilliseconds(500)),
                "a non-responsive loading window resets startup readiness before any COM attachment");
            Check(!gate.Observe(second, bounds, true, now.AddMilliseconds(700))
                && gate.Observe(second, new Rectangle(50, 90, 480, 320), true, now.AddMilliseconds(950)),
                "a recreated grid needs a new stable interval while moving its window does not reset it");
        }
        private static void CheckInputIsolation()
        {
            using (Host host = new Host(IntPtr.Zero))
            using (Host grid = new Host(host.Handle))
            using (ManualResetEvent entered = new ManualResetEvent(false))
            using (ManualResetEvent resume = new ManualResetEvent(false))
            {
                int observationThread = 0, throwHit = 0;
                MouseMonitor monitor = new MouseMonitor(delegate { }, hitTest: delegate(Native.Point point)
                {
                    observationThread = Thread.CurrentThread.ManagedThreadId;
                    entered.Set(); resume.WaitOne();
                    if (Interlocked.CompareExchange(ref throwHit, 0, 0) != 0)
                        throw new InvalidOperationException("The worksheet was destroyed during hit testing.");
                    return grid.Handle;
                });
                try
                {
                    Rectangle bounds = Native.ClientBounds(grid.Handle);
                    monitor.SetTarget(host.Handle, grid.Handle, bounds, IntPtr.Zero);
                    Native.Point point = new Native.Point { X = bounds.Left + 50, Y = bounds.Top + 60 };
                    monitor.QueueInput(0x0201, point);
                    Check(entered.WaitOne(2000), "the worksheet hit test can be deliberately blocked like a loading Excel window");
                    Thread hook = (Thread)typeof(MouseMonitor).GetField("_thread", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(monitor);
                    Check(observationThread != hook.ManagedThreadId && monitor.Available,
                        "slow window observation never runs on the global low-level mouse hook thread");
                    Stopwatch capture = Stopwatch.StartNew();
                    for (int index = 0; index < 500; index++)
                    {
                        point.X = bounds.Left + 50 + index % 100;
                        monitor.QueueInput(0x0200, point);
                        MouseState snapshot = monitor.Snapshot;
                    }
                    monitor.QueueInput(0x0202, point);
                    Check(capture.ElapsedMilliseconds < 150,
                        "500 mouse captures and snapshots stay responsive while Excel hit testing is blocked");
                    resume.Set();
                    Check(Wait(delegate { return monitor.Snapshot.Revision >= 2 && !monitor.Snapshot.Down; })
                        && monitor.Snapshot.Current == new Point(point.X, point.Y),
                        "queued moves converge to the last position and preserve the button-release edge");
                    Interlocked.Exchange(ref throwHit, 1); monitor.QueueInput(0x0201, point);
                    Thread.Sleep(80);
                    Interlocked.Exchange(ref throwHit, 0); monitor.QueueInput(0x0201, point);
                    Check(Wait(delegate { return monitor.Snapshot.Down; }),
                        "a disappeared worksheet cannot kill input observation or prevent the next gesture");
                    monitor.QueueInput(0x0202, point);
                    Check(Wait(delegate { return !monitor.Snapshot.Down; }), "input observation still receives release after recovery");
                }
                finally { resume.Set(); monitor.Dispose(); monitor.Dispose(); }
                Check(!monitor.Available, "repeated disposal safely stops the hook and its observation worker");
            }
        }
        private static void CheckDestroyedGridCallback()
        {
            IntPtr instance = MouseNative.GetModuleHandle(null);
            WindowClass definition = new WindowClass { Name = "NUIScrollbar", Instance = instance,
                Procedure = Marshal.GetFunctionPointerForDelegate(DefaultProcedure) };
            bool registered = RegisterClass(ref definition) != 0;
            if (!registered) throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
            try
            {
                using (Host host = new Host(IntPtr.Zero))
                using (Host grid = new Host(host.Handle))
                using (OverlayPresenter presenter = new OverlayPresenter(null, false))
                {
                    IntPtr scrollbar = CreateWindowEx(0, "NUIScrollbar", "", 0x50000000,
                        450, 0, 20, 280, host.Handle, IntPtr.Zero, instance, IntPtr.Zero);
                    Check(scrollbar != IntPtr.Zero && presenter.Render(FrameFor(grid.Handle), host.Handle, grid.Handle),
                        "a real child-control fixture has a live independently rendered worksheet frame");
                    try
                    {
                        grid.Dispose();
                        MethodInfo notify = typeof(OverlayPresenter).GetMethod("OnWindowEvent", BindingFlags.Instance | BindingFlags.NonPublic);
                        Stopwatch callback = Stopwatch.StartNew();
                        for (int index = 0; index < 500; index++)
                            notify.Invoke(presenter, new object[] { IntPtr.Zero, (uint)0x800B, scrollbar, 0, 0, (uint)0, (uint)0 });
                        Check(callback.ElapsedMilliseconds < 150,
                            "child-window notifications survive a destroyed grid and coalesce without synchronous geometry queries");
                        presenter.SetAppearance(HighlightAppearance.Default);
                        Check(!presenter.Visible, "the expired worksheet is hidden while its renderer remains alive");
                        using (Host replacement = new Host(host.Handle))
                            Check(presenter.Render(FrameFor(replacement.Handle), host.Handle, replacement.Handle) && presenter.Visible,
                                "a replacement worksheet reconnects on the same renderer after the former crash scenario");
                    }
                    finally { DestroyWindow(scrollbar); }
                }
            }
            finally { if (registered) UnregisterClass("NUIScrollbar", instance); }
        }
        internal static void Run()
        { CheckStartupReadiness(); CheckInputIsolation(); CheckDestroyedGridCallback(); }
    }
}
