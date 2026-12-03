using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal static class WindowFollowTests
    {
        [DllImport("user32.dll")]
        private static extern bool GetLayeredWindowAttributes(IntPtr hwnd, out uint key, out byte alpha, out uint flags);
        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hwnd, int message, IntPtr wparam, IntPtr lparam);

        private sealed class TestWindow : NativeWindow, IDisposable
        {
            internal TestWindow(IntPtr parent)
            {
                CreateParams parameters = new CreateParams { Caption = "Crosshair isolated moving-host test" };
                parameters.ExStyle = 0x08000000 | 0x80;
                parameters.Style = parent == IntPtr.Zero ? unchecked((int)0x80000000) : 0x50000000;
                parameters.Parent = parent;
                parameters.X = parent == IntPtr.Zero ? -30000 : 17;
                parameters.Y = parent == IntPtr.Zero ? -30000 : 31;
                parameters.Width = parent == IntPtr.Zero ? 340 : 300;
                parameters.Height = parent == IntPtr.Zero ? 240 : 190;
                CreateHandle(parameters);
                if (parent == IntPtr.Zero) Native.ShowWindow(Handle, 4);
            }
            public void Dispose() { DestroyHandle(); }
        }
        private static void Check(bool condition, string text)
        {
            if (!condition) throw new Exception("FAIL: " + text);
            Console.WriteLine("PASS: " + text);
        }
        private static bool AtGrid(IntPtr overlay, IntPtr grid)
        {
            Native.Rect rect;
            if (!Native.GetWindowRect(overlay, out rect)) return false;
            return Rectangle.FromLTRB(rect.Left, rect.Top, rect.Right, rect.Bottom) == Native.ClientBounds(grid);
        }
        private static string ReadLine(Process process)
        {
            System.Threading.Tasks.Task<string> read = process.StandardOutput.ReadLineAsync();
            if (!read.Wait(5000)) throw new TimeoutException("Moving-host test did not respond.");
            if (read.Result == null) throw new EndOfStreamException("Moving-host test exited unexpectedly.");
            return read.Result;
        }
        private static Frame FrameFor(IntPtr grid)
        {
            Frame frame = new Frame { Bounds = Native.ClientBounds(grid), Dpi = WindowEvents.Dpi(grid) };
            frame.Bands.Add(new Band(new Rectangle(Point.Empty, frame.Bounds.Size), new Rectangle(80, 60, 70, 20)));
            return frame;
        }

        // Child process owns its windows and moves them on its own message thread.
        // The publishing test thread never pumps messages during these movements.
        internal static int RunHost()
        {
            using (TestWindow root = new TestWindow(IntPtr.Zero))
            using (TestWindow grid = new TestWindow(root.Handle))
            using (System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer { Interval = 20 })
            {
                string command = null;
                object gate = new object();
                Thread reader = new Thread(delegate()
                {
                    string line;
                    while ((line = Console.ReadLine()) != null)
                        lock (gate) command = line;
                }) { IsBackground = true };
                reader.Start();
                IntPtr overlay = IntPtr.Zero;
                Point[] points = { new Point(-29600, -30000), new Point(-29600, -29600), new Point(-30100, -29800), new Point(-29800, -30200) };
                int step = -1;
                DateTime next = DateTime.MaxValue;
                timer.Tick += delegate
                {
                    string input;
                    lock (gate) { input = command; command = null; }
                    if (input != null && input.StartsWith("MOVE ", StringComparison.Ordinal))
                    {
                        overlay = new IntPtr(Int64.Parse(input.Substring(5)));
                        step = 0; next = DateTime.MinValue;
                    }
                    if (input == "QUIT") { Application.ExitThread(); return; }
                    if (step < 0 || DateTime.UtcNow < next) return;
                    if ((step & 1) == 0)
                    {
                        Point point = points[step / 2];
                        Native.SetWindowPos(root.Handle, IntPtr.Zero, point.X, point.Y, 0, 0, 0x1 | 0x4 | 0x10 | 0x200);
                        next = DateTime.UtcNow.AddMilliseconds(140); step++;
                    }
                    else
                    {
                        Console.WriteLine("STEP " + (step / 2) + " " + AtGrid(overlay, grid.Handle)); Console.Out.Flush();
                        step++;
                        if (step == points.Length * 2) { Console.WriteLine("HOLDING"); Console.Out.Flush(); step = -1; }
                        else next = DateTime.UtcNow;
                    }
                };
                timer.Start();
                Console.WriteLine(root.Handle.ToInt64() + " " + grid.Handle.ToInt64()); Console.Out.Flush();
                Application.Run();
            }
            return 0;
        }
        private static void CheckIndependentMovement(bool hooks)
        {
            ProcessStartInfo info = new ProcessStartInfo(System.Reflection.Assembly.GetExecutingAssembly().Location, "--moving-host")
            {
                UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true, RedirectStandardOutput = true
            };
            using (Process host = Process.Start(info))
            {
                try
                {
                    string[] ready = ReadLine(host).Split(' ');
                    IntPtr root = new IntPtr(Int64.Parse(ready[0])), grid = new IntPtr(Int64.Parse(ready[1]));
                    Frame frame = FrameFor(grid);
                    int refreshes = 0;
                    OverlayPresenter presenter = new OverlayPresenter(delegate { Interlocked.Increment(ref refreshes); }, hooks);
                    IntPtr overlay;
                    try
                    {
                        presenter.Render(frame, root, grid); overlay = presenter.Handle;
                        Check(AtGrid(overlay, grid), "independent presenter initially aligns with a child grid");
                        uint overlayThread = Native.GetWindowThreadProcessId(overlay, out DummyProcess);
                        Check(overlayThread != Native.GetWindowThreadProcessId(root, out DummyProcess) && overlayThread != MouseNative.GetCurrentThreadId(),
                            "overlay has a separate message thread from both Excel and the blocked publisher");
                        host.StandardInput.WriteLine("MOVE " + overlay.ToInt64()); host.StandardInput.Flush();
                        Thread.Sleep(1100); // No message pumping, frame publishing, COM reads or release event.
                        for (int step = 0; step < 4; step++)
                            Check(ReadLine(host) == "STEP " + step + " True", "move step " + step + " follows while the publishing thread is blocked (hooks=" + hooks + ")");
                        Check(ReadLine(host) == "HOLDING" && AtGrid(overlay, grid) && presenter.FollowCount >= 4,
                            "cached cross is aligned before any new frame or release notification");
                        if (hooks) Check(presenter.HooksAvailable && presenter.EventCount > 0, "native location events arrive on the independent thread");
                        else Check(!presenter.HooksAvailable, "native timer fallback works without location hooks");
                        presenter.Render(frame, root, grid); // Intentionally publish an old screen origin.
                        Check(AtGrid(overlay, grid), "a delayed frame cannot pull the overlay back to its old screen position");
                        uint key, flags; byte alpha;
                        presenter.SetAppearance(new HighlightAppearance(Color.FromArgb(54, 145, 90), 102));
                        Check(GetLayeredWindowAttributes(overlay, out key, out alpha, out flags) && alpha == 102,
                            "independent presenter still applies GUI strength changes synchronously");
                        Check(SendMessage(overlay, 0x84, IntPtr.Zero, IntPtr.Zero).ToInt64() == -1
                            && (Native.GetWindowLong(overlay, -20) & 8) == 0 && Native.GetWindow(overlay, 4) == root,
                            "moving overlay keeps click-through, non-topmost style and Excel ownership");
                        presenter.Hide();
                        presenter.SynchronizeZOrder(root);
                        Check(!presenter.Visible, "location maintenance does not re-show a paused overlay");
                        presenter.Render(frame, root, grid);
                        Native.ShowWindow(root, 0);
                        Thread.Sleep(hooks ? 70 : 150);
                        Check(!presenter.Visible, "hidden Excel hides its cached cross without a COM read");
                        Native.ShowWindow(root, 4); Thread.Sleep(hooks ? 70 : 150);
                        Check(presenter.Visible && AtGrid(overlay, grid), "restored Excel restores an aligned cached cross");
                        Native.ShowWindow(root, 6); Thread.Sleep(hooks ? 70 : 150);
                        Check(Native.IsIconic(root) && !presenter.Visible, "minimizing the host also hides its highlight");
                        Thread.Sleep(250);
                        Check(Native.IsIconic(root), "native tracking does not restore a minimized host");
                        Native.ShowWindow(root, 9); Thread.Sleep(hooks ? 70 : 150);
                        Check(!Native.IsIconic(root) && presenter.Visible && AtGrid(overlay, grid),
                            "manual host restoration returns the aligned highlight");
                        Native.SetWindowPos(grid, IntPtr.Zero, 0, 0, 260, 170, 0x2 | 0x4 | 0x10 | 0x200);
                        Thread.Sleep(hooks ? 70 : 150);
                        Check(!presenter.Visible, "a changed viewport hides known wrong-sized geometry instead of stretching it");
                        presenter.Render(frame, root, grid);
                        Check(!presenter.Visible, "a late old-sized frame cannot re-show a misaligned cross");
                        frame = FrameFor(grid); presenter.Render(frame, root, grid);
                        Check(presenter.Visible && AtGrid(overlay, grid), "a fresh viewport frame restores alignment after resizing");
                        Frame staleDpi = frame.CopyAt(frame.Bounds); staleDpi.Dpi += 48;
                        presenter.Render(staleDpi, root, grid);
                        Check(!presenter.Visible, "a frame from another DPI cannot be displayed at the wrong pixel scale");
                        presenter.Render(frame, root, grid);
                        IntPtr foreground = Native.GetForegroundWindow();
                        using (TestWindow nextRoot = new TestWindow(IntPtr.Zero))
                        using (TestWindow nextGrid = new TestWindow(nextRoot.Handle))
                        {
                            presenter.Render(FrameFor(nextGrid.Handle), nextRoot.Handle, nextGrid.Handle);
                            Check(presenter.Visible && AtGrid(presenter.Handle, nextGrid.Handle) && Native.GetWindow(presenter.Handle, 4) == nextRoot.Handle,
                                "switching Excel windows replaces native ownership and location tracking");
                            presenter.Render(frame, root, grid);
                            Check(presenter.Visible && AtGrid(presenter.Handle, grid) && Native.GetForegroundWindow() == foreground,
                                "returning to the original window preserves alignment without stealing focus");
                        }
                    }
                    finally { presenter.Dispose(); }
                    Check(!presenter.Alive && !presenter.Visible && presenter.Handle == IntPtr.Zero,
                        "disposing presenter stops its message thread and destroys the tracked overlay");
                    host.StandardInput.WriteLine("QUIT"); host.StandardInput.Flush();
                    Check(host.WaitForExit(3000), "moving-host test exits cleanly");
                }
                finally { if (!host.HasExited) { host.Kill(); host.WaitForExit(3000); } }
            }
        }
        private static uint DummyProcess;
        internal static void Run()
        {
            CheckIndependentMovement(true);
            CheckIndependentMovement(false);
        }
    }
}
