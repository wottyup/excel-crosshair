using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal static class SmokeTests
    {
        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hwnd, int message, IntPtr wparam, IntPtr lparam);
        [DllImport("user32.dll")]
        private static extern uint GetGuiResources(IntPtr process, uint flags);
        [DllImport("user32.dll")]
        private static extern IntPtr GetWindow(IntPtr hwnd, uint command);
        [DllImport("user32.dll", EntryPoint = "GetWindowLongW")]
        private static extern int GetWindowLong(IntPtr hwnd, int index);
        [DllImport("user32.dll")]
        private static extern int GetWindowRgn(IntPtr hwnd, IntPtr region);
        [DllImport("user32.dll")]
        private static extern bool GetLayeredWindowAttributes(IntPtr hwnd, out uint key, out byte alpha, out uint flags);
        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateRectRgn(int left, int top, int right, int bottom);
        [DllImport("gdi32.dll")]
        private static extern bool PtInRegion(IntPtr region, int x, int y);
        [StructLayout(LayoutKind.Sequential)]
        private struct LogBrush { public uint Style, Color; public IntPtr Hatch; }
        [DllImport("gdi32.dll", EntryPoint = "GetObjectW")]
        private static extern int GetBrush(IntPtr handle, int size, out LogBrush brush);

        private static void CheckLiveAppearance()
        {
            Frame frame = SelectionFrame(new Rectangle(80, 60, 120, 80));
            frame.Bounds = new Rectangle(-30000, -30000, 300, 200);
            HighlightAppearance orange = new HighlightAppearance(Color.FromArgb(232, 144, 51), 119);
            using (Surface host = new Surface(frame.Bounds))
            using (OverlayWindow overlay = new OverlayWindow())
            {
                overlay.Render(frame, host.Handle);
                IntPtr foreground = Native.GetForegroundWindow();
                int paints = overlay.PaintCount;
                System.Reflection.FieldInfo brushField = typeof(OverlayWindow).GetField("_brush", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
                IntPtr oldBrush = (IntPtr)brushField.GetValue(overlay);
                overlay.SetAppearance(orange); // No new frame/selection is sent.
                uint key, flags; byte alpha; LogBrush brush;
                Check(GetLayeredWindowAttributes(overlay.Handle, out key, out alpha, out flags) && alpha == orange.Alpha,
                    "strength changes the live native alpha without waiting for a selection change");
                Check(GetBrush((IntPtr)brushField.GetValue(overlay), Marshal.SizeOf(typeof(LogBrush)), out brush) != 0 && brush.Color == orange.ColorRef,
                    "the live native paint brush uses the chosen RGB color");
                Check(GetBrush(oldBrush, Marshal.SizeOf(typeof(LogBrush)), out brush) == 0,
                    "changing color immediately releases the previous GDI brush");
                Check(overlay.PaintCount > paints && overlay.Visible && GetWindow(overlay.Handle, 4) == host.Handle
                    && Above(overlay.Handle, host.Handle) && Native.GetForegroundWindow() == foreground,
                    "same-frame appearance update repaints immediately without losing ownership, visibility or focus");
                using (Bitmap preview = OverlayWindow.Draw(frame, orange))
                    Check(preview.GetPixel(30, 70).A == orange.Alpha && preview.GetPixel(100, 90).A == 0,
                        "custom preview shares the actual alpha and preserves the transparent selection");
                uint before = GetGuiResources(System.Diagnostics.Process.GetCurrentProcess().Handle, 0);
                for (int index = 0; index < 100; index++)
                    overlay.SetAppearance(new HighlightAppearance(Color.FromArgb(index, 144, 51), (byte)(13 + index)));
                uint after = GetGuiResources(System.Diagnostics.Process.GetCurrentProcess().Handle, 0);
                Check(after <= before + 1, "continuous color and strength changes do not leak GDI resources");
                overlay.Hide(); overlay.SetAppearance(HighlightAppearance.Default);
                Check(!overlay.Visible, "changing appearance does not reveal a hidden or paused overlay");
                overlay.Render(frame, host.Handle); CheckNativeRegion(overlay, frame);
            }
        }

        private sealed class Surface : NativeWindow, IDisposable
        {
            private readonly Rectangle _bounds;
            public Surface(Rectangle? bounds = null)
            {
                _bounds = bounds ?? new Rectangle(61, 83, 240, 160);
                CreateParams parameters = new CreateParams();
                parameters.Style = unchecked((int)0x80000000);
                parameters.ExStyle = 0x08000000 | 0x80;
                parameters.Caption = "ExcelCrosshair regression surface";
                CreateHandle(parameters);
                BringToTop();
            }
            public void BringToTop()
            {
                if (!Native.SetWindowPos(Handle, IntPtr.Zero, _bounds.X, _bounds.Y, _bounds.Width, _bounds.Height, 0x10 | 0x40))
                    throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
            }
            public void Dispose() { DestroyHandle(); }
        }

        private static bool Above(IntPtr upper, IntPtr lower)
        {
            for (IntPtr cursor = GetWindow(lower, 3); cursor != IntPtr.Zero; cursor = GetWindow(cursor, 3))
                if (cursor == upper) return true;
            return false;
        }

        private static void Check(bool condition, string description)
        {
            if (!condition) throw new Exception("FAIL: " + description);
            Console.WriteLine("PASS: " + description);
        }

        private static void CheckMessageLoopWithPausedConsole()
        {
            Action<string> originalSink = Log.ConsoleSink;
            using (System.Threading.ManualResetEvent entered = new System.Threading.ManualResetEvent(false))
            using (System.Threading.ManualResetEvent resume = new System.Threading.ManualResetEvent(false))
            using (System.Threading.ManualResetEvent finished = new System.Threading.ManualResetEvent(false))
            {
                try
                {
                    Log.ConsoleSink = delegate(string message) { entered.Set(); resume.WaitOne(); finished.Set(); };
                    Log.Write("[Test] Intentionally pausing console output.");
                    Check(entered.WaitOne(2000), "console output is deliberately blocked for this regression");
                    using (CrosshairContext context = new CrosshairContext())
                    using (System.Windows.Forms.Timer stop = new System.Windows.Forms.Timer { Interval = 1600 })
                    {
                        stop.Tick += delegate { stop.Stop(); context.ExitThread(); };
                        stop.Start();
                        Application.Run(context);
                        Check(context.PollCount >= 3, "real application message loop keeps polling while console output is blocked");
                        Console.WriteLine("[Integration] polls=" + context.PollCount + "; renders=" + context.RenderCount);
                    }
                    Check(System.IO.File.ReadAllText(Log.FilePath).Contains("[Heartbeat]"),
                        "heartbeat reaches file even while console output is blocked");
                }
                finally
                {
                    Log.ConsoleSink = originalSink;
                    resume.Set();
                    if (entered.WaitOne(0)) finished.WaitOne(2000);
                }
            }
        }

        private static Frame SelectionFrame(Rectangle selection)
        {
            Frame frame = new Frame { Bounds = new Rectangle(0, 0, 300, 200) };
            frame.Bands.Add(new Band(new Rectangle(20, 20, 260, 160), selection));
            return frame;
        }

        private static void CheckNativeRegion(OverlayWindow overlay, Frame frame)
        {
            uint key, flags;
            byte alpha;
            Check(GetLayeredWindowAttributes(overlay.Handle, out key, out alpha, out flags)
                && alpha == 55 && (flags & 2) != 0, "native region retains the expected constant transparency");
            IntPtr region = CreateRectRgn(0, 0, 0, 0);
            try
            {
                Check(region != IntPtr.Zero && GetWindowRgn(overlay.Handle, region) != 0,
                    "native window has the actual highlight shape");
                using (Bitmap reference = OverlayWindow.Draw(frame))
                {
                    bool matches = true;
                    for (int y = 0; y < frame.Bounds.Height && matches; y += 7)
                        for (int x = 0; x < frame.Bounds.Width; x += 7)
                            if (PtInRegion(region, x, y) != (reference.GetPixel(x, y).A != 0)) { matches = false; break; }
                    Check(matches, "native display region matches the selected-range bitmap mask");
                }
            }
            finally { if (region != IntPtr.Zero) Native.DeleteObject(region); }
        }

        private static void CheckWholeSelectionHighlight()
        {
            Frame frame = SelectionFrame(new Rectangle(80, 60, 120, 80));
            using (Bitmap image = OverlayWindow.Draw(frame))
            {
                Check(image.GetPixel(30, 70).A > 0 && image.GetPixel(30, 130).A > 0,
                    "horizontal highlight spans first through last selected row");
                Check(image.GetPixel(90, 30).A > 0 && image.GetPixel(190, 30).A > 0,
                    "vertical highlight spans first through last selected column");
                Check(image.GetPixel(80, 60).A == 0 && image.GetPixel(150, 100).A == 0
                    && image.GetPixel(199, 139).A == 0, "entire selected block remains transparent");
                Check(image.GetPixel(30, 30).A == 0, "unrelated corner stays transparent for a large selection");
            }
            Frame multiple = SelectionFrame(new Rectangle(50, 40, 40, 80));
            multiple.Bands.Add(new Band(new Rectangle(20, 20, 260, 160), new Rectangle(170, 80, 60, 60)));
            using (Bitmap image = OverlayWindow.Draw(multiple))
            {
                Check(image.GetPixel(190, 100).A == 0 && image.GetPixel(60, 100).A == 0,
                    "another area's stripe cannot paint inside any selected block");
                Check(image.GetPixel(30, 100).A == image.GetPixel(30, 50).A,
                    "overlapping selection stripes do not become darker");
            }
            using (Bitmap image = OverlayWindow.Draw(SelectionFrame(new Rectangle(-30, -20, 120, 80))))
            {
                Check(image.GetPixel(150, 30).A > 0 && image.GetPixel(50, 100).A > 0
                    && image.GetPixel(50, 30).A == 0, "partly offscreen selection preserves its full visible cross and empty center");
            }
            using (Bitmap image = OverlayWindow.Draw(SelectionFrame(new Rectangle(-100, -100, 500, 500))))
            {
                Check(image.GetPixel(30, 30).A == 0 && image.GetPixel(250, 150).A == 0,
                    "selecting the whole viewport does not tint the selection itself");
            }
            Check(frame.Key != SelectionFrame(new Rectangle(80, 60, 160, 80)).Key,
                "selection resizing invalidates the frame even when its first cell is unchanged");

            string preview = Environment.GetEnvironmentVariable("CROSSHAIR_PREVIEW_PATH");
            if (!String.IsNullOrEmpty(preview))
            {
                Frame sample = new Frame { Bounds = new Rectangle(0, 0, 600, 360) };
                Rectangle selection = new Rectangle(160, 100, 240, 160);
                sample.Bands.Add(new Band(sample.Bounds, selection));
                using (Bitmap image = new Bitmap(600, 360))
                using (Graphics graphics = Graphics.FromImage(image))
                using (Bitmap overlay = OverlayWindow.Draw(sample))
                using (Brush fill = new SolidBrush(Color.FromArgb(225, 228, 232)))
                using (Pen grid = new Pen(Color.FromArgb(215, 220, 225)))
                using (Pen border = new Pen(Color.FromArgb(33, 115, 70), 2))
                {
                    graphics.Clear(Color.White);
                    graphics.FillRectangle(fill, selection);
                    graphics.FillRectangle(Brushes.White, selection.X, selection.Y, 40, 20);
                    for (int x = 0; x < 600; x += 40) graphics.DrawLine(grid, x, 0, x, 360);
                    for (int y = 0; y < 360; y += 20) graphics.DrawLine(grid, 0, y, 600, y);
                    graphics.DrawImageUnscaled(overlay, 0, 0);
                    graphics.DrawRectangle(border, selection);
                    image.Save(preview, System.Drawing.Imaging.ImageFormat.Png);
                }
            }
        }

        private static void CheckDragPreview()
        {
            DragLayout layout = new DragLayout { Bounds = new Rectangle(100, 100, 300, 200) };
            AxisCell[] rows = new AxisCell[7], columns = new AxisCell[6];
            for (int index = 0; index < rows.Length; index++) rows[index] = new AxisCell(10 + index, 20 + index * 20, 40 + index * 20);
            for (int index = 0; index < columns.Length; index++) columns[index] = new AxisCell(5 + index, 20 + index * 40, 60 + index * 40);
            layout.Panes.Add(new PaneLayout { Clip = new Rectangle(20, 20, 240, 140), Rows = rows, Columns = columns });
            Frame committed = new Frame { Bounds = layout.Bounds };
            committed.Bands.Add(new Band(layout.Panes[0].Clip, new Rectangle(20, 20, 40, 20)));
            DragPreview drag = new DragPreview();
            MouseState mouse = new MouseState { Sequence = 1, Down = true, GridHit = true,
                Start = new Point(140, 130), Current = new Point(140, 130) };
            Frame preview;
            Check(!drag.TryFrame(mouse, layout, committed, out preview) && drag.HasAnchor,
                "mouse-down captures an anchor without changing a simple click");
            mouse.Current = new Point(300, 230);
            Check(drag.TryFrame(mouse, layout, committed, out preview) && mouse.Down
                && preview.Bands[0].Cell == new Rectangle(20, 20, 200, 120),
                "selection expands while the mouse is still held, before any release event");
            mouse.Current = new Point(180, 170);
            Check(drag.TryFrame(mouse, layout, committed, out preview)
                && preview.Bands[0].Cell == new Rectangle(20, 20, 80, 60), "dragging back shrinks the live range");
            using (Bitmap image = OverlayWindow.Draw(preview))
                Check(image.GetPixel(60, 50).A == 0 && image.GetPixel(200, 50).A > 0,
                    "live preview keeps the selected block empty and fills its outside row band");
            mouse.Down = false;
            Check(!drag.TryFrame(mouse, layout, committed, out preview) && !drag.HasAnchor,
                "release ends preview so Excel's committed selection can take over");
            mouse = new MouseState { Sequence = 2, Down = true, GridHit = true,
                Start = new Point(300, 230), Current = new Point(140, 130) };
            Check(drag.TryFrame(mouse, layout, committed, out preview)
                && preview.Bands[0].Cell == new Rectangle(20, 20, 200, 120), "reverse dragging produces the same full rectangle");
            mouse.Current = new Point(800, 800);
            Check(!drag.TryFrame(mouse, layout, committed, out preview) && drag.Cancelled,
                "leaving the cached viewport cancels approximation instead of guessing after auto-scroll");
            mouse.Sequence = 3; mouse.Start = new Point(140, 130); mouse.Current = new Point(300, 230); mouse.Modified = true;
            Check(!drag.TryFrame(mouse, layout, committed, out preview) && drag.Reason == "modifier-key",
                "modified mouse selection keeps Excel's existing interaction");
            mouse.Sequence = 4; mouse.Modified = false; mouse.Start = new Point(120, 120);
            Check(!drag.TryFrame(mouse, layout, committed, out preview) && drag.Reason == "selection-border",
                "selection border and fill-handle operations are not mistaken for new range selection");
            DragLayout uneven = new DragLayout { Bounds = layout.Bounds };
            uneven.Panes.Add(new PaneLayout { Clip = new Rectangle(20, 20, 240, 140),
                Rows = new[] { new AxisCell(10, 20, 40), new AxisCell(12, 40, 100) },
                Columns = new[] { new AxisCell(5, 20, 60), new AxisCell(7, 60, 180) } });
            int row, column;
            Check(uneven.TryCell(new Point(180, 170), out row, out column) && row == 12 && column == 7,
                "variable row heights, column widths and hidden index gaps map correctly");
            DragLayout split = new DragLayout { Bounds = new Rectangle(0, 0, 300, 200) };
            split.Panes.Add(new PaneLayout { Clip = new Rectangle(0, 20, 40, 140), Rows = rows,
                Columns = new[] { new AxisCell(1, 0, 40) } });
            split.Panes.Add(new PaneLayout { Clip = new Rectangle(40, 20, 260, 140), Rows = rows,
                Columns = new[] { new AxisCell(10, 40, 80), new AxisCell(11, 80, 120) } });
            Frame across = split.Selection(10, 1, 12, 11);
            Check(across.Bands.Count == 2 && across.Bands[0].Cell.Width == 40
                && across.Bands[1].Cell.Width == 80, "cached pane projection keeps frozen-column and scrolled-column spans separate");
            MouseMonitor monitor = new MouseMonitor(delegate { });
            try { Check(monitor.Available, "dedicated input thread installs the observation hook"); }
            finally { monitor.Dispose(); }
            Check(!monitor.Available, "disposing the input observer removes its hook and stops its message loop");
        }

        [STAThread]
        private static int Main(string[] args)
        {
            Native.EnableDpiAwareness();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            if (args.Length == 2 && args[0] == "--program-first")
            {
                try { return MultiWorkbookTests.RunProgramFirst(args[1]); }
                catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            }
            if (args.Length == 1 && args[0] == "--startup-recovery")
            {
                try { StartupRecoveryTests.Run(); ColdScrollTests.Run(); return 0; }
                catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            }
            if (args.Length == 1 && args[0] == "--scroll-snapshot") return Program.Diagnose();
            if (args.Length == 1 && args[0] == "--scroll-trace") return LiveScrollTrace.Run();
            if (args.Length == 1 && args[0] == "--scroll-bars") return LiveScrollTrace.SnapshotScrollBars();
            if (args.Length == 1 && args[0] == "--viewport-edges") return ViewportEdgeTests.RunExcel();
            if (args.Length == 1 && args[0] == "--focus-workbooks") return MultiWorkbookTests.Run();
            if (args.Length == 1 && args[0] == "--focus-features")
            {
                try { FocusOptionsTests.Run(); FocusFeatureTests.Run(); ColdScrollTests.Run(); return 0; }
                catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            }
            if (args.Length == 4 && args[0] == "--startup-shell") return StartupTests.Shell(args[1], args[2], args[3]);
            if (args.Length == 2 && args[0] == "--gui-scroll-child") return ExcelDiagnostics.CheckGuiScroll(args[1]);
            if (args.Length == 1 && args[0] == "--gui-scroll-check") return StartupTests.CheckGuiScroll();
            if (args.Length == 2 && args[0] == "--gui-large-child") return ExcelDiagnostics.CheckGuiScroll(args[1], false, true);
            if (args.Length == 1 && args[0] == "--gui-large-check") return StartupTests.CheckGuiScroll(false, true);
            if (args.Length == 2 && args[0] == "--gui-workbook-check") return StartupTests.CheckGuiScroll(false, false, args[1]);
            if (args.Length == 2 && args[0] == "--gui-workbook-child")
                return ExcelDiagnostics.CheckGuiScroll(args[1], false, false, System.IO.File.ReadAllText(args[1] + ".workbook", System.Text.Encoding.UTF8),
                    System.IO.File.Exists(args[1] + ".cold"));
            if (args.Length == 2 && args[0] == "--gui-minimize-child") return ExcelDiagnostics.CheckGuiScroll(args[1], true);
            if (args.Length == 1 && args[0] == "--gui-minimize-check") return StartupTests.CheckGuiScroll(true);
            if (args.Length == 2 && args[0] == "--startup-child") return StartupTests.Child(args[1]);
            if (args.Length == 1 && args[0] == "--startup-check") return StartupTests.Run();
            if (args.Length == 1 && args[0] == "--launch-gui") return StartupTests.LaunchGui();
            if (args.Length == 1 && args[0] == "--excel-probe") return ExcelDiagnostics.Run();
            if (args.Length == 1 && args[0] == "--caret-probe") return ExcelDiagnostics.CaretProbe();
            if (args.Length == 1 && args[0] == "--release-geometry") return ReleaseGeometryTests.Run();
            if (args.Length == 1 && args[0] == "--scroll-continuity") return ScrollContinuityTests.Run();
            if (args.Length == 1 && args[0] == "--verify-running") return ExcelDiagnostics.VerifyRunning();
            if (args.Length == 1 && args[0] == "--verify-panel") return ExcelDiagnostics.VerifyPanel();
            if (args.Length == 1 && args[0] == "--recovery-check") return PerformanceTests.RecoveryCheck();
            if (args.Length == 1 && args[0] == "--load-check") return PerformanceTests.LoadCheck();
            if (args.Length == 1 && args[0] == "--interaction-load-check") return StartupTests.CheckInteractionLoad();
            if (args.Length == 2 && args[0] == "--interaction-load-child") return InteractionLoadTests.Run(args[1]);
            if (args.Length == 1 && args[0] == "--large-workbook-check") return PerformanceTests.LargeWorkbookCheck();
            if (args.Length == 1 && args[0] == "--moving-host") return WindowFollowTests.RunHost();
            if (args.Length == 1 && args[0] == "--host")
            {
                using (Surface surface = new Surface())
                {
                    Console.WriteLine(surface.Handle.ToInt64());
                    Console.Out.Flush();
                    Application.Run();
                }
                return 0;
            }
            if (args.Length == 1 && args[0] == "--profile")
            {
                IntPtr root = Native.FindVisibleExcel();
                if (root == IntPtr.Zero) { Console.WriteLine("No visible Excel for read-only profiling."); return 1; }
                Frame profileFrame = null;
                string profileLocation = null;
                System.Collections.Generic.List<double> discovery = new System.Collections.Generic.List<double>();
                for (int index = 0; index < 20; index++)
                {
                    System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
                    Native.FindVisibleExcel();
                    discovery.Add(clock.Elapsed.TotalMilliseconds);
                }
                discovery.Sort();
                Console.WriteLine("FindVisibleExcel median ms=" + discovery[discovery.Count / 2].ToString("F2"));
                using (ExcelConnection connection = new ExcelConnection(root))
                {
                    System.Collections.Generic.List<double> samples = new System.Collections.Generic.List<double>();
                    for (int index = 0; index < 21; index++)
                    {
                        string location;
                        System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
                        Frame read = connection.ReadFrame(out location);
                        profileFrame = read;
                        profileLocation = location;
                        double elapsed = clock.Elapsed.TotalMilliseconds;
                        if (read.Bands.Count == 0) throw new Exception("No frame from real Excel.");
                        if (index == 0)
                        {
                            Console.WriteLine("First ReadFrame ms=" + elapsed.ToString("F2"));
                            Console.WriteLine("Selection=" + location + "; segments=" + read.Bands.Count
                                + "; first rectangle=" + read.Bands[0].Cell);
                        }
                        else samples.Add(elapsed);
                    }
                    samples.Sort();
                    Console.WriteLine("Warm ReadFrame median ms=" + samples[samples.Count / 2].ToString("F2")
                        + "; max ms=" + samples[samples.Count - 1].ToString("F2"));
                    System.Diagnostics.Stopwatch cacheClock = System.Diagnostics.Stopwatch.StartNew();
                    connection.PrepareDragLayout(profileFrame);
                    Console.WriteLine("Drag layout ms=" + cacheClock.Elapsed.TotalMilliseconds.ToString("F2")
                        + "; ready=" + (connection.DragLayout != null && connection.DragLayout.SupportsPreview));
                    if (connection.DragLayout != null && connection.DragLayout.SupportsPreview)
                    {
                        Band first = profileFrame.Bands[0];
                        Point inside = new Point(first.Cell.Left + 2, first.Cell.Top + 2);
                        if (first.Clip.Contains(inside))
                        {
                            int row, column;
                            System.Text.RegularExpressions.Match coordinates = System.Text.RegularExpressions.Regex.Match(profileLocation, @"^R(\d+)C(\d+)");
                            Point screen = new Point(inside.X + profileFrame.Bounds.X, inside.Y + profileFrame.Bounds.Y);
                            Check(connection.DragLayout.TryCell(screen, out row, out column)
                                && row == Int32.Parse(coordinates.Groups[1].Value) && column == Int32.Parse(coordinates.Groups[2].Value),
                                "cached grid hit testing agrees with the real Excel selection's top-left cell");
                        }
                    }
                }
                using (System.Diagnostics.Process process = System.Diagnostics.Process.GetCurrentProcess())
                {
                    process.Refresh();
                    int handles = process.HandleCount;
                    bool valid = true;
                    for (int index = 0; index < 200; index++) valid &= Native.IsExcel(root);
                    process.Refresh();
                    Check(valid && process.HandleCount <= handles + 2, "direct Excel identity checks close their process handles");
                }
                profileFrame.Bounds = new Rectangle(-30000, -30000, profileFrame.Bounds.Width, profileFrame.Bounds.Height);
                using (Surface host = new Surface(profileFrame.Bounds))
                using (OverlayWindow overlay = new OverlayWindow())
                {
                    overlay.Render(profileFrame, host.Handle);
                    System.Collections.Generic.List<double> render = new System.Collections.Generic.List<double>();
                    for (int index = 0; index < 20; index++)
                    {
                        System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
                        overlay.Render(profileFrame, host.Handle);
                        Application.DoEvents();
                        render.Add(clock.Elapsed.TotalMilliseconds);
                    }
                    render.Sort();
                    Console.WriteLine("Warm Render median ms=" + render[render.Count / 2].ToString("F2")
                        + "; max ms=" + render[render.Count - 1].ToString("F2"));
                }
                return 0;
            }
            Frame frame = new Frame { Bounds = new Rectangle(61, 83, 240, 160) };
            frame.Bands.Add(new Band(new Rectangle(20, 20, 200, 120), new Rectangle(70, 60, 40, 20)));
            string originalLog = Log.FilePath;
            string temporaryLog = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "crosshair-smoke-" + Guid.NewGuid().ToString("N") + ".log");
            Log.FilePath = temporaryLog;
            try
            {
                GuiTests.Run();
                FocusOptionsTests.Run();
                FocusFeatureTests.Run();
                ViewportEdgeTests.RunNative();
                ColdScrollTests.Run();
                PerformanceTests.Run();
                StartupRecoveryTests.Run();
                NativeSelectionTests.Run();
                WindowFollowTests.Run();
                DragRenderTests.Run();
                CheckLiveAppearance();
                CheckDragPreview();
                CheckWholeSelectionHighlight();
                using (Bitmap image = OverlayWindow.Draw(frame))
                {
                    Check(image.GetPixel(30, 65).A > 0, "row is translucent");
                    Check(image.GetPixel(80, 30).A > 0, "column is translucent");
                    Check(image.GetPixel(80, 65).A == 0, "active cell remains transparent");
                    Check(image.GetPixel(30, 30).A == 0, "unrelated cell remains transparent");
                    Check(image.GetPixel(5, 65).A == 0, "row is clipped to worksheet pane");
                }
                Application.DoEvents(); // Settle activation messages from earlier modal/host tests.
                IntPtr foreground = Native.GetForegroundWindow();
                using (Surface host = new Surface())
                using (OverlayWindow overlay = new OverlayWindow())
                {
                    overlay.Render(frame, host.Handle);
                    Application.DoEvents(); // WM_PAINT is delivered by the real message loop.
                    Check(overlay.Visible, "first render explicitly shows overlay");
                    Check(overlay.PaintCount > 0, "native WM_PAINT fills the highlight surface");
                    CheckNativeRegion(overlay, frame);
                    Check(Above(overlay.Handle, host.Handle), "overlay is actually above its host (V4 regression)");
                    Check((GetWindowLong(overlay.Handle, -20) & 0x8) == 0, "overlay is not globally topmost");
                    Check(GetWindow(overlay.Handle, 4) == host.Handle, "overlay belongs to its host");
                    Native.Rect bounds;
                    Check(Native.GetWindowRect(overlay.Handle, out bounds)
                        && bounds.Left == 61 && bounds.Top == 83 && bounds.Right == 301 && bounds.Bottom == 243,
                        "layered window uses requested screen coordinates and size");
                    Check(Native.GetForegroundWindow() == foreground, "showing overlay does not steal focus; before="
                        + foreground + "; after=" + Native.GetForegroundWindow());
                    Check(SendMessage(overlay.Handle, 0x0084, IntPtr.Zero, IntPtr.Zero) == new IntPtr(-1),
                        "overlay hit test is transparent");
                    overlay.Hide();
                    Check(!overlay.Visible, "hide actually removes overlay");
                    overlay.Render(frame, host.Handle);
                    Check(overlay.Visible, "same cell can reappear after hide");
                    using (Surface covering = new Surface())
                    {
                        overlay.SynchronizeZOrder(host.Handle);
                        Check(Above(covering.Handle, overlay.Handle) && Above(overlay.Handle, host.Handle),
                            "covering window stays above overlay, and overlay stays above host");
                        Native.SetWindowPos(covering.Handle, new IntPtr(-1), 0, 0, 0, 0, 0x1 | 0x2 | 0x10);
                        overlay.SynchronizeZOrder(host.Handle);
                        Check((GetWindowLong(overlay.Handle, -20) & 0x8) == 0
                            && Above(covering.Handle, overlay.Handle) && Above(overlay.Handle, host.Handle),
                            "topmost covering window does not promote overlay to global topmost");
                        Native.SetWindowPos(covering.Handle, new IntPtr(-2), 0, 0, 0, 0, 0x1 | 0x2 | 0x10);
                        host.BringToTop();
                        overlay.SynchronizeZOrder(host.Handle);
                        Check(Above(overlay.Handle, host.Handle) && Above(host.Handle, covering.Handle),
                            "host returning to front keeps its overlay above it");
                    }
                    frame.Bounds = new Rectangle(-280, -180, 240, 160);
                    overlay.Render(frame, host.Handle);
                    Check(Native.GetWindowRect(overlay.Handle, out bounds) && bounds.Left == -280 && bounds.Top == -180,
                        "negative monitor coordinates are preserved");
                    overlay.Render(frame, host.Handle); // Warm up before measuring native handles.
                    uint before = GetGuiResources(System.Diagnostics.Process.GetCurrentProcess().Handle, 0);
                    for (int index = 0; index < 40; index++) overlay.Render(frame, host.Handle);
                    uint after = GetGuiResources(System.Diagnostics.Process.GetCurrentProcess().Handle, 0);
                    Check(after <= before + 2, "repeated renders release GDI resources");
                    Frame multiple = SelectionFrame(new Rectangle(50, 40, 40, 80));
                    multiple.Bounds = new Rectangle(-30000, -30000, 300, 200);
                    multiple.Bands.Add(new Band(new Rectangle(20, 20, 260, 160), new Rectangle(170, 80, 60, 60)));
                    overlay.Render(multiple, host.Handle);
                    CheckNativeRegion(overlay, multiple);
                    Frame whole = SelectionFrame(new Rectangle(-100, -100, 500, 500));
                    whole.Bounds = new Rectangle(-30000, -30000, 300, 200);
                    overlay.Render(whole, host.Handle);
                    CheckNativeRegion(overlay, whole);
                    using (Surface nextHost = new Surface())
                    {
                        overlay.Render(frame, nextHost.Handle);
                        Check(GetWindow(overlay.Handle, 4) == nextHost.Handle && Above(overlay.Handle, nextHost.Handle),
                            "switching hosts updates ownership and keeps highlight above new host");
                    }
                }
                System.Diagnostics.ProcessStartInfo childInfo = new System.Diagnostics.ProcessStartInfo(
                    System.Reflection.Assembly.GetExecutingAssembly().Location, "--host");
                childInfo.UseShellExecute = false;
                childInfo.CreateNoWindow = true;
                childInfo.RedirectStandardOutput = true;
                using (System.Diagnostics.Process child = System.Diagnostics.Process.Start(childInfo))
                {
                    try
                    {
                        System.Threading.Tasks.Task<string> ready = child.StandardOutput.ReadLineAsync();
                        if (!ready.Wait(5000)) throw new TimeoutException("Separate host process did not become ready.");
                        IntPtr externalHost = new IntPtr(Int64.Parse(ready.Result));
                        using (OverlayWindow overlay = new OverlayWindow())
                        {
                            overlay.Render(frame, externalHost);
                            Check(GetWindow(overlay.Handle, 4) == externalHost && Above(overlay.Handle, externalHost),
                                "ownership and overlay order work with host in a separate process");
                            using (Surface covering = new Surface())
                            {
                                overlay.SynchronizeZOrder(externalHost);
                                Check(Above(covering.Handle, overlay.Handle) && Above(overlay.Handle, externalHost),
                                    "separate-process host remains below highlight and covering window");
                            }
                        }
                    }
                    finally { if (!child.HasExited) { child.Kill(); child.WaitForExit(5000); } }
                }
                int toggles = 0;
                using (HotkeyWindow hotkey = new HotkeyWindow(delegate { toggles++; }))
                {
                    hotkey.Register();
                    SendMessage(hotkey.Handle, Native.WM_HOTKEY, new IntPtr(1), IntPtr.Zero);
                    SendMessage(hotkey.Handle, Native.WM_HOTKEY, new IntPtr(1), IntPtr.Zero);
                    Check(toggles == 2, "hotkey messages reach toggle callback");
                }
                int immediateRefreshes = 0;
                using (HotkeyWindow refreshHost = new HotkeyWindow(delegate { }, delegate { immediateRefreshes++; }))
                {
                    for (int index = 0; index < 100; index++) refreshHost.RequestRefresh();
                    Application.DoEvents();
                    Check(immediateRefreshes == 1, "selection refresh messages are immediate and coalesced");
                    refreshHost.RequestRefresh();
                    Application.DoEvents();
                    Check(immediateRefreshes == 2, "a later selection can immediately schedule another refresh");
                }
                Check(ExcelBusy.IsTemporary(new COMException("Excel updating", unchecked((int)0x800AC472)))
                    && ExcelBusy.IsTemporary(new COMException("Call rejected", unchecked((int)0x80010001)))
                    && ExcelBusy.IsTemporary(new COMException("Retry later", unchecked((int)0x8001010A))),
                    "Excel update and temporary call rejections use quick recovery");
                Check(!ExcelBusy.IsTemporary(new COMException("Disconnected", unchecked((int)0x80010108)))
                    && !ExcelBusy.IsTemporary(new InvalidOperationException("Missing grid")),
                    "disconnected Excel and missing grid still require full recovery");
                CheckMessageLoopWithPausedConsole();
                Console.WriteLine("PASS: smoke checks finished; all test windows disposed.");
                return 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            finally
            {
                Log.FilePath = originalLog;
                if (System.IO.File.Exists(temporaryLog)) System.IO.File.Delete(temporaryLog);
            }
        }
    }
}
