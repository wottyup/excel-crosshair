using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using System.IO;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelCrosshair
{
    internal static class MultiWorkbookTests
    {
        [DllImport("user32.dll")]
        private static extern bool GetLayeredWindowAttributes(IntPtr window, out uint key, out byte alpha, out uint flags);
        [DllImport("user32.dll")]
        private static extern uint MapVirtualKey(uint code, uint kind);

        private sealed class View
        {
            internal Excel.Workbook Book;
            internal Excel.Sheets Sheets;
            internal Excel.Worksheet Sheet;
            internal Excel.Windows Windows;
            internal Excel.Window Window;
            internal IntPtr Root;
            internal bool Closed;

            internal void Close()
            {
                if (Closed || Book == null) return;
                Book.Close(false); Closed = true;
            }
            internal void Release()
            {
                ReleaseOne(Window); Window = null; ReleaseOne(Windows); Windows = null;
                ReleaseOne(Sheet); Sheet = null; ReleaseOne(Sheets); Sheets = null;
                ReleaseOne(Book); Book = null;
            }
        }

        private sealed class OwnedExcel : IDisposable
        {
            internal Excel.Application App;
            private Excel.Workbooks _books;
            private readonly List<View> _views = new List<View>();
            private readonly HashSet<uint> _protected;
            private DateTime _created;
            internal uint ProcessId;
            internal bool CleanupSucceeded { get; private set; }
            private bool _owned;

            internal OwnedExcel(HashSet<uint> protectedProcesses)
            {
                _protected = new HashSet<uint>(protectedProcesses);
                try
                {
                    App = new Excel.Application();
                    uint process;
                    if (Native.GetWindowThreadProcessId(new IntPtr(App.Hwnd), out process) == 0
                        || process == 0 || _protected.Contains(process))
                        throw new Exception("A new isolated Excel process is required; an existing process will not be changed or quit.");
                    ProcessId = process; _owned = true;
                    using (Process current = Process.GetProcessById((int)process)) _created = current.StartTime.ToUniversalTime();
                    App.Visible = false; App.DisplayAlerts = false;
                    _books = App.Workbooks;
                }
                catch { Dispose(); throw; }
            }

            internal View AddBook(string address, int left)
            {
                View view = new View(); _views.Add(view);
                view.Book = _books.Add(); view.Sheets = view.Book.Worksheets;
                view.Sheet = (Excel.Worksheet)view.Sheets[1];
                view.Windows = view.Book.Windows; view.Window = view.Windows[1];
                view.Window.WindowState = Excel.XlWindowState.xlNormal;
                view.Window.Left = left; view.Window.Top = 0;
                view.Window.Width = 700; view.Window.Height = 500; view.Window.Zoom = 100;
                view.Root = new IntPtr(view.Window.Hwnd);
                uint process;
                Check(Native.GetWindowThreadProcessId(view.Root, out process) != 0 && process == ProcessId,
                    "the workbook window belongs to this test's new Excel process");
                Check(Native.SetWindowPos(view.Root, IntPtr.Zero, left, 0, 0, 0, 0x1 | 0x4 | 0x10 | 0x200),
                    "the owned workbook is positioned offscreen without activation");
                Select(view, address);
                Native.ShowWindow(view.Root, 4); // SW_SHOWNOACTIVATE; all test windows remain offscreen.
                Native.Rect placed;
                Check(Native.GetWindowRect(view.Root, out placed) && placed.Right < 0,
                    "the isolated workbook remains entirely outside the visible desktop");
                return view;
            }

            internal View OpenReadOnly(string path)
            {
                View view = new View(); _views.Add(view);
                IntPtr initial = new IntPtr(App.Hwnd);
                Native.SetWindowPos(initial, IntPtr.Zero, -20000, 0, 900, 650, 0x4 | 0x10 | 0x200);
                App.Visible = true;
                view.Book = _books.Open(path, UpdateLinks: 0, ReadOnly: true,
                    IgnoreReadOnlyRecommended: true, AddToMru: false);
                Check(view.Book.ReadOnly, "the large-workbook startup test opens the supplied file read-only");
                view.Sheets = view.Book.Worksheets; view.Sheet = (Excel.Worksheet)view.Sheets[1];
                view.Windows = view.Book.Windows; view.Window = view.Windows[1];
                view.Root = new IntPtr(view.Window.Hwnd);
                Native.SetWindowPos(view.Root, IntPtr.Zero, -20000, 0, 900, 650, 0x4 | 0x10 | 0x200);
                return view;
            }

            internal void AbortTimedOutTest()
            {
                if (!_owned || ProcessId == 0 || _protected.Contains(ProcessId)) return;
                try
                {
                    using (Process process = Process.GetProcessById((int)ProcessId))
                        if (process.ProcessName == "EXCEL" && process.StartTime.ToUniversalTime() == _created)
                            process.Kill();
                }
                catch (ArgumentException) { }
            }

            public void Dispose()
            {
                if (_owned)
                    foreach (View view in _views)
                    {
                        TryEscape(view);
                        try { view.Close(); }
                        catch (Exception error) { Console.WriteLine("[MultiWorkbook] Unsaved close deferred: " + error.Message); }
                    }
                if (_owned && App != null)
                {
                    try { App.Quit(); }
                    catch (Exception error) { Console.WriteLine("[MultiWorkbook] Owned Excel quit deferred: " + error.Message); }
                }
                foreach (View view in _views) view.Release();
                _views.Clear(); ReleaseOne(_books); _books = null; ReleaseOne(App); App = null;
                if (!_owned || ProcessId == 0 || _protected.Contains(ProcessId)) { CleanupSucceeded = true; return; }
                try
                {
                    using (Process residual = Process.GetProcessById((int)ProcessId))
                    {
                        if (residual.WaitForExit(1200)) CleanupSucceeded = true;
                        else if (String.Equals(residual.ProcessName, "EXCEL", StringComparison.OrdinalIgnoreCase)
                            && residual.StartTime.ToUniversalTime() == _created)
                        {
                            Console.WriteLine("[MultiWorkbook] Cleaning only owned residual Excel pid=" + ProcessId);
                            residual.Kill();
                            CleanupSucceeded = residual.WaitForExit(1500);
                            if (!CleanupSucceeded) Console.WriteLine("FAIL: owned process has not exited: " + ProcessId);
                        }
                        else CleanupSucceeded = true; // The recorded process exited and its PID was reused.
                    }
                }
                catch (ArgumentException) { CleanupSucceeded = true; }
                catch (Exception error) { Console.WriteLine("[MultiWorkbook] Owned process cleanup: " + error.Message); }
                _owned = false;
            }
        }

        private static void ReleaseOne(object value)
        {
            try { Native.Release(value); }
            catch (InvalidComObjectException) { }
            catch (COMException error) { Console.WriteLine("[MultiWorkbook] COM release: " + error.Message); }
        }
        private static void Check(bool condition, string description)
        {
            if (!condition) throw new Exception("FAIL: " + description);
            Console.WriteLine("PASS: " + description);
        }
        private static void Pump(int milliseconds)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (clock.ElapsedMilliseconds < milliseconds) { Application.DoEvents(); Thread.Sleep(4); }
        }
        private static bool Await(Func<bool> condition, int milliseconds)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (clock.ElapsedMilliseconds < milliseconds)
            {
                if (condition()) return true;
                Pump(8);
            }
            return condition();
        }
        private static void Select(View view, string address)
        {
            IntPtr before = Native.GetForegroundWindow();
            view.Window.Activate();
            Excel.Range range = view.Sheet.get_Range(address);
            try { range.Select(); } finally { ReleaseOne(range); }
            IntPtr after = Native.GetForegroundWindow();
            if (before != after)
                Console.WriteLine("[MultiWorkbook] Owned offscreen activation changed foreground " + before + " -> " + after);
        }
        private static Frame Expected(View view)
        {
            using (ExcelConnection reference = new ExcelConnection(view.Root))
            {
                string location;
                Frame frame = reference.ReadFrame(out location);
                if (frame.Bands.Count == 0 || frame.PaneClips.Count != 1)
                    throw new Exception("Expected an ordinary single-pane fixture, hwnd=" + view.Root + "; " + location);
                return frame;
            }
        }
        private static bool Matches(CrosshairContext engine, Frame expected, HighlightAppearance appearance)
        {
            if (engine == null || !engine.OverlayVisible || engine.OverlayHandle == IntPtr.Zero) return false;
            Native.Rect bounds;
            return Native.GetWindowRect(engine.OverlayHandle, out bounds)
                && Rectangle.FromLTRB(bounds.Left, bounds.Top, bounds.Right, bounds.Bottom) == expected.Bounds
                && NativeSelectionTests.Matches(engine.OverlayHandle, expected, 1, appearance);
        }
        private static string Describe(CrosshairContext engine, Frame expected)
        {
            return "status=" + (engine == null ? "no engine" : engine.StatusText)
                + "; connected=" + (engine != null && engine.Connected)
                + "; visible=" + (engine != null && engine.OverlayVisible)
                + "; reads=" + (engine == null ? 0 : engine.ComReadCount)
                + "; expected=" + (expected == null ? "not read" : expected.Bands[0].Cell.ToString())
                + "; last=" + (engine == null || engine.LastFrame == null || engine.LastFrame.Bands.Count == 0
                    ? "none" : engine.LastFrame.Bands[0].Cell.ToString());
        }
        private static void MatchWithin(CrosshairContext engine, Frame expected, HighlightAppearance appearance, string description, int milliseconds = 1500)
        {
            Stopwatch clock = Stopwatch.StartNew();
            bool aligned = Await(delegate { return Matches(engine, expected, appearance); }, milliseconds);
            Check(aligned, description + "; elapsed=" + clock.ElapsedMilliseconds + "ms; " + Describe(engine, expected));
        }
        private static void CheckOpacity(CrosshairContext engine, HighlightAppearance appearance)
        {
            uint key, flags; byte alpha;
            Check(GetLayeredWindowAttributes(engine.OverlayHandle, out key, out alpha, out flags)
                && (flags & 2) != 0 && alpha == appearance.EffectiveAlpha,
                "the shared profile applies the effective native opacity, hwnd=" + engine.OverlayHandle);
        }

        private static bool Editor(View view, out Rectangle rectangle)
        {
            rectangle = Rectangle.Empty;
            uint process;
            uint thread = Native.GetWindowThreadProcessId(view.Root, out process);
            MouseNative.GuiInfo info = new MouseNative.GuiInfo { Size = (uint)Marshal.SizeOf(typeof(MouseNative.GuiInfo)) };
            if (thread == 0 || !MouseNative.GetGUIThreadInfo(thread, ref info) || !Native.IsWindow(info.Focus)
                || !Native.IsWindowVisible(info.Focus) || Native.ClassName(info.Focus) != "EXCEL6"
                || Native.GetAncestor(info.Focus, 2) != view.Root) return false;
            uint focusedProcess;
            Native.GetWindowThreadProcessId(info.Focus, out focusedProcess);
            if (focusedProcess != process) return false;
            IntPtr grid = Native.FindGrid(view.Root);
            if (grid == IntPtr.Zero) return false;
            try { rectangle = Rectangle.Intersect(Native.ClientBounds(grid), Native.ClientBounds(info.Focus)); }
            catch (InvalidOperationException) { return false; }
            return rectangle.Width > 0 && rectangle.Height > 0;
        }
        private static bool PostKey(IntPtr window, uint key)
        {
            if (!Native.IsWindow(window)) return false;
            uint scan = MapVirtualKey(key, 0);
            int down = 1 | (int)(scan << 16), up = down | unchecked((int)0xC0000000);
            return Native.PostMessage(window, 0x100, new IntPtr(key), new IntPtr(down))
                && Native.PostMessage(window, 0x101, new IntPtr(key), new IntPtr(up));
        }
        private static void TryEscape(View view)
        {
            if (view.Root == IntPtr.Zero || !Native.IsWindow(view.Root)) return;
            uint process;
            uint thread = Native.GetWindowThreadProcessId(view.Root, out process);
            MouseNative.GuiInfo info = new MouseNative.GuiInfo { Size = (uint)Marshal.SizeOf(typeof(MouseNative.GuiInfo)) };
            if (MouseNative.GetGUIThreadInfo(thread, ref info) && Native.ClassName(info.Focus) == "EXCEL6"
                && Native.GetAncestor(info.Focus, 2) == view.Root) PostKey(info.Focus, 0x1B);
            IntPtr grid = Native.FindGrid(view.Root);
            if (grid != IntPtr.Zero) PostKey(grid, 0x1B);
        }
        private static void CheckEditing(WorkbookManager manager, View view, CrosshairContext engine)
        {
            HighlightAppearance appearance = new HighlightAppearance(Color.FromArgb(62, 147, 96), 88,
                FocusShape.Cross, FocusStyle.WideStripe, 2, false, true);
            manager.SetAppearance(appearance);
            Select(view, "F6"); Frame normal = Expected(view);
            MatchWithin(engine, normal, appearance, "editing fixture starts from its own authoritative cell");
            IntPtr grid = Native.FindGrid(view.Root);
            Rectangle edit = Rectangle.Empty;
            long readsDuringEdit = -1;
            try
            {
                if (grid == IntPtr.Zero || !PostKey(grid, 0x71)
                    || !Await(delegate { return Editor(view, out edit); }, 650))
                {
                    Console.WriteLine("SKIP: owned EXCEL7 PostMessage(F2) did not expose an inline EXCEL6 editor; no global input was used.");
                    return;
                }
                readsDuringEdit = engine.ComReadCount;
                Frame displayed = engine.LastFrame.CopyAt(Native.ClientBounds(grid));
                edit.Offset(-displayed.Bounds.X, -displayed.Bounds.Y); displayed.EditingRegion = edit;
                MatchWithin(engine, displayed, appearance, "actual EXCEL6 editing area is highlighted by native pixels", 600);
                Pump(220);
                Rectangle stillEditing;
                Check(Editor(view, out stillEditing) && engine.ComReadCount == readsDuringEdit && engine.LastFrame.EditingRegion.IsEmpty,
                    "actual editing neither reads Excel COM geometry nor contaminates the committed selection");
                manager.SetEnabled(false);
                Check(!engine.OverlayVisible && !engine.Editing, "pausing a real editor clears its overlay and active editing tracker");
                manager.SetEnabled(true);
                MatchWithin(engine, displayed, appearance, "enabling during a real edit restores its native pixels", 300);
                Check(engine.Editing && engine.ComReadCount == readsDuringEdit,
                    "editing pause and resume do not require a COM read or ending the edit");
            }
            finally { TryEscape(view); Pump(80); }
            Check(Await(delegate { Rectangle ignored; return !Editor(view, out ignored); }, 800),
                "owned PostMessage(Escape) leaves the real editor");
            Frame committed = Expected(view);
            MatchWithin(engine, committed, appearance, "leaving actual editing restores the authoritative selection");
            Check(engine.ComReadCount > readsDuringEdit, "leaving actual editing performs an authoritative correction");
        }

        private static void CheckColdScroll(WorkbookManager manager, View view)
        {
            manager.SetEnabled(false);
            view.Window.Activate(); view.Window.Height = 800; view.Window.Width = 1400; view.Window.Zoom = 115;
            foreach (string column in new[] { "A:A", "C:C", "F:F", "P:P", "Z:Z", "AN:AN" })
            {
                Excel.Range sized = view.Sheet.get_Range(column);
                try { sized.ColumnWidth = column[0] % 2 == 0 ? 19 : 7; } finally { ReleaseOne(sized); }
            }
            Select(view, "D23"); view.Window.ScrollRow = 1; view.Window.ScrollColumn = 16;
            bool busy = false;
            using (CrosshairContext engine = new CrosshairContext(false, isBusy: delegate { return busy; }, fixedRoot: view.Root))
            {
                Check(Await(delegate { return engine.LastFrame != null && engine.OverlayVisible; }, 3000),
                    "cold scrolling obtains one real offscreen-cell frame before warming caches");
                busy = true;
                Frame basis = engine.LastFrame;
                Check(basis.NativeViewport != null && basis.Bands[0].LastColumn == 4 && engine.NativeMetricBatchCount == 0,
                    "the cold fixture has real scrollbar calibration and selection indices with zero metric batches");
                Action notify = (Action)Delegate.CreateDelegate(typeof(Action), engine, typeof(CrosshairContext).GetMethod(
                    "RequestViewportRead", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance));
                int hides = engine.OverlayHideCount;
                long metrics = engine.NativeMetricBatchCount;
                Frame row = basis.CopyAt(basis.Bounds);
                foreach (Band band in row.Bands) band.Cell.X = band.Clip.Left - band.Cell.Width - 1;
                foreach (int column in new[] { 24, 48, 32, 16 })
                {
                    view.Window.ScrollColumn = column;
                    notify(); notify(); notify(); // The production wheel/value/caret notification route.
                    System.Threading.Thread.Sleep(400); // Deliberately withhold the publishing thread and all COM updates.
                    Check(engine.OverlayVisible && engine.OverlayHideCount == hides
                        && NativeSelectionTests.Matches(engine.OverlayHandle, row, 1),
                        "real Excel cold-scroll row stays aligned while its publisher is blocked for 400ms; column=" + column);
                }
                Check(engine.NativeMetricBatchCount == metrics && !engine.LastFrame.PartialViewport,
                    "native cold-scroll display needs no cache work and does not replace authoritative workbook geometry");
                busy = false; view.Window.ScrollColumn = 1; notify();
                Frame expected = Expected(view);
                MatchWithin(engine, expected, HighlightAppearance.Default, "returning from cold scrolling restores the whole cross", 1200);
                Check(engine.OverlayHideCount == hides, "cold horizontal reversals and return create no Hide calls");
            }
            view.Window.ScrollRow = 1; view.Window.ScrollColumn = 1;
            busy = false;
            using (CrosshairContext engine = new CrosshairContext(false, isBusy: delegate { return busy; }, fixedRoot: view.Root))
            {
                Check(Await(delegate { return engine.LastFrame != null && engine.OverlayVisible; }, 3000),
                    "cold vertical scrolling starts from a newly connected real worksheet");
                busy = true; Frame basis = engine.LastFrame;
                Check(basis.NativeViewport != null && basis.Bands[0].LastRow == 23 && engine.NativeMetricBatchCount == 0,
                    "the cold vertical fixture has actual selection row indices and zero metric batches");
                int hides = engine.OverlayHideCount;
                Action notify = (Action)Delegate.CreateDelegate(typeof(Action), engine, typeof(CrosshairContext).GetMethod(
                    "RequestViewportRead", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance));
                foreach (int row in new[] { 32, 48, 96, 32, 1 })
                {
                    view.Window.ScrollRow = row; notify();
                    Frame expected = basis.CopyAt(basis.Bounds);
                    if (row > 23) foreach (Band band in expected.Bands) band.Cell.Y = band.Clip.Top - band.Cell.Height - 1;
                    Thread.Sleep(400);
                    Check(engine.OverlayVisible && engine.OverlayHideCount == hides
                        && NativeSelectionTests.Matches(engine.OverlayHandle, expected, 1),
                        "real Excel vertical cold scroll follows with the publisher blocked for 400ms; row=" + row);
                }
                Check(engine.NativeMetricBatchCount == 0 && !engine.LastFrame.PartialViewport,
                    "vertical cold-scroll continuity does not require COM cache work or alter confirmed selection geometry");
            }
            Point? nativePosition = null;
            using (ExcelConnection recovery = new ExcelConnection(view.Root, nativeBars: new NativeScrollBars(delegate { return nativePosition; })))
            {
                string location;
                Frame seed = recovery.ReadFrame(out location);
                Check(seed.NativeViewport != null && seed.NativeSample == null,
                    "a temporary native read failure preserves coordinate calibration without granting a fresh position sample");
                nativePosition = seed.NativeViewport.First;
                Frame restored = recovery.TryReadViewport(seed, out location);
                Check(restored != null && restored.NativeViewport != null && restored.NativeSample != null,
                    "native scrollbar recovery restores the fast projection instead of latching into geometry-unavailable");
                Frame missing = seed.CopyAt(seed.Bounds); missing.NativeViewport = null;
                Check(recovery.TryReadViewport(missing, out location) == null,
                    "an actually missing single-pane calibration requests a full read instead of propagating null geometry");
            }
        }

        internal static int RunProgramFirst(string workbookPath)
        {
            if (!File.Exists(workbookPath)) throw new FileNotFoundException("The read-only test workbook was not found.", workbookPath);
            FileInfo original = new FileInfo(workbookPath);
            long originalLength = original.Length; DateTime originalWrite = original.LastWriteTimeUtc;
            HashSet<uint> existing = new HashSet<uint>();
            foreach (Process process in Process.GetProcessesByName("EXCEL"))
                using (process) existing.Add((uint)process.Id);
            OwnedExcel owned = null; View view = null; Exception failure = null;
            int ownedPid = 0, timedOut = 0;
            long loadMs = 0;
            using (ManualResetEvent loaded = new ManualResetEvent(false))
            using (ManualResetEvent finish = new ManualResetEvent(false))
            using (ManualResetEvent done = new ManualResetEvent(false))
            using (ApplicationContext loop = new ApplicationContext())
            {
                List<IntPtr> roots = new List<IntPtr>();
                using (WorkbookManager manager = new WorkbookManager(false, delegate
                {
                    Dictionary<IntPtr, uint> result = new Dictionary<IntPtr, uint>();
                    uint permitted = (uint)Interlocked.CompareExchange(ref ownedPid, 0, 0);
                    if (permitted != 0) Native.EnumWindows(delegate(IntPtr window, IntPtr unused)
                    {
                        uint pid;
                        if (Native.GetWindowThreadProcessId(window, out pid) != 0 && pid == permitted
                            && Native.ClassName(window) == "XLMAIN" && Native.IsWindowVisible(window)) result[window] = pid;
                        return true;
                    }, IntPtr.Zero);
                    roots = new List<IntPtr>(result.Keys); return result;
                }))
                {
                    Thread loader = new Thread(delegate()
                    {
                        try
                        {
                            owned = new OwnedExcel(existing);
                            Interlocked.Exchange(ref ownedPid, (int)owned.ProcessId);
                            Stopwatch opening = Stopwatch.StartNew();
                            view = owned.OpenReadOnly(workbookPath);
                            loadMs = opening.ElapsedMilliseconds;
                        }
                        catch (Exception error) { failure = error; }
                        finally { loaded.Set(); }
                        finish.WaitOne();
                        try { if (owned != null) owned.Dispose(); }
                        catch (Exception error) { failure = failure ?? error; }
                    }) { IsBackground = true, Name = "Owned read-only workbook loader" };
                    loader.SetApartmentState(ApartmentState.STA);
                    Thread watchdog = new Thread(delegate()
                    {
                        if (done.WaitOne(120000)) return;
                        Interlocked.Exchange(ref timedOut, 1);
                        if (owned != null) owned.AbortTimedOutTest();
                    }) { IsBackground = true, Name = "Owned startup test timeout" };
                    Stopwatch total = Stopwatch.StartNew();
                    long previousTick = 0, maximumGap = 0, visibleSince = -1;
                    bool visible = false;
                    using (System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer { Interval = 50 })
                    {
                        timer.Tick += delegate
                        {
                            long elapsed = total.ElapsedMilliseconds;
                            maximumGap = Math.Max(maximumGap, elapsed - previousTick); previousTick = elapsed;
                            if (Interlocked.CompareExchange(ref timedOut, 0, 0) != 0 || (loaded.WaitOne(0) && failure != null))
                            { timer.Stop(); loop.ExitThread(); return; }
                            if (!loaded.WaitOne(0)) return;
                            foreach (IntPtr root in roots)
                            {
                                CrosshairContext engine = manager.EngineFor(root);
                                if (engine != null && engine.OverlayVisible && engine.LastFrame != null) visible = true;
                            }
                            if (visible && visibleSince < 0) visibleSince = elapsed;
                            if ((visibleSince >= 0 && elapsed - visibleSince >= 2000) || elapsed > 110000)
                            { timer.Stop(); loop.ExitThread(); }
                        };
                        try
                        {
                            Check(manager.SessionCount == 0, "the crosshair manager is running before the test Excel process exists");
                            timer.Start(); watchdog.Start(); loader.Start(); Application.Run(loop);
                            if (failure != null) throw failure;
                            Check(Interlocked.CompareExchange(ref timedOut, 0, 0) == 0 && visible,
                                "starting the crosshair before opening the real large workbook connects and renders without exiting");
                            Console.WriteLine("[ProgramFirst] bytes=" + originalLength + "; loadMs=" + loadMs
                                + "; maxGuiGapMs=" + maximumGap + "; ownedPid=" + ownedPid + "; protectedExisting=" + existing.Count);
                            Check(maximumGap < 1000, "initial workbook loading does not block the crosshair GUI for a second");
                        }
                        finally
                        {
                            timer.Stop(); manager.Dispose(); finish.Set();
                            if (!loader.Join(15000) && owned != null) owned.AbortTimedOutTest();
                            if (!loader.Join(3000)) throw new Exception("The owned workbook loader did not terminate.");
                            done.Set(); watchdog.Join(1000);
                        }
                    }
                }
            }
            Check(owned != null && owned.CleanupSucceeded, "only the startup test's owned Excel process was closed");
            original.Refresh();
            Check(original.Length == originalLength && original.LastWriteTimeUtc == originalWrite,
                "the supplied workbook remains unchanged after the read-only startup test");
            return 0;
        }

        internal static int Run()
        {
            HashSet<uint> existing = new HashSet<uint>();
            foreach (Process process in Process.GetProcessesByName("EXCEL")) using (process) existing.Add((uint)process.Id);
            IntPtr initialForeground = Native.GetForegroundWindow();
            OwnedExcel first = null, third = null; WorkbookManager manager = null;
            int result = 1;
            try
            {
                first = new OwnedExcel(existing);
                View a = first.AddBook("D8:F12", -20000), b = first.AddBook("H14:K18", -19000);
                Check(a.Root != b.Root, "two unsaved workbooks expose distinct roots in the same new Excel process");
                Dictionary<IntPtr, uint> allowed = new Dictionary<IntPtr, uint>();
                allowed.Add(a.Root, first.ProcessId); allowed.Add(b.Root, first.ProcessId);
                manager = new WorkbookManager(false, delegate
                {
                    Dictionary<IntPtr, uint> discovered = new Dictionary<IntPtr, uint>();
                    foreach (KeyValuePair<IntPtr, uint> pair in new Dictionary<IntPtr, uint>(allowed))
                        if (Native.IsWindow(pair.Key) && Native.IsWindowVisible(pair.Key)) discovered.Add(pair.Key, pair.Value);
                    return discovered;
                });
                HighlightAppearance profile = new HighlightAppearance(Color.FromArgb(55, 129, 144), 92,
                    FocusShape.Horizontal, FocusStyle.Hollow, 2);
                manager.SetAppearance(profile);
                Check(Await(delegate
                {
                    CrosshairContext x = manager.EngineFor(a.Root), y = manager.EngineFor(b.Root);
                    return manager.SessionCount == 2 && x != null && y != null && x.Connected && y.Connected
                        && x.OverlayVisible && y.OverlayVisible;
                }, 3000), "the manager connects only the two allowed offscreen workbooks within 3000ms; A: "
                    + Describe(manager.EngineFor(a.Root), null) + "; B: " + Describe(manager.EngineFor(b.Root), null));
                CrosshairContext engineA = manager.EngineFor(a.Root), engineB = manager.EngineFor(b.Root);
                Check(!Object.ReferenceEquals(engineA, engineB) && !manager.HotkeyAvailable
                    && !engineA.HotkeyAvailable && !engineB.HotkeyAvailable,
                    "workbooks have separate fixed engines and this isolated test claims no global F9");
                Frame expectedA = Expected(a), expectedB = Expected(b);
                MatchWithin(engineA, expectedA, profile, "workbook A has the horizontal hollow profile");
                MatchWithin(engineB, expectedB, profile, "workbook B independently has the horizontal hollow profile");
                Check(Native.GetWindow(engineA.OverlayHandle, 4) == a.Root && Native.GetWindow(engineB.OverlayHandle, 4) == b.Root,
                    "each native overlay belongs to its own workbook root");
                Select(a, "B6:D9"); expectedA = Expected(a);
                bool siblingStayed = true;
                Check(Await(delegate
                {
                    siblingStayed &= Matches(engineB, expectedB, profile);
                    return Matches(engineA, expectedA, profile);
                }, 1500) && siblingStayed && Matches(engineB, expectedB, profile),
                    "changing A does not move or hide B's independent highlighted area; " + Describe(engineA, expectedA));

                long readsA = engineA.ComReadCount, readsB = engineB.ComReadCount;
                profile = new HighlightAppearance(Color.FromArgb(222, 127, 47), 111,
                    FocusShape.Vertical, FocusStyle.Line, 3);
                manager.SetAppearance(profile);
                Check(Matches(engineA, expectedA, profile) && Matches(engineB, expectedB, profile)
                    && engineA.ComReadCount == readsA && engineB.ComReadCount == readsB,
                    "one appearance change immediately updates both native regions without COM geometry");
                CheckOpacity(engineA, profile); CheckOpacity(engineB, profile);
                readsA = engineA.ComReadCount; readsB = engineB.ComReadCount;
                manager.SetEnabled(false);
                Check(!engineA.OverlayVisible && !engineB.OverlayVisible
                    && engineA.ComReadCount == readsA && engineB.ComReadCount == readsB,
                    "one pause immediately hides both overlays without reading COM geometry");
                Pump(180);
                Check(engineA.ComReadCount == readsA && engineB.ComReadCount == readsB,
                    "paused workbook engines do not poll Excel geometry");
                manager.SetEnabled(true);
                MatchWithin(engineA, expectedA, profile, "enabling resumes A with its budgeted geometry read");
                MatchWithin(engineB, expectedB, profile, "enabling resumes B with its budgeted geometry read");

                long connectionsA = engineA.ConnectionCount;
                Native.ShowWindow(a.Root, 6);
                Check(Await(delegate { return Native.IsIconic(a.Root) && !engineA.OverlayVisible; }, 450),
                    "minimizing A promptly hides only its overlay");
                Pump(750);
                Check(Native.IsIconic(a.Root) && manager.SessionCount == 2
                    && Object.ReferenceEquals(manager.EngineFor(a.Root), engineA) && engineA.ConnectionCount == connectionsA,
                    "discovery keeps the minimized session and connection without restoring Excel");
                Native.ShowWindow(a.Root, 9);
                expectedA = Expected(a);
                MatchWithin(engineA, expectedA, profile, "manual restoration returns A's aligned highlight");
                Check(engineA.ConnectionCount == connectionsA, "manual restoration reuses A's original connection");

                HashSet<uint> protectedForThird = new HashSet<uint>(existing); protectedForThird.Add(first.ProcessId);
                third = new OwnedExcel(protectedForThird);
                View c = third.AddBook("C5:E8", -18000); allowed.Add(c.Root, third.ProcessId);
                Check(Await(delegate
                {
                    CrosshairContext value = manager.EngineFor(c.Root);
                    return manager.SessionCount == 3 && value != null && value.Connected && value.OverlayVisible;
                }, 3000), "a separate newly created Excel process joins the same manager; " + Describe(manager.EngineFor(c.Root), null));
                CrosshairContext engineC = manager.EngineFor(c.Root); Frame expectedC = Expected(c);
                MatchWithin(engineC, expectedC, profile, "a newly discovered workbook inherits the current full profile");
                using (IDisposable blocked = ExcelComGate.TryEnter(a.Root))
                {
                    Check(blocked != null, "the test owns process A's shared COM gate");
                    using (IDisposable nested = ExcelComGate.TryEnter(b.Root))
                        Check(nested == null, "a sibling workbook cannot reenter the same process COM gate");
                    readsA = engineA.ComReadCount; readsB = engineB.ComReadCount;
                    long readsC = engineC.ComReadCount;
                    Select(a, "H10:J13"); expectedA = Expected(a);
                    Select(c, "K12:M16"); expectedC = Expected(c);
                    Check(Await(delegate { return engineC.ComReadCount > readsC && Matches(engineC, expectedC, profile); }, 1500),
                        "process C still reads and follows while process A's COM gate is held; " + Describe(engineC, expectedC));
                    Check(engineA.ComReadCount == readsA && engineB.ComReadCount == readsB,
                        "both process A workbook engines defer COM while their shared gate is held");
                }
                MatchWithin(engineA, expectedA, profile, "A recovers after its shared COM gate is released");

                IntPtr releasedOverlay = engineB.OverlayHandle;
                allowed.Remove(b.Root); b.Close();
                Check(Await(delegate
                {
                    return !Native.IsWindow(b.Root) && manager.SessionCount == 2 && manager.EngineFor(b.Root) == null
                        && !Native.IsWindow(releasedOverlay) && engineB.OverlayHandle == IntPtr.Zero;
                }, 1500), "closing unsaved B releases its overlay thread/hooks and session while A/C remain");
                Check(Object.ReferenceEquals(manager.EngineFor(a.Root), engineA)
                    && Object.ReferenceEquals(manager.EngineFor(c.Root), engineC), "closing B preserves both remaining workbook engines");
                CheckEditing(manager, a, engineA);
                CheckColdScroll(manager, a);
                Console.WriteLine("[MultiWorkbook] protectedExisting=" + existing.Count + "; ownedPids="
                    + first.ProcessId + "," + third.ProcessId + "; sessions=" + manager.SessionCount);
                result = 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); }
            finally
            {
                if (manager != null)
                {
                    try { manager.Dispose(); }
                    catch (Exception error) { Console.WriteLine("[MultiWorkbook] Manager cleanup: " + error); result = 1; }
                }
                if (third != null) third.Dispose();
                if (first != null) first.Dispose();
                if ((third != null && !third.CleanupSucceeded) || (first != null && !first.CleanupSucceeded)) result = 1;
                Console.WriteLine("[MultiWorkbook] foregroundBefore=" + initialForeground + "; foregroundAfter=" + Native.GetForegroundWindow()
                    + "; no global input or foreground restoration was issued.");
            }
            return result;
        }
    }
}
