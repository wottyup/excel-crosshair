using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelCrosshair
{
    internal static class ScrollContinuityTests
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct MouseInput { internal int X, Y; internal uint Data, Flags, Time; internal UIntPtr Extra; }
        [StructLayout(LayoutKind.Sequential)]
        private struct KeyInput { internal ushort Key, Scan; internal uint Flags, Time; internal UIntPtr Extra; }
        [StructLayout(LayoutKind.Explicit)]
        private struct InputUnion { [FieldOffset(0)] internal MouseInput Mouse; [FieldOffset(0)] internal KeyInput Keyboard; }
        [StructLayout(LayoutKind.Sequential)]
        private struct Input { internal uint Type; internal InputUnion Value; }
        [DllImport("user32.dll", SetLastError = true)] private static extern uint SendInput(uint count, Input[] input, int size);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern bool GetCursorPos(out Native.Point point);
        [DllImport("user32.dll")] private static extern bool SetCursorPos(int x, int y);
        private static void Check(bool condition, string description)
        {
            if (!condition) throw new Exception("FAIL: " + description);
            Console.WriteLine("PASS: " + description);
        }
        internal static int Run()
        {
            Excel.Application app = null; Excel.Workbooks books = null; Excel.Workbook book = null;
            Excel.Sheets sheets = null; Excel.Worksheet sheet = null; Excel.Windows windows = null; Excel.Window window = null;
            HashSet<int> existing = new HashSet<int>(); int testPid = 0;
            IntPtr traceHook = IntPtr.Zero;
            WindowEvents.Callback traceCallback = null;
            HashSet<string> scrollEvents = new HashSet<string>();
            foreach (Process process in Process.GetProcessesByName("EXCEL")) using (process) existing.Add(process.Id);
            try
            {
                app = new Excel.Application(); app.Visible = true; app.DisplayAlerts = false;
                uint pid; Native.GetWindowThreadProcessId(new IntPtr(app.Hwnd), out pid); testPid = (int)pid;
                books = app.Workbooks; book = books.Add(); sheets = book.Worksheets; sheet = (Excel.Worksheet)sheets[1];
                windows = book.Windows; window = windows[1]; window.WindowState = Excel.XlWindowState.xlNormal;
                window.Left = -20000; window.Top = 0; window.Width = 700; window.Height = 500;
                Excel.Range range = sheet.get_Range("D8:F12"); try { range.Select(); } finally { Native.Release(range); }
                IntPtr root = new IntPtr(window.Hwnd);
                if (Environment.GetEnvironmentVariable("CROSSHAIR_TEST_POSTED_ONLY") == "1")
                {
                    Check(!existing.Contains(testPid), "posted scroll messages target only this test's newly created Excel process");
                    CheckPostedScrolling(root);
                    return 0;
                }
                if (Environment.GetEnvironmentVariable("CROSSHAIR_TEST_INPUT_ONLY") == "1")
                {
                    Check(!existing.Contains(testPid), "input injection is restricted to this test's newly created Excel process");
                    CheckInjectedInteraction(window, sheet, root);
                    return 0;
                }
                traceCallback = delegate(IntPtr hook, uint kind, IntPtr target, int objectId, int childId, uint thread, uint time)
                {
                    if (kind == 0x800E || kind == 0x8015 || objectId == -8)
                    {
                        Native.Rect rect; Native.GetWindowRect(target, out rect);
                        scrollEvents.Add(kind.ToString("X") + "/" + objectId + "/" + Native.ClassName(target)
                            + "/rect=" + rect.Left + "," + rect.Top + "," + rect.Right + "," + rect.Bottom);
                    }
                };
                traceHook = WindowEvents.SetWinEventHook(0x8000, 0x8015, IntPtr.Zero, traceCallback, (uint)testPid, 0, 0);
                using (ExcelConnection connection = new ExcelConnection(root))
                using (OverlayPresenter presenter = new OverlayPresenter(null, true))
                {
                    presenter.AttachInput(delegate { return new MouseState(); }, delegate { return true; });
                    string location; Frame basis = connection.ReadFrame(out location);
                    Check(basis.NativeViewport != null, "real Excel exposes native scrollbar positions matching its viewport");
                    for (int batch = 0; batch < 24 && connection.NativeScrollPreparationPending; batch++)
                    {
                        basis.NativeViewport = connection.PrepareNativeScroll(basis);
                        System.Threading.Thread.Sleep(170);
                    }
                    basis.ViewportRevision = presenter.ViewportRevision;
                    Check(presenter.Render(basis, root, connection.Grid), "real Excel continuity calibration is displayed");
                    CheckSubCellScroll(connection, presenter, basis);
                    basis = connection.ReadFrame(out location); basis.ViewportRevision = presenter.ViewportRevision;
                    Check(presenter.Render(basis, root, connection.Grid), "idle budget uses actual worksheet geometry");
                    CheckNativeIdleBudget(root, presenter);
                    CheckStaleLayout(window, root);
                    connection.InvalidateNativeScroll(); basis = connection.ReadFrame(out location);
                    basis.NativeViewport = connection.PrepareNativeScroll(basis, rowSliceBudgetMs: 0);
                    Pump(170);
                    for (int batch = 0; batch < 40 && connection.NativeScrollPreparationPending; batch++)
                    { basis.NativeViewport = connection.PrepareNativeScroll(basis); Pump(170); }
                    window.ScrollRow = 5; Point recoveredFirst;
                    Check(basis.NativeViewport.Bars.TryRead(out recoveredFirst), "the slowed-slice fixture exposes its actual native position");
                    Frame recovered = basis.NativeViewport.Project(basis, recoveredFirst, Native.ClientBounds(connection.Grid));
                    Frame recoveredExpected = connection.ReadFrame(out location);
                    Check(recovered != null, "an exhausted row-slice budget recovers smaller pieces instead of leaving a permanent size gap");
                    recovered.ViewportRevision = presenter.ViewportRevision;
                    Check(presenter.Render(recovered, root, connection.Grid) && NativeSelectionTests.Matches(presenter.Handle, recoveredExpected, 1),
                        "recovered slow-slice metrics reproduce the actual Excel row position");
                    window.ScrollRow = 1; basis = connection.ReadFrame(out location); basis.ViewportRevision = presenter.ViewportRevision;
                    Check(presenter.Render(basis, root, connection.Grid), "slow-slice recovery restores the ordinary scroll basis");
                    Frame notified = connection.ReadFrame(out location);
                    notified.ViewportRevision = presenter.ViewportRevision;
                    Check(notified.NativeSample != null, "a coherent worksheet read carries post-read native position evidence");
                    for (int notification = 0; notification < 300; notification++) presenter.NotifyViewportChanged();
                    Check(presenter.Render(notified, root, connection.Grid) && notified.ViewportRevision == presenter.ViewportRevision,
                        "three hundred unchanged-position notifications cannot starve a verified real Excel frame");
                    for (int preparation = 0; preparation < 8 && connection.DragLayout == null; preparation++)
                    { Pump(170); connection.PrepareDragLayout(notified); }
                    DragLayout currentLayout = connection.DragLayout;
                    presenter.NotifyViewportChanged();
                    Check(currentLayout != null && presenter.UpdateDragLayout(currentLayout, 0, notified.ViewportRevision)
                        && presenter.DragLayoutReady,
                        "a prepared layout is accepted through unchanged-position notifications instead of remaining ready only in the backend");
                    Frame mixedPixels = notified.CopyAt(notified.Bounds); mixedPixels.Bands[0].Cell.Offset(7, 0);
                    presenter.NotifyViewportChanged();
                    Check(!presenter.Render(mixedPixels, root, connection.Grid),
                        "a matching native first and caret cannot certify pixels altered after their coherent read");
                    long selectionRevision = 1;
                    presenter.AttachSelectionVersion(delegate { return System.Threading.Interlocked.Read(ref selectionRevision); });
                    presenter.NotifyViewportChanged();
                    Check(!presenter.Render(notified, root, connection.Grid),
                        "position evidence cannot admit a frame from an older worksheet selection");
                    presenter.AttachSelectionVersion(null);
                    Frame wrongInput = notified.CopyAt(notified.Bounds); wrongInput.InputRevision++;
                    Check(!presenter.Render(wrongInput, root, connection.Grid),
                        "position evidence cannot admit a frame from an older mouse gesture");
                    window.ScrollRow = 5; presenter.NotifyViewportChanged();
                    Check(!presenter.UpdateDragLayout(currentLayout, 0, notified.ViewportRevision),
                        "a layout measured at an older real origin cannot be resent as current");
                    Check(!presenter.Render(notified, root, connection.Grid),
                        "real scrollbar movement rejects old pixels even when only notification metadata differed before");
                    Frame current = connection.ReadFrame(out location); current.ViewportRevision = notified.ViewportRevision;
                    Check(presenter.Render(current, root, connection.Grid),
                        "post-read position evidence admits the actual new viewport through notification churn");
                    presenter.InvalidateNativeViewport(); presenter.NotifyViewportChanged();
                    Check(!presenter.Render(current, root, connection.Grid),
                        "a scale-invalidated native sample does not bypass the viewport version guard");
                    window.ScrollRow = 1; basis = connection.ReadFrame(out location); basis.ViewportRevision = presenter.ViewportRevision;
                    Check(presenter.Render(basis, root, connection.Grid), "an authoritative current frame restores native calibration");
                    int hides = presenter.HideCount, offscreen = 0, steps = 0; long slowest = 0;
                    Point[] positions = { new Point(1, 5), new Point(1, 1), new Point(3, 1), new Point(1, 1),
                        new Point(1, 14), new Point(1, 1), new Point(8, 1), new Point(1, 1), new Point(3, 5), new Point(1, 1) };
                    foreach (Point position in positions)
                    {
                        presenter.NotifyViewportChanged(); Stopwatch clock = Stopwatch.StartNew();
                        window.ScrollRow = position.Y; window.ScrollColumn = position.X;
                        System.Windows.Forms.Application.DoEvents();
                        Point first;
                        Check(basis.NativeViewport.Bars.TryRead(out first), "native scrollbar query remains available during scrolling");
                        Frame nativePosition = basis.NativeViewport.Project(basis, first, Native.ClientBounds(connection.Grid));
                        Check(nativePosition != null, "cached metrics cover the native scroll position including offscreen cells");
                        Frame projected = connection.TryReadViewport(basis, out location);
                        Check(projected != null, "pane origin is available during four-direction scrolling");
                        if (NativeSelection.Read(connection.Grid).IsEmpty) offscreen++;
                        projected.ViewportRevision = presenter.ViewportRevision;
                        Check(presenter.Render(projected, root, connection.Grid), "the new scroll position replaces the frame without waiting for caret visibility");
                        long updated = clock.ElapsedMilliseconds;
                        Frame actual = connection.ReadFrame(out location);
                        nativePosition.ViewportRevision = presenter.ViewportRevision;
                        Check(presenter.Render(nativePosition, root, connection.Grid) && NativeSelectionTests.Matches(presenter.Handle, actual, 1),
                            "native scrollbar geometry matches real Excel without an object-model position read");
                        Check(NativeSelectionTests.Matches(presenter.Handle, actual, 1), "projected highlight matches actual Excel row=" + position.Y + " column=" + position.X);
                        Check(presenter.Visible && presenter.HideCount == hides, "four-direction scrolling keeps the native overlay visible with zero Hide calls");
                        basis = projected; slowest = Math.Max(slowest, updated); steps++;
                    }
                    Check(offscreen >= 2, "continuity includes both an offscreen active row and an offscreen active column");
                    Frame timedOutSample = basis.CopyAt(basis.Bounds); timedOutSample.NativeViewport = null;
                    timedOutSample.ViewportRevision = presenter.ViewportRevision;
                    Check(presenter.Render(timedOutSample, root, connection.Grid), "a transiently unavailable scrollbar sample does not discard valid worksheet geometry");
                    presenter.NotifyViewportChanged(); window.ScrollRow = 15;
                    Frame timeoutExpected = connection.ReadFrame(out location);
                    Check(NativeSelectionTests.AwaitMatch(presenter, timeoutExpected, 1) < 150 && presenter.HideCount == hides,
                        "the previous native calibration keeps following after a transient scrollbar query timeout");
                    window.ScrollRow = 1;
                    window.ScrollColumn = 8; Frame oldOrigin = connection.ReadFrame(out location);
                    window.ScrollColumn = 1;
                    Frame returned = connection.TryReadViewport(oldOrigin, out location);
                    Check(returned != null, "returning from an offscreen column produces a fresh viewport calibration");
                    connection.InvalidateDragLayout();
                    Stopwatch layoutReady = Stopwatch.StartNew();
                    while (connection.DragLayout == null && layoutReady.ElapsedMilliseconds < 3000)
                    {
                        if (connection.OptionalWork.CanBegin(DateTime.UtcNow, false)) connection.PrepareDragLayout(returned);
                        Pump(20);
                    }
                    Frame cached = connection.TryReadCached(out location);
                    Stopwatch cacheRead = Stopwatch.StartNew();
                    while (cached == null && connection.DragLayout != null && cacheRead.ElapsedMilliseconds < 500)
                    { Pump(100); cached = connection.TryReadCached(out location); }
                    if (cached == null) Console.WriteLine("[Returned cache] layout=" + (connection.DragLayout != null)
                        + "; preparedAxes=" + connection.PreparedAxisCount + "; canPrepare=" + connection.CanPrepareDragLayout
                        + "; optionalMaxMs=" + connection.OptionalWork.SlowestMs.ToString("F1"));
                    Check(cached != null, "address cache can rebuild directly from a returned scroll projection");
                    window.ScrollRow = 14;
                    Frame cachedScroll = connection.TryReadViewport(cached, out location);
                    Check(cachedScroll != null, "a subsequent vertical scroll can use the rebuilt address cache");
                    cachedScroll.ViewportRevision = presenter.ViewportRevision;
                    Check(presenter.Render(cachedScroll, root, connection.Grid), "scroll projection from the rebuilt cache commits");
                    Frame cachedExpected = connection.ReadFrame(out location);
                    Check(NativeSelectionTests.Matches(presenter.Handle, cachedExpected, 1),
                        "cached selections do not add an old horizontal displacement during a later vertical scroll");
                    window.ScrollRow = 1; window.ScrollColumn = 1;
                    Excel.Range changed = sheet.get_Range("B:B"); try { changed.ColumnWidth = 17; } finally { Native.Release(changed); }
                    changed = sheet.get_Range("E:E"); try { changed.ColumnWidth = 5; } finally { Native.Release(changed); }
                    changed = sheet.get_Range("3:3"); try { changed.RowHeight = 25; } finally { Native.Release(changed); }
                    changed = sheet.get_Range("6:6"); try { changed.RowHeight = 11; } finally { Native.Release(changed); }
                    Excel.Range hiddenCell = sheet.get_Range("A9");
                    changed = hiddenCell.EntireRow;
                    try { changed.Hidden = true; } finally { Native.Release(changed); Native.Release(hiddenCell); }
                    window.Zoom = 115; connection.InvalidateNativeScroll(); connection.InvalidateDragLayout();
                    basis = connection.ReadFrame(out location);
                    basis.ViewportRevision = presenter.ViewportRevision;
                    Check(presenter.Render(basis, root, connection.Grid), "new zoom geometry commits before optional native metrics are prepared");
                    for (int batch = 0; batch < 64; batch++)
                    {
                        double columns, rows;
                        if (NativeAxisSpan.Distance(basis.NativeViewport.Columns, 1, 9, out columns)
                            && NativeAxisSpan.Distance(basis.NativeViewport.Rows, 1, 21, out rows)) break;
                        // A temporary cooldown is not an exhausted work queue.
                        // Let the fixture warm the exact extent used below while
                        // keeping the production batch limits and backoff intact.
                        basis.NativeViewport = connection.PrepareNativeScroll(basis); Pump(170);
                    }
                    foreach (Point position in new[] { new Point(1, 5), new Point(3, 1), new Point(8, 20), new Point(1, 1) })
                    {
                        window.ScrollRow = position.Y; window.ScrollColumn = position.X; Point first;
                        Check(basis.NativeViewport.Bars.TryRead(out first), "variable-size viewport exposes a bounded native position");
                        Frame native = basis.NativeViewport.Project(basis, first, Native.ClientBounds(connection.Grid));
                        if (native == null)
                        {
                            Console.WriteLine("[Native metric gap] first=" + first + "; basis=" + basis.NativeViewport.First
                                + "; columns=" + basis.NativeViewport.Columns.Length + "; rows=" + basis.NativeViewport.Rows.Length);
                            foreach (NativeAxisSpan span in basis.NativeViewport.Rows) Console.WriteLine("[Row metric] " + span.First + ".." + span.Last + "=" + span.Points);
                        }
                        Check(native != null, "actual-size metrics cover hidden rows and unequal columns at 115 percent zoom");
                        native.ViewportRevision = presenter.ViewportRevision;
                        Frame actual = connection.ReadFrame(out location);
                        Check(presenter.Render(native, root, connection.Grid) && NativeSelectionTests.Matches(presenter.Handle, actual, 1),
                            "native projection matches variable heights, hidden rows, column widths and zoom");
                    }
                    window.ScrollRow = 1; window.ScrollColumn = 1;
                    basis = connection.ReadFrame(out location);
                    // Changing the zoom must reject translation until authoritative
                    // coordinates are read; it cannot scale an older rectangle.
                    window.Zoom = 80;
                    Check(connection.TryReadViewport(basis, out location) == null, "pane projection rejects a changed zoom");
                    basis = connection.ReadFrame(out location); basis.ViewportRevision = presenter.ViewportRevision;
                    Check(presenter.Render(basis, root, connection.Grid), "full geometry restores calibration after a zoom change");
                    window.SplitRow = 2; window.SplitColumn = 2; window.FreezePanes = true;
                    basis = connection.ReadFrame(out location); basis.ViewportRevision = presenter.ViewportRevision;
                    Check(presenter.Render(basis, root, connection.Grid), "frozen panes can establish their own origin calibration");
                    // Constructing panes changes scrollbar extents and may hide
                    // obsolete geometry. Measure subsequent scrolling from the
                    // newly committed pane layout, not the pre-freeze layout.
                    hides = presenter.HideCount;
                    foreach (Point position in new[] { new Point(4, 5), new Point(3, 3), new Point(6, 4), new Point(3, 3) })
                    {
                        presenter.NotifyViewportChanged(); Stopwatch clock = Stopwatch.StartNew(); window.ScrollRow = position.Y; window.ScrollColumn = position.X;
                        Frame projected = connection.TryReadViewport(basis, out location);
                        Check(projected != null, "each frozen pane retains a valid independent origin");
                        projected.ViewportRevision = presenter.ViewportRevision;
                        Check(presenter.Render(projected, root, connection.Grid), "frozen-pane projection commits without hiding");
                        slowest = Math.Max(slowest, clock.ElapsedMilliseconds); steps++;
                        Frame actual = connection.ReadFrame(out location);
                        Check(NativeSelectionTests.Matches(presenter.Handle, actual, 1) && presenter.HideCount == hides,
                            "frozen-pane scroll region matches actual Excel without a Hide call; hides=" + presenter.HideCount
                            + "; baseline=" + hides + "; " + NativeSelectionTests.Describe(presenter.Handle, actual));
                        basis = projected;
                    }
                    Console.WriteLine("[ScrollContinuity] realSteps=" + steps + "; offscreen=" + offscreen
                        + "; hideDelta=" + (presenter.HideCount - hides) + "; slowestProjectionMs=" + slowest);
                    Check(slowest < 150, "bounded pane-origin updates complete before the stale-frame grace period");
                    foreach (string item in scrollEvents) Console.WriteLine("[ScrollEvent] " + item);
                }
                Check(!existing.Contains(testPid), "input injection is restricted to this test's newly created Excel process");
                if (Environment.GetEnvironmentVariable("CROSSHAIR_TEST_NO_OS_INPUT") == "1")
                    Console.WriteLine("SKIP: physical keyboard/mouse injection disabled; this run checks native regions and automated scrolling only.");
                else CheckInjectedInteraction(window, sheet, root);
                return 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            finally
            {
                if (traceHook != IntPtr.Zero) WindowEvents.UnhookWinEvent(traceHook);
                GC.KeepAlive(traceCallback);
                if (book != null) book.Close(false);
                if (app != null) app.Quit();
                Native.Release(window); Native.Release(windows); Native.Release(sheet); Native.Release(sheets);
                Native.Release(book); Native.Release(books); Native.Release(app);
                if (testPid != 0 && !existing.Contains(testPid))
                {
                    try { using (Process process = Process.GetProcessById(testPid)) if (!process.WaitForExit(1000)) { process.Kill(); process.WaitForExit(2000); } }
                    catch (ArgumentException) { }
                }
            }
        }

        private static void CheckPostedScrolling(IntPtr root)
        {
            using (CrosshairContext engine = new CrosshairContext(false, isBusy: delegate { return false; }, fixedRoot: root))
            using (ExcelConnection reference = new ExcelConnection(root))
            {
                Stopwatch ready = Stopwatch.StartNew();
                while (engine.LastFrame == null && ready.ElapsedMilliseconds < 3000) Pump(10);
                Check(engine.LastFrame != null, "posted-scroll fixture has a confirmed worksheet selection");
                Rectangle bounds = Native.ClientBounds(reference.Grid);
                int x = bounds.Left + bounds.Width / 2, y = bounds.Top + bounds.Height / 2;
                IntPtr position = new IntPtr(((y & 65535) << 16) | (x & 65535));
                NativeScrollBars bars = NativeScrollBars.Find(root); int moved = 0;
                int[] messages = { 0x020A, 0x020A, 0x020E, 0x020E };
                int[] deltas = { -120, 120, 120, -120 };
                for (int phase = 0; phase < messages.Length; phase++)
                {
                    Point before, after; Check(bars.TryRead(out before), "posted-scroll native origin can be read");
                    int hides = engine.OverlayHideCount;
                    for (int step = 0; step < 4; step++)
                    {
                        Check(Native.PostMessage(reference.Grid, messages[phase], new IntPtr(deltas[phase] << 16), position),
                            "the owned worksheet accepts a queued wheel message");
                        Pump(12);
                        string atLocation; Frame intermediate = reference.ReadFrame(out atLocation);
                        Stopwatch response = Stopwatch.StartNew();
                        while (!NativeSelectionTests.Matches(engine.OverlayHandle, intermediate, 1) && response.ElapsedMilliseconds < 150) Pump(3);
                        Check(NativeSelectionTests.Matches(engine.OverlayHandle, intermediate, 1) && engine.OverlayHideCount == hides,
                            "each intermediate posted wheel position follows the selected range without a hide");
                        Pump(35);
                        Check(NativeSelectionTests.Matches(engine.OverlayHandle, intermediate, 1), "a delayed update does not move the band away from its column");
                    }
                    Check(bars.TryRead(out after), "posted-scroll native result can be read");
                    if (after != before) moved++;
                    string location; Frame expected = reference.ReadFrame(out location);
                    Stopwatch aligned = Stopwatch.StartNew();
                    while (!NativeSelectionTests.Matches(engine.OverlayHandle, expected, 1) && aligned.ElapsedMilliseconds < 500) Pump(3);
                    Console.WriteLine("[PostedScroll] message=" + messages[phase].ToString("X")
                        + "; from=" + before + "; to=" + after + "; caret=" + expected.Caret
                        + "; match=" + NativeSelectionTests.Matches(engine.OverlayHandle, expected, 1)
                        + "; hides=" + (engine.OverlayHideCount - hides) + "; notifications=" + engine.ViewportNotificationCount);
                    if (after != before) Check(NativeSelectionTests.Matches(engine.OverlayHandle, expected, 1), "posted scrolling follows the actual Excel position");
                }
                Console.WriteLine("[PostedScroll] movedPhases=" + moved + "; no global input or foreground activation used");
            }
        }
        private static void CheckSubCellScroll(ExcelConnection connection, OverlayPresenter presenter, Frame basis)
        {
            Frame calibration = basis.CopyAt(basis.Bounds);
            Rectangle cell = calibration.Bands[0].Cell;
            calibration.Caret = new Rectangle(cell.X, cell.Y, 61, 21);
            object gate = new object(); Rectangle caret = calibration.Caret;
            presenter.AttachCaret(delegate { lock (gate) return caret; });
            calibration.ViewportRevision = presenter.ViewportRevision;
            Check(presenter.Render(calibration, connection.Root, connection.Grid), "sub-cell scrolling establishes a native position baseline");
            long slowest = 0; int hides = presenter.HideCount;
            foreach (Point offset in new[] { new Point(-7, -5), new Point(-19, -9), new Point(-4, -2), Point.Empty })
            {
                Rectangle next = calibration.Caret; next.Offset(offset);
                lock (gate) caret = next;
                presenter.NotifyViewportChanged();
                Frame expected = calibration.CopyAt(calibration.Bounds); expected.Bands[0].Cell.Offset(offset);
                long elapsed = NativeSelectionTests.AwaitMatch(presenter, expected);
                slowest = Math.Max(slowest, elapsed);
                presenter.UpdateNativeViewport(calibration);
                Pump(35);
                Check(NativeSelectionTests.Matches(presenter.Handle, expected, 1),
                    "updating measured sizes preserves the precise pixel position");
            }
            Check(slowest < 80 && presenter.HideCount == hides,
                "pixel movement follows in all directions while the native first row and column remain unchanged; maxMs=" + slowest);
            Rectangle wholeCellJump = calibration.Caret; wholeCellJump.Offset(200, 0);
            lock (gate) caret = wholeCellJump;
            long preciseFrames = presenter.PreciseScrollFrameCount;
            presenter.NotifyViewportChanged(); Pump(55);
            Check(presenter.PreciseScrollFrameCount == preciseFrames && NativeSelectionTests.Matches(presenter.Handle, calibration, 1),
                "an unrelated whole-cell caret jump is not accepted as fractional scrolling");
            presenter.AttachCaret(null);
        }
        private static void CheckNativeIdleBudget(IntPtr root, OverlayPresenter presenter)
        {
            uint pid; Native.GetWindowThreadProcessId(root, out pid);
            using (Process current = Process.GetCurrentProcess())
            using (Process excel = Process.GetProcessById((int)pid))
            {
                Pump(60); current.Refresh(); excel.Refresh();
                TimeSpan processBefore = current.TotalProcessorTime, excelBefore = excel.TotalProcessorTime;
                int paints = presenter.PaintCount; Stopwatch clock = Stopwatch.StartNew();
                Pump(1000); current.Refresh(); excel.Refresh();
                double processMs = (current.TotalProcessorTime - processBefore).TotalMilliseconds;
                double excelMs = (excel.TotalProcessorTime - excelBefore).TotalMilliseconds;
                Console.WriteLine("[Native idle budget] wallMs=" + clock.ElapsedMilliseconds + "; trackerAndFixtureCpuMs="
                    + processMs.ToString("F1") + "; ExcelCpuMs=" + excelMs.ToString("F1")
                    + "; extraPaints=" + (presenter.PaintCount - paints));
                Check(processMs < clock.ElapsedMilliseconds * .35 && excelMs < clock.ElapsedMilliseconds * .20,
                    "responsive native polling stays below the idle CPU budget without Excel COM reads");
                Check(presenter.PaintCount == paints, "native position polling does not redraw an unchanged highlight");
            }
        }
        private static void CheckStaleLayout(Excel.Window window, IntPtr root)
        {
            using (ExcelConnection reference = new ExcelConnection(root))
            {
                string location;
                window.ScrollColumn = 8; Frame oldOrigin = reference.ReadFrame(out location);
                window.ScrollColumn = 1;
                for (int attempt = 0; attempt < 8 && reference.DragLayout == null; attempt++)
                { Pump(170); reference.PrepareDragLayout(oldOrigin); }
                Check(reference.DragLayout == null,
                    "a layout measured after scrolling cannot pair with a frame from the previous viewport");
                Check(reference.DragLayoutNeedsFrame, "rejecting an obsolete layout requests a current viewport instead of silently stalling");
                Frame current = reference.ReadFrame(out location);
                for (int attempt = 0; attempt < 8 && reference.DragLayout == null; attempt++)
                { Pump(170); reference.PrepareDragLayout(current); }
                Check(reference.DragLayout != null && reference.DragLayout.SupportsPreview && !reference.DragLayoutNeedsFrame,
                    "layout preparation recovers with the actual current viewport after rejecting the old basis");
            }
        }
        private static void Pump(int milliseconds)
        {
            Stopwatch wait = Stopwatch.StartNew();
            while (wait.ElapsedMilliseconds < milliseconds)
            { System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(2); }
        }
        private static Point CellCenter(DragLayout layout, int row, int column)
        {
            AxisCell r = new AxisCell(), c = new AxisCell(); bool rowFound = false, columnFound = false;
            foreach (AxisCell item in layout.Panes[0].Rows) if (item.Index == row) { r = item; rowFound = true; }
            foreach (AxisCell item in layout.Panes[0].Columns) if (item.Index == column) { c = item; columnFound = true; }
            if (!rowFound || !columnFound) throw new Exception("The injected target cell must be visible.");
            return new Point(layout.Bounds.Left + (c.Start + c.End) / 2, layout.Bounds.Top + (r.Start + r.End) / 2);
        }
        private static void RequireInputTarget(IntPtr root, Point cursor, bool shift = false)
        {
            Native.Point actual;
            if (Native.GetAncestor(Native.GetForegroundWindow(), 2) != root || !GetCursorPos(out actual)
                || actual.X != cursor.X || actual.Y != cursor.Y
                || Native.GetAncestor(MouseNative.WindowFromPoint(actual), 2) != root
                || (MouseNative.GetAsyncKeyState(0x10) < 0) != shift
                || MouseNative.GetAsyncKeyState(0x11) < 0 || MouseNative.GetAsyncKeyState(0x12) < 0)
                throw new Exception("Scoped input stopped because the temporary Excel lost focus, cursor, or modifier ownership.");
        }
        private static void Inject(IntPtr root, Point cursor, uint flags, int data = 0, bool shift = false)
        {
            RequireInputTarget(root, cursor, shift);
            Input input = new Input { Value = new InputUnion { Mouse = new MouseInput { Data = unchecked((uint)data), Flags = flags } } };
            if (SendInput(1, new[] { input }, Marshal.SizeOf(typeof(Input))) != 1)
                throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error(), "Scoped mouse injection failed.");
        }
        private static void InjectShift(IntPtr root, Point cursor, bool down)
        {
            RequireInputTarget(root, cursor, !down);
            Input key = new Input { Type = 1, Value = new InputUnion { Keyboard = new KeyInput { Key = 0x10, Flags = down ? 0U : 2U } } };
            if (SendInput(1, new[] { key }, Marshal.SizeOf(typeof(Input))) != 1)
                throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error(), "Scoped Shift injection failed.");
            Pump(4);
        }
        private static Point MoveInjected(IntPtr root, Point cursor, Point target)
        {
            RequireInputTarget(root, cursor);
            Rectangle desktop = System.Windows.Forms.SystemInformation.VirtualScreen;
            Input input = new Input { Value = new InputUnion { Mouse = new MouseInput { Flags = 0xC001,
                X = (int)Math.Round((target.X - desktop.Left) * 65535.0 / Math.Max(1, desktop.Width - 1)),
                Y = (int)Math.Round((target.Y - desktop.Top) * 65535.0 / Math.Max(1, desktop.Height - 1)) } } };
            if (SendInput(1, new[] { input }, Marshal.SizeOf(typeof(Input))) != 1)
                throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error(), "Scoped mouse movement failed.");
            Pump(8); Native.Point actual; GetCursorPos(out actual);
            if (Math.Abs(actual.X - target.X) > 2 || Math.Abs(actual.Y - target.Y) > 2)
                throw new Exception("Scoped absolute mouse coordinates did not match the temporary Excel target.");
            return new Point(actual.X, actual.Y);
        }
        private static void CheckInjectedInteraction(Excel.Window window, Excel.Worksheet sheet, IntPtr root)
        {
            IntPtr previousForeground = Native.GetForegroundWindow(); Native.Point originalCursor;
            GetCursorPos(out originalCursor); Point cursor = new Point(originalCursor.X, originalCursor.Y); bool pressed = false, shiftPressed = false;
            string previousLog = Log.FilePath;
            string temporaryLog = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "crosshair-injected-input-" + Guid.NewGuid().ToString("N") + ".log");
            Log.FilePath = temporaryLog;
            try
            {
                window.FreezePanes = false; window.SplitRow = 0; window.SplitColumn = 0; window.Zoom = 100;
                window.Left = 40; window.Top = 40; window.Width = 700; window.Height = 500;
                window.ScrollRow = 1; window.ScrollColumn = 1;
                Excel.Range selected = sheet.get_Range("D8:F12"); try { selected.Select(); } finally { Native.Release(selected); }
                SetForegroundWindow(root); Pump(80);
                if (Native.GetAncestor(Native.GetForegroundWindow(), 2) != root)
                {
                    // The standard shell activation API targets only this
                    // fixture's verified process; it sends no input to the
                    // currently foreground application.
                    uint ownedPid; Native.GetWindowThreadProcessId(root, out ownedPid);
                    object shell = null;
                    try
                    {
                        shell = Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
                        shell.GetType().InvokeMember("AppActivate", System.Reflection.BindingFlags.InvokeMethod, null, shell, new object[] { (int)ownedPid });
                        Pump(120);
                    }
                    catch (COMException) { }
                    finally { Native.Release(shell); }
                }
                if (Native.GetAncestor(Native.GetForegroundWindow(), 2) != root)
                {
                    Console.WriteLine("SKIP: OS mouse injection was not attempted because Windows did not grant foreground focus to the owned temporary Excel.");
                    return;
                }
                selected = sheet.get_Range("D8:F12"); try { selected.Select(); } finally { Native.Release(selected); }
                using (CrosshairContext engine = new CrosshairContext(false, delegate(IntPtr target)
                {
                    if (target != root) throw new Exception("Input fixture must never attach to another Excel window.");
                    ExcelConnection connection = new ExcelConnection(target);
                    connection.OptionalWork.TryBegin(DateTime.UtcNow, false); connection.OptionalWork.Complete(DateTime.UtcNow, 117);
                    return connection;
                }, delegate { return false; }))
                using (ExcelConnection reference = new ExcelConnection(root))
                {
                    Stopwatch ready = Stopwatch.StartNew();
                    while (!engine.DragLayoutReady && ready.ElapsedMilliseconds < 5000) Pump(10);
                    Check(engine.DragLayoutReady, "OS-input fixture recovers a usable real layout after the 117ms slow-batch condition");
                    long recoveredLayoutMs = ready.ElapsedMilliseconds, slowestHeldMoveMs = 0;
                    string location; Frame basis = reference.ReadFrame(out location);
                    for (int attempt = 0; attempt < 8 && reference.DragLayout == null; attempt++)
                    { reference.PrepareDragLayout(basis); Pump(170); }
                    DragLayout layout = reference.DragLayout;
                    Check(layout != null && layout.SupportsPreview, "injected gestures use measured worksheet geometry");
                    cursor = CellCenter(layout, 8, 4); SetCursorPos(cursor.X, cursor.Y); Pump(30);
                    Inject(root, cursor, 0x0002); pressed = true; Pump(30);
                    foreach (Point cell in new[] { new Point(8, 14), new Point(5, 10), new Point(3, 6) })
                    {
                        RequireInputTarget(root, cursor);
                        Stopwatch heldMove = Stopwatch.StartNew();
                        cursor = MoveInjected(root, cursor, CellCenter(layout, cell.Y, cell.X));
                        Frame expected = layout.Selection(8, 4, cell.Y, cell.X); Stopwatch match = Stopwatch.StartNew();
                        foreach (PaneLayout pane in layout.Panes) expected.PaneClips.Add(pane.Clip);
                        while (!NativeSelectionTests.Matches(engine.OverlayHandle, expected, 1) && match.ElapsedMilliseconds < 300) Pump(4);
                        if (!NativeSelectionTests.Matches(engine.OverlayHandle, expected, 1))
                        {
                            uint process; MouseNative.GuiInfo gui = new MouseNative.GuiInfo { Size = (uint)Marshal.SizeOf(typeof(MouseNative.GuiInfo)) };
                            MouseNative.GetGUIThreadInfo(Native.GetWindowThreadProcessId(root, out process), ref gui);
                            MouseState observed = engine.DragInputState;
                            Console.WriteLine("[Injected drag mismatch] reason=" + engine.DragPreviewReason + "; previewFrames=" + engine.DragPreviewFrameCount
                                + "; layoutReady=" + engine.DragLayoutReady + "; flags=" + gui.Flags + "; capture=" + Native.ClassName(gui.Capture)
                                + "; focus=" + Native.ClassName(gui.Focus) + "; frameRevision=" + engine.LastFrame.ViewportRevision
                                + "; viewportRevision=" + engine.ViewportNotificationCount + "; down=" + observed.Down + "; grid=" + observed.GridHit
                                + "; modified=" + observed.Modified + "; inputStart=" + observed.Start + "; inputCurrent=" + observed.Current
                                + "; " + NativeSelectionTests.Describe(engine.OverlayHandle, expected));
                        }
                        Check(MouseNative.GetAsyncKeyState(1) < 0 && NativeSelectionTests.Matches(engine.OverlayHandle, expected, 1),
                            "OS-injected held drag expands, shrinks and reverses before mouse-up: " + cell);
                        slowestHeldMoveMs = Math.Max(slowestHeldMoveMs, heldMove.ElapsedMilliseconds);
                    }
                    Stopwatch commit = Stopwatch.StartNew(); Inject(root, cursor, 0x0004); pressed = false; Pump(150);
                    Frame committed = reference.ReadFrame(out location);
                    while (!NativeSelectionTests.Matches(engine.OverlayHandle, committed, 1) && commit.ElapsedMilliseconds < 800) Pump(4);
                    Check(engine.DragPreviewFrameCount >= 3 && NativeSelectionTests.Matches(engine.OverlayHandle, committed, 1),
                        "the real OS hook produced live drag frames and the released selection stays aligned");
                    long releasedAlignedMs = commit.ElapsedMilliseconds;
                    Pump(1300); // Give bounded native expansion time; no direct preparation bypass.
                    int startNotifications = engine.ViewportNotificationCount, hidden = 0, wheelCount = 0;
                    Stopwatch wheelBurst = Stopwatch.StartNew();
                    int lines = System.Windows.Forms.SystemInformation.MouseWheelScrollLines;
                    int perDirection = lines > 0 ? Math.Max(1, Math.Min(16, 60 / lines)) : 1;
                    for (int phase = 0; phase < 4; phase++)
                        for (int step = 0; step < perDirection; step++)
                        {
                            Inject(root, cursor, 0x0800, phase % 2 == 0 ? -120 : 120); wheelCount++;
                            Pump(8); if (!engine.OverlayVisible) hidden++;
                        }
                    long wheelBurstMs = wheelBurst.ElapsedMilliseconds;
                    Pump(200); Frame scrolled = reference.ReadFrame(out location); Stopwatch settle = Stopwatch.StartNew();
                    while (!NativeSelectionTests.Matches(engine.OverlayHandle, scrolled, 1) && settle.ElapsedMilliseconds < 600) Pump(4);
                    Check(engine.ViewportNotificationCount - startNotifications >= wheelCount,
                        "OS-injected wheel messages traverse the actual mouse hook and viewport notification path");
                    Check(NativeSelectionTests.Matches(engine.OverlayHandle, scrolled, 1), "wheel input settles at actual Excel coordinates");
                    Console.WriteLine("[OS input injection] recoveredLayoutMs=" + recoveredLayoutMs + "; dragFrames=" + engine.DragPreviewFrameCount
                        + "; maxHeldMoveMs=" + slowestHeldMoveMs + "; releasedAlignedMs=" + releasedAlignedMs + "; wheelBurstMs=" + wheelBurstMs
                        + "; wheelMessages=" + wheelCount + "; viewportNotifications=" + (engine.ViewportNotificationCount - startNotifications)
                        + "; hiddenSamples=" + hidden + "; after200msQuietCheckMs=" + settle.ElapsedMilliseconds);
                    Check(hidden == 0, "the highlight remains visible across the injected wheel burst");
                    int shiftNotifications = engine.ViewportNotificationCount, shiftWheels = 0;
                    int firstColumn = window.ScrollColumn, furthestColumn = firstColumn;
                    InjectShift(root, cursor, true); shiftPressed = true;
                    for (int phase = 0; phase < 4; phase++)
                        for (int step = 0; step < 4; step++)
                        {
                            Inject(root, cursor, 0x0800, phase % 2 == 0 ? -120 : 120, true); shiftWheels++;
                            Pump(12); if (!engine.OverlayVisible) hidden++;
                            furthestColumn = Math.Max(furthestColumn, window.ScrollColumn);
                        }
                    InjectShift(root, cursor, false); shiftPressed = false;
                    Pump(120); Frame shifted = reference.ReadFrame(out location);
                    Stopwatch shiftSettled = Stopwatch.StartNew();
                    while (!NativeSelectionTests.Matches(engine.OverlayHandle, shifted, 1) && shiftSettled.ElapsedMilliseconds < 500) Pump(4);
                    Check(engine.ViewportNotificationCount - shiftNotifications >= shiftWheels,
                        "Shift plus wheel reaches the actual viewport hook without being rejected as modified selection");
                    Check(NativeSelectionTests.Matches(engine.OverlayHandle, shifted, 1) && hidden == 0,
                        "Shift plus wheel keeps the highlight visible and aligned with the actual worksheet");
                    Console.WriteLine("[OS Shift wheel] messages=" + shiftWheels + "; notifications="
                        + (engine.ViewportNotificationCount - shiftNotifications) + "; firstColumn=" + firstColumn
                        + "; furthestColumn=" + furthestColumn + "; hiddenSamples=" + hidden);
                    if (furthestColumn == firstColumn)
                        Console.WriteLine("NOTE: this Excel session did not move horizontally for Shift+wheel; horizontal geometry is covered by the separate streaming check.");
                }
            }
            catch
            {
                if (System.IO.File.Exists(temporaryLog))
                {
                    string[] lines = System.IO.File.ReadAllLines(temporaryLog);
                    for (int line = Math.Max(0, lines.Length - 12); line < lines.Length; line++) Console.Error.WriteLine(lines[line]);
                }
                throw;
            }
            finally
            {
                if (shiftPressed)
                {
                    Input releaseShift = new Input { Type = 1, Value = new InputUnion { Keyboard = new KeyInput { Key = 0x10, Flags = 2 } } };
                    SendInput(1, new[] { releaseShift }, Marshal.SizeOf(typeof(Input)));
                }
                if (pressed)
                {
                    Input release = new Input { Value = new InputUnion { Mouse = new MouseInput { Flags = 0x0004 } } };
                    SendInput(1, new[] { release }, Marshal.SizeOf(typeof(Input)));
                }
                Native.Point now;
                if (Native.GetAncestor(Native.GetForegroundWindow(), 2) == root)
                {
                    if (GetCursorPos(out now) && now.X == cursor.X && now.Y == cursor.Y) SetCursorPos(originalCursor.X, originalCursor.Y);
                    if (Native.IsWindow(previousForeground)) SetForegroundWindow(previousForeground);
                }
                window.Left = -20000;
                Log.FilePath = previousLog;
                if (System.IO.File.Exists(temporaryLog)) System.IO.File.Delete(temporaryLog);
            }
        }
    }
}
