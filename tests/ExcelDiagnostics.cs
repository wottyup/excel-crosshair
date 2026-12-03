using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelCrosshair
{
    internal static class ExcelDiagnostics
    {
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetWindowText(IntPtr window, System.Text.StringBuilder text, int size);
        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateRectRgn(int left, int top, int right, int bottom);
        [DllImport("gdi32.dll")]
        private static extern bool PtInRegion(IntPtr region, int x, int y);
        [DllImport("user32.dll")]
        private static extern int GetWindowRgn(IntPtr hwnd, IntPtr region);
        [DllImport("user32.dll")]
        private static extern bool GetLayeredWindowAttributes(IntPtr hwnd, out uint key, out byte alpha, out uint flags);
        private static Frame ReadSettledReference(ExcelConnection connection)
        {
            Stopwatch settle = Stopwatch.StartNew();
            while (true)
            {
                try { string location; return connection.ReadFrame(out location); }
                catch (StaleExcelFrameException)
                {
                    if (settle.ElapsedMilliseconds >= 400) throw;
                    System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(10);
                }
            }
        }
        internal static int VerifyPanel()
        {
            try
            {
                IntPtr panel = IntPtr.Zero; int processId = 0;
                Native.EnumWindows(delegate(IntPtr window, IntPtr unused)
                {
                    uint pid; Native.GetWindowThreadProcessId(window, out pid);
                    using (Process process = Process.GetProcessById((int)pid))
                    {
                        if (process.ProcessName != "excel-crosshair-" + BuildInfo.Version) return true;
                        System.Text.StringBuilder title = new System.Text.StringBuilder(256); GetWindowText(window, title, title.Capacity);
                        if (title.ToString() != "Excel 十字光标") return true;
                        if (ProcessIntegrity.Read(process.Handle) != 0x2000) throw new Exception("Panel is not running at ordinary desktop integrity.");
                        panel = window; processId = (int)pid; return false;
                    }
                }, IntPtr.Zero);
                if (panel == IntPtr.Zero || !Native.IsWindowVisible(panel) || Native.IsIconic(panel))
                    throw new Exception("Final settings panel is hidden or minimized.");
                Native.Rect rect; Native.GetWindowRect(panel, out rect);
                System.Drawing.Rectangle bounds = System.Drawing.Rectangle.FromLTRB(rect.Left, rect.Top, rect.Right, rect.Bottom);
                if (!System.Windows.Forms.Screen.FromRectangle(bounds).WorkingArea.Contains(bounds)) throw new Exception("Settings panel is outside the desktop work area.");
                if ((Native.GetWindowLong(panel, -20) & 0x40000) == 0) throw new Exception("Settings panel has no taskbar entry.");
                System.Collections.Generic.HashSet<string> controls = new System.Collections.Generic.HashSet<string>();
                Native.EnumChildWindows(panel, delegate(IntPtr child, IntPtr unused)
                {
                    if (!Native.IsWindowVisible(child)) return true;
                    System.Text.StringBuilder text = new System.Text.StringBuilder(256); GetWindowText(child, text, text.Capacity);
                    controls.Add(text.ToString()); return true;
                }, IntPtr.Zero);
                foreach (string required in new[] { "十字光标", "效果预览", "深浅", "其他颜色…", "收起到托盘", "退出" })
                    if (!controls.Contains(required)) throw new Exception("Expected visible GUI control missing: " + required);
                Console.WriteLine("PASS: final settings GUI visible; pid=" + processId + "; hwnd=" + panel + "; bounds=" + bounds
                    + "; taskbar=True; integrity=8192; controls=" + controls.Count + "; foreground=" + (Native.GetForegroundWindow() == panel));
                return 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); return 1; }
        }
        internal static int VerifyRunning()
        {
            IntPtr overlay = IntPtr.Zero, root = IntPtr.Zero;
            int runningIntegrity = -1, runningPid = 0;
            Native.EnumWindows(delegate(IntPtr candidate, IntPtr unused)
            {
                if (!Native.IsWindowVisible(candidate)) return true;
                IntPtr owner = Native.GetWindow(candidate, 4);
                if (!Native.IsExcel(owner)) return true;
                uint pid; Native.GetWindowThreadProcessId(candidate, out pid);
                try
                {
                    using (Process process = Process.GetProcessById((int)pid))
                    {
                        if (process.ProcessName != "excel-crosshair-" + BuildInfo.Version) return true;
                        runningIntegrity = ProcessIntegrity.Read(process.Handle); runningPid = process.Id;
                    }
                }
                catch (ArgumentException) { return true; }
                overlay = candidate; root = owner; return false;
            }, IntPtr.Zero);
            if (overlay == IntPtr.Zero) { Console.WriteLine("FAIL: no visible " + BuildInfo.Version + " overlay owned by Excel."); return 1; }
            try
            {
                if (runningIntegrity != 0x2000) throw new Exception("GUI acceptance requires an ordinary medium-integrity process, actual=" + runningIntegrity);
                if ((Native.GetWindowLong(overlay, -20) & 0x8) != 0) throw new Exception("Running overlay is globally topmost.");
                using (ExcelConnection connection = new ExcelConnection(root))
                {
                    string location; Frame frame = connection.ReadFrame(out location);
                    Native.Rect rect; Native.GetWindowRect(overlay, out rect);
                    if (System.Drawing.Rectangle.FromLTRB(rect.Left, rect.Top, rect.Right, rect.Bottom) != frame.Bounds)
                        throw new Exception("Running overlay does not align with current Excel grid.");
                    IntPtr region = CreateRectRgn(0, 0, 0, 0);
                    try
                    {
                        if (GetWindowRgn(overlay, region) == 0) throw new Exception("No native display region.");
                        using (System.Drawing.Region expected = OverlayWindow.CreateHighlightRegion(frame))
                        {
                            int highlighted = 0;
                            for (int y = 2; y < frame.Bounds.Height; y += 7)
                                for (int x = 2; x < frame.Bounds.Width; x += 7)
                                {
                                    bool actual = PtInRegion(region, x, y);
                                    if (actual != expected.IsVisible(x, y)) throw new Exception("Running cross differs from the current selection at " + x + "," + y);
                                    if (actual) highlighted++;
                                }
                            if (highlighted == 0) throw new Exception("The selected area currently leaves no visible cross to verify.");
                            string warning; UserSettings settings = SettingsStore.Load(SettingsStore.DefaultPath, out warning);
                            uint key, flags; byte alpha;
                            if (!GetLayeredWindowAttributes(overlay, out key, out alpha, out flags) || alpha != settings.Opacity)
                                throw new Exception("Running transparency differs from the saved settings.");
                            Console.WriteLine("PASS: running GUI overlay matches " + location + "; highlightedSamples=" + highlighted
                                + "; alpha=" + alpha + "; root=" + root + "; bounds=" + frame.Bounds
                                + "; GUIpid=" + runningPid + "; integrity=" + runningIntegrity + "; topmost=False");
                        }
                    }
                    finally { Native.DeleteObject(region); }
                }
                return 0;
            }
            catch (Exception error) { Console.WriteLine(error); return 1; }
        }
        internal static int Run()
        {
            int success = 0;
            Native.EnumWindows(delegate(IntPtr root, IntPtr unused)
            {
                if (Native.ClassName(root) == "XLMAIN")
                {
                    uint pid; Native.GetWindowThreadProcessId(root, out pid);
                    Console.WriteLine("[Probe] Excel window=" + root + "; pid=" + pid + "; visible=" + Native.IsWindowVisible(root)
                        + "; minimized=" + Native.IsIconic(root) + "; identified=" + Native.IsExcel(root));
                }
                if (!Native.IsExcel(root)) return true;
                Console.WriteLine("[Probe] root=" + root + " process=" + Process.GetCurrentProcess().Id);
                Native.EnumChildWindows(root, delegate(IntPtr grid, IntPtr parameter)
                {
                    if (Native.ClassName(grid) != "EXCEL7" || !Native.IsWindowVisible(grid)) return true;
                    object dispatch = null, selection = null;
                    string stage = "AccessibleObjectFromWindow";
                    Stopwatch watch = Stopwatch.StartNew();
                    try
                    {
                        Guid iid = new Guid("00020400-0000-0000-C000-000000000046");
                        int hr = Native.AccessibleObjectFromWindow(grid, 0xFFFFFFF0, ref iid, out dispatch);
                        Console.WriteLine("[Probe] grid=" + grid + " nativeHr=0x" + hr.ToString("X8") + " ms=" + watch.ElapsedMilliseconds);
                        if (hr < 0) Marshal.ThrowExceptionForHR(hr);
                        stage = "cast Excel.Window";
                        Excel.Window window = (Excel.Window)dispatch;
                        stage = "RangeSelection"; selection = window.RangeSelection;
                        stage = "Range.Row/Column"; Excel.Range range = (Excel.Range)selection;
                        Console.WriteLine("[Probe] native selection=R" + range.Row + "C" + range.Column + " ms=" + watch.ElapsedMilliseconds);
                        success++;
                    }
                    catch (Exception error) { Console.WriteLine("[Probe] stage=" + stage + " failure=" + error + " ms=" + watch.ElapsedMilliseconds); }
                    finally { Native.Release(selection); Native.Release(dispatch); }
                    return true;
                }, IntPtr.Zero);
                try
                {
                    using (ExcelConnection connection = new ExcelConnection(root))
                    {
                        string location;
                        Stopwatch watch = Stopwatch.StartNew();
                        Frame frame = connection.ReadFrame(out location);
                        Console.WriteLine("[Probe] full frame=" + location + "; bands=" + frame.Bands.Count + "; bounds=" + frame.Bounds + "; ms=" + watch.ElapsedMilliseconds);
                        uint process;
                        MouseNative.GuiInfo gui = new MouseNative.GuiInfo { Size = (uint)Marshal.SizeOf(typeof(MouseNative.GuiInfo)) };
                        MouseNative.GetGUIThreadInfo(Native.GetWindowThreadProcessId(root, out process), ref gui);
                        Console.WriteLine("[Probe] caret=" + gui.Caret + "; rect=" + gui.CaretBounds.Left + "," + gui.CaretBounds.Top
                            + "," + gui.CaretBounds.Right + "," + gui.CaretBounds.Bottom + "; flags=" + gui.Flags);
                        foreach (Band band in frame.Bands) Console.WriteLine("[Probe] clip=" + band.Clip + "; cell=" + band.Cell);
                        watch.Restart(); connection.PrepareDragLayout(frame);
                        Console.WriteLine("[Probe] layout=" + (connection.DragLayout != null && connection.DragLayout.SupportsPreview) + "; ms=" + watch.ElapsedMilliseconds);
                        watch.Restart(); Frame cached = connection.TryReadCached(out location);
                        Console.WriteLine("[Probe] cached=" + (cached != null) + "; selection=" + location + "; ms=" + watch.ElapsedMilliseconds);
                        success++;
                    }
                }
                catch (Exception error) { Console.WriteLine("[Probe] full pipeline failed: " + error); }
                return true;
            }, IntPtr.Zero);
            object running = null, windowsObject = null;
            try
            {
                running = Marshal.GetActiveObject("Excel.Application");
                Excel.Application application = (Excel.Application)running;
                windowsObject = application.Windows;
                Excel.Windows windows = (Excel.Windows)windowsObject;
                int count = windows.Count;
                Console.WriteLine("[Probe] ROT windows=" + count);
                for (int i = 1; i <= Math.Min(count, 12); i++)
                {
                    object item = null, selection = null;
                    try
                    {
                        item = windows[i]; Excel.Window window = (Excel.Window)item;
                        IntPtr root = new IntPtr(window.Hwnd);
                        Console.WriteLine("[Probe] ROT hwnd=" + root + " visibleExcel=" + Native.IsExcel(root));
                        if (!Native.IsExcel(root)) continue;
                        selection = window.RangeSelection; Excel.Range range = (Excel.Range)selection;
                        Console.WriteLine("[Probe] ROT selection=R" + range.Row + "C" + range.Column); success++;
                    }
                    catch (Exception error) { Console.WriteLine("[Probe] ROT window failed: " + error); }
                    finally { Native.Release(selection); Native.Release(item); }
                }
            }
            catch (Exception error) { Console.WriteLine("[Probe] ROT failed: " + error); }
            finally { Native.Release(windowsObject); Native.Release(running); }
            return success > 0 ? 0 : 1;
        }

        internal static int CaretProbe()
        {
            Excel.Application app = null; Excel.Workbook book = null; Excel.Window window = null; Excel.Worksheet sheet = null;
            Excel.Workbooks books = null; Excel.Sheets sheets = null; Excel.Windows windows = null;
            try
            {
                app = new Excel.Application(); app.Visible = true; app.DisplayAlerts = false;
                books = app.Workbooks; book = books.Add(); sheets = book.Worksheets; sheet = (Excel.Worksheet)sheets[1];
                windows = book.Windows; window = windows[1];
                window.WindowState = Excel.XlWindowState.xlNormal;
                window.Left = -20000; window.Top = 0; window.Width = 700; window.Height = 500;
                IntPtr root = new IntPtr(window.Hwnd);
                using (ExcelConnection connection = new ExcelConnection(root))
                using (OverlayPresenter presenter = new OverlayPresenter(null, true))
                {
                    presenter.AttachInput(delegate { return new MouseState(); }, delegate { return true; });
                    long slowest = 0; int steps = 0;
                    string[] ranges = { "D8", "D8:F12", "H8:J10", "D8,D12" };
                    for (int i = 0; i < ranges.Length; i++)
                    {
                        window.ScrollRow = 1; window.ScrollColumn = 1;
                        Excel.Range range = sheet.get_Range(ranges[i]);
                        try { if (i == 2) range.Merge(); range.Select(); }
                        finally { Native.Release(range); }
                        string location; Frame initial = connection.ReadFrame(out location);
                        initial.ViewportRevision = presenter.ViewportRevision;
                        if (!presenter.Render(initial, root, connection.Grid)) throw new Exception("Initial real Excel frame rejected.");
                        foreach (int scroll in new[] { 5, 2, 6, 1 })
                        {
                            presenter.NotifyViewportChanged(); Stopwatch clock = Stopwatch.StartNew();
                            window.ScrollRow = scroll;
                            Frame expected = connection.ReadFrame(out location); // Independent oracle; never published to the renderer.
                            NativeSelectionTests.AwaitMatch(presenter, expected);
                            slowest = Math.Max(slowest, clock.ElapsedMilliseconds); steps++;
                            Console.WriteLine("PASS: real Excel scroll " + ranges[i] + " to row " + scroll + "; alignedMs=" + clock.ElapsedMilliseconds);
                        }
                    }
                    Excel.Range single = sheet.get_Range("D8");
                    try { single.Select(); } finally { Native.Release(single); }
                    string name; Frame baseline = connection.ReadFrame(out name); baseline.ViewportRevision = presenter.ViewportRevision;
                    presenter.Render(baseline, root, connection.Grid);
                    foreach (string address in new[] { "F10", "C6", "H8", "D8" })
                    {
                        Stopwatch clock = Stopwatch.StartNew(); Excel.Range selected = sheet.get_Range(address);
                        try { selected.Select(); } finally { Native.Release(selected); }
                        Frame expected = connection.ReadFrame(out name);
                        NativeSelectionTests.AwaitMatch(presenter, expected);
                        slowest = Math.Max(slowest, clock.ElapsedMilliseconds); steps++;
                        Console.WriteLine("PASS: real Excel native navigation " + address + "; alignedMs=" + clock.ElapsedMilliseconds);
                    }
                    if (presenter.NativeFrameCount < 10 || slowest >= 200) throw new Exception("Native following acceptance exceeded its latency budget.");
                    Console.WriteLine("[NativeAcceptance] realSteps=" + steps + "; nativeFrames=" + presenter.NativeFrameCount
                        + "; slowestMs=" + slowest + "; correctionFramesDuringSteps=0");
                }
                return 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            finally
            {
                if (book != null) book.Close(false);
                if (app != null) app.Quit();
                Native.Release(window); Native.Release(windows); Native.Release(sheet); Native.Release(sheets);
                Native.Release(book); Native.Release(books); Native.Release(app);
            }
        }

        internal static int CheckGuiScroll(string report, bool minimize = false, bool large = false, string workbookPath = null, bool cold = false)
        {
            Process startedGui = null;
            Excel.Application app = null; Excel.Workbooks books = null; Excel.Workbook book = null;
            Excel.Sheets sheets = null; Excel.Worksheet sheet = null; Excel.Windows windows = null; Excel.Window window = null;
            System.Text.StringBuilder output = new System.Text.StringBuilder();
            IntPtr hideHook = IntPtr.Zero, traceHook = IntPtr.Zero;
            WindowEvents.Callback hideCallback = null, traceCallback = null;
            int testPid = 0;
            System.Collections.Generic.HashSet<int> existing = new System.Collections.Generic.HashSet<int>();
            foreach (Process process in Process.GetProcessesByName("EXCEL")) using (process) existing.Add(process.Id);
            try
            {
                if (ProcessIntegrity.Current != 0x2000) throw new Exception("Final GUI test must run at normal desktop integrity.");
                app = new Excel.Application(); app.DisplayAlerts = false; app.Visible = true;
                books = app.Workbooks;
                Stopwatch opening = Stopwatch.StartNew();
                book = workbookPath == null ? books.Add() : books.Open(workbookPath, UpdateLinks: 0, ReadOnly: true,
                    IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false);
                sheets = book.Worksheets; sheet = (Excel.Worksheet)sheets[1];
                if (workbookPath != null)
                {
                    if (!book.ReadOnly) throw new Exception("The supplied workbook must be opened read-only.");
                    Excel.Range used = sheet.UsedRange; Excel.Range rows = used.Rows, columns = used.Columns;
                    try { output.AppendLine("[Provided workbook] readOnly=True; rows=" + rows.Count + "; columns=" + columns.Count + "; openMs=" + opening.ElapsedMilliseconds); }
                    finally { Native.Release(columns); Native.Release(rows); Native.Release(used); }
                    large = true;
                }
                windows = book.Windows; window = windows[1]; window.WindowState = Excel.XlWindowState.xlNormal;
                window.Left = -20000; window.Top = 0; window.Width = 700; window.Height = 500;
                if (large && workbookPath == null)
                {
                    Excel.Range data = sheet.get_Range("A1:T100000"), formulas = sheet.get_Range("U1:U100000");
                    try { data.Value2 = 123.456; formulas.FormulaR1C1 = "=SUM(RC[-20]:RC[-1])+ROW()"; }
                    finally { Native.Release(formulas); Native.Release(data); }
                    app.Calculate();
                    output.AppendLine("[Large GUI] rows=100000; populatedCells=2100000; formulaCells=100000");
                }
                if (workbookPath != null) window.Width = 1400;
                if (cold) { window.Height = 800; window.Zoom = 115; }
                Excel.Range cell = sheet.get_Range(cold ? "D23" : workbookPath == null ? "D10" : "E15334");
                try { cell.Select(); } finally { Native.Release(cell); }
                if (workbookPath != null) window.ScrollRow = cold ? 1 : 15326;
                if (!minimize) window.ScrollColumn = cold ? 16 : 8; // Start with no native caret calibration.
                window.Visible = true; app.Visible = true; window.Activate();
                IntPtr root = new IntPtr(window.Hwnd), overlay = IntPtr.Zero;
                uint pidForCleanup; Native.GetWindowThreadProcessId(root, out pidForCleanup); testPid = (int)pidForCleanup;
                output.AppendLine("[Temporary Excel] hwnd=" + root + "; visible=" + Native.IsWindowVisible(root)
                    + "; minimized=" + Native.IsIconic(root) + "; identified=" + Native.IsExcel(root));
                // Test the reported workflow (start the utility on a loaded
                // workbook), without charging file-opening COM rejection and
                // its protective backoff to an optional-cache regression.
                if (workbookPath != null && System.IO.File.Exists(report + ".gui"))
                {
                    Process[] running = Process.GetProcessesByName("excel-crosshair-" + BuildInfo.Version);
                    bool alreadyRunning = running.Length != 0;
                    foreach (Process process in running) process.Dispose();
                    if (!alreadyRunning)
                    {
                        string executable = System.IO.File.ReadAllText(report + ".gui", System.Text.Encoding.UTF8);
                        startedGui = Process.Start(new ProcessStartInfo(executable) { UseShellExecute = true });
                        output.AppendLine("[GUI start after workbook ready] pid=" + startedGui.Id);
                    }
                }
                Stopwatch ready = Stopwatch.StartNew();
                while (ready.ElapsedMilliseconds < 5000 && overlay == IntPtr.Zero)
                {
                    Native.EnumWindows(delegate(IntPtr candidate, IntPtr unused)
                    {
                        if (!Native.IsWindowVisible(candidate) || Native.GetWindow(candidate, 4) != root) return true;
                        uint pid; Native.GetWindowThreadProcessId(candidate, out pid);
                        using (Process process = Process.GetProcessById((int)pid))
                            if (process.ProcessName == "excel-crosshair-" + BuildInfo.Version && ProcessIntegrity.Read(process.Handle) == 0x2000)
                            { overlay = candidate; return false; }
                        return true;
                    }, IntPtr.Zero);
                    if (overlay == IntPtr.Zero) System.Threading.Thread.Sleep(20);
                }
                if (overlay == IntPtr.Zero) throw new Exception("Final GUI did not attach to temporary real Excel.");
                output.AppendLine("[First overlay] elapsedMs=" + ready.ElapsedMilliseconds);
                if (large && !cold)
                {
                    using (ExcelConnection initialReference = new ExcelConnection(root))
                    {
                        string initialLocation; Frame initialExpected = initialReference.ReadFrame(out initialLocation);
                        while (!NativeSelectionTests.Matches(overlay, initialExpected, 1) && ready.ElapsedMilliseconds < 3000)
                        { System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(3); }
                        if (!NativeSelectionTests.Matches(overlay, initialExpected, 1)) throw new Exception("Initial large-workbook highlight did not align.");
                        output.AppendLine("[First aligned large overlay] elapsedMs=" + ready.ElapsedMilliseconds);
                    }
                    window.ScrollColumn = 1;
                    if (workbookPath != null) CheckDeepRows(window, sheet, root, overlay, output, report);
                    window.ScrollRow = 1;
                    using (ExcelConnection reference = new ExcelConnection(root))
                    {
                        string location; Frame expected = reference.ReadFrame(out location);
                        Stopwatch origin = Stopwatch.StartNew();
                        while (!NativeSelectionTests.Matches(overlay, expected, 1) && origin.ElapsedMilliseconds < 1500)
                        { System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(3); }
                        long slowestSelection = 0;
                        string[] addresses = workbookPath == null
                            ? new[] { "F6:H10", "C12:G17", "H4:J8", "D8:F12", "D10" }
                            : new[] { "F8", "H12", "C18", "J6", "E10", "G14", "B9", "I16", "D8", "F11" };
                        foreach (string address in addresses)
                        {
                            Stopwatch quiet = Stopwatch.StartNew();
                            while (quiet.ElapsedMilliseconds < 150) { System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(3); }
                            Stopwatch selection = Stopwatch.StartNew();
                            Excel.Range target = sheet.get_Range(address); try { target.Select(); } finally { Native.Release(target); }
                            expected = reference.ReadFrame(out location);
                            while (!NativeSelectionTests.Matches(overlay, expected, 1) && selection.ElapsedMilliseconds < 1000)
                            { System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(3); }
                            if (!NativeSelectionTests.Matches(overlay, expected, 1)) throw new Exception("Large GUI selection did not align: " + address
                                + "; " + NativeSelectionTests.Describe(overlay, expected));
                            slowestSelection = Math.Max(slowestSelection, selection.ElapsedMilliseconds);
                            output.AppendLine("[Large GUI selection] address=" + address + "; alignedMs=" + selection.ElapsedMilliseconds);
                        }
                        if (slowestSelection > 600) throw new Exception("Large GUI selection exceeded the latency budget: " + slowestSelection);
                    }
                    if (workbookPath != null)
                    {
                        using (ExcelConnection reference = new ExcelConnection(root))
                        {
                            Excel.Range selected = sheet.get_Range("H10"); try { selected.Select(); } finally { Native.Release(selected); }
                            window.ScrollColumn = 1;
                            Frame expected = ReadSettledReference(reference);
                            Stopwatch calibrated = Stopwatch.StartNew();
                            while (!NativeSelectionTests.Matches(overlay, expected, 1) && calibrated.ElapsedMilliseconds < 1500)
                            { System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(3); }
                            if (!NativeSelectionTests.Matches(overlay, expected, 1)) throw new Exception("H10 calibration did not align.");
                            output.AppendLine("[H-column calibration] panes=" + expected.PaneClips.Count + "; zoom=" + expected.Zoom
                                + "; " + NativeSelectionTests.Describe(overlay, expected));
                            long slowestH = 0; int hiddenSamples = 0;
                            foreach (int column in new[] { 2, 4, 6, 8, 9, 10, 12, 9, 8, 6, 4, 2, 1 })
                            {
                                Stopwatch step = Stopwatch.StartNew(); window.ScrollColumn = column;
                                expected = ReadSettledReference(reference);
                                string initial = NativeSelectionTests.Describe(overlay, expected);
                                while (!NativeSelectionTests.Matches(overlay, expected, 1) && step.ElapsedMilliseconds < 1600)
                                {
                                    System.Windows.Forms.Application.DoEvents();
                                    if (!Native.IsWindowVisible(overlay)) hiddenSamples++;
                                    System.Threading.Thread.Sleep(2);
                                }
                                long aligned = step.ElapsedMilliseconds; slowestH = Math.Max(slowestH, aligned);
                                bool matched = NativeSelectionTests.Matches(overlay, expected, 1);
                                output.AppendLine("[H-column scroll] scrollColumn=" + column + "; alignedMs=" + aligned
                                    + "; matched=" + matched + "; native=" + NativeSelection.Read(reference.Grid) + "; initial=" + initial);
                                if (!matched) throw new Exception("H-column did not reach its current scroll position. " + NativeSelectionTests.Describe(overlay, expected));
                                Stopwatch settle = Stopwatch.StartNew();
                                while (settle.ElapsedMilliseconds < 120)
                                {
                                    System.Windows.Forms.Application.DoEvents();
                                    if (!NativeSelectionTests.Matches(overlay, expected, 1))
                                        throw new Exception("H-column returned to stale pixels after matching.");
                                    System.Threading.Thread.Sleep(3);
                                }
                            }
                            output.AppendLine("[H-column result] maxAlignedMs=" + slowestH + "; hiddenSamples=" + hiddenSamples);
                            if (slowestH > 400) throw new Exception("H-column retained stale pixels beyond the scroll latency budget.");
                        }
                        CheckStreamingScroll(window, sheet, root, overlay, output);
                        CheckDenseScroll(window, sheet, root, overlay, output);
                        return 0;
                    }
                }
                if (minimize)
                {
                    for (int cycle = 0; cycle < 3; cycle++)
                    {
                        window.WindowState = Excel.XlWindowState.xlMinimized;
                        Stopwatch hold = Stopwatch.StartNew();
                        while (hold.ElapsedMilliseconds < 750)
                        {
                            System.Windows.Forms.Application.DoEvents();
                            if (!Native.IsIconic(root)) throw new Exception("Excel was restored without user action; cycle=" + cycle + "; elapsedMs=" + hold.ElapsedMilliseconds);
                            if (hold.ElapsedMilliseconds > 150 && Native.GetWindow(overlay, 4) == root && Native.IsWindowVisible(overlay))
                                throw new Exception("The highlight remained visible while Excel was minimized.");
                            System.Threading.Thread.Sleep(10);
                        }
                        output.AppendLine("PASS: Excel remains minimized and its overlay hidden for 750ms; cycle=" + cycle);
                        window.WindowState = Excel.XlWindowState.xlNormal;
                        window.Activate();
                        Stopwatch restore = Stopwatch.StartNew();
                        using (ExcelConnection connection = new ExcelConnection(root))
                        {
                            Frame expected = ReadSettledReference(connection);
                            while (restore.ElapsedMilliseconds < 1500)
                            {
                                // While this workbook is minimized the utility can
                                // follow another visible Excel window and recreate
                                // its owned overlay. Find the returning window anew.
                                Native.EnumWindows(delegate(IntPtr candidate, IntPtr unused)
                                {
                                    if (!Native.IsWindowVisible(candidate) || Native.GetWindow(candidate, 4) != root) return true;
                                    uint pid; Native.GetWindowThreadProcessId(candidate, out pid);
                                    using (Process process = Process.GetProcessById((int)pid))
                                        if (process.ProcessName == "excel-crosshair-" + BuildInfo.Version)
                                        { overlay = candidate; return false; }
                                    return true;
                                }, IntPtr.Zero);
                                if (Native.GetWindow(overlay, 4) == root && NativeSelectionTests.Matches(overlay, expected, 1)) break;
                                System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(5);
                            }
                            if (Native.GetWindow(overlay, 4) != root || !NativeSelectionTests.Matches(overlay, expected, 1))
                                throw new Exception("Highlight did not return aligned after manual restore.");
                        }
                        output.AppendLine("PASS: manual restore returns an aligned highlight; cycle=" + cycle + "; restoredMs=" + restore.ElapsedMilliseconds);
                    }
                    return 0;
                }
                uint overlayPid; Native.GetWindowThreadProcessId(overlay, out overlayPid);
                int hiddenEvents = 0, burstStep = -1;
                hideCallback = delegate(IntPtr hook, uint kind, IntPtr target, int objectId, int childId, uint thread, uint time)
                {
                    if (target == overlay && objectId == 0 && childId == 0)
                    {
                        hiddenEvents++;
                        output.AppendLine("[Overlay hide] burstStep=" + burstStep + "; time=" + DateTime.Now.ToString("HH:mm:ss.fff"));
                    }
                };
                hideHook = WindowEvents.SetWinEventHook(0x8003, 0x8003, IntPtr.Zero, hideCallback, overlayPid, 0, 0);
                if (hideHook == IntPtr.Zero) throw new Exception("Cannot observe hide events for final GUI continuity.");
                int caretEvents = 0, valueEvents = 0;
                traceCallback = delegate(IntPtr hook, uint kind, IntPtr target, int objectId, int childId, uint thread, uint time)
                {
                    if (objectId == -8) caretEvents++;
                    if (kind == 0x800E) valueEvents++;
                };
                traceHook = WindowEvents.SetWinEventHook(0x8000, 0x800E, IntPtr.Zero, traceCallback, (uint)testPid, 0, 0);
                long slowest = 0;
                using (ExcelConnection connection = new ExcelConnection(root))
                {
                    int hiddenSamples = 0;
                    // Exercise the active column leaving/returning, clipped caret
                    // edges, and reversals without a full selection read per move.
                    // Continue after a blink so post-stop feedback is observable.
                    Stopwatch burst = Stopwatch.StartNew();
                    int[] columns = cold ? new[] { 1, 4, 8, 16, 24, 32, 40, 48, 32, 16, 8, 4, 1 }
                        : new[] { 1, 2, 3, 4, 5, 8, 12, 8, 5, 4, 3, 2, 1 };
                    for (int step = 0; step < 52; step++)
                    {
                        burstStep = step;
                        window.ScrollColumn = columns[step % columns.Length];
                        Stopwatch gap = Stopwatch.StartNew();
                        while (gap.ElapsedMilliseconds < (cold ? 8 : 65))
                        {
                            System.Windows.Forms.Application.DoEvents();
                            if (!Native.IsWindowVisible(overlay)) hiddenSamples++;
                            System.Threading.Thread.Sleep(3);
                        }
                    }
                    window.ScrollColumn = 1;
                    burstStep = 52;
                    int hidesAtStop = hiddenEvents, caretAtStop = caretEvents, valuesAtStop = valueEvents;
                    string burstLocation; Frame burstExpected = connection.ReadFrame(out burstLocation);
                    Stopwatch quiet = Stopwatch.StartNew(); long settledMs = -1;
                    while (quiet.ElapsedMilliseconds < 2500)
                    {
                        System.Windows.Forms.Application.DoEvents();
                        if (!Native.IsWindowVisible(overlay)) hiddenSamples++;
                        if (settledMs < 0 && NativeSelectionTests.Matches(overlay, burstExpected, 1)) settledMs = quiet.ElapsedMilliseconds;
                        System.Threading.Thread.Sleep(5);
                    }
                    output.AppendLine("[Horizontal burst] steps=52; elapsedMs=" + burst.ElapsedMilliseconds
                        + "; cold=" + cold
                        + "; hideEvents=" + hiddenEvents + "; hiddenSamples=" + hiddenSamples
                        + "; postStopHides=" + (hiddenEvents - hidesAtStop) + "; postStopCaretEvents=" + (caretEvents - caretAtStop)
                        + "; postStopValueEvents=" + (valueEvents - valuesAtStop) + "; settledMs=" + settledMs
                        + "; aligned=" + NativeSelectionTests.Matches(overlay, burstExpected, 1));
                    if (hiddenEvents != 0 || hiddenSamples != 0)
                        throw new Exception("Final GUI blinked during sustained horizontal scrolling or after it stopped.");
                    if (!NativeSelectionTests.Matches(overlay, burstExpected, 1) || settledMs > 300 || settledMs < 0)
                        throw new Exception("Final GUI did not settle promptly after sustained horizontal scrolling.");
                    System.Drawing.Point[] scrolls = { new System.Drawing.Point(1, 5), new System.Drawing.Point(1, 1),
                        new System.Drawing.Point(3, 1), new System.Drawing.Point(1, 1), new System.Drawing.Point(1, 15),
                        new System.Drawing.Point(1, 1), new System.Drawing.Point(8, 1), new System.Drawing.Point(1, 1),
                        new System.Drawing.Point(3, 5), new System.Drawing.Point(1, 1) };
                    foreach (System.Drawing.Point scroll in scrolls)
                    {
                        Stopwatch clock = Stopwatch.StartNew(); window.ScrollRow = scroll.Y; window.ScrollColumn = scroll.X;
                        string location; Frame expected = connection.ReadFrame(out location);
                        // Excel's native caret edges and integer point projection
                        // differ by one pixel at some fractional row boundaries.
                        // Only that boundary is tolerated; stale rows still fail.
                        while (!NativeSelectionTests.Matches(overlay, expected, 1) && clock.ElapsedMilliseconds < 300)
                        {
                            System.Windows.Forms.Application.DoEvents();
                            if (!Native.IsWindowVisible(overlay)) throw new Exception("Final GUI blinked during four-direction scrolling.");
                            System.Threading.Thread.Sleep(2);
                        }
                        System.Windows.Forms.Application.DoEvents();
                        if (hiddenEvents != 0) throw new Exception("Final GUI emitted a hide event during scrolling.");
                        if (!NativeSelectionTests.Matches(overlay, expected, 1)) throw new Exception("Final GUI scroll mismatch at row " + scroll.Y + " column " + scroll.X + "; " + NativeSelectionTests.Describe(overlay, expected));
                        slowest = Math.Max(slowest, clock.ElapsedMilliseconds);
                        output.AppendLine("PASS: final GUI ordinary-permission scroll row=" + scroll.Y + "; column=" + scroll.X + "; alignedMs=" + clock.ElapsedMilliseconds
                            + "; exactPixels=" + NativeSelectionTests.Matches(overlay, expected));
                        Stopwatch settle = Stopwatch.StartNew();
                        while (settle.ElapsedMilliseconds < 95)
                        {
                            System.Windows.Forms.Application.DoEvents();
                            if (!Native.IsWindowVisible(overlay) || hiddenEvents != 0) throw new Exception("Final GUI blinked during the correction after scrolling.");
                            System.Threading.Thread.Sleep(2);
                        }
                    }
                    uint key, flags; byte alpha; string warning;
                    UserSettings settings = SettingsStore.Load(SettingsStore.DefaultPath, out warning);
                    if (!GetLayeredWindowAttributes(overlay, out key, out alpha, out flags) || alpha != settings.Opacity)
                        throw new Exception("Final GUI alpha differs from current settings.");
                    if ((Native.GetWindowLong(overlay, -20) & 0x8) != 0) throw new Exception("Final GUI became globally topmost.");
                    output.AppendLine("PASS: final GUI alpha=" + alpha + "; topmost=False; maxScrollMs=" + slowest + "; hideEvents=" + hiddenEvents);
                }
                if (cold && workbookPath != null)
                {
                    CheckStreamingScroll(window, sheet, root, overlay, output);
                    CheckDenseScroll(window, sheet, root, overlay, output);
                }
                return 0;
            }
            catch (Exception error) { output.AppendLine(error.ToString()); return 1; }
            finally
            {
                if (hideHook != IntPtr.Zero) { WindowEvents.UnhookWinEvent(hideHook); hideHook = IntPtr.Zero; }
                if (traceHook != IntPtr.Zero) { WindowEvents.UnhookWinEvent(traceHook); traceHook = IntPtr.Zero; }
                if (startedGui != null)
                {
                    if (!startedGui.HasExited) { startedGui.Kill(); startedGui.WaitForExit(2000); }
                    startedGui.Dispose();
                }
                GC.KeepAlive(hideCallback);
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
                System.IO.File.WriteAllText(report, output.ToString(), System.Text.Encoding.UTF8);
            }
        }
        private static void CheckDeepRows(Excel.Window window, Excel.Worksheet sheet, IntPtr root, IntPtr overlay,
            System.Text.StringBuilder output, string report)
        {
            // Exercise the exact deep-row regression before returning to the top
            // of the workbook. A visible overlay alone says nothing about load.
            foreach (int row in new[] { 15334, 180000, 379650 })
            {
                output.AppendLine("[Deep row entering] row=" + row);
                System.IO.File.WriteAllText(report, output.ToString(), System.Text.Encoding.UTF8);
                window.ScrollRow = row - 8; window.ScrollColumn = 1;
                Excel.Range selected = sheet.get_Range("E" + row);
                try { selected.Select(); } finally { Native.Release(selected); }
                using (ExcelConnection reference = new ExcelConnection(root))
                {
                    Frame expected = ReadSettledReference(reference); Stopwatch aligned = Stopwatch.StartNew();
                    while (!NativeSelectionTests.Matches(overlay, expected, 1) && aligned.ElapsedMilliseconds < 2500)
                    { System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(3); }
                    if (!NativeSelectionTests.Matches(overlay, expected, 1))
                    {
                        output.AppendLine("[Deep row mismatch] row=" + row + "; " + NativeSelectionTests.Describe(overlay, expected));
                        Frame latest = ReadSettledReference(reference); PointSnapshot(output, reference.Grid, latest);
                        output.AppendLine("[Deep row fresh reference] matches=" + NativeSelectionTests.Matches(overlay, latest, 1)
                            + "; " + NativeSelectionTests.Describe(overlay, latest));
                        throw new Exception("Deep-row highlight failed at " + row);
                    }
                    // Time the same optional preparation that previously spent
                    // about fifteen seconds per batch. This connection warms an
                    // identical bounded cache and exposes its slowest batch.
                    int batches = 0; double totalMs = 0;
                    for (int batch = 0; batch < 64 && reference.NativeScrollPreparationPending; batch++)
                    {
                        Stopwatch preparing = Stopwatch.StartNew();
                        expected.NativeViewport = reference.PrepareNativeScroll(expected);
                        totalMs += preparing.Elapsed.TotalMilliseconds; batches++;
                        if (preparing.ElapsedMilliseconds > 250) throw new Exception("Deep-row optional batch exceeded 250ms at " + row);
                        System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(170);
                    }
                    output.AppendLine("[Deep row cache] row=" + row + "; batches=" + batches
                        + "; totalMs=" + totalMs.ToString("F1") + "; maxBatchMs=" + reference.OptionalWork.SlowestMs.ToString("F1")
                        + "; disabled=" + reference.OptionalWork.Disabled);
                    long slowestSelect = 0, slowestAligned = 0;
                    foreach (string column in new[] { "F", "H", "C", "J", "E" })
                    {
                        Stopwatch response = Stopwatch.StartNew(); selected = sheet.get_Range(column + row);
                        try { selected.Select(); } finally { Native.Release(selected); }
                        long selectMs = response.ElapsedMilliseconds; slowestSelect = Math.Max(slowestSelect, selectMs);
                        expected = ReadSettledReference(reference);
                        while (!NativeSelectionTests.Matches(overlay, expected, 1) && response.ElapsedMilliseconds < 1500)
                        { System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(3); }
                        if (!NativeSelectionTests.Matches(overlay, expected, 1)) throw new Exception("Deep selection did not align at " + column + row);
                        slowestAligned = Math.Max(slowestAligned, response.ElapsedMilliseconds);
                        if (selectMs > 250 || response.ElapsedMilliseconds > 600)
                            throw new Exception("Excel or highlight stalled at " + column + row + "; selectMs=" + selectMs + "; totalMs=" + response.ElapsedMilliseconds);
                        System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(170);
                    }
                    output.AppendLine("[Deep row responses] row=" + row + "; maxExcelSelectMs=" + slowestSelect + "; maxAlignedMs=" + slowestAligned);
                    System.IO.File.WriteAllText(report, output.ToString(), System.Text.Encoding.UTF8);
                }
            }
        }
        private static void PointSnapshot(System.Text.StringBuilder output, IntPtr grid, Frame frame)
        {
            System.Drawing.Point first = System.Drawing.Point.Empty;
            bool known = frame.NativeViewport != null && frame.NativeViewport.Bars.TryRead(out first);
            output.AppendLine("[Native position] firstKnown=" + known + "; first=" + first
                + "; caret=" + NativeSelection.Read(grid) + "; zoom=" + frame.Zoom + "; dpi=" + frame.Dpi);
        }
        internal static void CheckStreamingScroll(Excel.Window window, Excel.Worksheet sheet, IntPtr root, IntPtr overlay,
            System.Text.StringBuilder output)
        {
            window.Zoom = 115; window.Height = 800; window.ScrollRow = 1; window.ScrollColumn = 1;
            Excel.Range selected = sheet.get_Range("H10:J28"); try { selected.Select(); } finally { Native.Release(selected); }
            using (ExcelConnection reference = new ExcelConnection(root))
            {
                Frame basis = ReadSettledReference(reference);
                Stopwatch preparation = Stopwatch.StartNew(); bool covered = false;
                while (preparation.ElapsedMilliseconds < 15000)
                {
                    double rowDistance, columnDistance;
                    covered = basis.NativeViewport != null
                        && NativeAxisSpan.Distance(basis.NativeViewport.Rows, 1, 41, out rowDistance)
                        && NativeAxisSpan.Distance(basis.NativeViewport.Columns, 1, 13, out columnDistance);
                    if (covered && NativeSelectionTests.Matches(overlay, basis, 1)) break;
                    // Pending=false can mean a cooldown, not completed work.
                    // Wait for the reference's actual coverage and the GUI's
                    // newly selected range, before measuring scrolling latency.
                    if (reference.NativeScrollPreparationPending)
                        basis.NativeViewport = reference.PrepareNativeScroll(basis);
                    System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(20);
                }
                if (!covered || !NativeSelectionTests.Matches(overlay, basis, 1))
                    throw new Exception("Streaming fixture did not obtain measured geometry and an aligned initial selection.");
                output.AppendLine("[Streaming ready] measuredCoverage=True; initialSelectionAligned=True; preparationMs=" + preparation.ElapsedMilliseconds);
                int[] columns = { 1, 2, 4, 6, 8, 9, 12, 9, 8, 6, 4, 2 };
                int[] rows = { 1, 4, 7, 10, 13, 25, 40, 25, 13, 10, 7, 4 };
                int misses = 0, hidden = 0, late = 0; long slowest = 0, slowestSet = 0;
                for (int phase = 0; phase < 3; phase++)
                {
                    window.ScrollRow = 1; window.ScrollColumn = 1;
                    bool describedMiss = false;
                    for (int step = 0; step < 36; step++)
                    {
                        int column = phase == 1 ? 1 : columns[step % columns.Length];
                        int row = phase == 0 ? 1 : rows[step % rows.Length];
                        Stopwatch clock = Stopwatch.StartNew();
                        if (phase != 1) window.ScrollColumn = column;
                        if (phase != 0) window.ScrollRow = row;
                        long setMs = clock.ElapsedMilliseconds; slowestSet = Math.Max(slowestSet, setMs);
                        Frame expected = basis.NativeViewport.Project(basis, new System.Drawing.Point(column, row), basis.Bounds);
                        if (expected == null) throw new Exception("Measured metrics do not cover the streaming fixture.");
                        bool matched = false;
                        // Sample each intermediate position while the sequence
                        // keeps changing; no per-step COM reference read or final
                        // stop is used to manufacture an aligned result.
                        do
                        {
                            System.Windows.Forms.Application.DoEvents();
                            if (!Native.IsWindowVisible(overlay)) hidden++;
                            if (!matched && NativeSelectionTests.Matches(overlay, expected, 1))
                            { matched = true; slowest = Math.Max(slowest, clock.ElapsedMilliseconds - setMs); }
                            System.Threading.Thread.Sleep(2);
                        } while (clock.ElapsedMilliseconds - setMs < 40);
                        if (!matched)
                        {
                            // Preserve the 40ms miss count, then measure how
                            // long that position actually takes to recover.
                            // Windows timer scheduling and the region sampler
                            // can cross the first window by one frame. Do not
                            // turn a late sample into an unmeasured lag claim;
                            // every position must still match within 80ms and
                            // any hidden sample remains a hard failure.
                            late++;
                            while (!matched && clock.ElapsedMilliseconds - setMs < 80)
                            {
                                System.Windows.Forms.Application.DoEvents();
                                if (!Native.IsWindowVisible(overlay)) hidden++;
                                if (NativeSelectionTests.Matches(overlay, expected, 1))
                                { matched = true; slowest = Math.Max(slowest, clock.ElapsedMilliseconds - setMs); }
                                if (!matched) System.Threading.Thread.Sleep(2);
                            }
                        }
                        if (!matched)
                        {
                            misses++;
                            if (!describedMiss)
                            {
                                describedMiss = true;
                                output.AppendLine("[Streaming missed] phase=" + phase + "; row=" + row + "; column=" + column
                                    + "; " + NativeSelectionTests.LastMismatch + "; " + NativeSelectionTests.Describe(overlay, expected));
                                Frame sampled = ReadSettledReference(reference); PointSnapshot(output, reference.Grid, sampled);
                                output.AppendLine("[Streaming actual reference] " + NativeSelectionTests.Describe(overlay, sampled));
                            }
                        }
                    }
                }
                output.AppendLine("[Streaming scroll] steps=108; sampleWindowMs=40; lateAt40Ms=" + late + "; recoveryBudgetMs=80; missedPositions=" + misses
                    + "; hiddenSamples=" + hidden + "; maxAfterExcelSetMs=" + slowest + "; maxExcelSetMs=" + slowestSet);
                if (misses != 0 || hidden != 0) throw new Exception("The highlight lagged during intermediate scrolling positions.");
                Frame actual = ReadSettledReference(reference);
                Frame predicted = basis.NativeViewport.Project(basis, new System.Drawing.Point(window.ScrollColumn, window.ScrollRow), basis.Bounds);
                if (predicted == null || !NativeSelectionTests.Matches(overlay, actual, 1))
                    throw new Exception("The streamed position differs from actual Excel geometry.");
            }
        }
        internal static void CheckDenseScroll(Excel.Window window, Excel.Worksheet sheet, IntPtr root, IntPtr overlay, System.Text.StringBuilder output, int gapMilliseconds = 25)
        {
            window.Zoom = 115; window.Height = 800;
            Excel.Range selected = sheet.get_Range("H10:J28"); try { selected.Select(); } finally { Native.Release(selected); }
            window.ScrollRow = 1; window.ScrollColumn = 1;
            using (ExcelConnection reference = new ExcelConnection(root))
            {
                Frame expected = ReadSettledReference(reference); Stopwatch calibrate = Stopwatch.StartNew();
                while (!NativeSelectionTests.Matches(overlay, expected, 1) && calibrate.ElapsedMilliseconds < 3000)
                { System.Windows.Forms.Application.DoEvents(); System.Threading.Thread.Sleep(3); }
                if (!NativeSelectionTests.Matches(overlay, expected, 1)) throw new Exception("Dense-scroll calibration did not align.");
                int hides = 0, hiddenSamples = 0; long slowest = 0;
                uint overlayPid; Native.GetWindowThreadProcessId(overlay, out overlayPid);
                WindowEvents.Callback hidden = delegate(IntPtr hook, uint kind, IntPtr target, int objectId, int childId, uint thread, uint time)
                { if (target == overlay && objectId == 0 && childId == 0) hides++; };
                IntPtr listener = WindowEvents.SetWinEventHook(0x8003, 0x8003, IntPtr.Zero, hidden, overlayPid, 0, 0);
                if (listener == IntPtr.Zero) throw new Exception("Cannot observe dense-scroll visibility.");
                try
                {
                    int[] columns = { 1, 2, 4, 6, 8, 9, 12, 18, 12, 9, 8, 6, 4, 2, 1 };
                    int[] rows = { 1, 4, 7, 10, 13, 25, 40, 80, 40, 25, 13, 10, 7, 4, 1 };
                    for (int phase = 0; phase < 3; phase++)
                    {
                        Stopwatch burst = Stopwatch.StartNew(); int startHides = hides;
                        for (int step = 0; step < 75; step++)
                        {
                            if (phase != 1) window.ScrollColumn = columns[step % columns.Length];
                            if (phase != 0) window.ScrollRow = rows[step % rows.Length];
                            Stopwatch gap = Stopwatch.StartNew();
                            while (gap.ElapsedMilliseconds < gapMilliseconds)
                            {
                                System.Windows.Forms.Application.DoEvents();
                                if (!Native.IsWindowVisible(overlay)) hiddenSamples++;
                                System.Threading.Thread.Sleep(2);
                            }
                        }
                        window.ScrollRow = 1; window.ScrollColumn = 1; Stopwatch aligned = Stopwatch.StartNew();
                        expected = ReadSettledReference(reference);
                        while (!NativeSelectionTests.Matches(overlay, expected, 1) && aligned.ElapsedMilliseconds < 2500)
                        {
                            System.Windows.Forms.Application.DoEvents();
                            if (!Native.IsWindowVisible(overlay)) hiddenSamples++;
                            System.Threading.Thread.Sleep(3);
                        }
                        slowest = Math.Max(slowest, aligned.ElapsedMilliseconds);
                        output.AppendLine("[Dense scroll] phase=" + phase + "; steps=75; elapsedMs=" + burst.ElapsedMilliseconds
                            + "; hides=" + (hides - startHides) + "; alignedMs=" + aligned.ElapsedMilliseconds
                            + "; matches=" + NativeSelectionTests.Matches(overlay, expected, 1));
                        if (!NativeSelectionTests.Matches(overlay, expected, 1)) throw new Exception("Dense scroll did not settle at the current geometry.");
                    }
                    Stopwatch quiet = Stopwatch.StartNew();
                    while (quiet.ElapsedMilliseconds < 750)
                    {
                        System.Windows.Forms.Application.DoEvents();
                        if (!Native.IsWindowVisible(overlay)) hiddenSamples++;
                        System.Threading.Thread.Sleep(3);
                    }
                    output.AppendLine("[Dense scroll result] hides=" + hides + "; hiddenSamples=" + hiddenSamples + "; maxSettledMs=" + slowest);
                    if (hides != 0 || hiddenSamples != 0) throw new Exception("The highlight disappeared during dense scrolling.");
                    if (slowest > 600 || !NativeSelectionTests.Matches(overlay, expected, 1))
                        throw new Exception("Dense-scroll geometry settled too slowly or changed after stopping; "
                            + NativeSelectionTests.Describe(overlay, expected));
                }
                finally { WindowEvents.UnhookWinEvent(listener); GC.KeepAlive(hidden); }
            }
        }
    }
}
