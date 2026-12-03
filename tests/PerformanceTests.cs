using System;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelCrosshair
{
    internal static class PerformanceTests
    {
        private static void Check(bool condition, string text)
        {
            if (!condition) throw new Exception("FAIL: " + text);
            Console.WriteLine("PASS: " + text);
        }
        internal static void Run()
        {
            DateTime start = new DateTime(2026, 12, 1);
            ExcelReadScheduler nativeScroll = new ExcelReadScheduler(); bool nativeRequested;
            nativeScroll.TryBegin(start, false, out nativeRequested); nativeScroll.Complete(start, 5, true, false, true);
            int redundantReads = 0;
            for (int ms = 100; ms < 3100; ms += 10)
            {
                DateTime now = start.AddMilliseconds(ms);
                nativeScroll.NoteViewportInput(now); nativeScroll.RequestProjection();
                if (nativeScroll.TryBegin(now, false, false, true, false, out nativeRequested, true))
                { redundantReads++; nativeScroll.Complete(now, 5, true, false, true); }
            }
            Check(redundantReads == 0, "three seconds of confirmed native scrolling cause no redundant COM projections");
            Check(!nativeScroll.TryBegin(start.AddMilliseconds(3289), false, false, true, false, out nativeRequested, true)
                && nativeScroll.TryBegin(start.AddMilliseconds(3290), false, false, true, false, out nativeRequested, true),
                "one authoritative correction becomes eligible 200ms after the scroll burst ends");
            nativeScroll.Complete(start.AddMilliseconds(3290), 5, true, false, true);
            nativeScroll.NoteViewportInput(start.AddMilliseconds(3400)); nativeScroll.RequestProjection();
            Check(!nativeScroll.TryBegin(start.AddMilliseconds(3400), false, false, true, false, out nativeRequested, false)
                && nativeScroll.TryBegin(start.AddMilliseconds(3416), false, false, true, false, out nativeRequested, false),
                "missing native geometry gets a prompt fallback after one observer turn, without waiting for input to stop");
            nativeScroll.Complete(start.AddMilliseconds(3416), 5, true, false, true);
            nativeScroll.NoteViewportInput(start.AddMilliseconds(3500)); nativeScroll.RequestProjection();
            Check(nativeScroll.TryBegin(start.AddMilliseconds(3500), false, false, true, false, out nativeRequested, false),
                "continued input does not postpone an unresolved native fallback");
            nativeScroll.Complete(start.AddMilliseconds(3500), 5, true, false, true);
            nativeScroll.NoteViewportInput(start.AddMilliseconds(3600)); nativeScroll.RequestInteractive(start.AddMilliseconds(3600), false);
            Check(nativeScroll.TryBegin(start.AddMilliseconds(3600), false, false, false, true, out nativeRequested, true),
                "a changed selection bypasses native-scroll debounce");
            OptionalExcelWork optional = new OptionalExcelWork();
            Check(!optional.TryBegin(start, true), "busy Excel receives no optional cache preparation");
            Check(optional.TryBegin(start, false) && !optional.TryBegin(start, false), "optional cache work cannot overlap");
            optional.Complete(start, 15);
            Check(!optional.CanBegin(start.AddMilliseconds(179), false) && optional.TryBegin(start.AddMilliseconds(180), false),
                "optional preparation yields proportionally between batches");
            optional.Complete(start.AddMilliseconds(180), 15000);
            Check(!optional.CanBegin(start.AddSeconds(30), false)
                && optional.TryBegin(start.AddMilliseconds(30180), false),
                "a successful fifteen-second optional query gets thirty seconds of quiet, then can recover");
            Check(optional.LimitUnits(4) == 2, "slow optional work resumes with a smaller native batch");
            optional.Complete(start.AddMilliseconds(30180), 117);
            Check(!optional.CanBegin(start.AddMilliseconds(31583), false)
                && optional.TryBegin(start.AddMilliseconds(31584), false),
                "one 117ms preparation cannot permanently remove both drag and scroll tracking");
            Check(optional.LimitUnits(4) == 1, "repeated slow preparations further reduce work per batch");
            optional.Complete(start.AddMilliseconds(31584), 10);
            for (int batch = 0; batch < 3; batch++)
            {
                DateTime next = start.AddMilliseconds(31734 + batch * 150);
                Check(optional.TryBegin(next, false), "recovered optional batches keep their quiet interval");
                optional.Complete(next, 10);
            }
            Check(optional.LimitUnits(4) == 2, "healthy batches gradually restore capacity instead of staying degraded forever");
            ExcelReadScheduler interactive = new ExcelReadScheduler(); bool interaction;
            interactive.TryBegin(start, false, out interaction); interactive.Complete(start, 40, true, false, true);
            interactive.RequestInteractive(start.AddMilliseconds(10), false);
            Check(interactive.TryBegin(start.AddMilliseconds(80), false, out interaction), "interaction after a normal read does not inherit 480ms of idle cooldown");
            interactive.Complete(start.AddMilliseconds(80), 40, true, false, true);
            int prematureCorrections = 0;
            for (int i = 100; i < 1000; i += 10)
            {
                interactive.RequestInteractive(start.AddMilliseconds(i), true);
                if (interactive.TryBegin(start.AddMilliseconds(i), false, out interaction)) prematureCorrections++;
            }
            Check(prematureCorrections == 0, "ninety native-tracked input changes do not cause ninety COM corrections");
            Check(interactive.TryBegin(start.AddMilliseconds(1070), false, out interaction), "one correction becomes ready after the native-tracked input burst settles");
            interactive.Complete(start.AddMilliseconds(1070), 150, true, false, true);
            interactive.RequestInteractive(start.AddMilliseconds(1100), false);
            Check(!interactive.TryBegin(start.AddMilliseconds(1200), false, out interaction), "slow COM work retains proportional backoff during interaction");
            ExcelReadScheduler projection = new ExcelReadScheduler();
            projection.TryBegin(start, true, out interaction); projection.Complete(start, 150, true, true, true);
            projection.RequestProjection();
            Check(!projection.TryBegin(start.AddMilliseconds(80), true, false, false, out interaction),
                "a projection notification cannot give an unvalidated full read the lightweight allowance");
            Check(projection.TryBegin(start.AddMilliseconds(80), true, false, true, out interaction), "pane projection has a bounded opportunity without inheriting full background-read cooldown");
            projection.Complete(start.AddMilliseconds(80), 5, true, true, true);
            int projectionReads = 0;
            for (int i = 81; i < 1080; i++)
            {
                projection.RequestProjection();
                if (projection.TryBegin(start.AddMilliseconds(i), true, false, true, out interaction))
                { projectionReads++; projection.Complete(start.AddMilliseconds(i), 5, true, true, true); }
            }
            Check(projectionReads <= 12 && projectionReads > 0, "continuous projection requests remain bounded instead of waiting for scrolling to stop");
            projection.RequestProjection(); projection.Complete(start.AddMilliseconds(1080), 5, false, false, true);
            Check(!projection.TryBegin(start.AddMilliseconds(1100), false, false, true, out interaction), "pane projection does not bypass failure backoff");
            ExcelReadScheduler busyProjection = new ExcelReadScheduler();
            busyProjection.TryBegin(start, false, true, out interaction); busyProjection.Complete(start, 40, true, false, true);
            busyProjection.RequestProjection();
            Check(!busyProjection.TryBegin(start.AddMilliseconds(80), false, true, false, out interaction)
                && busyProjection.TryBegin(start.AddMilliseconds(80), false, true, true, out interaction),
                "a validated viewport-only batch can update under host CPU load while full geometry remains deferred");
            busyProjection.Complete(start.AddMilliseconds(80), 48, true, false, true); busyProjection.RequestProjection();
            Check(!busyProjection.TryBegin(start.AddMilliseconds(175), false, true, true, out interaction)
                && busyProjection.TryBegin(start.AddMilliseconds(176), false, true, true, out interaction),
                "a normal viewport read completes its bounded quiet interval before the stale-frame deadline");
            busyProjection.Complete(start.AddMilliseconds(176), 120, true, false, true); busyProjection.RequestProjection();
            Check(!busyProjection.TryBegin(start.AddMilliseconds(500), false, true, true, out interaction),
                "an actually slow viewport batch retains proportional and busy-host protection");
            ExcelReadScheduler correction = new ExcelReadScheduler();
            correction.TryBegin(start, false, out interaction); correction.Complete(start, 5, true, false, true);
            correction.RequestSettledCorrection(start);
            Check(!correction.TryBegin(start.AddMilliseconds(249), false, out interaction)
                && correction.TryBegin(start.AddMilliseconds(250), false, out interaction),
                "full selection and layout correction waits until the scroll burst settles");
            correction.Complete(start.AddMilliseconds(250), 5, true, false, true);
            correction.RequestProjection(); correction.RequestSettledCorrection(start.AddMilliseconds(260));
            Check(correction.TryBegin(start.AddMilliseconds(330), false, false, true, out interaction),
                "a scroll arriving during projection is not delayed by a later full-correction debounce");
            ExcelReadScheduler idle = new ExcelReadScheduler(); bool requested;
            Check(idle.TryBegin(start, false, out requested) && requested, "initial frame is requested immediately");
            idle.Complete(start, 5, true, false, true);
            int reads = 0;
            for (int ms = 1; ms < 10000; ms += 20)
                if (idle.TryBegin(start.AddMilliseconds(ms), false, out requested)) reads++;
            Check(reads == 0, "ten seconds of unchanged state do not poll Excel again");
            Check(idle.TryBegin(start.AddSeconds(10), false, out requested) && !requested, "idle correction is sparse and marked as a fallback");
            ExcelReadScheduler storm = new ExcelReadScheduler(); int stormReads = 0;
            for (int ms = 0; ms < 3000; ms++)
            {
                storm.Request();
                DateTime now = start.AddMilliseconds(ms);
                if (storm.TryBegin(now, false, out requested)) { stormReads++; storm.Complete(now, 5, true, false, true); }
            }
            Check(stormReads <= 30, "3000 event notifications are coalesced to at most 30 reads");
            ExcelReadScheduler slow = new ExcelReadScheduler(); slow.TryBegin(start, false, out requested);
            slow.Request(); slow.Complete(start, 100, true, false, true);
            Check(!slow.TryBegin(start.AddMilliseconds(1199), false, out requested)
                && slow.TryBegin(start.AddMilliseconds(1200), false, out requested) && requested,
                "slow COM work gets proportional quiet time without losing a newer request");
            Check(!slow.TryBegin(start.AddSeconds(5), false, out requested), "a read cannot reenter while another is in flight");
            ExcelReadScheduler busy = new ExcelReadScheduler(); busy.TryBegin(start, false, out requested); busy.Complete(start, 3, false, false, true);
            Check(!busy.TryBegin(start.AddMilliseconds(199), false, out requested) && busy.TryBegin(start.AddMilliseconds(200), false, out requested),
                "busy Excel receives a quiet retry interval instead of a 20ms retry loop");
            busy.Complete(start.AddMilliseconds(200), 3, false, false, true);
            Check(!busy.TryBegin(start.AddMilliseconds(599), false, out requested) && busy.TryBegin(start.AddMilliseconds(600), false, out requested),
                "repeated busy replies increase backoff");
            ExcelReadScheduler failedSlow = new ExcelReadScheduler(); failedSlow.TryBegin(start, false, out requested); failedSlow.Complete(start, 1000, false, false, true);
            Check(!failedSlow.TryBegin(start.AddSeconds(11), false, out requested), "a slow failed connection is not repeated every two seconds");
            ExcelReadScheduler background = new ExcelReadScheduler(); background.TryBegin(start, true, out requested); background.Complete(start, 5, true, true, true);
            Check(!background.TryBegin(start.AddSeconds(29), true, out requested) && background.TryBegin(start.AddSeconds(30), true, out requested),
                "background Excel uses a thirty-second fallback");
            ExcelReadScheduler alwaysBusy = new ExcelReadScheduler();
            int busyReads = 0;
            for (int ms = 0; ms < 10000; ms += 20)
            {
                DateTime now = start.AddMilliseconds(ms); alwaysBusy.Request();
                if (alwaysBusy.TryBegin(now, false, true, out requested))
                {
                    busyReads++; alwaysBusy.Complete(now, 5, true, false, true);
                }
            }
            Check(busyReads == 5, "sustained high CPU allows the first frame and bounded recovery without starving forever");
            ExcelReadScheduler recovery = new ExcelReadScheduler(); recovery.TryBegin(start, false, true, out requested);
            recovery.Complete(start, 5, false, false, true);
            Check(!recovery.TryBegin(start.AddMilliseconds(1999), false, true, out requested)
                && recovery.TryBegin(start.AddSeconds(2), false, true, out requested),
                "an E_FAIL connection can retry under sustained high CPU without a restart");
            recovery.Complete(start.AddSeconds(2), 2000, false, false, true);
            recovery.TargetChanged(start.AddSeconds(3));
            Check(recovery.TryBegin(start.AddMilliseconds(3100), false, true, out requested),
                "changing Excel windows cannot inherit another workbook's long error cooldown");
            ExcelReadScheduler selection = new ExcelReadScheduler();
            selection.TryBegin(start, true, true, out requested);
            selection.Complete(start, 150, true, true, true, 8);
            selection.RequestInteractive(start.AddMilliseconds(10), false);
            Check(selection.TryBegin(start.AddMilliseconds(80), true, true, false, true, out requested),
                "a real selection change with fast geometry avoids connection and background CPU cooldown");
            selection.Complete(start.AddMilliseconds(80), 100, true, true, true, 100);
            selection.RequestInteractive(start.AddMilliseconds(100), false);
            Check(!selection.TryBegin(start.AddMilliseconds(200), true, true, false, true, out requested),
                "an actually slow geometry read still throttles subsequent real selection changes");
            ExcelReadScheduler selectionStorm = new ExcelReadScheduler(); int selectionReads = 0;
            selectionStorm.TryBegin(start, false, true, out requested); selectionStorm.Complete(start, 5, true, false, true);
            for (int ms = 1; ms <= 2000; ms++)
            {
                selectionStorm.RequestInteractive(start.AddMilliseconds(ms), false);
                if (selectionStorm.TryBegin(start.AddMilliseconds(ms), false, true, false, true, out requested))
                { selectionReads++; selectionStorm.Complete(start.AddMilliseconds(ms), 5, true, false, true); }
            }
            Check(selectionReads > 0 && selectionReads <= 25,
                "two thousand real selection notifications remain limited to at most 25 reads in two seconds");
            selectionStorm.Complete(start.AddMilliseconds(2000), 5, false, false, true);
            selectionStorm.RequestInteractive(start.AddMilliseconds(2001), false);
            Check(!selectionStorm.TryBegin(start.AddMilliseconds(2080), false, true, false, true, out requested),
                "new selections cannot bypass an actual failed geometry read");
            ExcelReadScheduler obsolete = new ExcelReadScheduler();
            obsolete.TryBegin(start, false, true, out requested);
            obsolete.CompleteObsolete(start.AddMilliseconds(1500));
            Check(!obsolete.TryBegin(start.AddMilliseconds(1599), false, true, out requested)
                && obsolete.TryBegin(start.AddMilliseconds(1600), false, true, out requested),
                "a slow read invalidated by loading retries the new geometry after 100ms instead of eighteen seconds");
            obsolete.CompleteObsolete(start.AddMilliseconds(1600));
            Check(!obsolete.TryBegin(start.AddMilliseconds(1799), false, true, out requested)
                && obsolete.TryBegin(start.AddMilliseconds(1800), false, true, out requested),
                "repeatedly changing viewports receive increasing quiet time");
            obsolete.Complete(start.AddMilliseconds(1800), 1500, false, false, true);
            Check(!obsolete.TryBegin(start.AddMilliseconds(3000), false, true, out requested),
                "an actual slow COM failure keeps its original protective backoff");
            ExcelReadScheduler moving = new ExcelReadScheduler();
            moving.TryBegin(start, false, out requested); moving.Complete(start, 20, true, false, true);
            for (int batch = 0; batch < 10; batch++)
            {
                DateTime now = start.AddMilliseconds(100 + batch * 100);
                moving.RequestProjection();
                Check(moving.TryBegin(now, false, true, true, out requested),
                    "bounded viewport work remains scheduled during continuing native position changes");
                moving.CompleteObsolete(now, 20, true);
                Check(!moving.TryBegin(now.AddMilliseconds(79), false, true, true, out requested),
                    "discarded origin reads still yield the normal projection quiet interval");
            }
            Check(moving.TryBegin(start.AddMilliseconds(1080), false, true, true, out requested),
                "notification churn cannot escalate a fast viewport-only read into two seconds of starvation");
            moving.CompleteObsolete(start.AddMilliseconds(1080), 120, true);
            Check(!moving.TryBegin(start.AddMilliseconds(2000), false, true, true, out requested),
                "a genuinely slow torn viewport read retains proportional protection");
        }
        internal static int RecoveryCheck()
        {
            if (Native.FindVisibleExcel() == IntPtr.Zero) { Console.WriteLine("FAIL: no visible Excel for recovery acceptance."); return 1; }
            string previousLog = Log.FilePath;
            string temporaryLog = Path.Combine(Path.GetTempPath(), "crosshair-recovery-" + Guid.NewGuid().ToString("N") + ".log");
            Log.FilePath = temporaryLog;
            int attempts = 0;
            try
            {
                Stopwatch elapsed = Stopwatch.StartNew();
                bool sawVisible = false, sawAligned = false;
                using (CrosshairContext context = new CrosshairContext(false,
                    delegate(IntPtr root)
                    {
                        if (++attempts == 1) throw new System.Runtime.InteropServices.COMException("Controlled first-connection E_FAIL", unchecked((int)0x80004005));
                        return new ExcelConnection(root);
                    }, delegate { return true; }))
                using (System.Windows.Forms.Timer stop = new System.Windows.Forms.Timer { Interval = 100 })
                {
                    stop.Tick += delegate
                    {
                        if (context.OverlayVisible && context.LastFrame != null)
                        {
                            sawVisible = true;
                            Native.Rect bounds;
                            sawAligned |= Native.GetWindowRect(context.OverlayHandle, out bounds)
                                && System.Drawing.Rectangle.FromLTRB(bounds.Left, bounds.Top, bounds.Right, bounds.Bottom) == context.LastFrame.Bounds;
                        }
                        if (elapsed.ElapsedMilliseconds >= 7000 || (context.OverlayVisible && elapsed.ElapsedMilliseconds >= 4500))
                        { stop.Stop(); context.ExitThread(); }
                    };
                    stop.Start(); Application.Run(context);
                    Check(attempts >= 2 && context.ConnectionCount > 0, "real Excel reconnects after a controlled E_FAIL while CPU is classified busy");
                    Check(context.RenderCount > 0 && sawVisible,
                        "recovery produces a visible native overlay from an actual Excel selection");
                    Check(sawAligned,
                        "recovered overlay is aligned with the real Excel grid bounds");
                    Console.WriteLine("[Recovery] elapsedMs=" + elapsed.ElapsedMilliseconds + "; batches=" + context.ComBatchCount
                        + "; reads=" + context.ComReadCount + "; renders=" + context.RenderCount + "; COMworkMs=" + context.ComWorkMs.ToString("F2"));
                    Check(context.ComBatchCount <= 5, "recovering the missing cross does not restore dense COM polling");
                }
                return 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            finally { Log.FilePath = previousLog; if (File.Exists(temporaryLog)) File.Delete(temporaryLog); }
        }
        internal static int LoadCheck()
        {
            IntPtr root = Native.FindVisibleExcel();
            if (root == IntPtr.Zero) { Console.WriteLine("SKIP: no visible Excel for bounded load check."); return 0; }
            uint pid; Native.GetWindowThreadProcessId(root, out pid);
            string previousLog = Log.FilePath, temporaryLog = Path.Combine(Path.GetTempPath(), "crosshair-load-" + Guid.NewGuid().ToString("N") + ".log");
            Log.FilePath = temporaryLog;
            try
            {
                using (Process excel = Process.GetProcessById((int)pid))
                {
                    excel.Refresh(); double before = excel.TotalProcessorTime.TotalMilliseconds;
                    Stopwatch baseline = Stopwatch.StartNew(); Thread.Sleep(2000); excel.Refresh();
                    double baselineRate = (excel.TotalProcessorTime.TotalMilliseconds - before) / baseline.Elapsed.TotalMilliseconds;
                    excel.Refresh(); before = excel.TotalProcessorTime.TotalMilliseconds;
                    Stopwatch active = Stopwatch.StartNew();
                    using (CrosshairContext context = new CrosshairContext(false))
                    using (System.Windows.Forms.Timer stop = new System.Windows.Forms.Timer { Interval = 100 })
                    {
                        string warning; context.SetAppearance(SettingsStore.Load(SettingsStore.DefaultPath, out warning).Appearance);
                        stop.Tick += delegate { if (active.ElapsedMilliseconds >= 8000 || context.ComBatchCount > 20) { stop.Stop(); context.ExitThread(); } };
                        stop.Start(); Application.Run(context);
                        excel.Refresh();
                        Console.WriteLine("[Load] seconds=" + active.Elapsed.TotalSeconds.ToString("F2") + "; batches=" + context.ComBatchCount + "; reads=" + context.ComReadCount
                            + "; cachedReads=" + context.CachedReadCount + "; COMworkMs=" + context.ComWorkMs.ToString("F2")
                            + "; baselineExcelCoreCpu=" + (baselineRate * 100).ToString("F2")
                            + "%; enabledExcelCoreCpu=" + ((excel.TotalProcessorTime.TotalMilliseconds - before) / active.Elapsed.TotalMilliseconds * 100).ToString("F2") + "%");
                        Check(context.ComBatchCount <= 20, "bounded live load check stays within its call budget");
                        Console.WriteLine(context.RenderCount > 0 ? "[Load] Real Excel rendered successfully." : "[Load] No real frame; busy/unavailable host was deferred. This is not an end-to-end performance acceptance.");
                    }
                }
                return 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            finally { Log.FilePath = previousLog; if (File.Exists(temporaryLog)) File.Delete(temporaryLog); }
        }
        internal static int LargeWorkbookCheck()
        {
            Excel.Application app = null; Excel.Workbooks books = null; Excel.Workbook book = null;
            Excel.Sheets sheets = null; Excel.Worksheet sheet = null; Excel.Windows windows = null; Excel.Window window = null;
            System.Collections.Generic.HashSet<int> existing = new System.Collections.Generic.HashSet<int>(); int testPid = 0;
            foreach (Process process in Process.GetProcessesByName("EXCEL")) using (process) existing.Add(process.Id);
            try
            {
                app = new Excel.Application(); app.DisplayAlerts = false;
                books = app.Workbooks; book = books.Add(); sheets = book.Worksheets; sheet = (Excel.Worksheet)sheets[1];
                windows = book.Windows; window = windows[1]; window.WindowState = Excel.XlWindowState.xlNormal;
                window.Left = -20000; window.Top = 0; window.Width = 700; window.Height = 500;
                IntPtr root = new IntPtr(window.Hwnd); uint pid; Native.GetWindowThreadProcessId(root, out pid); testPid = (int)pid;
                foreach (int rows in new[] { 200, 100000 })
                {
                    Stopwatch load = Stopwatch.StartNew();
                    Excel.Range data = sheet.get_Range("A1:T" + rows), formulas = sheet.get_Range("U1:U" + rows);
                    try { data.Value2 = 123.456; formulas.FormulaR1C1 = "=SUM(RC[-20]:RC[-1])+ROW()"; }
                    finally { Native.Release(formulas); Native.Release(data); }
                    app.Calculate();
                    Console.WriteLine("[LargeWorkbook] rows=" + rows + "; populatedCells=" + (rows * 21) + "; fillMs=" + load.ElapsedMilliseconds);
                    Excel.Range selected = sheet.get_Range("D8:F12"); try { selected.Select(); } finally { Native.Release(selected); }
                    window.Visible = true; app.Visible = true; window.Activate();
                    if (rows == 200) CheckOptionalPreparation(root);
                    using (ExcelConnection reference = new ExcelConnection(root))
                    {
                        string location; Stopwatch read = Stopwatch.StartNew(); Frame initial = reference.ReadFrame(out location);
                        double initialReadMs = read.Elapsed.TotalMilliseconds;
                        read.Restart(); reference.PrepareDragLayout(initial); double cacheMs = read.Elapsed.TotalMilliseconds;
                        Console.WriteLine("[LargeWorkbook] rows=" + rows + "; geometryMs=" + initialReadMs.ToString("F2") + "; layoutMs=" + cacheMs.ToString("F2"));
                        foreach (bool classifyBusy in rows == 200 ? new[] { false } : new[] { false, true })
                        using (CrosshairContext engine = new CrosshairContext(false, null,
                            classifyBusy ? (Func<IntPtr, DateTime, bool>)delegate { return true; } : null))
                        {
                            Stopwatch ready = Stopwatch.StartNew();
                            while (!engine.OverlayVisible && ready.ElapsedMilliseconds < 5000) { Application.DoEvents(); Thread.Sleep(2); }
                            Check(engine.OverlayVisible, "real " + rows + "-row workbook produces its first highlight; busyClassifier=" + classifyBusy);
                            long firstMs = ready.ElapsedMilliseconds, slowest = 0;
                            foreach (string address in new[] { "F6:H10", "C12:G17", "H4:J8", "D8:F12" })
                            {
                                Stopwatch quiet = Stopwatch.StartNew();
                                while (quiet.ElapsedMilliseconds < 120) { Application.DoEvents(); Thread.Sleep(2); }
                                Stopwatch response = Stopwatch.StartNew();
                                selected = sheet.get_Range(address); try { selected.Select(); } finally { Native.Release(selected); }
                                Frame expected = reference.ReadFrame(out location);
                                while (!NativeSelectionTests.Matches(engine.OverlayHandle, expected, 1) && response.ElapsedMilliseconds < 4000)
                                { Application.DoEvents(); Thread.Sleep(2); }
                                Check(NativeSelectionTests.Matches(engine.OverlayHandle, expected, 1), "large-workbook selected range is aligned: " + address);
                                slowest = Math.Max(slowest, response.ElapsedMilliseconds);
                                Console.WriteLine("[LargeResponse] rows=" + rows + "; busyClassifier=" + classifyBusy + "; address=" + address + "; elapsedMs=" + response.ElapsedMilliseconds);
                            }
                            Console.WriteLine("[LargeSummary] rows=" + rows + "; busyClassifier=" + classifyBusy + "; firstMs=" + firstMs
                                + "; maxSelectionMs=" + slowest + "; batches=" + engine.ComBatchCount + "; reads=" + engine.ComReadCount
                                + "; comWorkMs=" + engine.ComWorkMs.ToString("F2"));
                            Console.WriteLine("[LargeCache] batches=" + engine.CacheBatchCount + "; workMs=" + engine.CacheWorkMs.ToString("F2"));
                            Check(firstMs < 1500 && slowest < 600, "large-workbook display and selection responses stay within the measured latency budget");
                            long readsBeforeIdle = engine.ComReadCount;
                            Stopwatch idleWindow = Stopwatch.StartNew();
                            while (idleWindow.ElapsedMilliseconds < 1600) { Application.DoEvents(); Thread.Sleep(3); }
                            if (!classifyBusy) Check(engine.DragLayoutReady, "idle preparation makes drag preview available for the real workbook");
                            Check(engine.CacheBatchCount <= 3 && engine.ComReadCount - readsBeforeIdle <= 1,
                                "finishing optional preview cache does not repeatedly reread worksheet selections");
                            Console.WriteLine("[LargeIdle] rows=" + rows + "; busyClassifier=" + classifyBusy + "; cacheBatches=" + engine.CacheBatchCount
                                + "; cacheMs=" + engine.CacheWorkMs.ToString("F2") + "; extraGeometryReads=" + (engine.ComReadCount - readsBeforeIdle));
                        }
                    }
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
                if (testPid != 0 && !existing.Contains(testPid))
                {
                    try { using (Process process = Process.GetProcessById(testPid)) if (!process.WaitForExit(1000)) { process.Kill(); process.WaitForExit(2000); } }
                    catch (ArgumentException) { }
                }
            }
        }
        private static void CheckOptionalPreparation(IntPtr root)
        {
            string previousLog = Log.FilePath;
            string temporaryLog = Path.Combine(Path.GetTempPath(), "crosshair-cache-priority-" + Guid.NewGuid().ToString("N") + ".log");
            Log.FilePath = temporaryLog;
            try
            {
                ExcelConnection connection = null;
                using (CrosshairContext engine = new CrosshairContext(false, delegate(IntPtr target)
                {
                    connection = new ExcelConnection(target);
                    connection.OptionalWork.TryBegin(DateTime.UtcNow, false);
                    connection.OptionalWork.Complete(DateTime.UtcNow, 117); // Actual user's slow-batch regression.
                    return connection;
                }, delegate { return false; }))
                {
                    Stopwatch recovery = Stopwatch.StartNew();
                    bool nativePending = false;
                    while (!engine.DragLayoutReady && recovery.ElapsedMilliseconds < 4500)
                    {
                        Application.DoEvents(); Thread.Sleep(3);
                        if (connection != null) nativePending |= connection.NativeScrollPreparationPending;
                        if (engine.NativeMetricBatchCount != 0 && engine.CacheBatchCount == 0)
                            throw new Exception("Native prefetch ran before the first required drag-layout opportunity.");
                    }
                    Check(nativePending, "real Excel fixture has pending native metric work during preview preparation");
                    Check(engine.DragLayoutReady && engine.CacheBatchCount > 0,
                        "current-view drag layout gets the first preparation opportunity and recovers alongside pending native work");
                    Check(recovery.ElapsedMilliseconds >= 1404 && recovery.ElapsedMilliseconds < 4500,
                        "the actual 117ms slow-batch cooldown recovers without permanently losing preview");
                    Check(connection.PreparedAxisCount > 0 && engine.ComReadCount <= 2,
                        "cache recovery retains actual sizes without increasing worksheet selection polling");
                    Console.WriteLine("[OptionalRecovery] elapsedMs=" + recovery.ElapsedMilliseconds + "; cacheBatches=" + engine.CacheBatchCount
                        + "; nativeMetricBatches=" + engine.NativeMetricBatchCount + "; preparedAxes=" + connection.PreparedAxisCount);
                }
            }
            finally
            {
                Log.FilePath = previousLog;
                if (File.Exists(temporaryLog)) File.Delete(temporaryLog);
            }
        }
    }
}
