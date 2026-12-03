using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelCrosshair
{
    // Repeatable comparison on our own unsaved workbook. Raw wheel notifications
    // are replayed alongside real Excel scroll changes; this measures work, not
    // physical mouse end-to-end latency. No user workbook is opened or saved.
    internal static class InteractionLoadTests
    {
        private sealed class PixelObservation
        {
            internal long Started, Milliseconds;
            internal volatile bool Done;
            internal bool Matched;
            internal int Hidden;
            internal Exception Error;
        }
        // Sampling must not share the COM/UI publisher's message pump. Otherwise
        // an optional Excel read can make an already-aligned overlay LOOK late
        // merely because the assertion itself did not run until that read ended.
        private sealed class PixelSampler : IDisposable
        {
            private readonly IntPtr _grid, _overlay;
            private readonly Frame _basis;
            private readonly AutoResetEvent _wake = new AutoResetEvent(false);
            private readonly Thread _thread;
            private PixelObservation _pending;
            private volatile bool _stop;
            internal PixelSampler(IntPtr grid, IntPtr overlay, Frame basis)
            {
                _grid = grid; _overlay = overlay; _basis = basis.CopyAt(basis.Bounds);
                _thread = new Thread(Run) { IsBackground = true, Name = "Crosshair pixel latency sampler" };
                _thread.Start();
            }
            internal PixelObservation Begin(long started)
            {
                PixelObservation sample = new PixelObservation { Started = started };
                Interlocked.Exchange(ref _pending, sample); _wake.Set(); return sample;
            }
            private void Run()
            {
                while (!_stop)
                {
                    _wake.WaitOne(1000); if (_stop) return;
                    PixelObservation sample = Interlocked.Exchange(ref _pending, null);
                    if (sample == null) continue;
                    try
                    {
                        do
                        {
                            var caret = NativeSelection.Read(_grid);
                            Frame expected = NativeSelection.Project(_basis, caret, Native.ClientBounds(_grid), true, false, _basis.InputRevision);
                            if (!Native.IsWindowVisible(_overlay)) sample.Hidden++;
                            bool matches = expected != null && NativeSelectionTests.Matches(_overlay, expected, 1)
                                && caret == NativeSelection.Read(_grid);
                            sample.Milliseconds = (Stopwatch.GetTimestamp() - sample.Started) * 1000 / Stopwatch.Frequency;
                            if (matches && sample.Milliseconds <= 80) { sample.Matched = true; break; }
                            Thread.Sleep(1);
                        } while (!_stop && sample.Milliseconds < 80);
                    }
                    catch (Exception error) { sample.Error = error; }
                    finally { sample.Done = true; }
                }
            }
            public void Dispose()
            {
                _stop = true; _wake.Set();
                if (!_thread.Join(1500)) throw new TimeoutException("Pixel sampler did not exit.");
                _wake.Dispose();
            }
        }
        private const BindingFlags Members = BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic;
        private static object Get(object target, string name)
        { return target.GetType().GetProperty(name, Members).GetValue(target, null); }
        private static double Number(object target, string name) { return target == null ? 0 : Convert.ToDouble(Get(target, name)); }
        private static void Pump(int milliseconds)
        {
            Stopwatch wait = Stopwatch.StartNew();
            do { Application.DoEvents(); Thread.Sleep(2); } while (wait.ElapsedMilliseconds < milliseconds);
        }
        private static void Check(bool value, string message)
        { if (!value) throw new Exception(message); }
        internal static int Run(string report)
        {
            StringBuilder output = new StringBuilder();
            Excel.Application app = null; Excel.Workbooks books = null; Excel.Workbook book = null;
            Excel.Sheets sheets = null; Excel.Worksheet sheet = null; Excel.Windows windows = null; Excel.Window window = null;
            HashSet<int> existing = new HashSet<int>(); int testPid = 0; bool owned = false;
            string temporaryLog = report + ".engine";
            foreach (Process p in Process.GetProcessesByName("EXCEL")) using (p) existing.Add(p.Id);
            try
            {
                Check(ProcessIntegrity.Current == 0x2000, "Load comparison requires ordinary desktop integrity.");
                app = new Excel.Application();
                uint pid; Native.GetWindowThreadProcessId(new IntPtr(app.Hwnd), out pid); testPid = (int)pid;
                Check(testPid != 0 && !existing.Contains(testPid), "Test must own a new Excel process before changing anything."); owned = true;
                app.DisplayAlerts = false;
                bool controls = File.Exists(report + ".controls");
                string sourcePath = controls ? File.ReadAllText(report + ".controls") : null;
                books = app.Workbooks;
                book = String.IsNullOrEmpty(sourcePath) ? books.Add() : books.Open(sourcePath, UpdateLinks: 0, ReadOnly: true,
                    IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false);
                if (!String.IsNullOrEmpty(sourcePath)) Check(book.ReadOnly, "The provided workbook must remain read-only.");
                sheets = book.Worksheets; sheet = (Excel.Worksheet)sheets[1];
                windows = book.Windows; window = windows[1]; app.Visible = true;
                window.WindowState = Excel.XlWindowState.xlNormal;
                Check(Native.SetWindowPos(new IntPtr(window.Hwnd), IntPtr.Zero, -20000, 0, 1200, 800, 0x4 | 0x10),
                    "Could not place the owned test window outside the working desktop.");
                if (!controls)
                {
                    Excel.Range data = sheet.get_Range("A1:T100000");
                    try { data.Value2 = 123.456; } finally { Native.Release(data); }
                }
                app.Visible = true; window.Activate();
                IntPtr root = new IntPtr(window.Hwnd);
                if (controls)
                {
                    string previousLog = Log.FilePath; Log.FilePath = temporaryLog;
                    try
                    {
                        if (File.Exists(report + ".pixels"))
                        {
                            window.Caption = "十字光标像素验证（自动测试）";
                            Native.SetWindowPos(root, IntPtr.Zero, 60, 60, 0, 0, 0x1 | 0x4 | 0x10);
                            using (CrosshairContext engine = new CrosshairContext(false, fixedRoot: root))
                                CheckVisibleCellPixels(window, sheet, root, engine, output, report);
                        }
                        else CheckScrollControls(window, sheet, root, output, !String.IsNullOrEmpty(sourcePath));
                        return 0;
                    }
                    finally { Log.FilePath = previousLog; }
                }
                Assembly previous = Assembly.LoadFrom(File.ReadAllText(report + ".baseline"));
                Assembly current = Assembly.GetExecutingAssembly();
                Assembly[] versions = { null, previous, current, null };
                string[] labels = { "disabled-before", "dev.11", "candidate", "disabled-after" };
                double oldReads = 0, newReads = 0;
                using (Process excel = Process.GetProcessById(testPid))
                for (int mode = 0; mode < versions.Length; mode++)
                {
                    window.ScrollRow = 101; window.ScrollColumn = 1;
                    Excel.Range selected = sheet.get_Range("H105"); try { selected.Select(); } finally { Native.Release(selected); }
                    object engine = null, observer = null;
                    FieldInfo log = null; object priorLog = null;
                    try
                    {
                        if (versions[mode] != null)
                        {
                            log = versions[mode].GetType("ExcelCrosshair.Log").GetField("FilePath", BindingFlags.Static | BindingFlags.NonPublic);
                            priorLog = log.GetValue(null); log.SetValue(null, temporaryLog);
                            Type type = versions[mode].GetType("ExcelCrosshair.CrosshairContext");
                            engine = type.GetConstructors(Members)[0].Invoke(new object[] { false, null, null, root });
                            observer = type.GetField("_overlay", Members).GetValue(engine);
                            Stopwatch ready = Stopwatch.StartNew();
                            while (!(bool)Get(engine, "OverlayVisible") && ready.ElapsedMilliseconds < 8000) Pump(20);
                            Check((bool)Get(engine, "OverlayVisible"), labels[mode] + " did not display its first frame.");
                            Pump(5000); // Both versions get the same cache preparation window.
                        }
                        else Pump(500);
                        excel.Refresh(); double idleCpu = excel.TotalProcessorTime.TotalMilliseconds;
                        Stopwatch idle = Stopwatch.StartNew(); Pump(1500); excel.Refresh();
                        double idleRate = (excel.TotalProcessorTime.TotalMilliseconds - idleCpu) / idle.Elapsed.TotalMilliseconds * 100;
                        double reads = Number(engine, "ComReadCount"), work = Number(engine, "ComWorkMs"), cache = Number(engine, "CacheWorkMs");
                        double hides = Number(engine, "OverlayHideCount"), frames = Number(observer, "NativeScrollFrameCount");
                        MethodInfo notify = engine == null ? null : engine.GetType().GetMethod("RequestViewportRead", Members);
                        List<double> commands = new List<double>();
                        excel.Refresh(); double cpu = excel.TotalProcessorTime.TotalMilliseconds;
                        Stopwatch active = Stopwatch.StartNew();
                        for (int step = 0; step < 120; step++)
                        {
                            Stopwatch action = Stopwatch.StartNew();
                            int phase = step % 20, column = phase < 10 ? 1 + phase : 20 - phase;
                            window.ScrollColumn = column; window.ScrollRow = 101 + step % 7;
                            commands.Add(action.Elapsed.TotalMilliseconds);
                            if (notify != null) notify.Invoke(engine, null);
                            Pump(Math.Max(1, 40 - (int)action.ElapsedMilliseconds));
                        }
                        excel.Refresh(); commands.Sort();
                        double actualReads = Number(engine, "ComReadCount") - reads;
                        output.AppendLine("[InteractionLoad] " + labels[mode] + "; steps=120; elapsedMs=" + active.ElapsedMilliseconds
                            + "; idleExcelCoreCpu=" + idleRate.ToString("F2")
                            + "; activeExcelCoreCpu=" + ((excel.TotalProcessorTime.TotalMilliseconds - cpu) / active.Elapsed.TotalMilliseconds * 100).ToString("F2")
                            + "; comReads=" + actualReads + "; comWorkMs=" + (Number(engine, "ComWorkMs") - work).ToString("F1")
                            + "; optionalWorkMs=" + (Number(engine, "CacheWorkMs") - cache).ToString("F1")
                            + "; nativeFrames=" + (Number(observer, "NativeScrollFrameCount") - frames)
                            + "; hides=" + (Number(engine, "OverlayHideCount") - hides)
                            + "; excelCommandP95Ms=" + commands[(int)(commands.Count * .95)].ToString("F2"));
                        File.WriteAllText(report, output.ToString(), Encoding.UTF8);
                        if (mode == 1) oldReads = actualReads;
                        if (mode == 2) newReads = actualReads;
                        if (engine != null)
                        {
                            Pump(600);
                            using (ExcelConnection reference = new ExcelConnection(root))
                            {
                                string location; Frame expected = reference.ReadFrame(out location);
                                Check(NativeSelectionTests.Matches((IntPtr)Get(engine, "OverlayHandle"), expected, 1), labels[mode] + " ended at the wrong pixels.");
                            }
                            output.AppendLine("[Aligned] " + labels[mode] + "; final native overlay matches Excel geometry.");
                        }
                    }
                    finally
                    {
                        if (engine != null) ((IDisposable)engine).Dispose();
                        if (log != null) log.SetValue(null, priorLog);
                    }
                }
                Check(oldReads > 10 && newReads <= oldReads / 3, "Candidate did not remove most redundant scrolling COM reads.");
                output.AppendLine("PASS: actual Excel scroll workload retains alignment with at least two thirds fewer COM reads.");
                return 0;
            }
            catch (Exception error)
            {
                if (File.Exists(temporaryLog))
                {
                    string[] lines = File.ReadAllLines(temporaryLog);
                    for (int index = Math.Max(0, lines.Length - 80); index < lines.Length; index++)
                        output.AppendLine("[Engine trace] " + lines[index]);
                }
                output.AppendLine("FAIL: " + error); return 1;
            }
            finally
            {
                if (owned) { if (book != null) book.Close(false); if (app != null) app.Quit(); }
                Native.Release(window); Native.Release(windows); Native.Release(sheet); Native.Release(sheets);
                Native.Release(book); Native.Release(books); Native.Release(app);
                if (owned)
                    try { using (Process p = Process.GetProcessById(testPid)) if (!p.WaitForExit(1000)) { p.Kill(); p.WaitForExit(2000); } }
                    catch (ArgumentException) { }
                File.WriteAllText(report, output.ToString(), Encoding.UTF8);
                if (File.Exists(temporaryLog)) File.Delete(temporaryLog);
            }
        }
        private static void CheckScrollControls(Excel.Window window, Excel.Worksheet sheet, IntPtr root, StringBuilder output, bool providedWorkbook)
        {
            int mismatches = 0;
            foreach (int view in providedWorkbook ? new[] { 1 } : new[] { 1, 3, 2, 1 })
            {
                window.View = (Excel.XlWindowView)view;
                foreach (int column in new[] { 1, 4, 16, 40, 1 })
                {
                    window.ScrollColumn = column; window.ScrollRow = column == 1 ? 101 : 110;
                    Pump(100);
                    PointCapture(window, root, output, ref mismatches);
                }
            }
            window.DisplayHorizontalScrollBar = false;
            foreach (int column in new[] { 4, 16, 40, 1 })
            { window.ScrollColumn = column; Pump(100); PointCapture(window, root, output, ref mismatches); }
            window.DisplayHorizontalScrollBar = true;
            window.SplitColumn = 2; window.SplitRow = 3; window.FreezePanes = true; Pump(100);
            window.ScrollColumn = 8; window.ScrollRow = 150; Pump(100);
            window.FreezePanes = false; window.SplitColumn = 0; window.SplitRow = 0;
            foreach (int column in new[] { 1, 4, 16, 40, 1 })
            { window.ScrollColumn = column; window.ScrollRow = 4998; Pump(100); PointCapture(window, root, output, ref mismatches); }
            NativeScrollBars bound = NativeScrollBars.Find(root);
            Check(bound != null && bound.BindingValid, "Current scrollbar binding must be valid.");
            window.DisplayHorizontalScrollBar = false; window.DisplayVerticalScrollBar = false; Pump(40);
            Check(!bound.BindingValid, "Hiding previously visible controls must invalidate cached binding.");
            NativeScrollBars refreshed = bound.Refresh();
            Check(refreshed != null && refreshed.BindingValid && refreshed.Horizontal == bound.Horizontal && refreshed.Vertical == bound.Vertical,
                "When both axes are deliberately hidden, rebinding must retain primary controls, not the unused split controls.");
            window.ScrollColumn = 16; window.ScrollRow = 5010; Pump(100); PointCapture(window, root, output, ref mismatches);
            window.DisplayHorizontalScrollBar = true; window.DisplayVerticalScrollBar = true; Pump(40);
            Check(mismatches == 0, "Native scrollbar selection did not match the actual Excel origin; mismatches=" + mismatches);
            output.AppendLine("PASS: native positions agree with Excel across worksheet views.");
            ((Excel._Worksheet)sheet).Activate();
            using (CrosshairContext engine = new CrosshairContext(false, fixedRoot: root))
            {
                Stopwatch ready = Stopwatch.StartNew();
                while (!engine.OverlayVisible && ready.ElapsedMilliseconds < 8000) Pump(10);
                Check(engine.OverlayVisible, "The post-split fast-scroll fixture has no visible highlight.");
                ExcelDiagnostics.CheckStreamingScroll(window, sheet, root, engine.OverlayHandle, output);
                ExcelDiagnostics.CheckDenseScroll(window, sheet, root, engine.OverlayHandle, output, 8);
                output.AppendLine("PASS: post-split continuous four-direction scrolling includes 108 intermediate positions and 225 dense updates with an 8ms gap.");
            }
        }
        private static void CheckVisibleCellPixels(Excel.Window window, Excel.Worksheet sheet, IntPtr root, CrosshairContext engine, StringBuilder output, string report)
        {
            window.ScrollColumn = 3; window.ScrollRow = 1360;
            Excel.Range selected = sheet.get_Range("H1370"); try { selected.Select(); } finally { Native.Release(selected); }
            IntPtr grid = Native.FindGrid(root); Stopwatch ready = Stopwatch.StartNew();
            File.WriteAllText(report + ".pixel-ready", "window=" + root + "; caption=" + window.Caption);
            while ((engine.LastFrame == null || !NativeSelection.IsSingleCell(engine.LastFrame)
                || !NativeSelection.MatchesCalibration(engine.LastFrame, NativeSelection.Read(grid))) && ready.ElapsedMilliseconds < 60000) Pump(10);
            Frame basis = engine.LastFrame;
            Check(basis != null && NativeSelection.IsSingleCell(basis) && NativeSelection.MatchesCalibration(basis, NativeSelection.Read(grid)),
                "Visible-cell fixture did not establish its actual border.");
            OverlayPresenter observer = (OverlayPresenter)typeof(CrosshairContext).GetField("_overlay", Members).GetValue(engine);
            long before = observer.PreciseScrollFrameCount; int hides = engine.OverlayHideCount, misses = 0, late = 0, hidden = 0;
            long slowest = 0; int[] columns = { 3, 4, 5, 3, 2, 1, 2, 4 };
            int[] rows = { 1360, 1363, 1366, 1362, 1358, 1355, 1358, 1361 };
            MethodInfo notify = typeof(CrosshairContext).GetMethod("RequestViewportRead", Members);
            using (PixelSampler sampler = new PixelSampler(grid, engine.OverlayHandle, basis))
            for (int step = 0; step < 96; step++)
            {
                int phase = step / 32, index = step % columns.Length;
                if (phase != 1) window.ScrollColumn = columns[index];
                if (phase != 0) window.ScrollRow = rows[index];
                long started = Stopwatch.GetTimestamp(); notify.Invoke(engine, null);
                PixelObservation sample = sampler.Begin(started);
                Stopwatch wait = Stopwatch.StartNew();
                while (!sample.Done && wait.ElapsedMilliseconds < 1500) Pump(2);
                Check(sample.Done && sample.Error == null, "Independent pixel sampling did not complete: " + sample.Error);
                hidden += sample.Hidden;
                if (!sample.Matched) misses++;
                if (sample.Milliseconds > 32) late++;
                slowest = Math.Max(slowest, sample.Milliseconds);
                Pump(8);
            }
            output.AppendLine("[Visible cell pixels] independentSampler=True; steps=96; missedPositions=" + misses + "; lateAt32Ms=" + late
                + "; maxAfterExcelSetMs=" + slowest + "; hides=" + (engine.OverlayHideCount - hides) + "; hiddenSamples=" + hidden
                + "; preciseFrames=" + (observer.PreciseScrollFrameCount - before));
            Check(misses == 0 && hidden == 0 && engine.OverlayHideCount == hides,
                "Highlight pixels lagged the actual visible cell border during continuous scrolling.");
            // A caret event can also win the race through the existing native
            // fallback before the scrollbar sample. Require actual alignment
            // for every step, not a quota for one internal rendering path.
            Check(observer.PreciseScrollFrameCount > before, "The visible-cell workload did not exercise precise pixel tracking.");
        }
        private static void PointCapture(Excel.Window window, IntPtr root, StringBuilder output, ref int mismatches)
        {
            var native = NativeScrollBars.Find(root); System.Drawing.Point first = System.Drawing.Point.Empty;
            bool readable = false;
            for (int retry = 0; retry < 5 && !readable; retry++)
            { readable = native != null && native.TryRead(out first); if (!readable) Pump(10); }
            int row = window.ScrollRow, column = window.ScrollColumn;
            output.AppendLine("[View] mode=" + window.View + "; COM=" + column + "," + row + "; native=" + first);
            if (!readable || first != new System.Drawing.Point(column, row)) mismatches++;
            TextWriter saved = Console.Out;
            using (StringWriter capture = new StringWriter(output))
                try { Console.SetOut(capture); LiveScrollTrace.SnapshotScrollBars(root); }
                finally { Console.SetOut(saved); }
        }
    }
}
