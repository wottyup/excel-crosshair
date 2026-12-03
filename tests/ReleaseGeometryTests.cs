using System;
using System.Diagnostics;
using System.Drawing;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelCrosshair
{
    internal static class ReleaseGeometryTests
    {
        private static void Check(bool passed, string description)
        {
            if (!passed) throw new Exception("FAIL: " + description);
            Console.WriteLine("PASS: " + description);
        }
        private static bool Same(Frame a, Frame b)
        {
            if (a == null || a.Bands.Count != b.Bands.Count || a.Bounds != b.Bounds) return false;
            for (int i = 0; i < a.Bands.Count; i++)
            {
                Rectangle x = VisibleEdges(a.Bands[i]), y = VisibleEdges(b.Bands[i]);
                if (Math.Abs(x.Left - y.Left) > 2 || Math.Abs(x.Right - y.Right) > 2
                    || Math.Abs(x.Top - y.Top) > 2 || Math.Abs(x.Bottom - y.Bottom) > 2) return false;
            }
            return true;
        }
        private static Rectangle VisibleEdges(Band band)
        {
            // Cached axes only cover the viewport. An unrendered offscreen tail
            // can differ while every visible row/column boundary is identical.
            Rectangle clip = band.Clip, cell = band.Cell;
            return Rectangle.FromLTRB(Math.Max(clip.Left, Math.Min(clip.Right, cell.Left)),
                Math.Max(clip.Top, Math.Min(clip.Bottom, cell.Top)), Math.Max(clip.Left, Math.Min(clip.Right, cell.Right)),
                Math.Max(clip.Top, Math.Min(clip.Bottom, cell.Bottom)));
        }
        private static void Warm(ExcelConnection connection, Frame frame)
        {
            WaitForOptional(connection);
            connection.PrepareDragLayout(frame);
            for (int retry = 0; retry < 2 && connection.DragLayout == null; retry++)
            {
                System.Threading.Thread.Sleep(170);
                connection.PrepareDragLayout(frame);
            }
        }
        private static void WaitForOptional(ExcelConnection connection)
        {
            Stopwatch quiet = Stopwatch.StartNew();
            while (!connection.OptionalWork.CanBegin(DateTime.UtcNow, false) && quiet.ElapsedMilliseconds < 2000)
                System.Threading.Thread.Sleep(10);
            if (connection.OptionalWork.Disabled) throw new Exception("Optional preparation exceeded its slow-work limit.");
        }
        internal static int Run()
        {
            Excel.Application app = null; Excel.Workbooks books = null; Excel.Workbook book = null;
            Excel.Sheets sheets = null; Excel.Worksheet sheet = null; Excel.Windows windows = null; Excel.Window window = null;
            try
            {
                app = new Excel.Application(); app.Visible = true; app.DisplayAlerts = false;
                books = app.Workbooks; book = books.Add(); sheets = book.Worksheets; sheet = (Excel.Worksheet)sheets[1];
                windows = book.Windows; window = windows[1]; window.WindowState = Excel.XlWindowState.xlNormal;
                window.Left = -20000; window.Top = 0; window.Width = 700; window.Height = 500; window.Zoom = 115;
                Excel.Range selection = sheet.get_Range("D8:J14"); try { selection.Select(); } finally { Native.Release(selection); }
                window.ScrollColumn = 3; window.ScrollRow = 1;
                using (ExcelConnection connection = new ExcelConnection(new IntPtr(window.Hwnd)))
                {
                    string location; Frame original = connection.ReadFrame(out location); Warm(connection, original);
                    Frame warm = connection.TryReadCached(out location);
                    Check(warm != null && Same(warm, original), "initial address cache agrees with the actual multi-cell selection");
                    window.ScrollColumn = 1;
                    Frame candidate = connection.TryReadCached(out location);
                    Frame actual = connection.ReadFrame(out location);
                    Console.WriteLine("[ReleaseGeometry] after horizontal scroll: cached=" + (candidate == null ? "rejected" : candidate.Bands[0].Cell.ToString())
                        + "; actual=" + actual.Bands[0].Cell);
                    Check(candidate == null || Same(candidate, actual), "an old horizontal viewport cannot shift the committed selection two columns left");
                    Warm(connection, actual);
                    Check(Same(connection.TryReadCached(out location), actual), "the cache can be rebuilt at the new horizontal origin");
                    window.ScrollRow = 5;
                    candidate = connection.TryReadCached(out location); actual = connection.ReadFrame(out location);
                    Check(candidate == null || Same(candidate, actual), "vertical scrolling invalidates stale row coordinates too");
                    Warm(connection, actual);
                    window.Zoom = 80;
                    candidate = connection.TryReadCached(out location); actual = connection.ReadFrame(out location);
                    Check(candidate == null || Same(candidate, actual), "zoom changes cannot reuse the previous address projection");
                    Warm(connection, actual);
                    Check(Same(connection.TryReadCached(out location), actual), "valid cache remains available after rebuilding at a different zoom");
                    string[] targets = { "F8:J14", "D8:F11", "H6:K12", "C10:G18" };
                    int commits = 0; double work = 0;
                    using (OverlayPresenter presenter = new OverlayPresenter(null, false))
                    {
                        presenter.AttachInput(delegate { return new MouseState(); }, delegate { return true; });
                        foreach (int zoom in new[] { 80, 100, 115 })
                        {
                            window.Zoom = zoom;
                            foreach (string target in targets)
                            {
                                window.ScrollColumn = commits % 2 == 0 ? 3 : 1;
                                Excel.Range range = sheet.get_Range(target);
                                try { range.Select(); } finally { Native.Release(range); }
                                Stopwatch clock = Stopwatch.StartNew();
                                Frame committed = connection.ReadFrame(out location);
                                work += clock.Elapsed.TotalMilliseconds;
                                Check(presenter.Render(committed, connection.Root, connection.Grid)
                                    && NativeSelectionTests.Matches(presenter.Handle, committed),
                                    "actual full-range commit stays aligned: " + target + " zoom=" + zoom);
                                Warm(connection, committed);
                                Frame next = connection.TryReadCached(out location);
                                Check(next == null || Same(next, committed), "any reusable cache agrees with that real range commit");
                                commits++;
                            }
                        }
                        string[] columns = { "D:D", "F:F", "H:H" }; double[] widths = { 12, 4, 19 };
                        for (int i = 0; i < columns.Length; i++)
                        {
                            Excel.Range column = sheet.get_Range(columns[i]);
                            try { column.ColumnWidth = widths[i]; } finally { Native.Release(column); }
                        }
                        connection.InvalidateDragLayout();
                        foreach (string target in targets)
                        {
                            Excel.Range range = sheet.get_Range(target);
                            try { range.Select(); } finally { Native.Release(range); }
                            Frame committed = connection.ReadFrame(out location);
                            Check(presenter.Render(committed, connection.Root, connection.Grid)
                                && NativeSelectionTests.Matches(presenter.Handle, committed),
                                "variable-width columns preserve the real committed range: " + target);
                            Warm(connection, committed);
                            Frame cached = connection.TryReadCached(out location);
                            if (cached != null && !Same(cached, committed))
                            {
                                Console.WriteLine("[VariableCache] actual=" + committed.Bands[0].Cell + "; cached=" + cached.Bands[0].Cell);
                                Excel.Range visible = window.VisibleRange, visibleColumns = visible.Columns;
                                try
                                {
                                    object direct = visible.ColumnWidth, axisWidth = visibleColumns.ColumnWidth;
                                    Console.WriteLine("[VariableCache] directWidth=" + (direct == null ? "null" : direct + "/" + direct.GetType().Name)
                                        + "; axisWidth=" + (axisWidth == null ? "null" : axisWidth + "/" + axisWidth.GetType().Name));
                                }
                                finally { Native.Release(visibleColumns); Native.Release(visible); }
                                foreach (AxisCell axis in connection.DragLayout.Panes[0].Columns)
                                    Console.WriteLine("[VariableCache] col=" + axis.Index + "; pixels=" + axis.Start + ".." + axis.End);
                            }
                            Check(cached == null || Same(cached, committed), "variable-width cache is either accurate or safely unavailable");
                        }
                    }
                    Console.WriteLine("[ReleaseGeometry] realCommits=" + commits + "; totalGeometryMs=" + work.ToString("F2"));
                    connection.InvalidateDragLayout();
                    Frame resumeFrame = connection.ReadFrame(out location);
                    WaitForOptional(connection);
                    connection.PrepareDragLayout(resumeFrame, 3);
                    Check(connection.DragLayout == null && connection.PreparedAxisCount == 3,
                        "a bounded cache batch retains actual column widths without publishing an incomplete layout");
                    System.Threading.Thread.Sleep(170);
                    Check(connection.LayoutRefreshPending, "incomplete cache preparation schedules a bounded continuation");
                    connection.PrepareDragLayout(resumeFrame);
                    Check(connection.DragLayout != null && connection.DragLayout.SupportsPreview
                        && Same(connection.TryReadCached(out location), resumeFrame) && !connection.LayoutRefreshPending,
                        "the next batch completes an accurate cache and stops continuation requests");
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
    }
}
