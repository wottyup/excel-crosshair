using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelCrosshair
{
    internal static class ViewportEdgeTests
    {
        [DllImport("gdi32.dll")] private static extern IntPtr CreateRectRgn(int left, int top, int right, int bottom);
        [DllImport("gdi32.dll")] private static extern bool PtInRegion(IntPtr region, int x, int y);
        [DllImport("user32.dll")] private static extern int GetWindowRgn(IntPtr window, IntPtr region);
        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr CreateWindowEx(int exStyle, string name, string title, int style,
            int x, int y, int width, int height, IntPtr parent, IntPtr menu, IntPtr module, IntPtr parameter);
        [DllImport("user32.dll")] private static extern bool DestroyWindow(IntPtr window);

        private sealed class Host : NativeWindow, IDisposable
        {
            private readonly bool _nativeChild;
            internal Host(IntPtr parent, Rectangle bounds, bool vertical = false)
            {
                CreateParams p = new CreateParams { Caption = "Crosshair viewport boundary regression", Parent = parent,
                    X = bounds.X, Y = bounds.Y, Width = bounds.Width, Height = bounds.Height,
                    Style = parent == IntPtr.Zero ? unchecked((int)0x80000000) : 0x50000000 | (vertical ? 1 : 0),
                    ExStyle = 0x08000080 };
                _nativeChild = parent != IntPtr.Zero;
                if (_nativeChild)
                {
                    IntPtr handle = CreateWindowEx(p.ExStyle, "SCROLLBAR", null, p.Style, p.X, p.Y, p.Width, p.Height,
                        parent, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
                    if (handle == IntPtr.Zero) throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
                    AssignHandle(handle);
                }
                else CreateHandle(p);
                Native.ShowWindow(Handle, 4);
            }
            public void Dispose() { if (_nativeChild) DestroyWindow(Handle); else DestroyHandle(); }
        }
        private static void Check(bool passed, string message)
        {
            if (!passed) throw new Exception("FAIL: " + message);
            Console.WriteLine("PASS: " + message);
        }
        private static bool EmptyRegionAt(IntPtr window, Rectangle reserved)
        {
            if (window == IntPtr.Zero) return true;
            IntPtr region = CreateRectRgn(0, 0, 0, 0);
            try
            {
                if (GetWindowRgn(window, region) == 0) return false;
                for (int y = reserved.Top; y < reserved.Bottom; y++)
                    for (int x = reserved.Left; x < reserved.Right; x++)
                        if (PtInRegion(region, x, y)) return false;
                return true;
            }
            finally { Native.DeleteObject(region); }
        }
        private static void VerifyModes(Frame frame, IntPtr owner, IList<Rectangle> reserved)
        {
            using (OverlayWindow overlay = new OverlayWindow())
                foreach (FocusShape shape in Enum.GetValues(typeof(FocusShape)))
                    foreach (FocusStyle style in Enum.GetValues(typeof(FocusStyle)))
                    {
                        HighlightAppearance appearance = new HighlightAppearance(Color.Teal, 92, shape, style, 3, false, true);
                        overlay.SetAppearance(appearance); overlay.Render(frame, owner);
                        using (Bitmap bitmap = OverlayWindow.Draw(frame, appearance))
                            foreach (Rectangle area in reserved)
                            {
                                Check(EmptyRegionAt(overlay.Handle, area) && EmptyRegionAt(overlay.OutlineHandle, area),
                                    shape + "/" + style + " native fill and outline avoid reserved edge " + area);
                                bool clean = true;
                                for (int y = area.Top; y < area.Bottom && clean; y++)
                                    for (int x = area.Left; x < area.Right; x++)
                                        if (bitmap.GetPixel(x, y).A != 0) { clean = false; break; }
                                Check(clean, shape + "/" + style + " bitmap does not tint the scrollbar or its separator");
                            }
                    }
        }
        internal static void RunNative()
        {
            using (Host grid = new Host(IntPtr.Zero, new Rectangle(-28000, -28000, 480, 320)))
            using (Host horizontal = new Host(grid.Handle, new Rectangle(100, 294, 360, 17)))
            using (Host upper = new Host(grid.Handle, new Rectangle(460, 0, 17, 140), true))
            using (Host lower = new Host(grid.Handle, new Rectangle(460, 160, 17, 130), true))
            {
                Rectangle bounds = Native.ClientBounds(grid.Handle), worksheet = Native.WorksheetBounds(grid.Handle);
                Rectangle local = worksheet; local.Offset(-bounds.X, -bounds.Y);
                Check(!MouseMonitor.IsWorksheetSelectionHit(grid.Handle, IntPtr.Zero, horizontal.Handle,
                    new Point(bounds.X + 170, bounds.Y + 300))
                    && !MouseMonitor.IsWorksheetSelectionHit(grid.Handle, IntPtr.Zero, grid.Handle,
                    new Point(bounds.X + 170, bounds.Y + 300)),
                    "scrollbar and bottom-strip mouse-downs do not become cell selection gestures");
                Check(MouseMonitor.IsWorksheetSelectionHit(grid.Handle, IntPtr.Zero, grid.Handle,
                    new Point(bounds.X + 170, bounds.Y + 120)),
                    "ordinary worksheet mouse-downs remain selectable");
                Check(local == new Rectangle(0, 0, 459, 289),
                    "worksheet excludes bottom/right controls and one separator pixel; split bars use the lowest end; actual=" + local);
                Frame frame = new Frame { Bounds = bounds, Dpi = WindowEvents.Dpi(grid.Handle),
                    EditingRegion = new Rectangle(140, 270, 180, 50) };
                Rectangle clip = Rectangle.Intersect(local, new Rectangle(20, 20, 460, 300));
                frame.PaneClips.Add(clip); frame.Bands.Add(new Band(clip, new Rectangle(150, 100, 100, 60)));
                VerifyModes(frame, grid.Handle, new[] { new Rectangle(0, 289, 480, 31), new Rectangle(459, 0, 21, 289) });
                using (Bitmap bitmap = OverlayWindow.Draw(frame))
                    Check(bitmap.GetPixel(170, 288).A != 0 && bitmap.GetPixel(288, 120).A != 0,
                        "the last worksheet pixels remain highlighted immediately before the protected separator");
                using (OverlayPresenter presenter = new OverlayPresenter())
                {
                    Check(presenter.Render(frame, grid.Handle), "a bounded worksheet establishes its native moving-window frame");
                    int hides = presenter.HideCount;
                    foreach (Point offset in new[] { new Point(45, 30), new Point(-60, 55), Point.Empty })
                    {
                        Native.SetWindowPos(grid.Handle, IntPtr.Zero, -28000 + offset.X, -28000 + offset.Y,
                            0, 0, 0x1 | 0x4 | 0x10 | 0x200);
                        Stopwatch movement = Stopwatch.StartNew();
                        while (movement.ElapsedMilliseconds < 500
                            && Native.ClientBounds(presenter.Handle) != Native.ClientBounds(grid.Handle)) Thread.Sleep(4);
                        Check(presenter.Visible && presenter.HideCount == hides
                            && Native.ClientBounds(presenter.Handle) == Native.ClientBounds(grid.Handle),
                            "moving the entire window preserves its clipped highlight without a structural hide");
                    }
                }
                bounds = Native.ClientBounds(grid.Handle);
                Native.ShowWindow(horizontal.Handle, 0);
                worksheet = Native.WorksheetBounds(grid.Handle); worksheet.Offset(-bounds.X, -bounds.Y);
                Check(worksheet.Bottom == 289, "a hidden horizontal bar still respects the visible vertical bar's lower edge");
                Native.ShowWindow(upper.Handle, 0); Native.ShowWindow(lower.Handle, 0);
                worksheet = Native.WorksheetBounds(grid.Handle); worksheet.Offset(-bounds.X, -bounds.Y);
                Check(worksheet == new Rectangle(0, 0, 479, 319), "hidden controls do not leave their old strip reserved");
                Native.ShowWindow(horizontal.Handle, 4);
                worksheet = Native.WorksheetBounds(grid.Handle); worksheet.Offset(-bounds.X, -bounds.Y);
                Check(worksheet.Bottom == 293 && worksheet.Right == 479,
                    "a lone horizontal bar protects its top border without inventing a vertical strip");
            }
        }
        private static Frame Read(ExcelConnection connection)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (true)
            {
                try { string location; return connection.ReadFrame(out location); }
                catch (StaleExcelFrameException)
                {
                    if (clock.ElapsedMilliseconds > 1000) throw;
                    Application.DoEvents(); Thread.Sleep(10);
                }
            }
        }
        private static void CheckExcelCase(Excel.Window window, IntPtr root, string label)
        {
            IntPtr grid = Native.FindGrid(root); Frame frame;
            using (ExcelConnection connection = new ExcelConnection(root)) frame = Read(connection);
            List<Rectangle> reserved = new List<Rectangle>();
            Native.EnumChildWindows(grid, delegate(IntPtr child, IntPtr unused)
            {
                if (!Native.IsWindowVisible(child)) return true;
                string name = Native.ClassName(child);
                if (name != "NUIScrollbar" && name != "XLCTL") return true;
                Native.Rect rect; Native.GetWindowRect(child, out rect);
                Rectangle area = Rectangle.FromLTRB(rect.Left - frame.Bounds.X, rect.Top - frame.Bounds.Y,
                    rect.Right - frame.Bounds.X, rect.Bottom - frame.Bounds.Y);
                area = Rectangle.Intersect(area, new Rectangle(Point.Empty, frame.Bounds.Size));
                if (area.Width > 0 && area.Height > 0) reserved.Add(area);
                return true;
            }, IntPtr.Zero);
            reserved.Add(new Rectangle(0, frame.Bounds.Height - 1, frame.Bounds.Width, 1));
            reserved.Add(new Rectangle(frame.Bounds.Width - 1, 0, 1, frame.Bounds.Height));
            Console.WriteLine("[Worksheet edge] " + label + "; bounds=" + frame.Bounds + "; panes=" + frame.PaneClips.Count
                + "; controls=" + (reserved.Count - 2) + "; clip=" + frame.PaneClips[frame.PaneClips.Count - 1]);
            VerifyModes(frame, root, reserved);
        }
        private static void CheckRowHeader(Excel.Window window, Excel.Worksheet sheet, IntPtr root)
        {
            using (ExcelConnection connection = new ExcelConnection(root))
            {
                string location;
                Frame initial = Read(connection); window.ScrollRow = 14;
                Check(connection.TryReadViewport(initial, out location) != null,
                    "crossing into two-digit rows keeps the cheap projection when the gutter is unchanged");
                window.ScrollRow = 15326;
                Excel.Range cell = sheet.get_Range("E15334"); try { cell.Select(); } finally { Native.Release(cell); }
                Frame before = Read(connection);
                window.ScrollRow = 179992;
                cell = sheet.get_Range("E180000"); try { cell.Select(); } finally { Native.Release(cell); }
                Frame actual = Read(connection), projected = connection.TryReadViewport(before, out location);
                Check(actual.PaneClips[0].Left == before.PaneClips[0].Left || projected == null,
                    "a real deep-row gutter-width change rejects the previous worksheet edge");
                window.ScrollRow = 1; window.ScrollColumn = 1;
                cell = sheet.get_Range("D8"); try { cell.Select(); } finally { Native.Release(cell); }
            }
        }
        internal static int RunExcel()
        {
            HashSet<int> protectedPids = new HashSet<int>();
            foreach (Process process in Process.GetProcessesByName("EXCEL")) using (process) protectedPids.Add(process.Id);
            Excel.Application app = null; Excel.Workbooks books = null; Excel.Workbook book = null;
            Excel.Sheets sheets = null; Excel.Worksheet sheet = null; Excel.Windows windows = null; Excel.Window window = null;
            int ownedPid = 0; DateTime created = DateTime.MinValue; int result = 1;
            try
            {
                RunNative(); app = new Excel.Application();
                uint pid; Native.GetWindowThreadProcessId(new IntPtr(app.Hwnd), out pid);
                if (pid == 0 || protectedPids.Contains((int)pid)) throw new Exception("An isolated Excel process is required.");
                ownedPid = (int)pid;
                using (Process own = Process.GetProcessById(ownedPid)) created = own.StartTime.ToUniversalTime();
                app.DisplayAlerts = false; books = app.Workbooks; book = books.Add();
                sheets = book.Worksheets; sheet = (Excel.Worksheet)sheets[1]; windows = book.Windows; window = windows[1];
                window.WindowState = Excel.XlWindowState.xlNormal; window.Left = -20000; window.Top = 0;
                window.Width = 700; window.Height = 500;
                Excel.Range cell = sheet.get_Range("D8"); try { cell.Select(); } finally { Native.Release(cell); }
                IntPtr root = new IntPtr(window.Hwnd);
                Native.SetWindowPos(root, IntPtr.Zero, -22000, -22000, 0, 0, 0x1 | 0x4 | 0x10 | 0x200);
                Native.ShowWindow(root, 4); Application.DoEvents();
                CheckRowHeader(window, sheet, root);
                CheckExcelCase(window, root, "normal");
                window.ScrollColumn = 4; window.ScrollRow = 12; CheckExcelCase(window, root, "scrolled/offscreen selection");
                window.ScrollColumn = 1; window.ScrollRow = 1;
                window.SplitColumn = 2; window.SplitRow = 3; window.FreezePanes = true;
                CheckExcelCase(window, root, "frozen panes");
                window.FreezePanes = false; window.SplitColumn = 0; window.SplitRow = 0;
                window.DisplayHorizontalScrollBar = false; CheckExcelCase(window, root, "horizontal scrollbar hidden");
                window.DisplayHorizontalScrollBar = true; window.DisplayVerticalScrollBar = false;
                CheckExcelCase(window, root, "vertical scrollbar hidden");
                window.DisplayHorizontalScrollBar = false; CheckExcelCase(window, root, "both scrollbars hidden");
                window.DisplayWorkbookTabs = false; CheckExcelCase(window, root, "all bottom controls hidden");
                result = 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); }
            finally
            {
                if (ownedPid != 0)
                {
                    try { if (book != null) book.Close(false); } catch (COMException) { }
                    try { if (app != null) app.Quit(); } catch (COMException) { }
                }
                Native.Release(window); Native.Release(windows); Native.Release(sheet); Native.Release(sheets);
                Native.Release(book); Native.Release(books); Native.Release(app);
                GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
                if (ownedPid != 0 && !protectedPids.Contains(ownedPid))
                {
                    try
                    {
                        using (Process own = Process.GetProcessById(ownedPid))
                            if (own.StartTime.ToUniversalTime() == created && own.ProcessName == "EXCEL" && !own.WaitForExit(1500))
                            { own.Kill(); own.WaitForExit(2000); }
                    }
                    catch (ArgumentException) { }
                }
            }
            return result;
        }
    }
}
