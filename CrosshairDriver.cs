using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

[assembly: AssemblyVersion("0.4.1.0")]
[assembly: AssemblyFileVersion("0.4.1.0")]
[assembly: AssemblyInformationalVersion(ExcelCrosshair.BuildInfo.Version)]

namespace ExcelCrosshair
{
    internal static class Native
    {
        public const int WM_HOTKEY = 0x0312;
        public const uint MOD_NOREPEAT = 0x4000;
        public static readonly IntPtr HWND_NOTOPMOST = new IntPtr(-2);
        public delegate bool EnumProc(IntPtr hwnd, IntPtr parameter);
        [StructLayout(LayoutKind.Sequential)]
        public struct Point { public int X, Y; }
        [StructLayout(LayoutKind.Sequential)]
        public struct Rect { public int Left, Top, Right, Bottom; }
        [StructLayout(LayoutKind.Sequential)]
        public struct Paint
        {
            public IntPtr Dc;
            public int Erase;
            public Rect Bounds;
            public int Restore, Update;
            [MarshalAs(UnmanagedType.ByValArray, SizeConst = 32)]
            public byte[] Reserved;
        }

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool SetWindowPos(IntPtr hwnd, IntPtr after, int x, int y, int width, int height, uint flags);
        [DllImport("user32.dll")]
        public static extern bool ShowWindow(IntPtr hwnd, int command);
        [DllImport("user32.dll")]
        public static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll")]
        public static extern bool IsWindow(IntPtr hwnd);
        [DllImport("user32.dll")]
        public static extern IntPtr GetWindow(IntPtr hwnd, uint command);
        [DllImport("user32.dll", EntryPoint = "GetWindowLongW")]
        public static extern int GetWindowLong(IntPtr hwnd, int index);
        [DllImport("user32.dll")]
        public static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")]
        public static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);
        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetClassName(IntPtr hwnd, StringBuilder name, int capacity);
        [DllImport("user32.dll")]
        public static extern bool EnumChildWindows(IntPtr hwnd, EnumProc callback, IntPtr parameter);
        [DllImport("user32.dll")]
        public static extern bool EnumWindows(EnumProc callback, IntPtr parameter);
        [DllImport("user32.dll")]
        public static extern bool GetClientRect(IntPtr hwnd, out Rect rect);
        [DllImport("user32.dll")]
        public static extern bool GetWindowRect(IntPtr hwnd, out Rect rect);
        [DllImport("user32.dll")]
        public static extern bool ClientToScreen(IntPtr hwnd, ref Point point);
        [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW", SetLastError = true)]
        private static extern IntPtr SendProbe(IntPtr window, uint message, IntPtr wparam, IntPtr lparam,
            uint flags, uint timeout, out IntPtr result);
        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool RegisterHotKey(IntPtr hwnd, int id, uint modifiers, uint key);
        [DllImport("user32.dll")]
        public static extern bool UnregisterHotKey(IntPtr hwnd, int id);
        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool PostMessage(IntPtr hwnd, int message, IntPtr wparam, IntPtr lparam);
        [DllImport("gdi32.dll")]
        public static extern bool DeleteObject(IntPtr value);
        [DllImport("gdi32.dll", SetLastError = true)]
        public static extern IntPtr CreateSolidBrush(uint color);
        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool SetLayeredWindowAttributes(IntPtr hwnd, uint key, byte alpha, uint flags);
        [DllImport("user32.dll", SetLastError = true)]
        public static extern int SetWindowRgn(IntPtr hwnd, IntPtr region, bool redraw);
        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool InvalidateRect(IntPtr hwnd, IntPtr bounds, bool erase);
        [DllImport("user32.dll")]
        public static extern bool UpdateWindow(IntPtr hwnd);
        [DllImport("user32.dll")]
        public static extern IntPtr BeginPaint(IntPtr hwnd, out Paint paint);
        [DllImport("user32.dll")]
        public static extern bool EndPaint(IntPtr hwnd, ref Paint paint);
        [DllImport("user32.dll")]
        public static extern int FillRect(IntPtr dc, ref Rect bounds, IntPtr brush);
        [DllImport("oleacc.dll")]
        public static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint objectId, ref Guid iid,
            [MarshalAs(UnmanagedType.IDispatch)] out object value);
        [DllImport("user32.dll")]
        public static extern bool SetProcessDPIAware();
        [DllImport("user32.dll")]
        public static extern bool SetProcessDpiAwarenessContext(IntPtr context);
        [DllImport("kernel32.dll")]
        public static extern IntPtr GetStdHandle(int number);
        [DllImport("kernel32.dll")]
        public static extern bool AttachConsole(uint processId);
        [DllImport("kernel32.dll")]
        public static extern bool GetConsoleMode(IntPtr handle, out uint mode);
        [DllImport("kernel32.dll")]
        public static extern bool SetConsoleMode(IntPtr handle, uint mode);
        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern IntPtr OpenProcess(uint access, bool inherit, uint processId);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern bool QueryFullProcessImageName(IntPtr process, uint flags, StringBuilder path, ref int size);
        [DllImport("kernel32.dll")]
        public static extern bool CloseHandle(IntPtr handle);

        public static void EnableDpiAwareness()
        {
            try { if (SetProcessDpiAwarenessContext(new IntPtr(-4))) return; }
            catch (EntryPointNotFoundException) { }
            SetProcessDPIAware();
        }
        public static string ClassName(IntPtr hwnd)
        {
            StringBuilder name = new StringBuilder(256);
            GetClassName(hwnd, name, name.Capacity);
            return name.ToString();
        }
        public static bool IsExcel(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero || !IsWindowVisible(hwnd) || IsIconic(hwnd) || ClassName(hwnd) != "XLMAIN") return false;
            return IsExcelIdentity(hwnd);
        }
        internal static bool IsExcelIdentity(IntPtr hwnd)
        {
            uint pid;
            GetWindowThreadProcessId(hwnd, out pid);
            IntPtr process = OpenProcess(0x1000, false, pid);
            if (process == IntPtr.Zero) return false;
            try
            {
                StringBuilder path = new StringBuilder(1024);
                int size = path.Capacity;
                return QueryFullProcessImageName(process, 0, path, ref size)
                    && String.Equals(Path.GetFileName(path.ToString()), "EXCEL.EXE", StringComparison.OrdinalIgnoreCase);
            }
            finally { CloseHandle(process); }
        }
        internal static bool IsActiveExcelWindow(IntPtr root)
        {
            uint pid; uint thread = GetWindowThreadProcessId(root, out pid);
            MouseNative.GuiInfo info = new MouseNative.GuiInfo { Size = (uint)Marshal.SizeOf(typeof(MouseNative.GuiInfo)) };
            if (MouseNative.GetGUIThreadInfo(thread, ref info) && info.Active != IntPtr.Zero)
                return GetAncestor(info.Active, 2) == root;
            int windows = 0;
            EnumWindows(delegate(IntPtr window, IntPtr unused)
            {
                if (ClassName(window) != "XLMAIN" || !IsWindowVisible(window)) return true;
                uint candidate; GetWindowThreadProcessId(window, out candidate);
                if (candidate == pid) windows++;
                return windows < 2;
            }, IntPtr.Zero);
            return windows <= 1;
        }
        public static Rectangle ClientBounds(IntPtr hwnd)
        {
            Rectangle bounds;
            if (!TryClientBounds(hwnd, out bounds))
                throw new InvalidOperationException("无法读取 Excel 网格位置。");
            return bounds;
        }
        internal static bool TryClientBounds(IntPtr hwnd, out Rectangle bounds)
        {
            bounds = Rectangle.Empty;
            Rect rect;
            Point origin = new Point();
            if (hwnd == IntPtr.Zero || !GetClientRect(hwnd, out rect) || !ClientToScreen(hwnd, ref origin)) return false;
            bounds = new Rectangle(origin.X, origin.Y, rect.Right - rect.Left, rect.Bottom - rect.Top);
            return true;
        }
        internal static bool WindowResponsive(IntPtr hwnd)
        {
            IntPtr result;
            // A bounded WM_NULL probe does not invoke Excel automation or pump
            // our STA callbacks while the new worksheet is still being built.
            return hwnd != IntPtr.Zero && SendProbe(hwnd, 0, IntPtr.Zero, IntPtr.Zero, 3, 15, out result) != IntPtr.Zero;
        }
        internal static Rectangle WorksheetBounds(IntPtr grid)
        {
            Rectangle bounds = ClientBounds(grid);
            int right = bounds.Right - 1, bottom = bounds.Bottom - 1;
            int verticalBottom = Int32.MinValue;
            EnumChildWindows(grid, delegate(IntPtr child, IntPtr unused)
            {
                if (!IsWindowVisible(child)) return true;
                string name = ClassName(child);
                bool scrollbar = name == "NUIScrollbar" || String.Equals(name, "ScrollBar", StringComparison.OrdinalIgnoreCase);
                if (!scrollbar && name != "XLCTL") return true;
                Rect native;
                if (!GetWindowRect(child, out native)) return true;
                Rectangle control = Rectangle.FromLTRB(native.Left, native.Top, native.Right, native.Bottom);
                if (control.Width <= 0 || control.Height <= 0 || !control.IntersectsWith(bounds)) return true;
                if (scrollbar)
                {
                    bool vertical = (GetWindowLong(child, -16) & 1) != 0;
                    if (vertical && control.Left > bounds.Left + bounds.Width / 2
                        && control.Right >= bounds.Right - 2 * control.Width)
                    {
                        right = Math.Min(right, control.Left - 1);
                        // Split panes may have several vertical scrollbars.
                        // Only their lowest end bounds the whole worksheet.
                        verticalBottom = Math.Max(verticalBottom, control.Bottom);
                    }
                    else if (!vertical && control.Top > bounds.Top + bounds.Height / 2)
                        bottom = Math.Min(bottom, control.Top - 1);
                }
                else if (GetAncestor(child, 1) == grid && control.Top > bounds.Top + bounds.Height / 2
                    && control.Bottom >= bounds.Bottom - 2 && control.Height <= bounds.Height / 3)
                {
                    // The tab/scrollbar splitter can start above the scrollbar
                    // thumb itself. Reserve that complete strip and its border.
                    bottom = Math.Min(bottom, control.Top - 1);
                }
                return true;
            }, IntPtr.Zero);
            if (verticalBottom > bounds.Top + bounds.Height / 2 && verticalBottom <= bounds.Bottom)
                bottom = Math.Min(bottom, verticalBottom - 1);
            return Rectangle.FromLTRB(bounds.Left, bounds.Top, Math.Max(bounds.Left, right), Math.Max(bounds.Top, bottom));
        }
        // Largest visible, non-minimized Excel main window (fallback when Excel is not foreground).
        public static IntPtr FindVisibleExcel()
        {
            IntPtr best = IntPtr.Zero;
            long largest = 0;
            EnumWindows(delegate(IntPtr hwnd, IntPtr lp)
            {
                if (IsExcel(hwnd))
                {
                    Rect r;
                    if (GetWindowRect(hwnd, out r))
                    {
                        long area = (long)(r.Right - r.Left) * (r.Bottom - r.Top);
                        if (area > largest) { largest = area; best = hwnd; }
                    }
                }
                return true;
            }, IntPtr.Zero);
            return best;
        }
        public static IntPtr FindGrid(IntPtr root)
        {
            IntPtr best = IntPtr.Zero;
            long largest = 0;
            // EnumChildWindows already visits all descendants.
            EnumChildWindows(root, delegate(IntPtr hwnd, IntPtr parameter)
            {
                if (IsWindowVisible(hwnd) && ClassName(hwnd) == "EXCEL7")
                {
                    Rect rect;
                    if (GetWindowRect(hwnd, out rect))
                    {
                        long area = (long)(rect.Right - rect.Left) * (rect.Bottom - rect.Top);
                        if (area > largest) { largest = area; best = hwnd; }
                    }
                }
                return true;
            }, IntPtr.Zero);
            return best;
        }
        public static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
        }
    }

    internal sealed class ConsoleInputMode : IDisposable
    {
        private readonly IntPtr _input;
        private readonly uint _original;
        private readonly bool _changed;
        public ConsoleInputMode()
        {
            _input = Native.GetStdHandle(-10);
            if (Native.GetConsoleMode(_input, out _original))
                _changed = Native.SetConsoleMode(_input, (_original | 0x80u) & ~0x40u);
        }
        public void Dispose() { if (_changed) Native.SetConsoleMode(_input, _original); }
    }

    internal static class Log
    {
        private static readonly object FileGate = new object(), QueueGate = new object();
        private static readonly Queue<string> Pending = new Queue<string>();
        private static readonly AutoResetEvent Ready = new AutoResetEvent(false);
        internal static volatile Action<string> ConsoleSink = Console.WriteLine;
        internal static string FilePath;
        internal static string InitializationWarning;

        static Log()
        {
            string preferred = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelCrosshair");
            if (!TryInitialize(preferred))
            {
                try { TryInitialize(ProcessIntegrity.LowLogFolder); }
                catch (COMException error) { InitializationWarning += "; LocalLow: " + error.Message; }
            }
            new Thread(Output) { IsBackground = true, Name = "Crosshair console output" }.Start();
        }

        private static bool TryInitialize(string folder)
        {
            try
            {
                Directory.CreateDirectory(folder);
                string path = Path.Combine(folder, "crosshair-" + BuildInfo.Version + ".log");
                using (Process process = Process.GetCurrentProcess())
                    File.AppendAllText(path, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff")
                        + " [Startup] pid=" + process.Id + "; session=" + process.SessionId
                        + "; integrity=" + ProcessIntegrity.Current + "; executable=" + process.MainModule.FileName
                        + "; preferredLogError=" + (InitializationWarning ?? "none") + Environment.NewLine,
                        new UTF8Encoding(false));
                FilePath = path;
                return true;
            }
            catch (IOException error) { InitializationWarning = error.Message; }
            catch (UnauthorizedAccessException error) { InitializationWarning = error.Message; }
            return false;
        }

        internal static void Record(string message)
        {
            if (FilePath == null) return;
            try
            {
                lock (FileGate) File.AppendAllText(FilePath,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + " " + message + Environment.NewLine,
                    new UTF8Encoding(false));
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        internal static void Write(string message)
        {
            Record(message); // Preserve diagnostics even when the console is paused.
            lock (QueueGate)
            {
                if (Pending.Count >= 128) Pending.Dequeue();
                Pending.Enqueue(message);
            }
            Ready.Set();
        }

        private static void Output()
        {
            while (true)
            {
                Ready.WaitOne();
                while (true)
                {
                    string message;
                    lock (QueueGate)
                    {
                        if (Pending.Count == 0) break;
                        message = Pending.Dequeue();
                    }
                    try { ConsoleSink(message); }
                    catch (IOException) { }
                    catch (ObjectDisposedException) { }
                }
            }
        }
    }

    internal sealed class HotkeyWindow : NativeWindow, IDisposable
    {
        private readonly Action _toggle;
        private readonly Action _refresh;
        private int _refreshPending, _disposed;
        private bool _registered;
        internal bool Registered { get { return _registered; } }
        public HotkeyWindow(Action toggle, Action refresh = null)
        {
            _toggle = toggle;
            _refresh = refresh;
            CreateParams parameters = new CreateParams();
            parameters.Parent = new IntPtr(-3); // Message-only; never takes focus.
            CreateHandle(parameters);
        }
        public void Register()
        {
            _registered = Native.RegisterHotKey(Handle, 1, Native.MOD_NOREPEAT, 0x78);
            if (_registered) Log.Write("[Crosshair] F9 注册成功（全局切换）。");
            else Log.Write("[Crosshair] F9 注册失败（错误 " + Marshal.GetLastWin32Error()
                + "）。请关闭旧版或其他占用 F9 的程序；也可使用面板开关。");
        }
        protected override void WndProc(ref Message message)
        {
            if (message.Msg == Native.WM_HOTKEY && message.WParam.ToInt32() == 1) { _toggle(); return; }
            if (message.Msg == 0x8001)
            {
                Interlocked.Exchange(ref _refreshPending, 0);
                if (_refresh != null) _refresh();
                return;
            }
            base.WndProc(ref message);
        }
        public void RequestRefresh()
        {
            if (Interlocked.CompareExchange(ref _disposed, 0, 0) != 0) return;
            if (Interlocked.Exchange(ref _refreshPending, 1) != 0) return;
            if (!Native.PostMessage(Handle, 0x8001, IntPtr.Zero, IntPtr.Zero))
                Interlocked.Exchange(ref _refreshPending, 0);
        }
        public void Dispose()
        {
            Interlocked.Exchange(ref _disposed, 1);
            if (_registered) Native.UnregisterHotKey(Handle, 1);
            DestroyHandle();
        }
    }

    internal sealed class Band
    {
        public Rectangle Clip, Cell;
        internal readonly int FirstColumn, LastColumn;
        internal readonly int FirstRow, LastRow;
        public Band(Rectangle clip, Rectangle cell, int firstColumn = 0, int lastColumn = 0, int firstRow = 0, int lastRow = 0)
        { Clip = clip; Cell = cell; FirstColumn = firstColumn; LastColumn = lastColumn; FirstRow = firstRow; LastRow = lastRow; }
    }
    internal sealed class ViewportAnchor
    {
        internal readonly int Pane, X, Y;
        internal readonly Point Origin;
        internal readonly Rectangle Clip;
        internal ViewportAnchor(int pane, int x, int y, Point origin, Rectangle clip)
        { Pane = pane; X = x; Y = y; Origin = origin; Clip = clip; }
    }
    internal sealed class Frame
    {
        public Rectangle Bounds;
        public int Dpi, InputRevision;
        public int ViewportRevision;
        public int Zoom;
        public long SelectionRevision;
        internal bool ViewportProjection;
        internal bool PartialViewport;
        internal NativeViewportGeometry NativeViewport;
        internal NativeViewportSample NativeSample;
        public Rectangle Caret;
        internal Rectangle EditingRegion;
        public readonly List<Band> Bands = new List<Band>();
        public readonly List<Rectangle> PaneClips = new List<Rectangle>();
        internal readonly List<ViewportAnchor> ViewportAnchors = new List<ViewportAnchor>();
        internal Frame CopyAt(Rectangle bounds)
        {
            Frame copy = new Frame { Bounds = bounds, Dpi = Dpi, InputRevision = InputRevision, ViewportRevision = ViewportRevision,
                Caret = Caret, Zoom = Zoom, SelectionRevision = SelectionRevision, ViewportProjection = ViewportProjection,
                NativeViewport = NativeViewport, NativeSample = NativeSample, EditingRegion = EditingRegion, PartialViewport = PartialViewport };
            foreach (Band band in Bands) copy.Bands.Add(new Band(band.Clip, band.Cell, band.FirstColumn, band.LastColumn, band.FirstRow, band.LastRow));
            copy.PaneClips.AddRange(PaneClips);
            copy.ViewportAnchors.AddRange(ViewportAnchors);
            return copy;
        }
        public string Key
        {
            get
            {
                StringBuilder key = new StringBuilder(Bounds.ToString()).Append(Dpi).Append('/').Append(InputRevision)
                    .Append('/').Append(ViewportRevision).Append('/').Append(SelectionRevision).Append('/').Append(Zoom).Append(Caret).Append(EditingRegion);
                key.Append(PartialViewport);
                foreach (Band band in Bands) key.Append(band.Clip).Append(band.Cell).Append('/').Append(band.FirstColumn).Append(':').Append(band.LastColumn)
                    .Append('/').Append(band.FirstRow).Append(':').Append(band.LastRow);
                return key.ToString();
            }
        }
        internal string VisualKey
        {
            get
            {
                StringBuilder key = new StringBuilder(Bounds.ToString()).Append(Dpi).Append(EditingRegion);
                foreach (Band band in Bands) key.Append(band.Clip).Append(band.Cell);
                return key.ToString();
            }
        }
    }

    internal sealed class OverlayWindow : NativeWindow, IDisposable
    {
        private IntPtr _owner;
        private IntPtr _brush;
        private Bitmap _regionBitmap;
        private Graphics _regionGraphics;
        private Rectangle _bounds;
        private string _visualKey;
        private HighlightAppearance _appearance = HighlightAppearance.Default;
        private readonly bool _outlineOnly;
        private OverlayWindow _outline;
        private Frame _lastFrame;
        internal OverlayWindow(bool outlineOnly = false) { _outlineOnly = outlineOnly; }
        internal IntPtr OutlineHandle { get { return _outline == null ? IntPtr.Zero : _outline.Handle; } }
        internal int PaintCount { get; private set; }
        internal int HideCount { get; private set; }
        public bool Visible { get { return Handle != IntPtr.Zero && Native.IsWindowVisible(Handle); } }
        internal static Region CreateHighlightRegion(Frame frame)
        { return CreateHighlightRegion(frame, HighlightAppearance.Default); }
        internal static Region CreateHighlightRegion(Frame frame, HighlightAppearance appearance)
        {
            Region highlights = new Region();
            try
            {
                highlights.MakeEmpty();
                foreach (Band band in frame.Bands)
                {
                    int width = appearance.Style == FocusStyle.Line ? appearance.Thickness : band.Cell.Width;
                    int height = appearance.Style == FocusStyle.Line ? appearance.Thickness : band.Cell.Height;
                    int top = appearance.Style == FocusStyle.Line ? band.Cell.Top + (band.Cell.Height - height) / 2 : band.Cell.Top;
                    int left = appearance.Style == FocusStyle.Line ? band.Cell.Left + (band.Cell.Width - width) / 2 : band.Cell.Left;
                    Rectangle row = Rectangle.Intersect(band.Clip, new Rectangle(band.Clip.Left, top, band.Clip.Width, height));
                    Rectangle column = Rectangle.Intersect(band.Clip, new Rectangle(left, band.Clip.Top, width, band.Clip.Height));
                    if (appearance.Shape != FocusShape.Vertical && row.Width > 0 && row.Height > 0) highlights.Union(row);
                    if (appearance.Shape != FocusShape.Horizontal && column.Width > 0 && column.Height > 0) highlights.Union(column);
                }
                // Exclude every selected area after joining all stripes. Another area's
                // row/column must not repaint a selection or make overlaps darker.
                if (!appearance.FillActiveArea) foreach (Band band in frame.Bands)
                {
                    Rectangle selection = Rectangle.Intersect(band.Cell, band.Clip);
                    if (selection.Width > 0 && selection.Height > 0) highlights.Exclude(selection);
                }
                if (appearance.FillEditingArea && !frame.EditingRegion.IsEmpty)
                    foreach (Band band in frame.Bands)
                    {
                        Rectangle edit = Rectangle.Intersect(frame.EditingRegion, band.Clip);
                        if (edit.Width > 0 && edit.Height > 0) highlights.Union(edit);
                    }
                if (appearance.Style == FocusStyle.Hollow)
                {
                    using (Region boundary = OutlineRegion(highlights))
                    { highlights.MakeEmpty(); highlights.Union(boundary); }
                }
                return highlights;
            }
            catch { highlights.Dispose(); throw; }
        }
        private static Region OutlineRegion(Region surface)
        {
            Region boundary = surface.Clone();
            using (Region inside = surface.Clone())
            {
                foreach (Point delta in new[] { new Point(1, 0), new Point(-1, 0), new Point(0, 1), new Point(0, -1) })
                    using (Region shifted = surface.Clone()) { shifted.Translate(delta.X, delta.Y); inside.Intersect(shifted); }
                boundary.Exclude(inside);
            }
            return boundary;
        }
        internal static Region CreateOutlineRegion(Frame frame, HighlightAppearance appearance)
        {
            using (Region surface = CreateHighlightRegion(frame, appearance)) return OutlineRegion(surface);
        }
        internal static Bitmap Draw(Frame frame)
        {
            return Draw(frame, HighlightAppearance.Default);
        }
        internal static Bitmap Draw(Frame frame, HighlightAppearance appearance)
        {
            Bitmap bitmap = new Bitmap(frame.Bounds.Width, frame.Bounds.Height, PixelFormat.Format32bppPArgb);
            using (Graphics graphics = Graphics.FromImage(bitmap))
            using (Brush brush = new SolidBrush(Color.FromArgb(appearance.EffectiveAlpha, appearance.Color)))
            using (Region highlights = CreateHighlightRegion(frame, appearance))
            {
                graphics.Clear(Color.Transparent);
                graphics.FillRegion(brush, highlights);
                if (appearance.Style == FocusStyle.WideStripe)
                    using (Region outline = CreateOutlineRegion(frame, appearance))
                    using (Brush border = new SolidBrush(appearance.Color)) graphics.FillRegion(border, outline);
            }
            return bitmap;
        }
        internal void SetAppearance(HighlightAppearance appearance)
        {
            if (_appearance.SameAs(appearance)) return;
            bool geometryChanged = _appearance.GeometryKey != appearance.GeometryKey;
            bool borderChanged = !_outlineOnly && (_appearance.Style == FocusStyle.WideStripe && _appearance.Alpha < 255)
                != (appearance.Style == FocusStyle.WideStripe && appearance.Alpha < 255);
            IntPtr brush = Native.CreateSolidBrush(appearance.ColorRef);
            if (brush == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error(), "CreateSolidBrush");
            if (Handle != IntPtr.Zero && !Native.SetLayeredWindowAttributes(Handle, 0, _outlineOnly ? (byte)255 : appearance.EffectiveAlpha, 2))
            {
                int error = Marshal.GetLastWin32Error();
                Native.DeleteObject(brush);
                throw new Win32Exception(error, "SetLayeredWindowAttributes");
            }
            IntPtr previous = _brush;
            _brush = brush;
            _appearance = appearance;
            if (geometryChanged || borderChanged) _visualKey = null;
            if (_outline != null)
            {
                if (appearance.Style == FocusStyle.WideStripe) _outline.SetAppearance(appearance);
                else { _outline.Dispose(); _outline = null; }
            }
            if (previous != IntPtr.Zero) Native.DeleteObject(previous);
            if (Handle != IntPtr.Zero)
            {
                if ((geometryChanged || borderChanged) && Visible && _lastFrame != null) Render(_lastFrame, _owner);
                Native.InvalidateRect(Handle, IntPtr.Zero, false);
                Native.UpdateWindow(Handle);
            }
        }
        private void EnsureOwner(IntPtr owner)
        {
            if (owner == IntPtr.Zero || !Native.IsWindow(owner))
                throw new InvalidOperationException("Excel 主窗口已关闭，等待重新连接。");
            if (Handle != IntPtr.Zero && _owner == owner) return;
            if (Handle != IntPtr.Zero) DestroyHandle();
            if (_brush == IntPtr.Zero)
            {
                _brush = Native.CreateSolidBrush(_appearance.ColorRef);
                if (_brush == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error(), "CreateSolidBrush");
            }
            CreateParams parameters = new CreateParams();
            parameters.Style = unchecked((int)0x80000000); // WS_POPUP: Parent is the owner.
            parameters.Parent = owner;
            // LAYERED | TRANSPARENT | NOACTIVATE | TOOLWINDOW. Never global TOPMOST.
            parameters.ExStyle = 0x00080000 | 0x20 | 0x08000000 | 0x80;
            CreateHandle(parameters);
            _owner = owner;
            _bounds = Rectangle.Empty;
            _visualKey = null;
            if (!Native.SetLayeredWindowAttributes(Handle, 0, _outlineOnly ? (byte)255 : _appearance.EffectiveAlpha, 2))
            {
                int error = Marshal.GetLastWin32Error();
                DestroyHandle();
                throw new Win32Exception(error, "SetLayeredWindowAttributes");
            }
        }

        public void SynchronizeZOrder(IntPtr owner)
        {
            if (Handle == IntPtr.Zero || _owner != owner) return;
            if (!Native.IsWindowVisible(owner) || Native.IsIconic(owner)) { Hide(); return; }
            // hWndInsertAfter names the window ABOVE the overlay. Passing the Excel
            // HWND itself puts the overlay BEHIND Excel (the dev.4 regression).
            IntPtr preceding = Native.GetWindow(owner, 3); // GW_HWNDPREV
            uint flags = 0x1 | 0x2 | 0x10 | 0x40 | 0x200; // Keep owner Z order and focus.
            if (preceding == Handle)
            {
                if (Visible) { SynchronizeOutline(); return; }
                flags |= 0x4; // SWP_NOZORDER: only show an already correctly placed window.
                preceding = IntPtr.Zero;
            }
            else if (preceding == IntPtr.Zero || (Native.GetWindowLong(preceding, -20) & 0x8) != 0)
            {
                // Never inherit TOPMOST by inserting after a globally topmost window.
                preceding = Native.HWND_NOTOPMOST;
            }
            if (!Native.SetWindowPos(Handle, preceding, 0, 0, 0, 0, flags))
                throw new Win32Exception(Marshal.GetLastWin32Error(), "SetWindowPos");
            SynchronizeOutline();
        }
        private void SynchronizeOutline()
        {
            if (_outline != null && Visible && _lastFrame != null) _outline.Render(_lastFrame, Handle);
        }

        public void Render(Frame frame, IntPtr owner)
        {
            if (frame.Bounds.Width <= 0 || frame.Bounds.Height <= 0) { Hide(); return; }
            EnsureOwner(owner);
            _lastFrame = frame.CopyAt(frame.Bounds);
            string visualKey = frame.VisualKey + _appearance.GeometryKey;
            if (_visualKey == visualKey)
            {
                SynchronizeZOrder(owner);
                return;
            }
            if (_regionGraphics == null)
            {
                _regionBitmap = new Bitmap(1, 1, PixelFormat.Format32bppPArgb);
                _regionGraphics = Graphics.FromImage(_regionBitmap);
                _regionGraphics.PageUnit = GraphicsUnit.Pixel;
            }
            using (Region highlights = _outlineOnly ? CreateOutlineRegion(frame, _appearance) : CreateHighlightRegion(frame, _appearance))
            {
                IntPtr region = highlights.GetHrgn(_regionGraphics);
                try
                {
                    if (Native.SetWindowRgn(Handle, region, false) == 0)
                        throw new Win32Exception(Marshal.GetLastWin32Error(), "SetWindowRgn");
                    region = IntPtr.Zero; // Windows owns the HRGN after successful SetWindowRgn.
                }
                finally { if (region != IntPtr.Zero) Native.DeleteObject(region); }
            }
            if (_bounds != frame.Bounds)
            {
                if (!Native.SetWindowPos(Handle, IntPtr.Zero, frame.Bounds.X, frame.Bounds.Y,
                    frame.Bounds.Width, frame.Bounds.Height, 0x4 | 0x10 | 0x200))
                    throw new Win32Exception(Marshal.GetLastWin32Error(), "SetWindowPos");
                _bounds = frame.Bounds;
            }
            SynchronizeZOrder(owner);
            if (!Native.InvalidateRect(Handle, IntPtr.Zero, false))
                throw new Win32Exception(Marshal.GetLastWin32Error(), "InvalidateRect");
            Native.UpdateWindow(Handle);
            _visualKey = visualKey;
            if (!_outlineOnly && _appearance.Style == FocusStyle.WideStripe && _appearance.Alpha < 255)
            {
                if (_outline == null) _outline = new OverlayWindow(true);
                _outline.SetAppearance(_appearance); _outline.Render(frame, Handle);
            }
            else if (_outline != null) { _outline.Dispose(); _outline = null; }
        }
        internal void FollowLocation(Rectangle bounds, IntPtr owner)
        {
            if (Handle == IntPtr.Zero || _owner != owner || bounds.Size != _bounds.Size) return;
            if (_bounds.Location != bounds.Location)
            {
                if (!Native.SetWindowPos(Handle, IntPtr.Zero, bounds.X, bounds.Y, 0, 0, 0x1 | 0x4 | 0x10 | 0x200))
                    throw new Win32Exception(Marshal.GetLastWin32Error(), "SetWindowPos(move)");
                _bounds = bounds;
                if (_lastFrame != null) _lastFrame.Bounds = bounds;
            }
            SynchronizeZOrder(owner);
            if (_outline != null) _outline.FollowLocation(bounds, Handle);
        }
        public void Hide(string reason = null)
        {
            if (_outline != null) _outline.Hide();
            if (Handle != IntPtr.Zero)
            {
                if (Visible)
                {
                    HideCount++;
                    if (reason != null) Log.Record("[OverlayHide] hwnd=" + _owner + "; reason=" + reason);
                }
                Native.ShowWindow(Handle, 0);
            }
        }
        public void Dispose()
        {
            if (_outline != null) { _outline.Dispose(); _outline = null; }
            if (Handle != IntPtr.Zero) DestroyHandle();
            if (_regionGraphics != null) { _regionGraphics.Dispose(); _regionGraphics = null; }
            if (_regionBitmap != null) { _regionBitmap.Dispose(); _regionBitmap = null; }
            if (_brush != IntPtr.Zero) { Native.DeleteObject(_brush); _brush = IntPtr.Zero; }
        }
        protected override void WndProc(ref Message message)
        {
            if (message.Msg == 0x000F) // WM_PAINT: the window region clips the solid color.
            {
                Native.Paint paint;
                IntPtr dc = Native.BeginPaint(Handle, out paint);
                if (dc != IntPtr.Zero)
                {
                    try
                    {
                        Native.Rect bounds;
                        if (_brush != IntPtr.Zero && Native.GetClientRect(Handle, out bounds)
                            && Native.FillRect(dc, ref bounds, _brush) != 0) PaintCount++;
                    }
                    finally { Native.EndPaint(Handle, ref paint); }
                }
                message.Result = IntPtr.Zero;
                return;
            }
            if (message.Msg == 0x0014) { message.Result = new IntPtr(1); return; } // WM_ERASEBKGND
            if (message.Msg == 0x0084) { message.Result = new IntPtr(-1); return; }
            if (message.Msg == 0x0021) { message.Result = new IntPtr(3); return; }
            base.WndProc(ref message);
        }
    }

    internal sealed class ExcelConnection : IDisposable
    {
        private struct SheetRectangle
        {
            public double Left, Top, Right, Bottom;
            public SheetRectangle(Excel.Range range)
            {
                Left = Convert.ToDouble((object)range.Left);
                Top = Convert.ToDouble((object)range.Top);
                Right = Left + Convert.ToDouble((object)range.Width);
                Bottom = Top + Convert.ToDouble((object)range.Height);
            }
        }
        public readonly IntPtr Root, Grid;
        private Excel.Window _window;
        private Excel.Application _application;
        private Excel.AppEvents_SheetSelectionChangeEventHandler _selectionHandler;
        private Excel.AppEvents_SheetActivateEventHandler _sheetActivated;
        private bool _eventsAttempted;
        private readonly bool _scopedEvents;
        private bool _windowEventsPending;
        private string _viewportKey;
        private string _layoutViewport;
        private Frame _viewportCalibration;
        private DateTime _nextLayoutRefresh;
        private readonly Dictionary<int, double> _columnSizes = new Dictionary<int, double>(), _rowSizes = new Dictionary<int, double>();
        private bool _layoutRetry;
        private NativeScrollBars _nativeBars;
        private readonly List<NativeAxisSpan> _nativeRows = new List<NativeAxisSpan>();
        private readonly Dictionary<int, double> _nativeColumns = new Dictionary<int, double>();
        private readonly Stack<Point> _nativeRowWork = new Stack<Point>();
        private readonly Queue<int> _nativeColumnWork = new Queue<int>();
        private int _nativeRowFirst, _nativeRowLast;
        private DateTime _nativePrepareDue;
        private int _nativePrepareFailures;
        internal readonly OptionalExcelWork OptionalWork = new OptionalExcelWork();
        internal bool NativeScrollPreparationPending { get { return !OptionalWork.Disabled && DateTime.UtcNow >= _nativePrepareDue && (_nativeRowWork.Count != 0 || _nativeColumnWork.Count != 0); } }
        private int _layoutAttempts;
        private int _layoutStalls;
        private static readonly Regex SimpleAddress = new Regex(@"^\$([A-Z]{1,3})\$(\d+)(?::\$([A-Z]{1,3})\$(\d+))?$", RegexOptions.CultureInvariant);
        public DragLayout DragLayout { get; private set; }
        internal bool DragLayoutNeedsFrame { get; private set; }
        public bool SelectionEventsEnabled { get; private set; }
        internal bool LayoutRefreshPending { get { return _layoutRetry && DateTime.UtcNow >= _nextLayoutRefresh; } }
        internal bool CanPrepareDragLayout { get { return DragLayout == null && DateTime.UtcNow >= _nextLayoutRefresh; } }
        internal int PreparedAxisCount { get { return _columnSizes.Count + _rowSizes.Count; } }
        private static int ColumnIndex(string letters)
        {
            int column = 0;
            foreach (char letter in letters) column = column * 26 + letter - 'A' + 1;
            return column;
        }
        private string LayoutViewport()
        {
            return _window.ScrollRow + "/" + _window.ScrollColumn + "/"
                + Convert.ToString((object)_window.Zoom, System.Globalization.CultureInfo.InvariantCulture);
        }
        internal Frame TryReadCached(out string location)
        {
            location = null;
            DragLayout layout = DragLayout;
            if (layout == null || !layout.SupportsPreview || layout.Panes.Count != 1 || _layoutViewport == null) return null;
            Rectangle bounds = Native.ClientBounds(Grid);
            Rectangle caret = NativeSelection.Read(Grid);
            if (layout.Bounds.Size != bounds.Size || layout.Dpi != WindowEvents.Dpi(Grid)) return null;
            object selected = null;
            try
            {
                if (LayoutViewport() != _layoutViewport)
                {
                    InvalidateDragLayout();
                    Log.Record("[Cache] Viewport changed; discarded old address projection.");
                    return null;
                }
                selected = _window.RangeSelection;
                Excel.Range range = (Excel.Range)selected;
                object merged = (object)range.MergeCells;
                if (!(merged is bool) || (bool)merged) return null;
                string address = range.get_Address(true, true, Excel.XlReferenceStyle.xlA1, false, Type.Missing);
                Match match = SimpleAddress.Match(address);
                if (!match.Success) return null;
                int firstRow = Int32.Parse(match.Groups[2].Value), firstColumn = ColumnIndex(match.Groups[1].Value);
                int lastRow = match.Groups[4].Success ? Int32.Parse(match.Groups[4].Value) : firstRow;
                int lastColumn = match.Groups[3].Success ? ColumnIndex(match.Groups[3].Value) : firstColumn;
                Frame frame = layout.CopyAt(bounds).Selection(firstRow, firstColumn, lastRow, lastColumn);
                frame.PaneClips.AddRange(layout.Panes.ConvertAll(delegate(PaneLayout pane) { return pane.Clip; }));
                if (caret != NativeSelection.Read(Grid) || LayoutViewport() != _layoutViewport)
                {
                    InvalidateDragLayout(); return null;
                }
                frame.Caret = caret;
                if (_viewportCalibration != null)
                {
                    frame.Zoom = _viewportCalibration.Zoom;
                    frame.NativeViewport = _viewportCalibration.NativeViewport;
                    frame.ViewportAnchors.AddRange(_viewportCalibration.ViewportAnchors);
                }
                Point first;
                if (frame.NativeViewport != null && frame.NativeViewport.Bars.TryRead(out first)
                    && first == frame.NativeViewport.First)
                    frame.NativeSample = new NativeViewportSample(first, caret, frame);
                location = "R" + firstRow + "C" + firstColumn + "; cached=True";
                return frame;
            }
            catch (COMException error)
            {
                if (error.HResult != unchecked((int)0x80004005)) throw;
                // The optional address/merge cache must not take down full geometry.
                InvalidateDragLayout();
                Log.Record("[Connection] Cached selection E_FAIL; retrying full geometry.");
                return null;
            }
            finally { Native.Release(selected); }
        }
        public ExcelConnection(IntPtr root, bool scopedEvents = false, NativeScrollBars nativeBars = null)
        {
            Root = root; _scopedEvents = scopedEvents; _nativeBars = nativeBars;
            Grid = Native.FindGrid(root);
            if (Grid == IntPtr.Zero) throw new InvalidOperationException("未找到工作表网格，请打开普通工作表并退出弹窗。");
            Guid dispatch = new Guid("00020400-0000-0000-C000-000000000046");
            object nativeWindow;
            int result = Native.AccessibleObjectFromWindow(Grid, 0xFFFFFFF0, ref dispatch, out nativeWindow);
            if (result < 0)
            {
                Native.Release(nativeWindow);
                throw new COMException("Excel 工作表接口暂不可用（网格 " + Grid + "）。", result);
            }
            if (nativeWindow == null) throw new InvalidOperationException("Excel 没有返回工作表窗口对象。");
            try { _window = (Excel.Window)nativeWindow; }
            catch { Native.Release(nativeWindow); throw; }
        }
        private static int ScreenX(Excel.Pane pane, double points) { return pane.PointsToScreenPixelsX(Convert.ToInt32(points)); }
        private static int ScreenY(Excel.Pane pane, double points) { return pane.PointsToScreenPixelsY(Convert.ToInt32(points)); }
        public void EnableSelectionEvents(Action changed)
        {
            if (_eventsAttempted) return;
            _eventsAttempted = true;
            try
            {
                _application = _window.Application;
                _selectionHandler = delegate(object sheet, Excel.Range target)
                {
                    if (!_scopedEvents || Native.IsActiveExcelWindow(Root)) changed();
                    else _windowEventsPending = true;
                };
                _application.SheetSelectionChange += _selectionHandler;
                SelectionEventsEnabled = true;
                _sheetActivated = delegate(object sheet)
                {
                    if (!_scopedEvents || Native.IsActiveExcelWindow(Root))
                    { InvalidateDragLayout(); InvalidateNativeScroll(); changed(); }
                    else _windowEventsPending = true;
                };
                _application.SheetActivate += _sheetActivated;
                Log.Write("[Crosshair] 已启用选区变化即时刷新。");
            }
            catch (COMException error)
            {
                Log.Write("[Crosshair] 选区事件暂不可用，使用快速轮询：" + error.Message);
            }
        }
        internal void ActivateTarget()
        {
            if (!_windowEventsPending) return;
            _windowEventsPending = false; InvalidateDragLayout(); InvalidateNativeScroll();
        }
        public Frame ReadFrame(out string location)
        {
            Frame frame = new Frame { Bounds = Native.ClientBounds(Grid), Dpi = WindowEvents.Dpi(Grid), Caret = NativeSelection.Read(Grid) };
            Rectangle worksheetBounds = Native.WorksheetBounds(Grid);
            NativeScrollBars priorBars = _nativeBars;
            _nativeBars = _nativeBars == null ? NativeScrollBars.Find(Root, Grid) : _nativeBars.Refresh();
            if (_nativeBars != null && !Object.ReferenceEquals(priorBars, _nativeBars))
                Log.Record("[NativeScroll] Bound grid=" + Grid + "; H=" + _nativeBars.Horizontal + "; V=" + _nativeBars.Vertical
                    + "; visible=" + Native.IsWindowVisible(_nativeBars.Horizontal) + "," + Native.IsWindowVisible(_nativeBars.Vertical));
            Point firstBefore = Point.Empty;
            bool nativeBefore = _nativeBars != null && _nativeBars.TryRead(out firstBefore);
            object selectionObject = null, areasObject = null, panesObject = null;
            List<SheetRectangle> selectionBounds = new List<SheetRectangle>();
            List<Point> selectionColumns = new List<Point>();
            List<Point> selectionRows = new List<Point>();
            List<Rectangle> clips = new List<Rectangle>();
            List<Rectangle[]> projectedSelections = new List<Rectangle[]>();
            List<ViewportAnchor> anchors = new List<ViewportAnchor>();
            StringBuilder viewport = new StringBuilder(frame.Bounds.Size.ToString()).Append(frame.Dpi);
            Point nativeFirst = Point.Empty; double nativeScaleX = 0, nativeScaleY = 0;
            try
            {
                Excel.Window window = _window;
                frame.Zoom = Convert.ToInt32((object)window.Zoom);
                selectionObject = window.RangeSelection;
                if (selectionObject == null) throw new InvalidOperationException("请先选中工作表中的单元格区域。");
                Excel.Range selection = (Excel.Range)selectionObject;
                location = "R" + selection.Row + "C" + selection.Column;
                areasObject = selection.Areas;
                Excel.Areas areas = (Excel.Areas)areasObject;
                int areaCount = areas.Count;
                for (int areaIndex = 1; areaIndex <= areaCount; areaIndex++)
                {
                    object areaObject = null, mergedObject = null, columnsObject = null;
                    try
                    {
                        areaObject = areas[areaIndex];
                        Excel.Range area = (Excel.Range)areaObject;
                        if (Convert.ToDouble((object)area.CountLarge) == 1)
                        {
                            mergedObject = area.MergeArea; // MergeArea accepts single cells only.
                            area = (Excel.Range)mergedObject;
                        }
                        selectionBounds.Add(new SheetRectangle(area));
                        Point columns = Point.Empty, rows = Point.Empty;
                        if (areaCount == 1)
                        {
                            columnsObject = area.Columns;
                            columns.X = area.Column;
                            columns.Y = columns.X + ((Excel.Range)columnsObject).Count - 1;
                            rows.X = area.Row;
                            rows.Y = rows.X + (int)(Convert.ToDouble((object)area.CountLarge) / (columns.Y - columns.X + 1)) - 1;
                        }
                        selectionColumns.Add(columns);
                        selectionRows.Add(rows);
                    }
                    finally { Native.Release(columnsObject); Native.Release(mergedObject); Native.Release(areaObject); }
                }
                location += "; areas=" + areaCount;
                panesObject = window.Panes;
                Excel.Panes panes = (Excel.Panes)panesObject;
                int count = panes.Count;
                for (int index = 1; index <= count; index++)
                {
                    object paneObject = null, visibleObject = null;
                    try
                    {
                        paneObject = panes[index];
                        Excel.Pane pane = (Excel.Pane)paneObject;
                        visibleObject = pane.VisibleRange;
                        Excel.Range visible = (Excel.Range)visibleObject;
                        double vl = Convert.ToDouble((object)visible.Left), vt = Convert.ToDouble((object)visible.Top);
                        if (count == 1)
                        {
                            nativeFirst = new Point(visible.Column, visible.Row);
                            nativeScaleX = (ScreenX(pane, vl + 7200) - ScreenX(pane, vl)) / 7200.0;
                            nativeScaleY = (ScreenY(pane, vt + 7200) - ScreenY(pane, vt)) / 7200.0;
                        }
                        Rectangle clip = Rectangle.FromLTRB(ScreenX(pane, vl), ScreenY(pane, vt),
                            ScreenX(pane, vl + Convert.ToDouble((object)visible.Width)), ScreenY(pane, vt + Convert.ToDouble((object)visible.Height)));
                        Rectangle relativeClip = clip; relativeClip.Offset(-frame.Bounds.X, -frame.Bounds.Y);
                        anchors.Add(new ViewportAnchor(index, Convert.ToInt32(vl), Convert.ToInt32(vt), relativeClip.Location, Rectangle.Empty));
                        viewport.Append(relativeClip).Append(vl).Append(vt);
                        Rectangle[] selected = new Rectangle[selectionBounds.Count];
                        for (int areaIndex = 0; areaIndex < selected.Length; areaIndex++)
                        {
                            SheetRectangle area = selectionBounds[areaIndex];
                            selected[areaIndex] = Rectangle.FromLTRB(ScreenX(pane, area.Left), ScreenY(pane, area.Top),
                                ScreenX(pane, area.Right), ScreenY(pane, area.Bottom));
                        }
                        clips.Add(Rectangle.Intersect(clip, frame.Bounds));
                        projectedSelections.Add(selected);
                    }
                    finally { Native.Release(visibleObject); Native.Release(paneObject); }
                }
                for (int index = 0; index < clips.Count; index++)
                {
                    Rectangle clip = clips[index];
                    if (clip.Width > 0 && clip.Height > 0)
                    {
                        // VisibleRange can stop at the last complete cell while
                        // the grid still displays part of the next one. Its end
                        // is not a stable viewport edge when column widths vary.
                        // The native grid and adjacent panes bound the viewport.
                        clip = Rectangle.FromLTRB(clip.Left, clip.Top, worksheetBounds.Right, worksheetBounds.Bottom);
                    }
                    foreach (Rectangle other in clips)
                    {
                        if (other.Left > clip.Left && other.Left < clip.Right) clip.Width = other.Left - clip.Left;
                        if (other.Top > clip.Top && other.Top < clip.Bottom) clip.Height = other.Top - clip.Top;
                    }
                    clip = Rectangle.Intersect(clip, worksheetBounds);
                    if (clip.Width <= 0 || clip.Height <= 0) { frame.PaneClips.Add(Rectangle.Empty); continue; }
                    clip.Offset(-frame.Bounds.X, -frame.Bounds.Y);
                    frame.PaneClips.Add(clip);
                    ViewportAnchor anchor = anchors[index];
                    frame.ViewportAnchors.Add(new ViewportAnchor(anchor.Pane, anchor.X, anchor.Y, anchor.Origin, clip));
                    for (int selectedIndex = 0; selectedIndex < projectedSelections[index].Length; selectedIndex++)
                    {
                        Rectangle local = projectedSelections[index][selectedIndex];
                        local.Offset(-frame.Bounds.X, -frame.Bounds.Y);
                        Point columns = selectionColumns[selectedIndex];
                        Point rows = selectionRows[selectedIndex];
                        frame.Bands.Add(new Band(clip, local, columns.X, columns.Y, rows.X, rows.Y));
                    }
                }
            }
            finally { Native.Release(panesObject); Native.Release(areasObject); Native.Release(selectionObject); }
            if (frame.Bounds != Native.ClientBounds(Grid) || worksheetBounds != Native.WorksheetBounds(Grid)
                || frame.Dpi != WindowEvents.Dpi(Grid) || frame.Caret != NativeSelection.Read(Grid)
                || frame.Zoom != Convert.ToInt32((object)_window.Zoom))
                throw new StaleExcelFrameException();
            string viewportKey = viewport.ToString();
            if (_viewportKey != viewportKey) { _viewportKey = viewportKey; InvalidateDragLayout(); }
            if (frame.PaneClips.Count == 1 && nativeScaleX > 0 && nativeScaleY > 0)
            {
                if (_nativeBars == null) _nativeBars = NativeScrollBars.Find(Root, Grid);
                Point first = Point.Empty;
                bool readAfter = _nativeBars != null && _nativeBars.TryRead(out first);
                if (_nativeBars != null && (!readAfter || first == nativeFirst))
                {
                    EnsureNativeMetrics(nativeFirst);
                    frame.NativeViewport = new NativeViewportGeometry(_nativeBars, nativeFirst, nativeScaleX, nativeScaleY,
                        NativeColumns(), _nativeRows.ToArray());
                    if (readAfter && nativeBefore && firstBefore == first)
                        frame.NativeSample = new NativeViewportSample(first, frame.Caret, frame);
                }
                else if (readAfter)
                    Log.Record("[NativeScroll] Origin mismatch; pane=" + nativeFirst + "; bars=" + first + "; hwnd=" + Root);
            }
            _viewportCalibration = frame.CopyAt(frame.Bounds);
            return frame;
        }
        internal Frame TryReadViewport(Frame basis, out string location)
        {
            location = null;
            if (basis == null || basis.ViewportAnchors.Count == 0) return null;
            // A hidden/destroyed former pane control is not a transient query
            // timeout. Rebuild from the current grid before projecting again.
            if (basis.NativeViewport != null && !basis.NativeViewport.Bars.BindingValid) return null;
            Rectangle bounds = Native.ClientBounds(Grid);
            if (bounds.Size != basis.Bounds.Size || WindowEvents.Dpi(Grid) != basis.Dpi) return null;
            Rectangle worksheet = Native.WorksheetBounds(Grid); worksheet.Offset(-bounds.X, -bounds.Y);
            int lastRight = 0, lastBottom = 0;
            foreach (Rectangle paneClip in basis.PaneClips)
            { lastRight = Math.Max(lastRight, paneClip.Right); lastBottom = Math.Max(lastBottom, paneClip.Bottom); }
            if (lastRight != worksheet.Right || lastBottom != worksheet.Bottom) return null;
            Point nativeBefore = Point.Empty;
            bool nativeKnown = basis.NativeViewport != null && basis.NativeViewport.Bars.TryRead(out nativeBefore);
            if (basis.PaneClips.Count == 1 && basis.NativeViewport == null && _nativeBars != null) return null;
            bool rowDigitsChanged = nativeKnown && nativeBefore.Y.ToString(System.Globalization.CultureInfo.InvariantCulture).Length
                != basis.NativeViewport.First.Y.ToString(System.Globalization.CultureInfo.InvariantCulture).Length;
            object panesObject = null;
            try
            {
                int zoom = Convert.ToInt32((object)_window.Zoom);
                if (zoom != basis.Zoom) return null;
                panesObject = _window.Panes;
                Excel.Panes panes = (Excel.Panes)panesObject;
                if (panes.Count != basis.PaneClips.Count) return null;
                Frame frame = basis.CopyAt(bounds);
                frame.ViewportProjection = true;
                frame.NativeSample = null;
                frame.Caret = Rectangle.Empty;
                frame.ViewportAnchors.Clear();
                bool viewportMoved = false;
                foreach (ViewportAnchor anchor in basis.ViewportAnchors)
                {
                    object paneObject = null;
                    try
                    {
                        paneObject = panes[anchor.Pane]; Excel.Pane pane = (Excel.Pane)paneObject;
                        Point origin = new Point(pane.PointsToScreenPixelsX(anchor.X) - bounds.X,
                            pane.PointsToScreenPixelsY(anchor.Y) - bounds.Y);
                        int dx = origin.X - anchor.Origin.X, dy = origin.Y - anchor.Origin.Y;
                        if (rowDigitsChanged)
                        {
                            // A digit transition alone need not resize the row
                            // header (for example, rows 1 to 15). Recalibrate only
                            // when the observed X origin includes a new gutter.
                            double columns;
                            NativeViewportGeometry geometry = basis.NativeViewport;
                            if (!NativeAxisSpan.Distance(geometry.Columns, geometry.First.X, nativeBefore.X, out columns)
                                || Math.Abs(dx + (int)Math.Round(columns * geometry.ScaleX)) > 1) return null;
                        }
                        if (dx != 0 || dy != 0) viewportMoved = true;
                        foreach (Band band in frame.Bands)
                            if (band.Clip == anchor.Clip) band.Cell.Offset(dx, dy);
                        if (basis.PaneClips.Count == 1 && !basis.Caret.IsEmpty)
                        {
                            Rectangle logicalCaret = basis.Caret; logicalCaret.Offset(dx, dy); frame.Caret = logicalCaret;
                        }
                        frame.ViewportAnchors.Add(new ViewportAnchor(anchor.Pane, anchor.X, anchor.Y, origin, anchor.Clip));
                    }
                    finally { Native.Release(paneObject); }
                }
                if (bounds != Native.ClientBounds(Grid) || zoom != Convert.ToInt32((object)_window.Zoom)) return null;
                // A full calibration may have been taken while the active cell
                // was offscreen. Recover its native anchor when it returns;
                // retaining Empty forever would request another origin on every
                // successful projection even after scrolling has stopped.
                Rectangle caret = NativeSelection.Read(Grid);
                if (NativeSelection.MatchesCalibration(frame, caret)) frame.Caret = caret;
                frame.NativeViewport = null;
                if (basis.NativeViewport != null)
                {
                    Point first;
                    if (basis.NativeViewport.Bars.TryRead(out first))
                    {
                        if (nativeKnown && first != nativeBefore) throw new StaleExcelFrameException();
                        Frame confirmed = basis.NativeViewport.Project(basis, first, bounds);
                        bool matches = confirmed != null && !confirmed.PartialViewport && confirmed.Bands.Count == frame.Bands.Count;
                        if (matches)
                            for (int index = 0; index < frame.Bands.Count; index++)
                            {
                                Rectangle a = confirmed.Bands[index].Cell, b = frame.Bands[index].Cell;
                                if (Math.Abs(a.Left - b.Left) > 1 || Math.Abs(a.Top - b.Top) > 1
                                    || Math.Abs(a.Right - b.Right) > 1 || Math.Abs(a.Bottom - b.Bottom) > 1) matches = false;
                            }
                        if (nativeKnown || matches)
                        {
                            EnsureNativeMetrics(first);
                            frame.NativeViewport = new NativeViewportGeometry(basis.NativeViewport.Bars, first,
                                basis.NativeViewport.ScaleX, basis.NativeViewport.ScaleY, NativeColumns(), _nativeRows.ToArray());
                            // Even equal before/after positions can hide an
                            // A->B->A scroll while X/Y are read. Grant the
                            // notification-version exception only when cached
                            // native metrics independently confirm every band.
                            if (matches) frame.NativeSample = new NativeViewportSample(first, caret, frame);
                        }
                    }
                    else throw new StaleExcelFrameException();
                    // Do not commit a frame that loses its native calibration.
                    // A single timeout must not latch subsequent scrolling into
                    // COM-only updates until the next full idle read.
                    if (frame.NativeViewport == null) return null;
                }
                location = "viewport-only; panes=" + frame.ViewportAnchors.Count;
                if (viewportMoved) InvalidateDragLayout();
                return frame;
            }
            finally { Native.Release(panesObject); }
        }
        public void InvalidateDragLayout()
        {
            DragLayout = null; _layoutViewport = null; _nextLayoutRefresh = DateTime.MinValue;
            DragLayoutNeedsFrame = false;
            _columnSizes.Clear(); _rowSizes.Clear(); _layoutRetry = false; _layoutAttempts = _layoutStalls = 0;
        }

        private void RejectDragLayoutBasis()
        {
            InvalidateDragLayout();
            DragLayoutNeedsFrame = true;
        }

        internal void InvalidateNativeScroll()
        {
            _nativeRows.Clear(); _nativeColumns.Clear(); _nativeRowWork.Clear(); _nativeColumnWork.Clear();
            _nativeRowFirst = _nativeRowLast = 0; _nativePrepareDue = DateTime.MinValue;
            _nativePrepareFailures = 0;
        }
        private void EnsureNativeMetrics(Point first)
        {
            if (first.Y < _nativeRowFirst || first.Y > _nativeRowLast)
            {
                _nativeRows.Clear(); _nativeRowWork.Clear();
                // Small, one-column slices only. Whole-row queries over thousands
                // of rows can keep Excel's UI busy for seconds on real workbooks.
                _nativeRowFirst = Math.Max(1, first.Y - 32); _nativeRowLast = Math.Min(1048576, first.Y + 95);
                for (int row = _nativeRowLast; row >= _nativeRowFirst; row -= 32)
                    _nativeRowWork.Push(new Point(Math.Max(_nativeRowFirst, row - 31), row));
            }
            if (_nativeColumns.Count >= 256 && !_nativeColumns.ContainsKey(first.X))
            { _nativeColumns.Clear(); _nativeColumnWork.Clear(); }
            // A jump/resize can leave an old viewport's queue ahead of every
            // column now needed by the native tracker. Keep measured widths,
            // but spend the SAME bounded budget nearest the current origin.
            // Alternate directions so a quick reversal is prepared as well.
            _nativeColumnWork.Clear();
            for (int distance = 0; distance <= 23; distance++)
            {
                int ahead = first.X + distance, behind = first.X - distance;
                if (ahead <= 16384 && !_nativeColumns.ContainsKey(ahead)) _nativeColumnWork.Enqueue(ahead);
                if (distance > 0 && distance <= 8 && behind >= 1 && !_nativeColumns.ContainsKey(behind)) _nativeColumnWork.Enqueue(behind);
            }
        }
        private NativeAxisSpan[] NativeColumns()
        {
            List<NativeAxisSpan> columns = new List<NativeAxisSpan>();
            foreach (KeyValuePair<int, double> pair in _nativeColumns) columns.Add(new NativeAxisSpan(pair.Key, pair.Key, pair.Value));
            columns.Sort(delegate(NativeAxisSpan a, NativeAxisSpan b) { return a.First.CompareTo(b.First); });
            return columns.ToArray();
        }
        private static string ColumnLetters(int column)
        {
            string letters = "";
            while (column > 0) { column--; letters = (char)('A' + column % 26) + letters; column /= 26; }
            return letters;
        }
        internal NativeViewportGeometry PrepareNativeScroll(Frame basis, bool hostBusy = false, int rowSliceBudgetMs = 25)
        {
            if (basis.NativeViewport == null || !NativeScrollPreparationPending
                || !OptionalWork.TryBegin(DateTime.UtcNow, hostBusy)) return basis.NativeViewport;
            object selection = null, worksheet = null; Stopwatch budget = Stopwatch.StartNew();
            _nativePrepareDue = DateTime.UtcNow.AddMilliseconds(80);
            try
            {
                selection = _window.RangeSelection; worksheet = ((Excel.Range)selection).Worksheet;
                Excel.Worksheet sheet = (Excel.Worksheet)worksheet;
                for (int units = 0; units < OptionalWork.LimitUnits(4) && budget.ElapsedMilliseconds < 25; units++)
                {
                    bool rows = _nativeRowWork.Count != 0 && (units % 2 == 0 || _nativeColumnWork.Count == 0);
                    if (rows)
                    {
                        Point block = _nativeRowWork.Pop(); object rangeObject = null;
                        try
                        {
                            string column = ColumnLetters(basis.NativeViewport.First.X);
                            rangeObject = sheet.get_Range(column + block.X + ":" + column + block.Y);
                            Excel.Range range = (Excel.Range)rangeObject;
                            if (block.X == block.Y)
                            {
                                // A single actual height includes hidden rows
                                // and completes this leaf even on a slow host.
                                _nativeRows.Add(new NativeAxisSpan(block.X, block.Y, Convert.ToDouble((object)range.Height)));
                                continue;
                            }
                            object height = (object)range.RowHeight;
                            if (budget.ElapsedMilliseconds >= rowSliceBudgetMs)
                            {
                                // Keep finite recovery work instead of leaving a
                                // permanent hole. Splitting never expands the
                                // original 128-row preparation interval.
                                int middle = block.X + (block.Y - block.X) / 2;
                                if (block.X < block.Y)
                                {
                                    _nativeRowWork.Push(new Point(middle + 1, block.Y));
                                    _nativeRowWork.Push(new Point(block.X, middle));
                                }
                                Log.Record("[NativeScroll] Deferred smaller row slices; first=" + block.X + "; last=" + block.Y);
                                break;
                            }
                            bool uniform = height != null && !(height is DBNull)
                                && Math.Abs(Convert.ToDouble(height) * (block.Y - block.X + 1) - Convert.ToDouble((object)range.Height)) < .01;
                            if (uniform)
                                _nativeRows.Add(new NativeAxisSpan(block.X, block.Y, Convert.ToDouble(height)));
                            else if (block.X == block.Y)
                                _nativeRows.Add(new NativeAxisSpan(block.X, block.Y, Convert.ToDouble((object)range.Height)));
                            else if (block.X < block.Y)
                            {
                                int middle = block.X + (block.Y - block.X) / 2;
                                _nativeRowWork.Push(new Point(middle + 1, block.Y)); _nativeRowWork.Push(new Point(block.X, middle));
                            }
                        }
                        catch (COMException) { _nativeRowWork.Push(block); throw; }
                        finally { Native.Release(rangeObject); }
                    }
                    else if (_nativeColumnWork.Count != 0)
                    {
                        int column = _nativeColumnWork.Dequeue(); object rangeObject = null;
                        try
                        {
                            string address = ColumnLetters(column) + basis.NativeViewport.First.Y;
                            rangeObject = sheet.get_Range(address);
                            _nativeColumns[column] = Convert.ToDouble((object)((Excel.Range)rangeObject).Width);
                        }
                        catch (COMException) { _nativeColumnWork.Enqueue(column); throw; }
                        finally { Native.Release(rangeObject); }
                    }
                    else break;
                    if (_nativeRows.Count >= 256) _nativeRowWork.Clear();
                }
                _nativePrepareFailures = 0;
                return basis.NativeViewport.WithMetrics(NativeColumns(), _nativeRows.ToArray());
            }
            catch (COMException error)
            {
                _nativePrepareFailures = Math.Min(5, _nativePrepareFailures + 1);
                _nativePrepareDue = DateTime.UtcNow.AddMilliseconds(Math.Min(30000, 2000 * (1 << (_nativePrepareFailures - 1))));
                Log.Record("[NativeScroll] Optional metric preparation deferred; hr=" + error.HResult.ToString("X8")
                    + "; attempts=" + _nativePrepareFailures);
                return basis.NativeViewport.WithMetrics(NativeColumns(), _nativeRows.ToArray());
            }
            finally
            {
                Native.Release(worksheet); Native.Release(selection);
                OptionalWork.Complete(DateTime.UtcNow, budget.Elapsed.TotalMilliseconds);
                if (OptionalWork.Disabled) Log.Record("[Cache] Optional work paused; slowBatchMs=" + OptionalWork.SlowestMs.ToString("F1"));
                DateTime quiet = DateTime.UtcNow.AddMilliseconds(150);
                if (_nativePrepareDue < quiet) _nativePrepareDue = quiet;
            }
        }

        private AxisCell[] ReadAxis(Excel.Range visible, bool rows, int start, int end, double length, Stopwatch budget, ref int units, int unitBudget)
        {
            object axisObject = null;
            try
            {
                axisObject = rows ? (object)visible.Rows : (object)visible.Columns;
                Excel.Range axis = (Excel.Range)axisObject;
                int count = axis.Count;
                if (count <= 0 || count > 4096 || length <= 0) throw new NotSupportedException("Viewport axis is too large.");
                int first = rows ? visible.Row : visible.Column;
                bool uniform = false;
                if (rows)
                {
                    object unit = (object)axis.RowHeight, hidden = (object)axis.Hidden;
                    uniform = unit != null && !(unit is DBNull) && hidden is bool && !(bool)hidden
                        && Math.Abs(Convert.ToDouble(unit) * count - length) < 0.1;
                }
                // Excel can report the first ColumnWidth even when visible columns
                // differ. Character widths cannot certify equal pixel widths.
                // Read actual widths once, within the existing bounded work budget.
                List<AxisCell> cells = new List<AxisCell>();
                double offset = 0;
                for (int index = 0; index < count; index++)
                {
                    double size;
                    if (uniform) size = length / count;
                    else
                    {
                        Dictionary<int, double> sizes = rows ? _rowSizes : _columnSizes;
                        if (!sizes.TryGetValue(first + index, out size))
                        {
                            if (_columnSizes.Count + _rowSizes.Count >= 48)
                                throw new NotSupportedException("Variable viewport exceeds the preview cell budget.");
                            if ((budget.ElapsedMilliseconds > 35 && units != 0) || units >= unitBudget)
                                throw new TimeoutException("Continue viewport preparation in another bounded batch.");
                            units++;
                            object partObject = null;
                            try
                            {
                                partObject = (object)axis[index + 1, Type.Missing];
                                Excel.Range part = (Excel.Range)partObject;
                                size = rows ? Convert.ToDouble((object)part.Height) : Convert.ToDouble((object)part.Width);
                                sizes[first + index] = size;
                            }
                            finally { Native.Release(partObject); }
                        }
                    }
                    int begin = start + (int)Math.Round(offset * (end - start) / length);
                    offset += size;
                    int finish = start + (int)Math.Round(offset * (end - start) / length);
                    if (finish > begin) cells.Add(new AxisCell(first + index, begin, finish));
                }
                return cells.ToArray();
            }
            finally { Native.Release(axisObject); }
        }

        public void PrepareDragLayout(Frame frame, int unitBudget = 48, bool hostBusy = false)
        {
            if (DateTime.UtcNow < _nextLayoutRefresh || !OptionalWork.TryBegin(DateTime.UtcNow, hostBusy)) return;
            DragLayoutNeedsFrame = false;
            _layoutRetry = false; _layoutAttempts++;
            _nextLayoutRefresh = DateTime.MaxValue; // Rebuild only after actual viewport invalidation.
            object panesObject = null;
            Stopwatch budget = Stopwatch.StartNew();
            int units = 0;
            int preparedBefore = PreparedAxisCount;
            unitBudget = OptionalWork.LimitUnits(unitBudget);
            try
            {
                string viewport = LayoutViewport();
                if (_layoutViewport != null && _layoutViewport != viewport)
                {
                    InvalidateDragLayout(); _layoutAttempts = 1; _nextLayoutRefresh = DateTime.MaxValue;
                }
                _layoutViewport = viewport;
                DragLayout layout = new DragLayout { Bounds = frame.Bounds, Dpi = frame.Dpi };
                string[] viewportParts = viewport.Split('/');
                layout.Zoom = Int32.Parse(viewportParts[2], System.Globalization.CultureInfo.InvariantCulture);
                panesObject = _window.Panes;
                Excel.Panes panes = (Excel.Panes)panesObject;
                if (panes.Count != frame.PaneClips.Count) { RejectDragLayoutBasis(); return; }
                if (panes.Count == 1) layout.NativeFirst = new Point(Int32.Parse(viewportParts[1]), Int32.Parse(viewportParts[0]));
                if (frame.Bounds != Native.ClientBounds(Grid) || frame.Dpi != WindowEvents.Dpi(Grid)
                    || frame.Zoom != layout.Zoom || frame.ViewportAnchors.Count != panes.Count
                    || (frame.NativeViewport != null && panes.Count == 1 && frame.NativeViewport.First != layout.NativeFirst))
                { RejectDragLayoutBasis(); return; }
                for (int index = 1; index <= panes.Count; index++)
                {
                    Rectangle clip = frame.PaneClips[index - 1];
                    if (clip.Width <= 0 || clip.Height <= 0) continue;
                    object paneObject = null, visibleObject = null;
                    try
                    {
                        paneObject = panes[index];
                        Excel.Pane pane = (Excel.Pane)paneObject;
                        ViewportAnchor anchor = frame.ViewportAnchors[index - 1];
                        if (anchor.Pane != index || ScreenX(pane, anchor.X) - frame.Bounds.X != anchor.Origin.X
                            || ScreenY(pane, anchor.Y) - frame.Bounds.Y != anchor.Origin.Y)
                        { RejectDragLayoutBasis(); return; }
                        visibleObject = pane.VisibleRange;
                        Excel.Range visible = (Excel.Range)visibleObject;
                        if (Convert.ToDouble((object)visible.CountLarge) > 8192)
                            throw new NotSupportedException("Visible cells exceed the optional preview budget.");
                        double left = Convert.ToDouble((object)visible.Left), top = Convert.ToDouble((object)visible.Top);
                        double width = Convert.ToDouble((object)visible.Width), height = Convert.ToDouble((object)visible.Height);
                        int x = ScreenX(pane, left) - frame.Bounds.X, y = ScreenY(pane, top) - frame.Bounds.Y;
                        object merges = (object)visible.MergeCells;
                        if (!(merges is bool) || (bool)merges)
                        {
                            DragLayout = new DragLayout { Bounds = frame.Bounds, Dpi = frame.Dpi, SupportsPreview = false };
                            return;
                        }
                        layout.Panes.Add(new PaneLayout { Clip = clip,
                            Columns = ReadAxis(visible, false, x, ScreenX(pane, left + width) - frame.Bounds.X, width, budget, ref units, unitBudget),
                            Rows = ReadAxis(visible, true, y, ScreenY(pane, top + height) - frame.Bounds.Y, height, budget, ref units, unitBudget) });
                    }
                    finally { Native.Release(visibleObject); Native.Release(paneObject); }
                }
                if (viewport != LayoutViewport() || frame.Bounds != Native.ClientBounds(Grid)
                    || frame.Dpi != WindowEvents.Dpi(Grid)) { RejectDragLayoutBasis(); return; }
                DragLayout = layout; _layoutViewport = viewport;
                // Address projection and its subsequent scroll projection must
                // share the same viewport calibration. A layout rebuilt after
                // scrolling cannot keep anchors from an older full-frame read.
                _viewportCalibration = frame.CopyAt(frame.Bounds);
            }
            catch (COMException) { _nextLayoutRefresh = DateTime.UtcNow.AddSeconds(2); }
            catch (TimeoutException)
            {
                _layoutStalls = PreparedAxisCount > preparedBefore ? 0 : Math.Min(4, _layoutStalls + 1);
                _layoutRetry = true;
                _nextLayoutRefresh = DateTime.UtcNow.AddMilliseconds(_layoutStalls == 0 ? 150 : 500 * _layoutStalls);
                Log.Record("[Cache] Preparation deferred; retainedSizes=" + PreparedAxisCount
                    + "; attempt=" + _layoutAttempts + "; stalled=" + _layoutStalls);
            }
            catch (NotSupportedException)
            {
                DragLayout = new DragLayout { Bounds = frame.Bounds, Dpi = frame.Dpi, SupportsPreview = false };
            }
            finally
            {
                Native.Release(panesObject);
                OptionalWork.Complete(DateTime.UtcNow, budget.Elapsed.TotalMilliseconds);
                if (OptionalWork.Disabled) Log.Record("[Cache] Optional work paused; slowBatchMs=" + OptionalWork.SlowestMs.ToString("F1"));
            }
        }

        public void Dispose()
        {
            try { if (_sheetActivated != null) _application.SheetActivate -= _sheetActivated; }
            catch (COMException) { }
            catch (InvalidComObjectException) { }
            _sheetActivated = null;
            try
            {
                if (SelectionEventsEnabled) _application.SheetSelectionChange -= _selectionHandler;
            }
            catch (COMException) { }
            catch (InvalidComObjectException) { }
            finally
            {
                SelectionEventsEnabled = false;
                _selectionHandler = null;
                Native.Release(_application); _application = null;
                Native.Release(_window); _window = null;
            }
        }
    }

    internal sealed class StaleExcelFrameException : Exception
    {
        internal StaleExcelFrameException() : base("读取期间 Excel 视口或选区已变化，等待最新坐标。") { }
    }

    internal static class ExcelBusy
    {
        public static bool IsTemporary(Exception error)
        {
            return error.HResult == unchecked((int)0x800AC472)
                || error.HResult == unchecked((int)0x80010001)
                || error.HResult == unchecked((int)0x8001010A);
        }
    }

    internal sealed class CrosshairContext : ApplicationContext
    {
        private readonly HotkeyWindow _host;
        private readonly System.Windows.Forms.Timer _timer;
        private readonly OverlayPresenter _overlay;
        private readonly MouseMonitor _mouse;
        private readonly ExcelReadScheduler _reads = new ExcelReadScheduler();
        private readonly ExcelHostLoad _hostLoad = new ExcelHostLoad();
        private readonly WorksheetStartupGate _startupGate = new WorksheetStartupGate();
        private readonly Func<IntPtr, ExcelConnection> _connect;
        private readonly Func<IntPtr, DateTime, bool> _isBusy;
        private readonly string _startupIssue;
        private readonly IntPtr _fixedRoot;
        private bool _wasTargetActive;
        private IntPtr _scheduledRoot;
        private string _phase = "连接工作表";
        private long _cpuDeferrals;
        private int _viewportDirty = 1;
        private int _fullReadRequested;
        private DateTime _geometryDue;
        private ExcelConnection _connection;
        private bool _enabled = true, _updating, _waitingForWindow, _requireFullViewport;
        private string _lastKey, _status;
        private DateTime _retryAt;
        private DateTime _nextHeartbeat;
        private DateTime _nextWindowSearch;
        private long _selectionEvents;
        private long _busyRetries;
        private double _lastReadMs, _lastRenderMs;
        private DateTime _layoutDue;
        private bool _preferNativePreparation;
        internal long PollCount { get; private set; }
        internal long RenderCount { get; private set; }
        internal long ConnectionCount { get; private set; }
        internal long ComReadCount { get; private set; }
        internal long ComBatchCount { get; private set; }
        internal long CachedReadCount { get; private set; }
        internal long ViewportReadCount { get; private set; }
        internal double ComWorkMs { get; private set; }
        internal long CacheBatchCount { get; private set; }
        internal double CacheWorkMs { get; private set; }
        internal long NativeMetricBatchCount { get; private set; }
        internal long DragPreviewFrameCount { get { return _overlay.DragFrameCount; } }
        internal string DragPreviewReason { get { return _overlay.DragReason; } }
        internal MouseState DragInputState { get { return _mouse.Snapshot; } }
        internal int ViewportNotificationCount { get { return _overlay.ViewportRevision; } }
        internal bool DragLayoutPrepared { get { return _connection != null && _connection.DragLayout != null && _connection.DragLayout.SupportsPreview; } }
        internal bool DragLayoutReady { get { return DragLayoutPrepared && _overlay.DragLayoutReady; } }
        internal IntPtr OverlayHandle { get { return _overlay.Handle; } }
        internal bool OverlayVisible { get { return _overlay.Visible; } }
        internal int OverlayHideCount { get { return _overlay.HideCount; } }
        internal bool Editing { get { return _overlay.Editing; } }
        internal Frame LastFrame { get; private set; }
        internal event EventHandler StateChanged;
        internal event EventHandler UpdateFinished;
        internal bool Enabled { get { return _enabled; } }
        internal bool Updating { get { return _updating; } }
        internal bool Connected { get { return _connection != null; } }
        internal bool HotkeyAvailable { get { return _host.Registered; } }
        internal string StatusText { get { return _status; } }
        public CrosshairContext(bool registerHotkey = true, Func<IntPtr, ExcelConnection> connect = null,
            Func<IntPtr, DateTime, bool> isBusy = null, IntPtr fixedRoot = default(IntPtr))
        {
            _fixedRoot = fixedRoot;
            _connect = connect ?? delegate(IntPtr root) { return new ExcelConnection(root, fixedRoot != IntPtr.Zero); };
            _isBusy = isBusy ?? _hostLoad.IsBusy;
            _startupIssue = ProcessIntegrity.ConnectionIssue(ProcessIntegrity.Current);
            _host = new HotkeyWindow(Toggle, delegate { OnTick(null, EventArgs.Empty); });
            _overlay = new OverlayPresenter(RequestRead, true, RequestViewportRead, RequestFullRead);
            if (registerHotkey) _host.Register();
            _mouse = new MouseMonitor(_overlay.NotifyInput, RequestViewportRead, RequestZoomRead);
            _overlay.AttachInput(delegate { return _mouse.Snapshot; });
            _overlay.AttachSelectionVersion(delegate { return Interlocked.Read(ref _selectionEvents); });
            Log.Write("[Crosshair] " + BuildInfo.Version + " 已启动；F9 切换，设置面板可调整外观。");
            Log.Write("[Crosshair] 运行日志：" + (Log.FilePath ?? "无法创建日志文件"));
            Log.Write("[Crosshair] 拖选输入监听：" + (_mouse.Available ? "已启用。" : "不可用，保持松手后同步。"));
            Status(_startupIssue ?? "等待 Excel：请打开微软 Excel 工作表。");
            _timer = new System.Windows.Forms.Timer { Interval = 100 };
            _timer.Tick += OnTick;
            _timer.Start();
        }
        private void RequestRead()
        {
            if (_overlay != null && _overlay.ScrollProjectionNeeded)
            { Interlocked.Exchange(ref _viewportDirty, 1); _reads.RequestProjection(); }
            else _reads.RequestInteractive(DateTime.UtcNow, _overlay != null && _overlay.NativeReady);
            _host.RequestRefresh();
        }
        private void RequestViewportRead()
        {
            Interlocked.Exchange(ref _viewportDirty, 1);
            _reads.NoteViewportInput(DateTime.UtcNow);
            if (_overlay != null) _overlay.NotifyViewportChanged();
            _reads.RequestProjection(); _host.RequestRefresh();
        }
        private void RequestZoomRead()
        {
            // Only a Ctrl-only vertical wheel changes scale. Ctrl+Shift is
            // horizontal scrolling and must retain the native geometry.
            _overlay.InvalidateNativeViewport();
            Interlocked.Exchange(ref _fullReadRequested, 1);
            RequestViewportRead();
        }
        private void RequestFullRead()
        {
            Interlocked.Exchange(ref _fullReadRequested, 1);
            _reads.Request(); _host.RequestRefresh();
        }
        private void Status(string message)
        {
            if (_status == message) return;
            _status = message;
            Log.Write("[Crosshair] " + message);
            if (StateChanged != null) StateChanged(this, EventArgs.Empty);
        }
        private void Toggle()
        {
            SetEnabled(!_enabled);
        }
        internal void SetEnabled(bool enabled)
        {
            if (_enabled == enabled) return;
            _enabled = enabled;
            _lastKey = null;
            _retryAt = DateTime.MinValue;
            Status(_enabled ? "已开启。切回 Excel 后自动显示。" : "已关闭。再按 F9 开启。");
            if (!_enabled) { _overlay.Hide(); _mouse.Release(); }
            else { _overlay.ResumeEditing(); RequestRead(); }
        }
        internal void SetAppearance(HighlightAppearance appearance)
        {
            _overlay.SetAppearance(appearance);
        }
        private bool ShowFrame(Frame frame, IntPtr root)
        {
            string key = frame.Key;
            if (key != _lastKey || !_overlay.Visible)
            {
                Stopwatch renderClock = Stopwatch.StartNew();
                if (!_overlay.Render(frame, root, _connection.Grid)) return false;
                LastFrame = frame.CopyAt(frame.Bounds);
                _lastRenderMs = renderClock.Elapsed.TotalMilliseconds;
                _lastKey = frame.Key;
                RenderCount++;
            }
            else _overlay.SynchronizeZOrder(root);
            return true;
        }

        private bool HandleDrag(IntPtr root)
        {
            MouseState input = _mouse.Snapshot;
            if (!input.Down || input.Root != root) return false;
            Status(_overlay.Previewing ? "正在实时预览拖选区域；松手后自动校正。" : "正在框选；松手后同步最终选区。");
            Heartbeat("dragging; independent preview=" + _overlay.Previewing + "; reason=" + (_overlay.DragReason ?? "pending"));
            return true;
        }
        private void PreparePendingLayout(IntPtr root, bool hostBusy)
        {
            if (_reads.NativeInputActive(DateTime.UtcNow) && _overlay.NativeViewportCurrent) return;
            if (_fixedRoot != IntPtr.Zero && !Native.IsActiveExcelWindow(root)) return;
            if (_connection == null || _connection.Root != root || LastFrame == null
                || _mouse.Snapshot.Down || _overlay.Moving
                || LastFrame.SelectionRevision != Interlocked.Read(ref _selectionEvents)
                || LastFrame.InputRevision != _mouse.Snapshot.Revision) return;
            if (DragLayoutPrepared && !_overlay.DragLayoutAccepted)
            {
                bool delivered = _overlay.UpdateDragLayout(_connection.DragLayout, LastFrame.InputRevision, LastFrame.ViewportRevision);
                if (!delivered && Interlocked.CompareExchange(ref _viewportDirty, 1, 0) == 0) _reads.RequestProjection();
            }
            if (!_connection.OptionalWork.CanBegin(DateTime.UtcNow, hostBusy)) return;
            bool nativeEligible = LastFrame.NativeViewport != null && _connection.NativeScrollPreparationPending
                && _lastReadMs <= 60;
            // Give an eligible stable viewport's drag layout first choice.
            // While scrolling, that layout cannot be prepared yet; bounded,
            // position-independent sizes must still make progress or offscreen
            // scroll tracking is starved instead.
            if (_connection.DragLayout == null && DateTime.UtcNow >= _layoutDue && _connection.CanPrepareDragLayout
                && !_overlay.ScrollProjectionNeeded && Interlocked.CompareExchange(ref _viewportDirty, 0, 0) == 0
                && (!_preferNativePreparation || !nativeEligible))
            {
                _phase = "准备拖选缓存";
                Stopwatch cache = Stopwatch.StartNew(); CacheBatchCount++;
                try
                {
                    _connection.PrepareDragLayout(LastFrame);
                    if (_connection.DragLayoutNeedsFrame)
                    {
                        Interlocked.Exchange(ref _viewportDirty, 1);
                        _reads.RequestProjection(); _host.RequestRefresh();
                    }
                    _overlay.UpdateDragLayout(_connection.DragLayout, LastFrame.InputRevision, LastFrame.ViewportRevision);
                }
                finally
                {
                    CacheWorkMs += cache.Elapsed.TotalMilliseconds; _layoutDue = DateTime.UtcNow.AddMilliseconds(150);
                    _preferNativePreparation = true;
                }
                return;
            }
            if (nativeEligible && !_mouse.Snapshot.Down && !_overlay.Moving
                && LastFrame.SelectionRevision == Interlocked.Read(ref _selectionEvents)
                && LastFrame.InputRevision == _mouse.Snapshot.Revision)
            {
                Stopwatch nativeWork = Stopwatch.StartNew(); NativeMetricBatchCount++;
                try
                {
                    NativeViewportGeometry metrics = _connection.PrepareNativeScroll(LastFrame);
                    LastFrame.NativeViewport = metrics;
                    _overlay.UpdateNativeViewport(LastFrame);
                }
                finally { CacheWorkMs += nativeWork.Elapsed.TotalMilliseconds; _preferNativePreparation = false; }
            }
        }
        private void OnTick(object sender, EventArgs args)
        {
            if (!_enabled || _updating) return;
            _updating = true;
            Stopwatch comWork = null;
            IDisposable comLease = null;
            double geometryWorkMs = -1;
            bool readSucceeded = false, readObsolete = false, background = false, projectionOnly = false;
            try
            {
                PollCount++;
                if (_startupIssue != null) { Status(_startupIssue); return; }
                IntPtr foreground = Native.GetAncestor(Native.GetForegroundWindow(), 2);
                IntPtr root = foreground;
                if (_fixedRoot != IntPtr.Zero)
                {
                    root = _fixedRoot; background = root != foreground;
                    if (!Native.IsExcel(root))
                    {
                        _overlay.Hide(); _lastKey = null; _waitingForWindow = true;
                        Status("等待此 Excel 工作表显示；最小化后请手动还原。"); return;
                    }
                    bool active = Native.IsActiveExcelWindow(root);
                    if (active && !_wasTargetActive && _connection != null)
                    {
                        _connection.ActivateTarget(); _geometryDue = DateTime.MinValue; _requireFullViewport = true;
                        Interlocked.Increment(ref _selectionEvents); Interlocked.Exchange(ref _viewportDirty, 1);
                        _overlay.InvalidateNativeViewport(); _reads.Request();
                    }
                    _wasTargetActive = active;
                }
                else if (!Native.IsExcel(foreground))
                {
                    if (_connection != null && Native.IsExcel(_connection.Root)) root = _connection.Root;
                    else
                    {
                        if (DateTime.UtcNow < _nextWindowSearch) return;
                        root = Native.FindVisibleExcel();
                        _nextWindowSearch = DateTime.UtcNow.AddMilliseconds(200);
                    }
                    background = root != IntPtr.Zero;
                    if (!background)
                    {
                        _overlay.Hide(); _lastKey = null;
                        _waitingForWindow = true;
                        Status("等待 Excel 工作表显示；最小化后请手动还原窗口。");
                        Heartbeat("waiting; foreground=" + foreground);
                        return;
                    }
                }
                if (_overlay.Moving) { Heartbeat("window-moving; native follow active"); return; }
                if (HandleDrag(root)) return;
                bool buttonHeld = foreground == root && MouseNative.GetAsyncKeyState(1) < 0;
                uint process;
                MouseNative.GuiInfo gui = new MouseNative.GuiInfo { Size = (uint)Marshal.SizeOf(typeof(MouseNative.GuiInfo)) };
                if (MouseNative.GetGUIThreadInfo(Native.GetWindowThreadProcessId(root, out process), ref gui)
                    && ((gui.Flags & 0x1E) != 0 || Native.ClassName(gui.Focus) == "EXCEL6")) return;
                comLease = ExcelComGate.TryEnter(root);
                if (comLease == null) return;
                if (Interlocked.Exchange(ref _fullReadRequested, 0) != 0)
                {
                    _requireFullViewport = true; _geometryDue = DateTime.MinValue;
                    Interlocked.Exchange(ref _viewportDirty, 1);
                    if (_connection != null) { _connection.InvalidateDragLayout(); _connection.InvalidateNativeScroll(); }
                }
                bool hostBusy = _isBusy(root, DateTime.UtcNow);
                if (_scheduledRoot != root || _waitingForWindow)
                {
                    _scheduledRoot = root; _waitingForWindow = false;
                    _reads.TargetChanged(DateTime.UtcNow); _retryAt = DateTime.MinValue;
                    Interlocked.Exchange(ref _viewportDirty, 1);
                }
                bool reconnect = _connection == null || _connection.Root != root || !Native.IsWindowVisible(_connection.Grid);
                IntPtr startupGrid = reconnect ? Native.FindGrid(root) : IntPtr.Zero;
                if (reconnect && startupGrid == IntPtr.Zero)
                {
                    // Loading a large workbook can expose XLMAIN before its
                    // worksheet exists. This is a native readiness check, not a
                    // failed COM request that should incur CPU/error backoff.
                    _overlay.Hide(); _lastKey = null;
                    Status("正在等待 Excel 工作表就绪。");
                    return;
                }
                if (reconnect && ConnectionCount == 0)
                {
                    Rectangle startupBounds;
                    bool hasBounds = Native.TryClientBounds(startupGrid, out startupBounds);
                    if (!_startupGate.Observe(startupGrid, startupBounds,
                        hasBounds && Native.WindowResponsive(startupGrid), DateTime.UtcNow))
                    {
                        Status("正在等待 Excel 完成工作表初始化。");
                        return;
                    }
                }
                if (reconnect) _reads.Request();
                if (_overlay.ScrollProjectionNeeded) _reads.RequestProjection();
                if (_connection == null && DateTime.UtcNow < _retryAt) return;
                bool requested;
                MouseState scheduledInput = _mouse.Snapshot;
                bool selectionChanged = !reconnect && LastFrame != null
                    && (LastFrame.SelectionRevision != Interlocked.Read(ref _selectionEvents)
                        || (scheduledInput.Root == root && LastFrame.InputRevision != scheduledInput.Revision));
                projectionOnly = !reconnect && !_requireFullViewport && _connection.SelectionEventsEnabled
                    && Interlocked.CompareExchange(ref _viewportDirty, 0, 0) != 0
                    && LastFrame != null && LastFrame.ViewportAnchors.Count > 0
                    && LastFrame.InputRevision == scheduledInput.Revision
                    && LastFrame.SelectionRevision == Interlocked.Read(ref _selectionEvents);
                // Dragging the scrollbar is not a worksheet selection gesture.
                // HandleDrag above already excludes grid drags. Keep bounded
                // viewport-only reads alive while the scrollbar is held.
                if (buttonHeld && !projectionOnly) return;
                if (!_reads.TryBegin(DateTime.UtcNow, background, hostBusy, projectionOnly, selectionChanged, out requested, _overlay.NativeViewportCurrent))
                {
                    if (hostBusy) _cpuDeferrals++;
                    if (!selectionChanged) PreparePendingLayout(root, hostBusy);
                    Heartbeat(hostBusy ? "Excel busy; bounded retry pending" : "idle; COM deferred"); return;
                }
                comWork = Stopwatch.StartNew();
                ComBatchCount++;
                if (reconnect)
                {
                    if (_connection != null) _connection.Dispose();
                    _connection = null;
                    _phase = "连接工作表";
                    Status("已发现 Excel，正在连接工作表（HWND=" + root + "）。");
                    _connection = _connect(root);
                    _preferNativePreparation = false;
                    LastFrame = null; _requireFullViewport = false;
                    Interlocked.Exchange(ref _viewportDirty, 1);
                    ConnectionCount++;
                    _lastKey = null;
                    Log.Write("[Crosshair] 已连接到微软 Excel"
                        + (background ? "（后台跟随；Excel 不在最前也能高亮）。" : "。"));
                }
                string location;
                MouseState beforeRead = _mouse.Snapshot;
                long selectionRevision = Interlocked.Read(ref _selectionEvents);
                int viewportRevision = _overlay.ViewportRevision;
                long positionEvents = _overlay.EventCount;
                Stopwatch readClock = Stopwatch.StartNew();
                bool dirty = Interlocked.Exchange(ref _viewportDirty, 0) != 0;
                // Raw caret visibility and wheel notifications can precede any
                // actual viewport change. ReadFrame/TryReadViewport invalidate
                // the layout after observing a changed origin, preserving work
                // across repeated clicks and unchanged notifications.
                Frame frame = null; location = null;
                ComReadCount++;
                _phase = "读取活动选区";
                bool released = beforeRead.Root == root && beforeRead.Sequence > 0
                    && (LastFrame == null || LastFrame.InputRevision != beforeRead.Revision);
                if (released && (beforeRead.Modified
                    || (LastFrame != null && LastFrame.PaneClips.Count == 1
                        && (beforeRead.Start.Y - LastFrame.Bounds.Y < LastFrame.PaneClips[0].Top
                            || beforeRead.Start.X - LastFrame.Bounds.X < LastFrame.PaneClips[0].Left))))
                    _connection.InvalidateNativeScroll();
                bool projectedViewport = false;
                if (projectionOnly && dirty && !released && _connection.SelectionEventsEnabled && LastFrame != null
                    && LastFrame.InputRevision == beforeRead.Revision && LastFrame.SelectionRevision == selectionRevision)
                {
                    frame = _connection.TryReadViewport(LastFrame, out location);
                    projectedViewport = frame != null;
                    if (projectedViewport) ViewportReadCount++;
                }
                if (projectionOnly && !projectedViewport)
                {
                    // A zoom/pane/input change needs full geometry. It must wait
                    // for the full-read budget instead of running on a cheap
                    // projection allowance under sustained Excel CPU load.
                    _requireFullViewport = true; Interlocked.Exchange(ref _viewportDirty, 1);
                    _reads.Request(); readSucceeded = true; return;
                }
                // A completed gesture needs one authoritative rectangle. Reusing
                // its old viewport mapping can shift the committed range at mouse-up.
                if (frame == null && !dirty && !released && requested && DateTime.UtcNow < _geometryDue)
                    frame = _connection.TryReadCached(out location);
                if (frame == null)
                {
                    frame = _connection.ReadFrame(out location);
                    _requireFullViewport = false;
                    _geometryDue = DateTime.UtcNow.AddSeconds(10);
                }
                else if (!projectedViewport) CachedReadCount++;
                readSucceeded = true;
                _lastReadMs = readClock.Elapsed.TotalMilliseconds;
                geometryWorkMs = _lastReadMs;
                // COM may pump messages. Recheck toggle and that target is still alive before showing.
                if (!_enabled || !Native.IsWindowVisible(root) || Native.IsIconic(root))
                {
                    _waitingForWindow = true; _overlay.Hide(); _lastKey = null; return;
                }
                MouseState afterRead = _mouse.Snapshot;
                if (beforeRead.Revision != afterRead.Revision || (afterRead.Down && afterRead.Root == root)
                    || selectionRevision != Interlocked.Read(ref _selectionEvents)) { readObsolete = true; _reads.Request(); return; }
                // A full/address read has no independent native rectangle
                // comparison. If its read straddled notifications, do not use
                // a matching final first/caret to certify possibly mixed pixels.
                if (!frame.ViewportProjection && viewportRevision != _overlay.ViewportRevision) frame.NativeSample = null;
                frame.InputRevision = beforeRead.Revision;
                frame.ViewportRevision = viewportRevision;
                frame.SelectionRevision = selectionRevision;
                if (_overlay.Moving || positionEvents != _overlay.EventCount)
                {
                    _connection.InvalidateDragLayout();
                    readObsolete = true;
                    _reads.Request();
                    return; // A move during projection can mix old/new screen coordinates.
                }
                if (frame.Bands.Count == 0) { _overlay.Hide(); _lastKey = null; return; }
                _phase = "显示高亮";
                if (!ShowFrame(frame, root)) { readObsolete = true; return; }
                if (released)
                    Log.Record("[SelectionCommit] sequence=" + beforeRead.Sequence + "; revision=" + beforeRead.Revision
                        + "; source=Excel geometry; first=" + frame.Bands[0].Cell);
                _mouse.SetTarget(root, _connection.Grid, frame.Bounds, _overlay.Handle);
                Status("十字高亮已显示；F9 可关闭。");
                _phase = "订阅选区变化";
                _connection.EnableSelectionEvents(delegate
                {
                    Interlocked.Increment(ref _selectionEvents);
                    RequestRead(); // Return to Excel before making another COM call.
                });
                if (projectedViewport) _reads.RequestSettledCorrection(DateTime.UtcNow);
                _layoutDue = DateTime.UtcNow.AddMilliseconds(250);
                if (_connection.DragLayout != null)
                    _overlay.UpdateDragLayout(_connection.DragLayout, frame.InputRevision, frame.ViewportRevision);
                Heartbeat("connected; hwnd=" + root + "; cell=" + location
                    + "; visible=" + _overlay.Visible
                    + "; nativePaints=" + _overlay.PaintCount
                    + "; aboveOwner=" + (Native.GetWindow(root, 3) == _overlay.Handle)
                    + "; topmost=" + ((Native.GetWindowLong(_overlay.Handle, -20) & 0x8) != 0));
            }
            catch (Exception error)
            {
                readSucceeded = false;
                if (error is StaleExcelFrameException)
                {
                    readObsolete = true;
                    Interlocked.Exchange(ref _viewportDirty, 1);
                    Log.Record("[Geometry] Discarded a frame changed during reading; retrying latest position.");
                    return;
                }
                Log.Record("[Connection] phase=" + _phase + "; hwnd=" + _scheduledRoot + "; " + error);
                if (ExcelBusy.IsTemporary(error))
                {
                    _busyRetries++;
                    // Scheduler backs off while retaining the last frame/connection.
                    return;
                }
                _overlay.Hide(); _lastKey = null;
                if (_connection != null) { _connection.Dispose(); _connection = null; }
                _retryAt = DateTime.UtcNow.AddMilliseconds(400);
                Status("暂未显示：" + _phase + "失败（0x" + error.HResult.ToString("X8")
                    + "），正在重新连接；恢复后自动显示。");
            }
            finally
            {
                if (comWork != null)
                {
                    double elapsed = comWork.Elapsed.TotalMilliseconds;
                    ComWorkMs += elapsed;
                    if (readObsolete) _reads.CompleteObsolete(DateTime.UtcNow, elapsed, projectionOnly);
                    else _reads.Complete(DateTime.UtcNow, elapsed, readSucceeded, background,
                        _connection != null && _connection.SelectionEventsEnabled, geometryWorkMs);
                }
                if (comLease != null) comLease.Dispose();
                _timer.Interval = projectionOnly && (_overlay.ScrollProjectionNeeded
                    || Interlocked.CompareExchange(ref _viewportDirty, 0, 0) != 0) ? 16 : 100;
                _updating = false;
                if (UpdateFinished != null) UpdateFinished(this, EventArgs.Empty);
            }
        }
        private void Heartbeat(string state)
        {
            if (DateTime.UtcNow < _nextHeartbeat) return;
            _nextHeartbeat = DateTime.UtcNow.AddSeconds(5);
            Log.Record("[Heartbeat] polls=" + PollCount + "; renders=" + RenderCount
                + "; comBatches=" + ComBatchCount + "; comReads=" + ComReadCount + "; cachedReads=" + CachedReadCount + "; comWorkMs=" + ComWorkMs.ToString("F1")
                + "; cpuDeferrals=" + _cpuDeferrals
                + "; cacheBatches=" + CacheBatchCount + "; cacheMs=" + CacheWorkMs.ToString("F1")
                + "; optionalMaxMs=" + (_connection == null ? "n/a" : _connection.OptionalWork.SlowestMs.ToString("F1"))
                + "; optionalStopped=" + (_connection != null && _connection.OptionalWork.Disabled)
                + "; nativeMetricBatches=" + NativeMetricBatchCount + "; nativeScrollFrames=" + _overlay.NativeScrollFrameCount
                + "; preciseScrollFrames=" + _overlay.PreciseScrollFrameCount + "; nativeScrollReason=" + _overlay.NativeScrollReason
                + "; connections=" + ConnectionCount
                + "; selectionEvents=" + Interlocked.Read(ref _selectionEvents) + "; busyRetries=" + _busyRetries
                + "; readMs=" + _lastReadMs.ToString("F2") + "; renderMs=" + _lastRenderMs.ToString("F2")
                + "; dragFrames=" + _overlay.DragFrameCount + "; preview=" + _overlay.Previewing
                + "; nativeFrames=" + _overlay.NativeFrameCount + "; nativeReady=" + _overlay.NativeReady
                + "; viewportReads=" + ViewportReadCount + "; hides=" + _overlay.HideCount + "; nestedEvents=" + _overlay.NestedEventCount
                + "; awaitingCommit=" + _overlay.AwaitingCommit + "; mouseHook=" + _mouse.Available
                + "; windowFollows=" + _overlay.FollowCount + "; windowEvents=" + _overlay.EventCount
                + "; dragPrepared=" + DragLayoutPrepared + "; dragAccepted=" + _overlay.DragLayoutAccepted
                + "; dragReady=" + DragLayoutReady
                + "; eventsEnabled=" + (_connection != null && _connection.SelectionEventsEnabled) + "; " + state);
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _timer.Stop(); _timer.Dispose();
                _enabled = false; _mouse.Dispose();
                if (_connection != null) _connection.Dispose();
                _overlay.Dispose(); _host.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    internal static class Program
    {
        internal static int Diagnose()
        {
            int found = 0, succeeded = 0;
            Native.EnumWindows(delegate(IntPtr root, IntPtr parameter)
            {
                if (!Native.IsExcel(root)) return true;
                found++;
                try
                {
                    using (ExcelConnection connection = new ExcelConnection(root))
                    {
                        string location;
                        Frame frame = connection.ReadFrame(out location);
                        Console.WriteLine("[Diagnose] Excel HWND=" + root + " Grid=" + connection.Grid
                            + " " + location + " Bounds=" + frame.Bounds + " Segments=" + frame.Bands.Count);
                        foreach (Band band in frame.Bands) Console.WriteLine("[Diagnose] Clip=" + band.Clip + " Cell=" + band.Cell);
                        NativeScrollBars bars = NativeScrollBars.Find(root); System.Drawing.Point first;
                        bool nativeKnown = bars != null && bars.TryRead(out first);
                        Console.WriteLine("[Diagnose] panes=" + frame.PaneClips.Count + "; caret=" + frame.Caret
                            + "; nativeGeometry=" + (frame.NativeViewport != null) + "; barsKnown=" + nativeKnown);
                        if (bars != null && bars.TryRead(out first)) Console.WriteLine("[Diagnose] nativeFirst=" + first);
                        if (frame.Bands.Count > 0) succeeded++;
                    }
                }
                catch (Exception error) { Console.WriteLine("[Diagnose] " + error.GetType().Name + ": " + error.Message); }
                return true;
            }, IntPtr.Zero);
            Console.WriteLine("[Diagnose] 可见 Excel=" + found + "，坐标读取成功=" + succeeded + "。未创建 Excel、未修改工作簿。");
            return succeeded > 0 ? 0 : 1;
        }
        [STAThread]
        private static int Main(string[] args)
        {
            bool diagnose = args.Length == 1 && args[0] == "--diagnose";
            if (diagnose) Native.AttachConsole(UInt32.MaxValue);
            try { Console.OutputEncoding = new UTF8Encoding(false); }
            catch (IOException) { }
            Native.EnableDpiAwareness();
            if (diagnose) return Diagnose();
            bool first;
            using (Mutex mutex = new Mutex(true, "Local\\ExcelCrosshairDriver", out first))
            {
                if (!first)
                {
                    if (CrosshairGuiContext.ActivateExisting()) return 0;
                    MessageBox.Show("已有旧版十字光标运行。请先关闭旧版程序，再打开图形版。", "Excel 十字光标", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return 1;
                }
                try
                {
                    Application.EnableVisualStyles();
                    Application.SetCompatibleTextRenderingDefault(false);
                    using (CrosshairGuiContext context = new CrosshairGuiContext()) Application.Run(context);
                }
                catch (Exception error)
                {
                    Log.Record("[Startup] " + error);
                    MessageBox.Show("启动失败：" + error.Message + "\n运行日志：" + Log.FilePath,
                        "Excel 十字光标", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return 1;
                }
                finally { mutex.ReleaseMutex(); }
            }
            return 0;
        }
    }
}
