using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal struct AxisCell
    {
        public int Index, Start, End;
        public AxisCell(int index, int start, int end) { Index = index; Start = start; End = end; }
    }

    internal sealed class PaneLayout
    {
        public Rectangle Clip;
        public AxisCell[] Rows, Columns;
    }

    internal sealed class DragLayout
    {
        public Rectangle Bounds;
        public int Dpi;
        internal Point NativeFirst;
        internal int Zoom;
        public bool SupportsPreview = true;
        public readonly List<PaneLayout> Panes = new List<PaneLayout>();
        internal DragLayout CopyAt(Rectangle bounds)
        {
            DragLayout copy = new DragLayout { Bounds = bounds, Dpi = Dpi, SupportsPreview = SupportsPreview,
                NativeFirst = NativeFirst, Zoom = Zoom };
            foreach (PaneLayout pane in Panes)
                copy.Panes.Add(new PaneLayout { Clip = pane.Clip, Rows = (AxisCell[])pane.Rows.Clone(), Columns = (AxisCell[])pane.Columns.Clone() });
            return copy;
        }
        internal bool MatchesCaret(Rectangle caret)
        {
            if (caret.IsEmpty) return true;
            Point center = new Point(caret.Left + caret.Width / 2, caret.Top + caret.Height / 2);
            foreach (PaneLayout pane in Panes)
                foreach (AxisCell row in pane.Rows)
                    if (row.Start <= center.Y && row.End > center.Y)
                        foreach (AxisCell column in pane.Columns)
                            if (column.Start <= center.X && column.End > center.X)
                                return Math.Abs(caret.Left - column.Start) <= 2 && Math.Abs(caret.Top - row.Start) <= 2
                                    && Math.Abs(caret.Right - (column.End + 1)) <= 2 && Math.Abs(caret.Bottom - (row.End + 1)) <= 2;
            return false;
        }

        public bool TryCell(Point screen, out int row, out int column)
        {
            Point point = new Point(screen.X - Bounds.X, screen.Y - Bounds.Y);
            foreach (PaneLayout pane in Panes)
            {
                if (!pane.Clip.Contains(point)) continue;
                row = Find(pane.Rows, point.Y);
                column = Find(pane.Columns, point.X);
                if (row >= 0 && column >= 0) return true;
            }
            row = column = -1;
            return false;
        }

        private static int Find(AxisCell[] cells, int coordinate)
        {
            foreach (AxisCell cell in cells)
                if (cell.Start <= coordinate && coordinate < cell.End) return cell.Index;
            return -1;
        }

        private static bool Span(AxisCell[] cells, int first, int last, out int start, out int end)
        {
            start = Int32.MaxValue; end = Int32.MinValue;
            foreach (AxisCell cell in cells)
            {
                if (cell.Index < first || cell.Index > last || cell.End <= cell.Start) continue;
                start = Math.Min(start, cell.Start); end = Math.Max(end, cell.End);
            }
            return start < end;
        }

        public Frame Selection(int firstRow, int firstColumn, int lastRow, int lastColumn)
        {
            Frame frame = new Frame { Bounds = Bounds, Dpi = Dpi };
            int minRow = Math.Min(firstRow, lastRow), maxRow = Math.Max(firstRow, lastRow);
            int minColumn = Math.Min(firstColumn, lastColumn), maxColumn = Math.Max(firstColumn, lastColumn);
            foreach (PaneLayout pane in Panes)
            {
                int left, right, top, bottom;
                bool rows = Span(pane.Rows, minRow, maxRow, out top, out bottom);
                bool columns = Span(pane.Columns, minColumn, maxColumn, out left, out right);
                if (!rows && !columns) continue;
                if (!rows) { top = pane.Clip.Bottom + 1; bottom = top + 1; }
                if (!columns) { left = pane.Clip.Right + 1; right = left + 1; }
                frame.Bands.Add(new Band(pane.Clip, Rectangle.FromLTRB(left, top, right, bottom), minColumn, maxColumn, minRow, maxRow));
            }
            return frame;
        }
    }

    internal struct MouseState
    {
        public int Sequence, Revision;
        public bool Down, GridHit, Modified;
        public Point Start, Current;
        public IntPtr Root;
        public long Started;
    }

    internal sealed class DragPreview
    {
        private int _sequence = -1, _anchorRow, _anchorColumn;
        private DragLayout _layout;
        private bool _started;
        public bool Cancelled { get; private set; }
        public bool HasAnchor { get; private set; }
        public string Reason { get; private set; }

        public void Cancel(string reason = "cancelled") { Cancelled = true; Reason = reason; }
        public void Reset() { _sequence = -1; _layout = null; _started = false; HasAnchor = false; Cancelled = false; Reason = null; }

        public bool TryFrame(MouseState mouse, DragLayout layout, Frame committed, out Frame frame)
        {
            frame = null;
            if (!mouse.Down) { Reset(); return false; }
            if (mouse.Sequence != _sequence)
            {
                Reset();
                _sequence = mouse.Sequence; _layout = layout;
                if (!mouse.GridHit) { Cancel("not-grid"); return false; }
                if (mouse.Modified) { Cancel("modifier-key"); return false; }
                if (layout == null) { Cancel("layout-not-ready"); return false; }
                if (!layout.SupportsPreview) { Cancel("merged-viewport"); return false; }
                if (!layout.TryCell(mouse.Start, out _anchorRow, out _anchorColumn)) { Cancel("outside-cells"); return false; }
                Point local = new Point(mouse.Start.X - layout.Bounds.X, mouse.Start.Y - layout.Bounds.Y);
                if (committed != null)
                {
                    foreach (Band band in committed.Bands)
                    {
                        Rectangle cell = band.Cell;
                        Rectangle border = cell; border.Inflate(3, 3);
                        Rectangle interior = cell; interior.Inflate(-3, -3);
                        if (border.Contains(local) && !interior.Contains(local)) { Cancel("selection-border"); return false; }
                    }
                }
                HasAnchor = true;
            }
            if (Cancelled) return false;
            if (!Object.ReferenceEquals(_layout, layout)) { Cancel("layout-changed"); return false; }
            int row, column;
            if (!layout.TryCell(mouse.Current, out row, out column)) { Cancel("outside-viewport"); return false; }
            if (!_started && row == _anchorRow && column == _anchorColumn) return false;
            _started = true;
            frame = layout.Selection(_anchorRow, _anchorColumn, row, column);
            return frame.Bands.Count > 0;
        }
    }

    internal static class WheelInput
    {
        internal static bool IsZoomModifiers(bool control, bool shift) { return control && !shift; }
        internal static bool IsZoomWheel(int message, bool control, bool shift)
        { return message == 0x020A && IsZoomModifiers(control, shift); }
        internal static bool ZoomModifiersDown
        { get { return IsZoomModifiers(MouseNative.GetAsyncKeyState(0x11) < 0, MouseNative.GetAsyncKeyState(0x10) < 0); } }
    }

    internal static class MouseNative
    {
        public delegate IntPtr HookProc(int code, IntPtr message, IntPtr data);
        [StructLayout(LayoutKind.Sequential)]
        public struct MouseInfo { public Native.Point Position; public uint Data, Flags, Time; public UIntPtr Extra; }
        [StructLayout(LayoutKind.Sequential)]
        public struct GuiInfo
        {
            public uint Size, Flags;
            public IntPtr Active, Focus, Capture, Menu, MoveSize, Caret;
            public Native.Rect CaretBounds;
        }
        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetWindowsHookEx(int kind, HookProc callback, IntPtr module, uint thread);
        [DllImport("user32.dll")]
        public static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")]
        public static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr message, IntPtr data);
        [DllImport("user32.dll")]
        public static extern IntPtr WindowFromPoint(Native.Point point);
        [DllImport("user32.dll")]
        public static extern short GetAsyncKeyState(int key);
        [DllImport("user32.dll")]
        public static extern bool GetGUIThreadInfo(uint thread, ref GuiInfo info);
        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool PostThreadMessage(uint thread, uint message, IntPtr wparam, IntPtr lparam);
        [DllImport("kernel32.dll")]
        public static extern uint GetCurrentThreadId();
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        public static extern IntPtr GetModuleHandle(string name);
        internal static bool AllowsPreview(IntPtr root, IntPtr grid)
        {
            if (Native.GetAncestor(Native.GetForegroundWindow(), 2) != root) return false;
            uint process;
            uint thread = Native.GetWindowThreadProcessId(grid, out process);
            GuiInfo info = new GuiInfo { Size = (uint)Marshal.SizeOf(typeof(GuiInfo)) };
            return GetGUIThreadInfo(thread, ref info) && (info.Flags & 0x1E) == 0
                && (info.Capture == IntPtr.Zero || info.Capture == grid || info.Capture == root
                    || (Native.ClassName(info.Capture) == "EXCEL7" && Native.GetAncestor(info.Capture, 2) == root))
                && (info.Focus == IntPtr.Zero || Native.ClassName(info.Focus) != "EXCEL6");
        }
    }

    internal sealed class MouseMonitor : IDisposable
    {
        internal static bool IsWorksheetSelectionHit(IntPtr grid, IntPtr overlay, IntPtr hit, Point point)
        {
            if (grid == IntPtr.Zero || hit == IntPtr.Zero || !Native.WorksheetBounds(grid).Contains(point)) return false;
            return hit == grid || (overlay != IntPtr.Zero && (hit == overlay || Native.GetWindow(hit, 4) == overlay))
                || Native.ClassName(hit) == "EXCEL7";
        }
        private sealed class Target { public IntPtr Root, Grid, Overlay; public Rectangle Bounds; }
        private volatile Target _target;
        private volatile bool _tracking;
        private readonly object _gate = new object();
        private MouseState _state;
        private readonly Action _changed;
        private readonly Action _viewportChanged;
        private readonly Action _zoomChanged;
        private readonly Thread _thread;
        private readonly Thread _observer;
        private readonly AutoResetEvent _inputReady = new AutoResetEvent(false);
        private readonly object _inputGate = new object();
        private readonly List<InputPacket> _inputs = new List<InputPacket>();
        private readonly Func<Native.Point, IntPtr> _hitTest;
        private volatile bool _stopping;
        private volatile bool _capturing;
        private int _disposed;
        private DateTime _nextObservationLog;
        private struct InputPacket
        {
            internal int Kind;
            internal Native.Point Position;
            internal bool Control, Shift, Alt;
            internal IntPtr Root, Grid;
            internal long Started;
        }
        private readonly ManualResetEvent _ready = new ManualResetEvent(false);
        private readonly MouseNative.HookProc _callback;
        private IntPtr _hook;
        private uint _threadId;
        public bool Available { get { return _hook != IntPtr.Zero; } }
        public MouseState Snapshot { get { lock (_gate) return _state; } }

        public MouseMonitor(Action changed, Action viewportChanged = null, Action zoomChanged = null,
            Func<Native.Point, IntPtr> hitTest = null)
        {
            _changed = changed; _viewportChanged = viewportChanged; _zoomChanged = zoomChanged; _callback = OnMouse;
            _hitTest = hitTest ?? delegate(Native.Point point) { return MouseNative.WindowFromPoint(point); };
            _observer = new Thread(ObserveInputs) { IsBackground = true, Name = "Excel input observation" };
            _observer.Start();
            _thread = new Thread(Run) { IsBackground = true, Name = "Excel drag input" };
            _thread.SetApartmentState(ApartmentState.STA);
            _thread.Start();
            _ready.WaitOne(1500);
        }

        public void SetTarget(IntPtr root, IntPtr grid, Rectangle bounds, IntPtr overlay)
        {
            Target current = _target;
            if (current != null && current.Root == root && current.Grid == grid && current.Bounds == bounds && current.Overlay == overlay) return;
            lock (_gate)
            {
                if (current == null || current.Root != root || current.Grid != grid)
                {
                    if (_state.Down) _state.Revision++;
                    _state.Down = false; _tracking = false; _capturing = false;
                }
                _target = new Target { Root = root, Grid = grid, Bounds = bounds, Overlay = overlay };
            }
        }

        public void Release()
        {
            lock (_gate) { if (_state.Down) _state.Revision++; _state.Down = false; }
            _tracking = false;
            _capturing = false;
        }

        private void Run()
        {
            try
            {
                using (HotkeyWindow queue = new HotkeyWindow(delegate { }))
                {
                    _threadId = MouseNative.GetCurrentThreadId();
                    _hook = MouseNative.SetWindowsHookEx(14, _callback, MouseNative.GetModuleHandle(null), 0);
                    _ready.Set();
                    if (_hook != IntPtr.Zero) Application.Run();
                }
            }
            catch (Exception error) { Log.Write("[Crosshair] 拖选输入监听不可用：" + error.Message); }
            finally
            {
                if (_hook != IntPtr.Zero) { MouseNative.UnhookWindowsHookEx(_hook); _hook = IntPtr.Zero; }
                _ready.Set();
            }
        }

        internal void ObserveWheel(int message, bool control, bool shift)
        {
            if (WheelInput.IsZoomWheel(message, control, shift) && _zoomChanged != null) _zoomChanged();
            else if (_viewportChanged != null) _viewportChanged();
        }
        private IntPtr OnMouse(int code, IntPtr message, IntPtr data)
        {
            try
            {
                int kind = message.ToInt32();
                if (code >= 0 && (kind == 0x020A || kind == 0x020E || kind == 0x0201
                    || ((_capturing || _tracking) && kind == 0x0200) || kind == 0x0202 || kind == 0x0204))
                {
                    MouseNative.MouseInfo info = (MouseNative.MouseInfo)Marshal.PtrToStructure(data, typeof(MouseNative.MouseInfo));
                    bool modifiers = kind == 0x0201 || kind == 0x020A || kind == 0x020E;
                    QueueInput(kind, info.Position, modifiers && MouseNative.GetAsyncKeyState(0x11) < 0,
                        modifiers && MouseNative.GetAsyncKeyState(0x10) < 0, modifiers && MouseNative.GetAsyncKeyState(0x12) < 0);
                }
            }
            catch { }
            return MouseNative.CallNextHookEx(_hook, code, message, data);
        }
        internal void QueueInput(int kind, Native.Point position, bool control = false, bool shift = false, bool alt = false)
        {
            Target target = _target;
            if (_stopping || target == null) return;
            if (kind == 0x0201)
            {
                if (!target.Bounds.Contains(position.X, position.Y)) return;
                _capturing = true;
            }
            else if (kind == 0x0200 && !_capturing && !_tracking) return;
            else if ((kind == 0x020A || kind == 0x020E) && !target.Bounds.Contains(position.X, position.Y)) return;
            InputPacket packet = new InputPacket { Kind = kind, Position = position, Control = control, Shift = shift, Alt = alt,
                Root = target.Root, Grid = target.Grid, Started = Stopwatch.GetTimestamp() };
            lock (_inputGate)
            {
                if (_stopping) return;
                int last = _inputs.Count - 1;
                // Keep button edges ordered, but never replay a backlog of old
                // mouse positions or equivalent wheel notifications.
                if (last >= 0 && (kind == 0x0200 || kind == 0x020A || kind == 0x020E)
                    && _inputs[last].Kind == kind && _inputs[last].Control == control
                    && _inputs[last].Shift == shift && _inputs[last].Alt == alt)
                    _inputs[last] = packet;
                else
                {
                    if (_inputs.Count >= 64) _inputs.RemoveAt(0);
                    _inputs.Add(packet);
                }
                _inputReady.Set();
                if (kind == 0x0202 || kind == 0x0204) _capturing = false;
            }
        }
        private void ObserveInputs()
        {
            while (!_stopping)
            {
                _inputReady.WaitOne();
                while (!_stopping)
                {
                    InputPacket packet;
                    lock (_inputGate)
                    {
                        if (_inputs.Count == 0) break;
                        packet = _inputs[0]; _inputs.RemoveAt(0);
                    }
                    try { ObserveInput(packet); }
                    catch (Exception error)
                    {
                        Release();
                        if (DateTime.UtcNow >= _nextObservationLog)
                        {
                            _nextObservationLog = DateTime.UtcNow.AddSeconds(5);
                            Log.Record("[Input] Window observation deferred: " + error.Message);
                        }
                    }
                }
            }
        }
        private void ObserveInput(InputPacket packet)
        {
            Target target = _target;
            if (target == null || target.Root != packet.Root || target.Grid != packet.Grid) return;
            int kind = packet.Kind;
            if ((kind == 0x0200 || kind == 0x0202 || kind == 0x0204) && !_tracking) return;
            Native.Point position = packet.Position;
            Point point = new Point(position.X, position.Y);
            if (kind == 0x020A || kind == 0x020E || kind == 0x0201)
            {
                if (!Native.ClientBounds(target.Grid).Contains(point)) return;
                IntPtr hit = _hitTest(position);
                Target current = _target;
                if (_stopping || current == null || current.Root != target.Root || current.Grid != target.Grid) return;
                bool ownWindow = Native.GetAncestor(hit, 2) == target.Root;
                bool ownOverlay = target.Overlay != IntPtr.Zero
                    && (hit == target.Overlay || Native.GetWindow(hit, 4) == target.Overlay);
                if (!ownWindow && !ownOverlay) return;
                if (kind != 0x0201)
                {
                    ObserveWheel(kind, packet.Control, packet.Shift);
                    return;
                }
                if (!IsWorksheetSelectionHit(target.Grid, target.Overlay, hit, point))
                {
                    bool ended = false;
                    lock (_gate)
                    {
                        if (_state.Down) { _state.Down = false; _state.Revision++; ended = true; }
                    }
                    _tracking = false;
                    if (ended) _changed();
                    if (_viewportChanged != null) _viewportChanged();
                    return;
                }
                lock (_gate)
                {
                    current = _target;
                    if (_stopping || current == null || current.Root != target.Root || current.Grid != target.Grid) return;
                    _state = new MouseState { Sequence = _state.Sequence + 1, Revision = _state.Revision + 1, Down = true,
                        Start = point, Current = point, Root = target.Root, Started = packet.Started,
                        GridHit = true, Modified = packet.Control || packet.Shift || packet.Alt };
                    _tracking = true;
                }
                _changed();
                return;
            }
            lock (_gate)
            {
                _state.Current = point;
                if (kind != 0x0200) { _state.Down = false; _state.Revision++; }
            }
            if (kind != 0x0200) _tracking = false;
            _changed();
        }

        public void Dispose()
        {
            if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
            _stopping = true;
            lock (_inputGate) { _inputs.Clear(); _inputReady.Set(); }
            _target = null;
            if (_threadId != 0) MouseNative.PostThreadMessage(_threadId, 0x0012, IntPtr.Zero, IntPtr.Zero);
            if (_thread.Join(1500)) _ready.Dispose();
            if (_observer.Join(1500)) _inputReady.Dispose();
        }
    }
}
