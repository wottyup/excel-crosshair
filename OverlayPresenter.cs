using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal static class WindowEvents
    {
        internal delegate void Callback(IntPtr hook, uint kind, IntPtr window, int objectId, int childId, uint thread, uint time);
        [DllImport("user32.dll", SetLastError = true)]
        internal static extern IntPtr SetWinEventHook(uint first, uint last, IntPtr module, Callback callback, uint process, uint thread, uint flags);
        [DllImport("user32.dll")]
        internal static extern bool UnhookWinEvent(IntPtr hook);
        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr window);

        internal static int Dpi(IntPtr window)
        {
            try { uint dpi = GetDpiForWindow(window); return dpi == 0 ? 96 : (int)dpi; }
            catch (EntryPointNotFoundException) { return 96; }
        }
    }

    // The native overlay and its location observer share this independent message
    // thread. A synchronous Excel COM call on the publishing thread cannot stop it.
    internal sealed class OverlayPresenter : IDisposable
    {
        private sealed class Work
        {
            internal Action Action;
            internal volatile bool Cancelled;
            internal readonly TaskCompletionSource<Exception> Completion = new TaskCompletionSource<Exception>();
        }
        private sealed class State
        {
            internal IntPtr Handle;
            internal int Paints;
            internal int Hides;
            internal long Follows, Events, DragFrames, NativeFrames, NativeScrollFrames, PreciseScrollFrames, NestedEvents;
            internal bool Visible, Moving, Hooks, Previewing, AwaitingCommit, NativeReady, ProjectionNeeded, LayoutReady, LayoutAccepted, Editing;
            internal string DragReason, NativeScrollReason;
            internal bool NativeViewportCurrent;
            internal int ConfirmedViewportRevision;
        }

        private readonly object _gate = new object();
        private readonly Queue<Work> _pending = new Queue<Work>();
        private readonly object _eventGate = new object();
        private readonly HashSet<IntPtr> _edgeEvents = new HashSet<IntPtr>();
        private readonly HashSet<IntPtr> _scrollEvents = new HashSet<IntPtr>();
        private bool _caretEvent, _processingEvents;
        private readonly ManualResetEvent _ready = new ManualResetEvent(false);
        private readonly Thread _thread;
        private readonly Action _requestRead;
        private readonly Action _viewportChanged;
        private readonly Action _editingEnded;
        private readonly bool _enableHooks;
        private readonly Func<bool> _readZoomModifiers;
        private readonly WindowEvents.Callback _callback;
        private volatile State _state = new State();
        private HotkeyWindow _dispatcher;
        private OverlayWindow _window;
        private System.Windows.Forms.Timer _timer;
        private Exception _startupError;
        private Frame _frame;
        private Frame _nativeScrollBasis;
        private Frame _nativePixelFrame;
        private Point _nativePixelFirst;
        private IntPtr _owner, _grid, _locationHook, _moveHook, _valueHook, _visibilityHook;
        private int _dpi, _disposed;
        private bool _shown, _following, _moving, _eventMoving, _needsFrame, _presenting, _followPending;
        private Rectangle _lastBounds;
        private long _follows, _events, _nestedEvents;
        private readonly DragPreview _drag = new DragPreview();
        private Func<MouseState> _readMouse;
        private Func<bool> _permitPreview;
        private DragLayout _layout, _layoutSource, _gestureLayout;
        private Frame _displayedFrame, _gestureBase;
        private bool _inputDown, _previewing, _awaitingCommit, _trustedSelection = true;
        private int _inputRevision, _inputSequence, _loggedPreview;
        private string _previewKey;
        private long _lastPreviewTick, _dragFrames, _gestureFrameStart;
        private int _viewportRevision, _viewportSignal;
        private bool _scrolling, _nativeUnavailable;
        private long _nativeFrames;
        private DateTime _nativeActiveUntil;
        private Rectangle _observedCaret;
        private bool _projectionWaiting;
        private DateTime _projectionDeadline;
        private Func<Rectangle> _readCaret;
        private Func<long> _readSelectionVersion;
        private volatile bool _nativeViewportDisabled;
        private long _nativeScrollFrames;
        private long _preciseScrollFrames, _scrollActivityUntil;
        private bool _nativeViewportCurrent;
        private int _confirmedViewportRevision;
        private string _nativeScrollReason;
        private HighlightAppearance _appearance = HighlightAppearance.Default;
        private bool _editing;
        private Func<Rectangle?> _editingSource;
        private string _lastRejection;
        private DateTime _nextRejectionLog;

        internal IntPtr Handle { get { return _state.Handle; } }
        internal bool Visible { get { return _state.Visible; } }
        internal bool Moving { get { return _state.Moving; } }
        internal int PaintCount { get { return _state.Paints; } }
        internal int HideCount { get { return _state.Hides; } }
        internal bool ScrollProjectionNeeded { get { return _state.ProjectionNeeded; } }
        internal long FollowCount { get { return _state.Follows; } }
        internal long EventCount { get { return _state.Events; } }
        internal long NestedEventCount { get { return _state.NestedEvents; } }
        internal bool HooksAvailable { get { return _state.Hooks; } }
        internal long DragFrameCount { get { return _state.DragFrames; } }
        internal bool Previewing { get { return _state.Previewing; } }
        internal bool DragLayoutReady { get { return _state.LayoutReady; } }
        internal bool DragLayoutAccepted { get { return _state.LayoutAccepted; } }
        internal bool AwaitingCommit { get { return _state.AwaitingCommit; } }
        internal string DragReason { get { return _state.DragReason; } }
        internal bool Alive { get { return _thread.IsAlive; } }
        internal bool NativeReady { get { return _state.NativeReady; } }
        internal long NativeFrameCount { get { return _state.NativeFrames; } }
        internal long NativeScrollFrameCount { get { return _state.NativeScrollFrames; } }
        internal long PreciseScrollFrameCount { get { return _state.PreciseScrollFrames; } }
        internal string NativeScrollReason { get { return _state.NativeScrollReason; } }
        internal bool Editing { get { return _state.Editing; } }
        internal bool NativeViewportCurrent
        {
            get
            {
                State state = _state;
                return !_nativeViewportDisabled && state.NativeViewportCurrent
                    && state.ConfirmedViewportRevision == ViewportRevision;
            }
        }
        internal int ViewportRevision { get { return Interlocked.CompareExchange(ref _viewportRevision, 0, 0); } }

        private bool ZoomModifiersDown { get { return _readZoomModifiers != null ? _readZoomModifiers() : WheelInput.ZoomModifiersDown; } }
        internal OverlayPresenter(Action requestRead = null, bool enableHooks = true, Action viewportChanged = null, Action editingEnded = null, Func<bool> readZoomModifiers = null)
        {
            _requestRead = requestRead; _viewportChanged = viewportChanged; _editingEnded = editingEnded; _enableHooks = enableHooks; _callback = OnWindowEvent;
            _readZoomModifiers = readZoomModifiers;
            _thread = new Thread(Run) { IsBackground = true, Name = "Excel highlight and window tracking" };
            _thread.SetApartmentState(ApartmentState.STA);
            _thread.Start();
            if (!_ready.WaitOne(3000)) throw new TimeoutException("高亮窗口线程启动超时。");
            if (_startupError != null) throw new InvalidOperationException("高亮窗口线程启动失败。", _startupError);
        }

        private void Invoke(Action action)
        {
            if (Thread.CurrentThread == _thread) { action(); return; }
            Work work = new Work { Action = action };
            lock (_gate)
            {
                if (_disposed != 0 || !_thread.IsAlive) throw new ObjectDisposedException("OverlayPresenter");
                _pending.Enqueue(work);
            }
            _dispatcher.RequestRefresh();
            if (!work.Completion.Task.Wait(2500))
            {
                work.Cancelled = true;
                throw new TimeoutException("高亮窗口暂未响应。");
            }
            Exception error = work.Completion.Task.Result;
            if (error != null) throw error;
        }
        private void Drain()
        {
            while (true)
            {
                Work work;
                lock (_gate) { if (_pending.Count == 0) return; work = _pending.Dequeue(); }
                Exception error = null;
                try { if (!work.Cancelled) work.Action(); }
                catch (Exception failure) { error = failure; }
                finally { PublishState(); work.Completion.TrySetResult(error); }
            }
        }
        private void Run()
        {
            try
            {
                using (_window = new OverlayWindow())
                using (_dispatcher = new HotkeyWindow(delegate { }, delegate { Drain(); ProcessWindowEventsSafely(); ProcessInputSafely(); FollowSafely(); }))
                using (_timer = new System.Windows.Forms.Timer { Interval = 100 })
                {
                    _timer.Tick += delegate { ProcessWindowEventsSafely(); ProcessInputSafely(); FollowSafely(); };
                    _timer.Start(); _ready.Set();
                    Application.Run();
                    _timer.Stop();
                    ClearHooks();
                }
            }
            catch (Exception error)
            {
                _startupError = error;
                Log.Record("[WindowFollow] Thread failed: " + error);
            }
            finally
            {
                ClearHooks();
                _state = new State();
                lock (_gate)
                {
                    while (_pending.Count != 0) _pending.Dequeue().Completion.TrySetResult(new ObjectDisposedException("OverlayPresenter"));
                }
                _ready.Set();
            }
        }

        internal bool Render(Frame frame, IntPtr owner, IntPtr grid = default(IntPtr))
        {
            Frame copy = frame.CopyAt(frame.Bounds);
            bool accepted = false;
            Invoke(delegate
            {
                _presenting = true;
                try
                {
                ProcessInputSafely();
                if (_readSelectionVersion != null && copy.SelectionRevision != _readSelectionVersion()) { RejectFrame("selection-before"); return; }
                if (_readMouse != null)
                {
                    MouseState input = _readMouse();
                    if ((input.Down && input.Root == owner) || copy.InputRevision != input.Revision) { RejectFrame("input-before"); return; }
                }
                IntPtr targetGrid = grid == IntPtr.Zero ? owner : grid;
                if (copy.ViewportRevision != ViewportRevision && (_owner != owner || _grid != targetGrid)) return;
                if (_owner != owner || _grid != targetGrid)
                {
                    ClearHooks(); _owner = owner; _grid = targetGrid; _moving = _eventMoving = false;
                    _layout = _layoutSource = _gestureLayout = null;
                    _drag.Reset(); _inputDown = _previewing = _awaitingCommit = false; _previewKey = null;
                    _scrolling = _nativeUnavailable = _editing = false; _observedCaret = Rectangle.Empty;
                    _projectionWaiting = false;
                    _nativeScrollBasis = null; _nativePixelFrame = null;
                    InstallHooks();
                }
                Rectangle bounds = Native.ClientBounds(_grid);
                int dpi = WindowEvents.Dpi(_grid);
                Rectangle caret = ReadCaret();
                if (!copy.ViewportProjection && !copy.Caret.IsEmpty && copy.Caret != caret) { RejectFrame("caret-changed"); RequestRead(); return; }
                if (copy.ViewportProjection && NativeSelection.MatchesCalibration(copy, caret)) copy.Caret = caret;
                // A late read must not pull the overlay back to an old screen position,
                // or present old-sized pixels after a resize/DPI transition.
                if (bounds.Size != copy.Bounds.Size || (copy.Dpi != 0 && copy.Dpi != dpi))
                {
                    _needsFrame = true; _shown = false; _window.Hide("frame-size-or-dpi"); RequestRead(); return;
                }
                if (!TryAdoptCurrentViewport(copy, owner, targetGrid)) { RejectFrame("viewport-unconfirmed"); return; }
                if (_readSelectionVersion != null && copy.SelectionRevision != _readSelectionVersion()) { RejectFrame("selection-after"); return; }
                if (_readMouse != null)
                {
                    MouseState input = _readMouse();
                    if ((input.Down && input.Root == owner) || copy.InputRevision != input.Revision) { RejectFrame("input-after"); return; }
                }
                _frame = copy; _dpi = dpi; _lastBounds = bounds; _nativePixelFrame = null;
                if (copy.NativeViewport != null) _nativeScrollBasis = copy.CopyAt(bounds);
                else if (_nativeScrollBasis != null && (_nativeScrollBasis.InputRevision != copy.InputRevision
                    || _nativeScrollBasis.SelectionRevision != copy.SelectionRevision || _nativeScrollBasis.Zoom != copy.Zoom
                    || _nativeScrollBasis.Dpi != copy.Dpi || _nativeScrollBasis.Bounds.Size != bounds.Size)) _nativeScrollBasis = null;
                _nativeViewportDisabled = false;
                _needsFrame = false; _shown = true;
                _scrolling = _nativeUnavailable = false; _observedCaret = caret;
                _projectionWaiting = false;
                Interlocked.Exchange(ref _viewportSignal, 0);
                _awaitingCommit = _previewing = false; _trustedSelection = true;
                _displayedFrame = copy.CopyAt(bounds);
                _window.Render(_displayedFrame, _owner);
                accepted = true;
                Follow();
                }
                finally { _presenting = false; QueuePendingFollow(); }
            });
            if (accepted) frame.ViewportRevision = copy.ViewportRevision;
            return accepted;
        }
        private void RejectFrame(string reason)
        {
            if (_lastRejection == reason && DateTime.UtcNow < _nextRejectionLog) return;
            _lastRejection = reason; _nextRejectionLog = DateTime.UtcNow.AddSeconds(1);
            Log.Record("[FrameRejected] hwnd=" + _owner + "; reason=" + reason + "; viewport=" + ViewportRevision);
        }
        private bool TryAdoptCurrentViewport(Frame frame, IntPtr owner, IntPtr grid, bool verifyNative = false)
        {
            if (!verifyNative && frame.ViewportRevision == ViewportRevision) return true;
            NativeViewportSample sample = frame.NativeSample;
            NativeViewportGeometry geometry = frame.NativeViewport;
            if (_owner != owner || _grid != grid || _frame == null || sample == null || geometry == null
                || frame.PaneClips.Count != 1 || frame.Zoom != _frame.Zoom || frame.Dpi != _dpi
                || _nativeViewportDisabled || ZoomModifiersDown
                || sample.First != geometry.First || !sample.Describes(frame)) return false;
            for (int attempt = 0; attempt < 2; attempt++)
            {
                int revision = ViewportRevision;
                Rectangle caret = ReadCaret(); Point first, verified;
                if (!geometry.Bars.TryRead(out first) || !sample.Matches(first, caret)
                    || ReadCaret() != caret || !geometry.Bars.TryRead(out verified) || verified != first) return false;
                if (revision != ViewportRevision) continue;
                // Only notification metadata became old. The post-read native
                // sample still describes the actual scroll position and caret.
                frame.ViewportRevision = revision;
                return true;
            }
            return false;
        }
        internal void AttachInput(Func<MouseState> source, Func<bool> permitPreview = null)
        {
            Invoke(delegate { _readMouse = source; _permitPreview = permitPreview; _drag.Reset(); _inputDown = false; });
        }
        internal void NotifyInput() { if (_disposed == 0) _dispatcher.RequestRefresh(); }
        internal void NotifyViewportChanged()
        {
            Interlocked.Increment(ref _viewportRevision);
            Interlocked.Exchange(ref _viewportSignal, 1);
            Interlocked.Exchange(ref _scrollActivityUntil, DateTime.UtcNow.AddMilliseconds(300).Ticks);
            if (_disposed == 0) _dispatcher.RequestRefresh();
        }
        internal void AttachCaret(Func<Rectangle> source) { Invoke(delegate { _readCaret = source; }); }
        internal void AttachEditingRegion(Func<Rectangle?> source) { Invoke(delegate { _editingSource = source; }); }
        internal void AttachSelectionVersion(Func<long> source) { Invoke(delegate { _readSelectionVersion = source; }); }
        internal void InvalidateNativeViewport() { _nativeViewportDisabled = true; }
        internal void UpdateNativeViewport(Frame basis)
        {
            NativeViewportGeometry geometry = basis.NativeViewport;
            Invoke(delegate
            {
                if (_frame == null || geometry == null || _frame.NativeViewport == null
                    || _frame.InputRevision != basis.InputRevision || _frame.SelectionRevision != basis.SelectionRevision
                    || _frame.ViewportRevision != basis.ViewportRevision || _frame.NativeViewport.First != geometry.First) return;
                _frame.NativeViewport = geometry;
                if (_nativeScrollBasis != null && _nativeScrollBasis.NativeViewport != null
                    && _nativeScrollBasis.InputRevision == _frame.InputRevision
                    && _nativeScrollBasis.SelectionRevision == _frame.SelectionRevision
                    && _nativeScrollBasis.Zoom == _frame.Zoom && _nativeScrollBasis.Dpi == _frame.Dpi
                    && _nativeScrollBasis.Bounds.Size == _frame.Bounds.Size)
                    _nativeScrollBasis.NativeViewport = new NativeViewportGeometry(geometry.Bars,
                        _nativeScrollBasis.NativeViewport.First, geometry.ScaleX, geometry.ScaleY, geometry.Columns, geometry.Rows);
                else _nativeScrollBasis = _frame.CopyAt(_frame.Bounds);
            });
        }
        private Rectangle ReadCaret() { return _readCaret != null ? _readCaret() : NativeSelection.Read(_grid); }
        internal bool UpdateDragLayout(DragLayout layout, int inputRevision, int viewportRevision = -1)
        {
            bool accepted = false;
            Invoke(delegate
            {
                if (_readMouse != null)
                {
                    MouseState input = _readMouse();
                    if (input.Down || input.Revision != inputRevision) return;
                }
                if (layout == null) { _layout = _layoutSource = null; return; }
                if (viewportRevision >= 0 && viewportRevision != ViewportRevision)
                {
                    if (_frame == null || layout.NativeFirst.IsEmpty || !LayoutMatchesNativePosition(layout)) return;
                    Frame current = _frame.CopyAt(_frame.Bounds);
                    if (!TryAdoptCurrentViewport(current, _owner, _grid, true)) return;
                    _frame.ViewportRevision = current.ViewportRevision;
                }
                Rectangle bounds = Native.ClientBounds(_grid);
                if (layout.Bounds.Size != bounds.Size || (layout.Dpi != 0 && layout.Dpi != _dpi)) return;
                if (!layout.NativeFirst.IsEmpty && !LayoutMatchesNativePosition(layout)) return;
                if (!Object.ReferenceEquals(layout, _layoutSource) || _layout == null || _layout.Bounds != bounds)
                {
                    _layoutSource = layout; _layout = layout.CopyAt(bounds);
                }
                accepted = _layout.SupportsPreview;
            });
            return accepted;
        }
        private bool LayoutMatchesNativePosition(DragLayout layout)
        {
            if (_frame == null || _frame.NativeViewport == null || layout.Panes.Count != 1
                || layout.NativeFirst.IsEmpty || layout.Zoom != _frame.Zoom || layout.Bounds.Size != Native.ClientBounds(_grid).Size
                || (layout.Dpi != 0 && layout.Dpi != WindowEvents.Dpi(_grid)) || _nativeViewportDisabled
                || ZoomModifiersDown) return false;
            Point first, again;
            return _frame.NativeViewport.Bars.TryRead(out first) && first == layout.NativeFirst
                && layout.MatchesCaret(ReadCaret()) && _frame.NativeViewport.Bars.TryRead(out again) && again == first;
        }
        internal void SetAppearance(HighlightAppearance appearance)
        { Invoke(delegate { _appearance = appearance; _window.SetAppearance(appearance); Follow(); }); }
        internal void SynchronizeZOrder(IntPtr owner)
        {
            Invoke(delegate { if (_owner == owner) Follow(); });
        }
        internal void Hide()
        {
            Invoke(delegate
            {
                bool edited = _editing;
                _shown = _previewing = _projectionWaiting = _editing = false; _drag.Reset(); _window.Hide("paused-or-unavailable");
                if (edited && _editingEnded != null) _editingEnded();
            });
        }
        internal bool ResumeEditing()
        {
            bool resumed = false;
            Invoke(delegate
            {
                if (_frame == null || !Native.IsWindow(_owner) || !Native.IsWindow(_grid)
                    || !Native.IsWindowVisible(_owner) || Native.IsIconic(_owner) || !Native.IsWindowVisible(_grid)) return;
                Rectangle bounds = Native.ClientBounds(_grid);
                if (bounds.Size != _frame.Bounds.Size || WindowEvents.Dpi(_grid) != _dpi) return;
                uint process;
                MouseNative.GuiInfo info = new MouseNative.GuiInfo { Size = (uint)Marshal.SizeOf(typeof(MouseNative.GuiInfo)) };
                MouseNative.GetGUIThreadInfo(Native.GetWindowThreadProcessId(_owner, out process), ref info);
                if (!ReadEditingRegion(info.Focus).HasValue) return;
                _shown = true;
                resumed = FollowEditing(bounds, info.Focus);
            });
            return resumed;
        }

        private void ProcessInputSafely()
        {
            if (_readMouse == null || !_shown || _frame == null || _owner == IntPtr.Zero) return;
            try { ProcessInput(); }
            catch (Exception error)
            {
                _previewing = false; _trustedSelection = false; _window.Hide("drag-error");
                _drag.Cancel("preview-error");
                Log.Record("[Drag] Preview paused: " + error.Message);
            }
            finally { PublishState(); }
        }
        private void ProcessInput()
        {
            MouseState input = _readMouse();
            if (input.Root != _owner) return;
            if (!input.Down)
            {
                if (_inputDown || input.Revision != _inputRevision)
                {
                    _inputDown = _previewing = false;
                    _inputRevision = input.Revision; _inputSequence = input.Sequence;
                    _awaitingCommit = _frame.InputRevision != input.Revision;
                    _drag.Reset(); _gestureLayout = null;
                    Log.Record("[Drag] released; sequence=" + input.Sequence + "; revision=" + input.Revision
                        + "; framesThisGesture=" + (_dragFrames - _gestureFrameStart) + "; totalFrames=" + _dragFrames);
                    RequestRead();
                }
                return;
            }
            bool starting = !_inputDown || input.Sequence != _inputSequence;
            long now = System.Diagnostics.Stopwatch.GetTimestamp();
            if (!starting && (now - _lastPreviewTick) * 1000.0 / System.Diagnostics.Stopwatch.Frequency < 16) return;
            _lastPreviewTick = now;
            if (starting)
            {
                _drag.Reset(); _previewKey = null;
                _inputDown = true; _inputSequence = input.Sequence; _inputRevision = input.Revision;
                _gestureFrameStart = _dragFrames;
                _gestureLayout = _layout; _gestureBase = _displayedFrame ?? _frame;
                if (_gestureLayout != null && !_gestureLayout.NativeFirst.IsEmpty && !LayoutMatchesNativePosition(_gestureLayout))
                {
                    _gestureLayout = null; _drag.Cancel("viewport-changed");
                }
                if (!_trustedSelection) _drag.Cancel("awaiting-final-selection");
            }
            bool allowed = _permitPreview != null ? _permitPreview() : MouseNative.AllowsPreview(_owner, _grid);
            if (!allowed)
            {
                double age = (now - input.Started) * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
                if (age < 150) return; // Excel may still be activating after mouse-down.
                _drag.Cancel("capture-or-focus");
            }
            if (_permitPreview == null && (MouseNative.GetAsyncKeyState(0x10) < 0 || MouseNative.GetAsyncKeyState(0x11) < 0
                || MouseNative.GetAsyncKeyState(0x12) < 0 || MouseNative.GetAsyncKeyState(0x1B) < 0)) _drag.Cancel("modifier-or-escape");
            if (_gestureLayout != null && (_gestureLayout.Bounds != Native.ClientBounds(_grid)
                || (_gestureLayout.Dpi != 0 && _gestureLayout.Dpi != WindowEvents.Dpi(_grid)))) _drag.Cancel("viewport-changed");
            Frame preview = null;
            bool ready = !_drag.Cancelled && _drag.TryFrame(input, _gestureLayout, _gestureBase, out preview);
            if (ready)
            {
                preview.InputRevision = input.Revision;
                string key = preview.Key;
                if (key != _previewKey || !_window.Visible)
                {
                    _window.Render(preview, _owner); _displayedFrame = preview; _previewKey = key;
                    _dragFrames++;
                }
                _previewing = true; _awaitingCommit = true; _trustedSelection = true;
                if (_loggedPreview != input.Sequence)
                {
                    _loggedPreview = input.Sequence;
                    Log.Record("[Drag] independent preview; sequence=" + input.Sequence + "; revision=" + input.Revision
                        + "; buttonHeld=" + input.Down + "; selection=" + preview.Bands[0].Cell);
                }
            }
            else if (_drag.Cancelled)
            {
                _previewing = false; _awaitingCommit = true; _trustedSelection = false;
                _window.Hide("drag-cancelled:" + _drag.Reason); // Never leave a known wrong cross inside Excel's new selection.
            }
        }

        private void InstallHooks()
        {
            if (!_enableHooks) return;
            uint process;
            Native.GetWindowThreadProcessId(_owner, out process);
            if (process == 0) return;
            _locationHook = WindowEvents.SetWinEventHook(0x800B, 0x800B, IntPtr.Zero, _callback, process, 0, 0);
            _moveHook = WindowEvents.SetWinEventHook(0x000A, 0x000B, IntPtr.Zero, _callback, process, 0, 0);
            _valueHook = WindowEvents.SetWinEventHook(0x800E, 0x800E, IntPtr.Zero, _callback, process, 0, 0);
            _visibilityHook = WindowEvents.SetWinEventHook(0x8000, 0x8003, IntPtr.Zero, _callback, process, 0, 0);
            Log.Record("[WindowFollow] Native tracking; locationHook=" + (_locationHook != IntPtr.Zero)
                + "; moveHook=" + (_moveHook != IntPtr.Zero) + "; nativeTimerMs=16; idleTimerMs=100; hwnd=" + _owner);
        }
        private void ClearHooks()
        {
            if (_locationHook != IntPtr.Zero) { WindowEvents.UnhookWinEvent(_locationHook); _locationHook = IntPtr.Zero; }
            if (_moveHook != IntPtr.Zero) { WindowEvents.UnhookWinEvent(_moveHook); _moveHook = IntPtr.Zero; }
            if (_valueHook != IntPtr.Zero) { WindowEvents.UnhookWinEvent(_valueHook); _valueHook = IntPtr.Zero; }
            if (_visibilityHook != IntPtr.Zero) { WindowEvents.UnhookWinEvent(_visibilityHook); _visibilityHook = IntPtr.Zero; }
        }
        private void OnWindowEvent(IntPtr hook, uint kind, IntPtr window, int objectId, int childId, uint thread, uint time)
        {
            // A WinEvent can arrive while Excel is destroying its grid, or
            // reenter a native query. Never query windows or let an exception
            // escape this unmanaged callback. Coalesce work on our dispatcher.
            try
            {
                if (_disposed != 0 || _owner == IntPtr.Zero || _dispatcher == null) return;
                bool relevant = false;
                lock (_eventGate)
                {
                    if (kind == 0x800E)
                    {
                        if (_scrollEvents.Count < 32) _scrollEvents.Add(window);
                        relevant = true;
                    }
                    else if (window == _owner || window == _grid)
                    {
                        if (window == _grid && objectId == -8
                            && (kind == 0x800B || (kind >= 0x8000 && kind <= 0x8003)))
                            _caretEvent = true;
                        else
                        {
                            if (kind == 0x800B && (objectId != 0 || childId != 0)) return;
                            _events++;
                            if (kind == 0x000A) _eventMoving = true;
                            if (kind == 0x000B) _eventMoving = false;
                        }
                        relevant = true;
                    }
                    else if (objectId == 0 && childId == 0
                        && (kind == 0x800B || kind == 0x8002 || kind == 0x8003))
                    {
                        if (_edgeEvents.Count < 32) _edgeEvents.Add(window);
                        relevant = true;
                    }
                    if (relevant && (_following || _presenting)) { _followPending = true; _nestedEvents++; }
                }
                if (relevant) _dispatcher.RequestRefresh();
            }
            catch { } // Exceptions cannot cross the WinEvent native boundary.
        }
        private void ProcessWindowEventsSafely()
        {
            if (_processingEvents || _following || _presenting) return;
            _processingEvents = true;
            try
            {
                IntPtr[] edges, scrolls;
                bool caret;
                lock (_eventGate)
                {
                    if (_edgeEvents.Count == 0 && _scrollEvents.Count == 0 && !_caretEvent) return;
                    edges = new IntPtr[_edgeEvents.Count]; _edgeEvents.CopyTo(edges); _edgeEvents.Clear();
                    scrolls = new IntPtr[_scrollEvents.Count]; _scrollEvents.CopyTo(scrolls); _scrollEvents.Clear();
                    caret = _caretEvent || scrolls.Length == 32; _caretEvent = false;
                }
                if (_frame == null || _owner == IntPtr.Zero || !Native.IsWindow(_grid)) return;
                foreach (IntPtr window in scrolls)
                    if (Native.GetAncestor(window, 2) == _owner && IsScrollHost(window)) { caret = true; break; }
                if (caret)
                {
                    _nativeActiveUntil = DateTime.UtcNow.AddMilliseconds(200);
                    if (_viewportChanged != null) _viewportChanged();
                }
                if (_needsFrame) return;
                bool checkEdges = edges.Length == 32; // Overflow still receives one complete edge check.
                foreach (IntPtr window in edges)
                {
                    if (Native.GetAncestor(window, 2) != _owner) continue;
                    string name = Native.ClassName(window);
                    if (name == "NUIScrollbar" || name == "XLCTL") { checkEdges = true; break; }
                }
                if (!checkEdges) return;
                Rectangle bounds = Native.ClientBounds(_grid), worksheet = Native.WorksheetBounds(_grid);
                worksheet.Offset(-bounds.X, -bounds.Y);
                int right = 0, bottom = 0;
                foreach (Rectangle clip in _frame.PaneClips)
                { right = Math.Max(right, clip.Right); bottom = Math.Max(bottom, clip.Bottom); }
                if (right == worksheet.Right && bottom == worksheet.Bottom) return;
                _needsFrame = true; _window.Hide("worksheet-edges");
                if (_editingEnded != null) _editingEnded(); else RequestRead();
            }
            catch (Exception error)
            {
                _needsFrame = true;
                _window.Hide("window-event-recovery");
                Log.Record("[WindowFollow] Window changed during notification; waiting for a fresh frame: " + error.Message);
                RequestRead();
            }
            finally { _processingEvents = false; }
        }
        private bool IsScrollHost(IntPtr window)
        {
            string name = Native.ClassName(window);
            if (name.IndexOf("scroll", StringComparison.OrdinalIgnoreCase) >= 0) return true;
            if (name != "NetUIHWND") return false;
            Native.Rect host, grid;
            if (!Native.GetWindowRect(window, out host) || !Native.GetWindowRect(_grid, out grid)) return false;
            // Modern Excel hosts both scrollbar values in the narrow NetUI strip
            // next to EXCEL7. Exclude Ribbon and other NetUI value notifications.
            return (Math.Abs(host.Top - grid.Bottom) <= 3 && host.Left < grid.Right && host.Right > grid.Left)
                || (Math.Abs(host.Left - grid.Right) <= 3 && host.Top < grid.Bottom && host.Bottom > grid.Top);
        }
        private void RecheckSelection()
        {
            if (!_presenting && !_following) { FollowSafely(); return; }
            // WinEvent callbacks can reenter a native query/paint. This only
            // requires another native sample; invalidating the geometry here
            // would latch tracking off until a COM frame happens to succeed.
            _followPending = true;
            _nestedEvents++;
        }
        private void QueuePendingFollow()
        {
            if (!_followPending || _following || _presenting) return;
            _followPending = false;
            _dispatcher.RequestRefresh();
        }
        private void FollowSafely()
        {
            try { Follow(); }
            catch (Exception error)
            {
                if (_window.Visible) _window.Hide("follow-error");
                _needsFrame = true;
                Log.Record("[WindowFollow] Awaiting a fresh frame: " + error.Message);
                RequestRead();
            }
            finally { PublishState(); }
        }
        private void Follow()
        {
            if (_following)
            {
                _followPending = true;
                return;
            }
            if (_owner == IntPtr.Zero) return;
            _following = true;
            try
            {
                bool wasMoving = _moving;
                uint process;
                uint thread = Native.GetWindowThreadProcessId(_owner, out process);
                MouseNative.GuiInfo info = new MouseNative.GuiInfo { Size = (uint)Marshal.SizeOf(typeof(MouseNative.GuiInfo)) };
                bool threadState = MouseNative.GetGUIThreadInfo(thread, ref info);
                // Several workbook windows can share one UI thread. Its move
                // loop belongs only to the active root, not every workbook.
                _moving = _eventMoving || (threadState && (info.Flags & 2) != 0
                    && Native.GetAncestor(info.Active, 2) == _owner);
                if (wasMoving && !_moving) RequestRead();
                if (!Native.IsWindow(_owner) || !Native.IsWindow(_grid)
                    || !Native.IsWindowVisible(_owner) || Native.IsIconic(_owner) || !Native.IsWindowVisible(_grid))
                {
                    _window.Hide("owner-or-grid-hidden"); return;
                }
                if (!_shown || _frame == null) return;
                Rectangle bounds = Native.ClientBounds(_grid);
                if (bounds.Size == _frame.Bounds.Size && WindowEvents.Dpi(_grid) == _dpi && FollowEditing(bounds, info.Focus)) return;
                if (Interlocked.Exchange(ref _viewportSignal, 0) != 0)
                {
                    _scrolling = true; _nativeActiveUntil = DateTime.UtcNow.AddMilliseconds(200);
                    bool unchanged = _layout != null && LayoutMatchesNativePosition(_layout);
                    if (!unchanged) _layout = _layoutSource = null;
                    if (_inputDown && !unchanged)
                    {
                        _drag.Cancel("viewport-changed"); _gestureLayout = null; _previewing = false;
                        _trustedSelection = false; _window.Hide("drag-viewport-changed");
                    }
                    // Even a nonempty native caret can still describe the
                    // previous viewport. Its existence alone cannot confirm
                    // that the old column is valid after a scroll notification.
                    if (!unchanged) AwaitScrollProjection(false);
                }
                if (bounds.Size != _frame.Bounds.Size || WindowEvents.Dpi(_grid) != _dpi)
                {
                    _needsFrame = true; _window.Hide("viewport-size-or-dpi");
                    if (!_moving) RequestRead();
                    return;
                }
                if (_needsFrame) { if (!_moving) RequestRead(); return; }
                FollowNativeSelection(bounds);
                if (_nativeUnavailable) return;
                if (_inputDown && !_previewing) return;
                if (_awaitingCommit && !_trustedSelection) return;
                if (bounds != _lastBounds)
                {
                    _window.FollowLocation(bounds, _owner);
                    _lastBounds = bounds; _follows++;
                    if (!_inputDown && _layout != null) _layout = _layout.CopyAt(bounds);
                    if (!_moving) RequestRead();
                }
                else _window.SynchronizeZOrder(_owner);
            }
            finally { _following = false; QueuePendingFollow(); }
        }
        private Rectangle? ReadEditingRegion(IntPtr focus)
        {
            Rectangle? edit = null;
            if (_editingSource != null) edit = _editingSource();
            else if (Native.IsWindow(focus) && Native.IsWindowVisible(focus) && Native.ClassName(focus) == "EXCEL6"
                && Native.GetAncestor(focus, 2) == _owner)
            {
                uint ownerPid, focusPid;
                Native.GetWindowThreadProcessId(_owner, out ownerPid); Native.GetWindowThreadProcessId(focus, out focusPid);
                if (ownerPid == focusPid)
                {
                    try { edit = Native.ClientBounds(focus); }
                    catch (InvalidOperationException) { edit = Rectangle.Empty; }
                }
            }
            return edit;
        }
        private bool FollowEditing(Rectangle bounds, IntPtr focus)
        {
            Rectangle? edit = ReadEditingRegion(focus);
            if (edit.HasValue)
            {
                _editing = true; _previewing = false; _projectionWaiting = false;
                Frame view = _frame.CopyAt(bounds);
                Rectangle clipped = Rectangle.Intersect(bounds, edit.Value);
                if (!clipped.IsEmpty) clipped.Offset(-bounds.X, -bounds.Y);
                // Keep the authoritative worksheet geometry untouched. Editing
                // pixels exist only in this temporary display frame.
                view.EditingRegion = _appearance.FillEditingArea ? clipped : Rectangle.Empty;
                _window.Render(view, _owner); _displayedFrame = view; _lastBounds = bounds;
                return true;
            }
            if (!_editing) return false;
            _editing = false; _needsFrame = true; _nativeUnavailable = true;
            _displayedFrame = null; _window.Hide("editing-ended");
            if (_editingEnded != null) _editingEnded(); else RequestRead();
            return true;
        }
        private void FollowNativeSelection(Rectangle bounds)
        {
            if (_moving) return;
            MouseState input = _readMouse != null ? _readMouse() : new MouseState();
            if (input.Down && input.Root == _owner) return; // Live drag owns its pixels, including an old offscreen caret.
            if (FollowNativeViewport(bounds)) return;
            if (_frame.PaneClips.Count != 1)
            {
                if (_scrolling) AwaitScrollProjection();
                else if (_frame.PaneClips.Count == 1)
                {
                    Rectangle current = ReadCaret();
                    if (!current.IsEmpty && current != _observedCaret) RefreshScrollOrigin();
                }
                return;
            }
            if (input.Down || (!_scrolling && _permitPreview == null && (MouseNative.GetAsyncKeyState(0x10) < 0
                || MouseNative.GetAsyncKeyState(0x11) < 0 || MouseNative.GetAsyncKeyState(0x12) < 0))) return;
            Rectangle caret = ReadCaret();
            if (caret.IsEmpty)
            {
                bool disappeared = !_observedCaret.IsEmpty;
                _observedCaret = Rectangle.Empty;
                if (!_projectionWaiting && (disappeared || _scrolling || _nativeScrollReason == "metrics-gap")) RefreshScrollOrigin();
                else if (_projectionWaiting) AwaitScrollProjection();
                return;
            }
            bool changed = caret != _observedCaret;
            bool newInput = input.Root == _owner && input.Revision != _frame.InputRevision;
            bool plainClick = newInput && input.GridHit && !input.Modified
                && Math.Abs(input.Current.X - input.Start.X) < 4 && Math.Abs(input.Current.Y - input.Start.Y) < 4;
            if (newInput && !plainClick) return;
            // A late COM projection can replace displayed pixels after this
            // caret was already observed. During scrolling, compare/project the
            // actual position even when the caret itself has not moved again.
            NativeViewportGeometry calibration = (_nativeScrollBasis ?? _frame).NativeViewport;
            Point firstBefore = Point.Empty;
            bool nativeKnown = calibration != null && !_nativeViewportDisabled
                && !newInput && (_readSelectionVersion == null || _frame.SelectionRevision == _readSelectionVersion())
                && !ZoomModifiersDown && calibration.Bars.TryRead(out firstBefore);
            bool needsPixelCorrection = _displayedFrame == null || _displayedFrame.Caret != caret;
            if (!changed && (!needsPixelCorrection || !nativeKnown || (!_scrolling && !_projectionWaiting)))
            {
                if (_projectionWaiting) AwaitScrollProjection();
                return;
            }
            Frame projected = NativeSelection.Project(_frame, caret, bounds, _scrolling || _projectionWaiting, plainClick, input.Revision);
            if (projected == null)
            {
                AwaitScrollProjection();
                return;
            }
            Point firstAfter;
            if (nativeKnown && calibration.Bars.TryRead(out firstAfter) && firstBefore == firstAfter && ReadCaret() == caret)
            {
                RememberNativePixels(projected, firstAfter);
            }
            _observedCaret = caret; _nativeUnavailable = false;
            _projectionWaiting = false;
            _nativeActiveUntil = DateTime.UtcNow.AddMilliseconds(200);
            if (_displayedFrame == null || _displayedFrame.Key != projected.Key || !_window.Visible)
            {
                _window.Render(projected, _owner); _displayedFrame = projected; _nativeFrames++;
                _lastBounds = bounds; _trustedSelection = true;
            }
        }
        private bool FollowNativeViewport(Rectangle bounds)
        {
            _nativeViewportCurrent = false;
            int revision = ViewportRevision;
            Frame basis = _nativeScrollBasis ?? _frame;
            NativeViewportGeometry geometry = basis == null ? null : basis.NativeViewport;
            if (_nativeViewportDisabled || geometry == null || _frame.PaneClips.Count != 1)
            { _nativeScrollReason = "geometry-unavailable"; return false; }
            if (_readSelectionVersion != null && _frame.SelectionRevision != _readSelectionVersion())
            { _nativeScrollReason = "selection-pending"; return false; }
            MouseState input = _readMouse != null ? _readMouse() : new MouseState();
            if (input.Down || input.Revision != _frame.InputRevision || ZoomModifiersDown)
            { _nativeScrollReason = "input-or-zoom-pending"; return false; }
            Rectangle caret = ReadCaret();
            if (!caret.IsEmpty && !_frame.Caret.IsEmpty
                && (Math.Abs(caret.Width - _frame.Caret.Width) > 2 || Math.Abs(caret.Height - _frame.Caret.Height) > 2))
            { _nativeScrollReason = "caret-size-changed"; return false; }
            Point first;
            if (!geometry.Bars.TryRead(out first)) { _nativeScrollReason = "bar-timeout"; return false; }
            if (first != geometry.First) _scrolling = true;
            if (_layout != null && !_layout.NativeFirst.IsEmpty && _layout.NativeFirst != first)
                _layout = _layoutSource = null;
            if (_nativePixelFrame != null)
            {
                Frame pixels = _nativePixelFrame;
                if (first == _nativePixelFirst && !caret.IsEmpty && caret == pixels.Caret
                    && pixels.InputRevision == _frame.InputRevision && pixels.SelectionRevision == _frame.SelectionRevision
                    && pixels.Dpi == _frame.Dpi && pixels.Bounds.Size == bounds.Size)
                {
                    pixels = pixels.CopyAt(bounds);
                    _nativeScrollReason = "native-pixels";
                    _nativeUnavailable = _projectionWaiting = false; _observedCaret = caret;
                    ConfirmNativeViewport(geometry, first, revision);
                    if (_displayedFrame == null || _displayedFrame.Key != pixels.Key || !_window.Visible)
                    {
                        _window.Render(pixels, _owner); _displayedFrame = pixels; _nativeScrollFrames++;
                        _lastBounds = bounds; _trustedSelection = true;
                    }
                    return true;
                }
                _nativePixelFrame = null;
            }
            Frame projected = geometry.Project(basis, first, bounds);
            // For one confirmed visible cell, its actual native border is
            // direct position evidence. During fast scrolling it can lead the
            // scrollbar by several whole cells, not just a fractional offset.
            // Keep these pixels display-only: they must never rebase the next
            // scrollbar delta. A proved offscreen cell still uses clipping,
            // even if Excel has briefly retained an unchanged old caret.
            bool currentPixels = caret != _observedCaret || (projected != null && projected.Bands.Count == 1 && !projected.PartialViewport
                && Rectangle.Intersect(projected.Bands[0].Cell, projected.Bands[0].Clip).Width > 0
                && Rectangle.Intersect(projected.Bands[0].Cell, projected.Bands[0].Clip).Height > 0);
            if (currentPixels && NativeSelection.IsSingleCell(basis) && !caret.IsEmpty)
            {
                Band selected = basis.Bands[0];
                if (selected.LastColumn > 0 && selected.LastRow > 0
                    && first.X <= selected.LastColumn && first.Y <= selected.LastRow
                    && Rectangle.Intersect(selected.Clip, caret).Width > 0 && Rectangle.Intersect(selected.Clip, caret).Height > 0)
                {
                    Frame visibleCell = NativeSelection.Project(basis, caret, bounds, true, false, input.Revision);
                    if (visibleCell != null)
                    {
                        RememberNativePixels(visibleCell, first);
                        _nativeScrollReason = "visible-cell-pixels";
                        _nativeUnavailable = _projectionWaiting = false; _observedCaret = caret;
                        ConfirmNativeViewport(geometry, first, revision);
                        if (_displayedFrame == null || _displayedFrame.Key != visibleCell.Key || !_window.Visible)
                        {
                            _window.Render(visibleCell, _owner); _displayedFrame = visibleCell; _nativeScrollFrames++; _preciseScrollFrames++;
                            _nativeActiveUntil = DateTime.UtcNow.AddMilliseconds(300);
                            _lastBounds = bounds; _trustedSelection = true;
                        }
                        return true;
                    }
                }
            }
            if (projected == null) { _nativeScrollReason = "metrics-gap"; return false; }
            bool precise = false;
            bool originChanged = first != geometry.First;
            if ((DateTime.UtcNow.Ticks < Interlocked.Read(ref _scrollActivityUntil) || originChanged)
                && (caret != _observedCaret || originChanged))
            {
                Frame refined = geometry.RefineWithCaret(basis, projected, caret, input.Revision);
                Point verified;
                if (refined != null && geometry.Bars.TryRead(out verified) && verified == first)
                {
                    projected = refined; precise = true;
                    RememberNativePixels(refined, first);
                }
            }
            _nativeScrollReason = projected.PartialViewport ? "partial-offscreen" : precise ? "precise-caret" : "row-column";
            _nativeUnavailable = _projectionWaiting = false; _observedCaret = caret;
            ConfirmNativeViewport(geometry, first, revision);
            if (_displayedFrame == null || _displayedFrame.Key != projected.Key || !_window.Visible)
            {
                _window.Render(projected, _owner); _displayedFrame = projected; _nativeScrollFrames++;
                if (precise) _preciseScrollFrames++;
                _nativeActiveUntil = DateTime.UtcNow.AddMilliseconds(300);
                _lastBounds = bounds; _trustedSelection = true;
            }
            return true;
        }
        private void ConfirmNativeViewport(NativeViewportGeometry geometry, Point first, int revision)
        {
            // A row-number digit transition can resize Excel's row header.
            // Preserve prompt COM correction for that geometry boundary.
            _nativeViewportCurrent = first.Y.ToString(System.Globalization.CultureInfo.InvariantCulture).Length
                == geometry.First.Y.ToString(System.Globalization.CultureInfo.InvariantCulture).Length;
            _confirmedViewportRevision = revision;
        }
        private void RememberNativePixels(Frame pixels, Point first)
        {
            // The caret can advance before its scrollbar (or vice versa).
            // Equal reads of both do not prove that they describe the same
            // scroll instant. Reuse these exact pixels only while BOTH inputs
            // remain unchanged. Never use them as the next offset baseline:
            // doing so applies a catching-up scrollbar delta a second time.
            pixels.NativeViewport = null; pixels.NativeSample = null; pixels.ViewportAnchors.Clear();
            _nativePixelFrame = pixels.CopyAt(pixels.Bounds); _nativePixelFirst = first;
        }
        private void RefreshScrollOrigin()
        {
            bool pending = _projectionWaiting;
            _scrolling = true; AwaitScrollProjection();
            if (!pending && _viewportChanged != null) _viewportChanged();
        }
        private void AwaitScrollProjection(bool expire = true)
        {
            if (!_projectionWaiting)
            {
                _projectionWaiting = true; _nativeUnavailable = true;
                _projectionDeadline = DateTime.UtcNow.AddMilliseconds(ExcelReadScheduler.ViewportGraceMs);
                PublishState(); // The callback must see that a viewport read, rather than a selection read, is required.
                RequestRead();
            }
            // A missing caret often lasts only one Excel repaint. Give the
            // low-cost pane-origin read time to replace the frame atomically.
            // An unresponsive host still cannot leave stale pixels indefinitely.
            if (expire && DateTime.UtcNow >= _projectionDeadline)
            {
                if (_window.Visible)
                    Log.Record("[ViewportWait] Projection deadline; revision=" + ViewportRevision
                        + "; frameCaret=" + _frame.Caret + "; nativeCaret=" + ReadCaret()
                        + "; reason=" + _nativeScrollReason + "; needsFrame=" + _needsFrame);
                _window.Hide("projection-timeout:" + _nativeScrollReason);
            }
        }
        private void RequestRead() { if (_requestRead != null) _requestRead(); }
        private void PublishState()
        {
            // Input and WinEvents wake the dispatcher immediately. Fast polling
            // bridges an active burst; quiet windows retain a low-rate fallback
            // for missed events, including an offscreen active cell.
            bool track = _shown && Native.IsWindowVisible(_owner) && !Native.IsIconic(_owner) && Native.IsWindowVisible(_grid);
            if (_timer != null) _timer.Interval = track && (_inputDown || _moving || _editing || _projectionWaiting
                || DateTime.UtcNow < _nativeActiveUntil || DateTime.UtcNow.Ticks < Interlocked.Read(ref _scrollActivityUntil)) ? 16 : 100;
            _state = new State { Handle = _window.Handle, Visible = _window.Visible, Paints = _window.PaintCount, Hides = _window.HideCount,
                Moving = _moving, Follows = _follows, Events = _events, NestedEvents = _nestedEvents, Hooks = _locationHook != IntPtr.Zero && _moveHook != IntPtr.Zero,
                Previewing = _previewing, AwaitingCommit = _awaitingCommit, DragFrames = _dragFrames, DragReason = _drag.Reason, Editing = _editing,
                NativeFrames = _nativeFrames, NativeReady = !_editing && _frame != null && !_frame.Caret.IsEmpty && _frame.PaneClips.Count == 1 && !_nativeUnavailable,
                NativeScrollFrames = _nativeScrollFrames,
                PreciseScrollFrames = _preciseScrollFrames, NativeScrollReason = _nativeScrollReason,
                ProjectionNeeded = _projectionWaiting,
                NativeViewportCurrent = track && !_needsFrame && !_editing && !_inputDown && !_projectionWaiting && _nativeViewportCurrent,
                ConfirmedViewportRevision = _confirmedViewportRevision,
                LayoutAccepted = _layout != null && _layout.SupportsPreview,
                LayoutReady = _layout != null && _layout.SupportsPreview && !_needsFrame && _trustedSelection };
        }
        public void Dispose()
        {
            if (Interlocked.CompareExchange(ref _disposed, 0, 0) != 0) return;
            try
            {
                if (_thread.IsAlive) Invoke(delegate { _shown = false; _window.Hide(); ClearHooks(); Application.ExitThread(); });
            }
            finally
            {
                Interlocked.Exchange(ref _disposed, 1);
                if (_thread.Join(1500)) _ready.Dispose();
            }
        }
    }
}
