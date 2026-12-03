using System;
using System.Collections.Generic;
using System.Threading;

namespace ExcelCrosshair
{
    // Owns one fixed-window engine per Excel root. Discovery and settings stay
    // on the GUI thread; each engine keeps its existing native drawing thread.
    internal sealed class WorkbookManager : IDisposable
    {
        private sealed class Session
        {
            internal readonly IntPtr Root;
            internal readonly uint ProcessId;
            internal readonly CrosshairContext Engine;
            internal bool Retiring;
            internal Session(IntPtr root, uint processId, CrosshairContext engine)
            { Root = root; ProcessId = processId; Engine = engine; }
        }

        private readonly Dictionary<IntPtr, Session> _sessions = new Dictionary<IntPtr, Session>();
        private readonly Dictionary<IntPtr, DateTime> _retryAfter = new Dictionary<IntPtr, DateTime>();
        private readonly HotkeyWindow _host;
        private readonly System.Windows.Forms.Timer _timer;
        private readonly Func<Dictionary<IntPtr, uint>> _discover;
        private HighlightAppearance _appearance = HighlightAppearance.Default;
        private bool _enabled = true, _disposed, _reconciling, _draining, _timerDisposed;
        private int _changing;
        private string _status = "等待 Excel：请打开微软 Excel 工作表。";
        private string _discoveryError;

        internal bool Enabled { get { return _enabled; } }
        internal bool HotkeyAvailable { get { return !_disposed && _host.Registered; } }
        internal string StatusText { get { return _status; } }
        internal event EventHandler StateChanged;
        internal int SessionCount { get { return _sessions.Count; } }
        internal CrosshairContext EngineFor(IntPtr root)
        { Session value; return _sessions.TryGetValue(root, out value) && !value.Retiring ? value.Engine : null; }

        internal WorkbookManager(bool registerHotkey = true, Func<Dictionary<IntPtr, uint>> discover = null)
        {
            _discover = discover ?? Discover;
            _host = new HotkeyWindow(delegate { SetEnabled(!_enabled); }, Reconcile);
            if (registerHotkey) _host.Register();
            _timer = new System.Windows.Forms.Timer { Interval = 650 };
            _timer.Tick += delegate { Reconcile(); };
            _timer.Start();
            // Let the GUI apply persisted appearance/enabled settings before
            // constructing engines or permitting their first worksheet read.
            _host.RequestRefresh();
        }

        private List<Session> Snapshot() { return new List<Session>(_sessions.Values); }

        private static bool SameWindow(Session session)
        {
            uint process;
            return Native.IsWindow(session.Root) && Native.ClassName(session.Root) == "XLMAIN"
                && Native.GetWindowThreadProcessId(session.Root, out process) != 0
                && process == session.ProcessId;
        }

        private static Dictionary<IntPtr, uint> Discover()
        {
            Dictionary<IntPtr, uint> windows = new Dictionary<IntPtr, uint>();
            Native.EnumWindows(delegate(IntPtr root, IntPtr ignored)
            {
                // A minimized window is still visible. Hidden automation
                // instances are not new sessions, but existing hidden sessions
                // are retained separately until their actual HWND disappears.
                if (Native.ClassName(root) == "XLMAIN" && Native.IsWindowVisible(root)
                    && Native.IsExcelIdentity(root))
                {
                    uint process;
                    if (Native.GetWindowThreadProcessId(root, out process) != 0 && process != 0)
                        windows[root] = process;
                }
                return true;
            }, IntPtr.Zero);
            return windows;
        }

        private void Reconcile()
        {
            if (_reconciling) return;
            _reconciling = true;
            try
            {
                if (_disposed) { DrainRetired(); return; }
                foreach (Session session in Snapshot())
                    if (!SameWindow(session)) Retire(session);
                DrainRetired();
                Dictionary<IntPtr, uint> windows = _discover();
                foreach (KeyValuePair<IntPtr, uint> window in windows)
                {
                    if (_disposed) break;
                    if (_sessions.ContainsKey(window.Key)) continue;
                    DateTime retry;
                    if (_retryAfter.TryGetValue(window.Key, out retry) && DateTime.UtcNow < retry) continue;
                    AddSession(window.Key, window.Value);
                }
                foreach (IntPtr root in new List<IntPtr>(_retryAfter.Keys))
                    if (!windows.ContainsKey(root) && !Native.IsWindow(root)) _retryAfter.Remove(root);
            }
            catch (Exception error)
            {
                _discoveryError = "暂时无法连接新的 Excel 窗口；将自动重试。";
                Log.Record("[WorkbookManager] Discovery deferred: " + error);
            }
            finally
            {
                _reconciling = false;
                UpdateStatus();
            }
        }

        private void AddSession(IntPtr root, uint processId)
        {
            CrosshairContext engine = null;
            try
            {
                engine = new CrosshairContext(false, fixedRoot: root);
                engine.SetEnabled(false);
                engine.SetAppearance(_appearance);
                if (_disposed) { engine.Dispose(); return; }
                engine.SetEnabled(_enabled);
                Session session = new Session(root, processId, engine);
                _sessions.Add(root, session);
                engine.StateChanged += OnEngineStateChanged;
                engine.UpdateFinished += OnEngineUpdateFinished;
                _retryAfter.Remove(root);
                _discoveryError = null;
                Log.Record("[WorkbookManager] Tracking hwnd=" + root + "; pid=" + processId);
            }
            catch (Exception error)
            {
                if (engine != null)
                {
                    try { engine.Dispose(); }
                    catch (Exception cleanup) { Log.Record("[WorkbookManager] Failed session cleanup: " + cleanup); }
                }
                _retryAfter[root] = DateTime.UtcNow.AddSeconds(3);
                _discoveryError = "暂时无法连接新的 Excel 窗口；将自动重试。";
                Log.Record("[WorkbookManager] Cannot start hwnd=" + root + "; pid=" + processId + "; " + error);
            }
        }

        private void Retire(Session session)
        {
            if (session.Retiring) return;
            session.Retiring = true;
            session.Engine.StateChanged -= OnEngineStateChanged;
            try { session.Engine.SetEnabled(false); }
            catch (Exception error) { Log.Record("[WorkbookManager] Pause during removal: " + error); }
        }

        private void DrainRetired()
        {
            if (_draining) return;
            _draining = true;
            try
            {
                foreach (Session session in Snapshot())
                {
                    if (!session.Retiring || session.Engine.Updating) continue;
                    // Unsubscribing Excel events can also pump STA messages.
                    // Keep it out of another window's in-flight COM batch.
                    using (IDisposable lease = ExcelComGate.TryEnter(session.ProcessId))
                    {
                        if (lease == null) continue;
                        _sessions.Remove(session.Root);
                        session.Engine.UpdateFinished -= OnEngineUpdateFinished;
                        try { session.Engine.Dispose(); }
                        catch (Exception error) { Log.Record("[WorkbookManager] Session cleanup: " + error); }
                    }
                    Log.Record("[WorkbookManager] Released hwnd=" + session.Root + "; pid=" + session.ProcessId);
                }
            }
            finally
            {
                _draining = false;
                if (_disposed && _sessions.Count == 0 && !_timerDisposed)
                {
                    _timer.Stop(); _timer.Dispose(); _timerDisposed = true;
                }
            }
        }

        internal void SetEnabled(bool enabled)
        {
            if (_disposed || _enabled == enabled) return;
            _enabled = enabled; _changing++;
            try
            {
                foreach (Session session in Snapshot())
                    if (!session.Retiring)
                    {
                        try { session.Engine.SetEnabled(enabled); }
                        catch (Exception error) { Log.Record("[WorkbookManager] Toggle hwnd=" + session.Root + ": " + error); }
                    }
            }
            finally { _changing--; UpdateStatus(true); }
            if (enabled) _host.RequestRefresh();
        }

        internal void SetAppearance(HighlightAppearance appearance)
        {
            if (appearance == null) throw new ArgumentNullException("appearance");
            if (_disposed || _appearance.SameAs(appearance)) return;
            HighlightAppearance previous = _appearance;
            _appearance = appearance; _changing++;
            try
            {
                foreach (Session session in Snapshot())
                    if (!session.Retiring) session.Engine.SetAppearance(appearance);
            }
            catch
            {
                // Preserve the GUI's existing all-or-previous settings behavior
                // if one native window cannot apply a new brush/opacity.
                _appearance = previous;
                foreach (Session session in Snapshot())
                    if (!session.Retiring)
                    {
                        try { session.Engine.SetAppearance(previous); }
                        catch (Exception error) { Log.Record("[WorkbookManager] Appearance rollback: " + error); }
                    }
                throw;
            }
            finally { _changing--; }
        }

        private void OnEngineStateChanged(object sender, EventArgs args)
        { if (!_reconciling && _changing == 0) UpdateStatus(); }
        private void OnEngineUpdateFinished(object sender, EventArgs args)
        { if (_disposed) DrainRetired(); }

        private void UpdateStatus(bool force = false)
        {
            if (_disposed) return;
            int tracked = 0, visible = 0;
            foreach (Session session in Snapshot())
                if (!session.Retiring) { tracked++; if (session.Engine.OverlayVisible) visible++; }
            IntPtr foreground = Native.GetAncestor(Native.GetForegroundWindow(), 2);
            Session active;
            string status;
            if (!_enabled) status = "已暂停全部 Excel 窗口；F9 或面板开关可恢复。";
            else if (_sessions.TryGetValue(foreground, out active) && !active.Retiring)
                status = active.Engine.StatusText ?? "正在连接当前 Excel 工作表。";
            else if (visible != 0)
                status = "已连接 " + visible + " 个 Excel 窗口；共跟随 " + tracked + " 个窗口。";
            else if (tracked != 0)
                status = "正在跟随 " + tracked + " 个 Excel 窗口；工作表显示后自动恢复高亮。";
            else status = _discoveryError ?? "等待 Excel：请打开微软 Excel 工作表。";
            if (!force && status == _status) return;
            _status = status;
            EventHandler changed = StateChanged;
            if (changed != null) changed(this, EventArgs.Empty);
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _host.Dispose();
            foreach (Session session in Snapshot()) Retire(session);
            DrainRetired();
            // An engine inside a COM call must unwind before its RCWs/events
            // are disposed. The existing timer performs only that cleanup now.
        }
    }

    internal static class ExcelComGate
    {
        private static readonly object Sync = new object();
        private static readonly HashSet<uint> Active = new HashSet<uint>();

        private sealed class Lease : IDisposable
        {
            private readonly uint _processId;
            private int _disposed;
            internal Lease(uint processId) { _processId = processId; }
            public void Dispose()
            {
                if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
                lock (Sync) Active.Remove(_processId);
            }
        }

        internal static IDisposable TryEnter(IntPtr root)
        {
            uint processId;
            if (root == IntPtr.Zero || Native.GetWindowThreadProcessId(root, out processId) == 0) return null;
            return TryEnter(processId);
        }

        internal static IDisposable TryEnter(uint processId)
        {
            if (processId == 0) return null;
            lock (Sync)
            {
                if (!Active.Add(processId)) return null;
                return new Lease(processId);
            }
        }
    }
}
