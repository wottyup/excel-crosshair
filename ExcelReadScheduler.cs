using System;

namespace ExcelCrosshair
{
    // Optional caches yield after slow work, then recover with smaller batches.
    // A deadline between COM calls cannot interrupt a single slow call.
    internal sealed class OptionalExcelWork
    {
        internal const int SlowBatchMs = 80;
        private DateTime _due;
        private DateTime _slowUntil;
        private bool _active;
        private int _penalty, _fastBatches;
        // Retained for diagnostics: this is now a temporary pause, never a
        // permanent loss of both drag and scroll preparation for a connection.
        internal bool Disabled { get { return DateTime.UtcNow < _slowUntil; } }
        internal double SlowestMs { get; private set; }
        internal int LimitUnits(int normal) { return Math.Max(1, normal >> _penalty); }
        internal bool CanBegin(DateTime now, bool hostBusy)
        { return !_active && !hostBusy && now >= _due; }
        internal bool TryBegin(DateTime now, bool hostBusy)
        {
            if (!CanBegin(now, hostBusy)) return false;
            _active = true; return true;
        }
        internal void Complete(DateTime now, double milliseconds)
        {
            _active = false; SlowestMs = Math.Max(SlowestMs, milliseconds);
            _due = now.AddMilliseconds(Math.Max(150, Math.Min(30000, milliseconds * 12)));
            if (milliseconds >= SlowBatchMs)
            {
                _slowUntil = _due; _penalty = Math.Min(3, _penalty + 1); _fastBatches = 0;
            }
            else if (milliseconds <= 25 && ++_fastBatches >= 3)
            {
                _penalty = Math.Max(0, _penalty - 1); _fastBatches = 0;
            }
        }
    }

    // Bound cross-process work, including storms of selection/scroll notifications.
    internal sealed class ExcelReadScheduler
    {
        internal const int FastViewportBudgetMs = 80;
        // One bounded projection, twice its duration of quiet, and an active
        // 16ms scheduling tick fit within this grace period. Slow/error backoff
        // may exceed it and still removes an untrustworthy stale frame.
        internal const int ViewportGraceMs = 280;
        private readonly object _gate = new object();
        private long _requested = 1, _served;
        private bool _inFlight;
        private int _failures;
        private DateTime _allowed, _fallback;
        private DateTime _nextBusyProbe;
        private DateTime _settleUntil, _completed;
        private double _lastWork;
        private bool _interactive, _lastSucceeded;
        private bool _projectionRequested, _projectionInFlight;
        private DateTime _projectionAllowed;
        private double _lastProjectionWork;
        private bool _hasProjectionResult;
        private DateTime _selectionAllowed;
        private double _lastGeometryWork;
        private int _obsoleteFrames;
        private DateTime _nativeSampleAfter, _nativeQuietUntil;
        internal void NoteViewportInput(DateTime now)
        {
            lock (_gate)
            {
                // Give the independent native observer one turn at the start
                // of a burst. Repeated input must not starve missing-geometry
                // recovery by continually moving this short deadline.
                if (now >= _nativeQuietUntil) _nativeSampleAfter = now.AddMilliseconds(16);
                _nativeQuietUntil = now.AddMilliseconds(200);
            }
        }
        internal bool NativeInputActive(DateTime now) { lock (_gate) return now < _nativeQuietUntil; }
        internal void Request() { lock (_gate) _requested++; }
        internal void RequestProjection()
        {
            lock (_gate)
            {
                _requested++; _projectionRequested = true; _settleUntil = DateTime.MinValue;
            }
        }
        internal void RequestInteractive(DateTime now, bool nativeReady)
        {
            lock (_gate)
            {
                _requested++; _interactive = true;
                // Native pixels follow immediately. Coalesce COM corrections until
                // the short input burst settles, without accumulating stale work.
                _settleUntil = nativeReady ? now.AddMilliseconds(80) : DateTime.MinValue;
            }
        }
        internal bool TryBegin(DateTime now, bool background, out bool requested)
        {
            return TryBegin(now, background, false, out requested);
        }
        internal bool TryBegin(DateTime now, bool background, bool hostBusy, out bool requested)
        {
            return TryBegin(now, background, hostBusy, false, out requested);
        }
        internal void RequestSettledCorrection(DateTime now)
        {
            lock (_gate)
            {
                _requested++; _interactive = false;
                if (!_projectionRequested) _settleUntil = now.AddMilliseconds(250);
            }
        }
        internal bool TryBegin(DateTime now, bool background, bool hostBusy, bool projectionOnly, out bool requested)
        {
            return TryBegin(now, background, hostBusy, projectionOnly, false, out requested);
        }
        internal bool TryBegin(DateTime now, bool background, bool hostBusy, bool projectionOnly, bool selectionChanged, out bool requested, bool nativeViewportCurrent = false)
        {
            lock (_gate)
            {
                requested = _requested != _served;
                if (projectionOnly && (now < _nativeSampleAfter || (nativeViewportCurrent && now < _nativeQuietUntil))) return false;
                DateTime allowed = _allowed;
                if (projectionOnly && _projectionRequested && _lastSucceeded) allowed = _projectionAllowed;
                else if (selectionChanged && _lastSucceeded) allowed = _selectionAllowed;
                else if (_interactive && _lastSucceeded && _lastWork <= 60 && !background)
                    allowed = _completed.AddMilliseconds(80);
                if (_inFlight || now < allowed || now < _settleUntil || (!requested && now < _fallback)) return false;
                // CPU load is advisory. A permanently busy process must still get
                // bounded opportunities to connect and recover its first frame.
                bool healthyProjection = projectionOnly && _lastSucceeded && (!_hasProjectionResult || _lastProjectionWork <= FastViewportBudgetMs);
                // A confirmed new selection deserves a bounded read when Excel
                // is answering geometry quickly. Workbook calculation CPU alone
                // must not add a two-second delay to every selection change.
                bool healthySelection = selectionChanged && _lastSucceeded && _lastGeometryWork <= 60;
                if (hostBusy && !healthyProjection && !healthySelection && now < _nextBusyProbe) return false;
                if (!healthyProjection && !healthySelection) _nextBusyProbe = hostBusy ? now.AddSeconds(2) : DateTime.MinValue;
                _served = _requested; _inFlight = true; _interactive = false;
                // Only a batch that cannot fall back to full geometry may use
                // this allowance while Excel's process is classified busy.
                _projectionInFlight = projectionOnly; _projectionRequested = false;
                return true;
            }
        }
        internal void TargetChanged(DateTime now)
        {
            lock (_gate)
            {
                _requested++; _failures = 0; _fallback = DateTime.MinValue; _settleUntil = DateTime.MinValue;
                _projectionRequested = false; _projectionAllowed = now;
                _hasProjectionResult = false;
                _nativeSampleAfter = _nativeQuietUntil = DateTime.MinValue;
                _obsoleteFrames = 0;
                // An old workbook's long backoff must not block a different window.
                if (_allowed > now.AddMilliseconds(100)) _allowed = now.AddMilliseconds(100);
                if (_nextBusyProbe > now.AddMilliseconds(100)) _nextBusyProbe = now.AddMilliseconds(100);
            }
        }
        internal void CompleteObsolete(DateTime now, double milliseconds = 0, bool viewportOnly = false)
        {
            lock (_gate)
            {
                _inFlight = false; _requested++;
                if (viewportOnly && milliseconds <= FastViewportBudgetMs)
                {
                    // A successful, bounded origin read that straddled a scroll
                    // is not a rejected COM call. Keep the existing projection
                    // work/quiet budget instead of treating input as an error
                    // and escalating to a two-second starvation interval.
                    _projectionRequested = true; _lastSucceeded = true;
                    _hasProjectionResult = true; _lastProjectionWork = milliseconds;
                    _allowed = _projectionAllowed = _fallback = now.AddMilliseconds(Math.Max(80, milliseconds * 2));
                    _settleUntil = DateTime.MinValue;
                    return;
                }
                _lastSucceeded = false;
                _obsoleteFrames = Math.Min(6, _obsoleteFrames + 1);
                // The calls returned, but sampled two different viewports.
                // Retry once promptly after loading/selection settles. Repeated
                // churn still backs off, without misclassifying it as a COM error.
                double quiet = Math.Min(2000, 100 * (1 << (_obsoleteFrames - 1)));
                if (viewportOnly) quiet = Math.Max(quiet, Math.Min(30000, milliseconds * 12));
                _allowed = _fallback = _nextBusyProbe = now.AddMilliseconds(quiet);
                _settleUntil = DateTime.MinValue;
            }
        }
        internal void Complete(DateTime now, double milliseconds, bool success, bool background, bool eventsAvailable, double geometryMilliseconds = -1)
        {
            lock (_gate)
            {
                _inFlight = false;
                _completed = now; _lastWork = milliseconds; _lastSucceeded = success;
                if (success)
                {
                    _obsoleteFrames = 0;
                    if (!_projectionInFlight) _lastGeometryWork = geometryMilliseconds < 0 ? milliseconds : geometryMilliseconds;
                    _selectionAllowed = now.AddMilliseconds(Math.Max(80, Math.Min(2000,
                        _lastGeometryWork * (_lastGeometryWork <= 60 ? 4 : 12))));
                    _failures = 0;
                    // At most 10 reads/second; slow calls receive proportionally more quiet time.
                    double quiet = Math.Max(background ? 1000 : 100, Math.Min(2000, milliseconds * 12));
                    _allowed = now.AddMilliseconds(quiet);
                    _fallback = now.AddMilliseconds(background ? 30000 : eventsAvailable ? 10000 : 1000);
                    if (_projectionInFlight) { _hasProjectionResult = true; _lastProjectionWork = milliseconds; }
                    _projectionAllowed = now.AddMilliseconds(_projectionInFlight
                        ? Math.Max(80, Math.Min(2000, milliseconds * (milliseconds <= FastViewportBudgetMs ? 2 : 12))) : 80);
                }
                else
                {
                    _requested++;
                    _failures = Math.Min(5, _failures + 1);
                    _allowed = now.AddMilliseconds(Math.Max(Math.Min(2000, 100 * (1 << _failures)), Math.Min(30000, milliseconds * 12)));
                    _fallback = _allowed;
                }
            }
        }
    }

    internal sealed class ExcelHostLoad
    {
        [System.Runtime.InteropServices.DllImport("kernel32.dll")]
        private static extern bool GetProcessTimes(IntPtr process, out long created, out long exited, out long kernel, out long user);
        private uint _pid;
        private long _cpu;
        private DateTime _sampleAt;
        private bool _busy;
        internal bool IsBusy(IntPtr root, DateTime now)
        {
            uint pid; Native.GetWindowThreadProcessId(root, out pid);
            if (pid == _pid && (now - _sampleAt).TotalMilliseconds < 250) return _busy;
            IntPtr process = Native.OpenProcess(0x1000, false, pid);
            if (process == IntPtr.Zero) return false;
            try
            {
                long created, exited, kernel, user;
                if (!GetProcessTimes(process, out created, out exited, out kernel, out user)) return false;
                long cpu = kernel + user;
                if (_pid != pid) _busy = true; // Observe a short baseline before asking Excel for COM objects.
                else _busy = (cpu - _cpu) / 10000.0 > (now - _sampleAt).TotalMilliseconds * .65;
                _pid = pid; _cpu = cpu; _sampleAt = now;
                return _busy;
            }
            finally { Native.CloseHandle(process); }
        }
    }
}
