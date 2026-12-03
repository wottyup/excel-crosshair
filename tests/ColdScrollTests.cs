using System;
using System.Diagnostics;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal static class ColdScrollTests
    {
        private sealed class Host : NativeWindow, IDisposable
        {
            internal Host()
            {
                CreateHandle(new CreateParams { Caption = "Crosshair cold-scroll regression", Style = unchecked((int)0x80000000),
                    ExStyle = 0x08000080, X = -27000, Y = -27000, Width = 480, Height = 320 });
                Native.ShowWindow(Handle, 4);
            }
            public void Dispose() { DestroyHandle(); }
        }
        private sealed class Feed
        {
            private readonly object _gate = new object();
            private Point? _first = new Point(1, 1);
            internal Point? Read() { lock (_gate) return _first; }
            internal void Set(Point? first) { lock (_gate) _first = first; }
        }
        private static void Check(bool passed, string description)
        {
            if (!passed) throw new Exception("FAIL: " + description);
            Console.WriteLine("PASS: " + description);
        }
        private static bool Wait(Func<bool> condition)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (clock.ElapsedMilliseconds < 400)
            {
                if (condition()) return true;
                Thread.Sleep(3);
            }
            return false;
        }
        internal static void Run()
        {
            CheckVisibleCellLeadingBySeveralCells();
            CheckIdleQueryBudget();
            CheckHorizontalModifiers();
            CheckCaretLeadingScrollBar();
            CheckScrollBarLeadingCaret();
            CheckReentrantTracking();
            CheckColdVerticalAndRecovery();
            CheckCellReturningBeforeCaches();
            Feed feed = new Feed(); NativeScrollBars bars = new NativeScrollBars(feed.Read);
            NativeViewportGeometry geometry = new NativeViewportGeometry(bars, new Point(1, 1), 1, 1,
                new NativeAxisSpan[0], new NativeAxisSpan[0]);
            OverlayPresenter observed = null; int viewportRequests = 0;
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(delegate
            {
                if (observed != null && observed.ScrollProjectionNeeded) Interlocked.Increment(ref viewportRequests);
            }, false))
            {
                observed = presenter;
                Frame basis = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle),
                    NativeViewport = geometry };
                Rectangle clip = new Rectangle(20, 20, 440, 280);
                basis.PaneClips.Add(clip); basis.Bands.Add(new Band(clip, new Rectangle(100, 60, 80, 20), 4, 4));
                presenter.AttachCaret(delegate { return Rectangle.Empty; });
                Check(presenter.Render(basis, host.Handle), "an offscreen-caret calibration can start before any metric cache is prepared");
                int hides = presenter.HideCount;
                foreach (int column in new[] { 16, 32, 48, 24, 8 })
                {
                    Point first = new Point(column, 1);
                    Frame expected = geometry.Project(basis, first, basis.Bounds);
                    Check(expected != null && expected.PartialViewport && expected.Bands[0].Cell.Right < clip.Left,
                        "known offscreen column " + column + " projects the actual row without inventing column widths");
                    feed.Set(first); presenter.NotifyViewportChanged();
                    Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, expected); }),
                        "cold horizontal scroll reaches the native row region without a new COM frame");
                    Thread.Sleep(40);
                }
                Thread.Sleep(400); // Keep the publishing thread blocked past the old 280ms hide deadline.
                Check(presenter.Visible && presenter.HideCount == hides && presenter.NativeScrollReason == "partial-offscreen",
                    "cold-cache horizontal scrolling stays visible past the old hide deadline while the publisher is blocked");
                feed.Set(null); presenter.NotifyViewportChanged(); Thread.Sleep(40);
                feed.Set(new Point(16, 1)); presenter.NotifyViewportChanged();
                Frame row = geometry.Project(basis, new Point(16, 1), basis.Bounds);
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, row); }) && presenter.HideCount == hides,
                    "a transient scrollbar timeout recovers to the verified row without hiding");
                feed.Set(new Point(1, 1)); presenter.NotifyViewportChanged();
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, basis); }) && presenter.HideCount == hides,
                    "returning to a known origin restores the full cross without replaying old column geometry");
                viewportRequests = 0; feed.Set(new Point(3, 1));
                Check(Wait(delegate { return Interlocked.CompareExchange(ref viewportRequests, 0, 0) > 0; }),
                    "native polling publishes projection-needed state before requesting a viewport update without another wheel notification");
                feed.Set(new Point(1, 1)); presenter.NotifyViewportChanged();
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, basis); }) && presenter.HideCount == hides,
                    "a missed scroll notification recovers without hiding a still-valid highlight");
                Check(geometry.Project(basis, new Point(3, 1), basis.Bounds) == null,
                    "unknown widths cannot guess the position of a column that may be visible");
                Check(geometry.Project(basis, new Point(16, 2), basis.Bounds) == null,
                    "an unknown row displacement cannot reuse the old highlighted row");
                Frame unknown = basis.CopyAt(basis.Bounds); unknown.Bands.Clear();
                unknown.Bands.Add(new Band(clip, basis.Bands[0].Cell));
                Check(geometry.Project(unknown, new Point(16, 1), basis.Bounds) == null,
                    "missing selection indices cannot assert that a column has left the viewport");
                Check(row.NativeViewport.Project(row, new Point(1, 1), basis.Bounds) == null && row.ViewportAnchors.Count == 0,
                    "a partial display never becomes a calibration or a pane-origin observation");
            }
        }
        private static void CheckVisibleCellLeadingBySeveralCells()
        {
            object gate = new object(); Point first = new Point(1, 1); Rectangle caret = new Rectangle(340, 220, 61, 21);
            NativeViewportGeometry geometry = new NativeViewportGeometry(new NativeScrollBars(delegate { lock (gate) return first; }),
                first, 1, 1, new[] { new NativeAxisSpan(1, 32, 60) }, new[] { new NativeAxisSpan(1, 100, 20) });
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Rectangle clip = new Rectangle(20, 20, 440, 280);
                Frame basis = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle), Caret = caret, NativeViewport = geometry };
                basis.PaneClips.Add(clip); basis.Bands.Add(new Band(clip, new Rectangle(340, 220, 60, 20), 6, 6, 11, 11));
                presenter.AttachCaret(delegate { lock (gate) return caret; });
                Check(presenter.Render(basis, host.Handle), "warm multi-cell-lag fixture starts from a confirmed single cell");
                Point[] origins = { new Point(2, 1), new Point(4, 1), new Point(4, 1), new Point(2, 1),
                    new Point(2, 2), new Point(2, 7), new Point(2, 7), new Point(2, 2) };
                Point[] pixels = { new Point(160, 220), new Point(160, 220), new Point(280, 220), new Point(280, 220),
                    new Point(280, 100), new Point(280, 100), new Point(280, 200), new Point(280, 200) };
                for (int step = 0; step < origins.Length; step++)
                {
                    lock (gate) { first = origins[step]; caret.Location = pixels[step]; }
                    presenter.NotifyViewportChanged();
                    Frame expected = basis.CopyAt(basis.Bounds); expected.Bands[0].Cell.Location = pixels[step];
                    Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, expected); }),
                        "visible cell pixels follow at step " + step + " when cached scrollbar positions lag by several rows or columns");
                }
                lock (gate) first = new Point(8, 2); // Selection column 6 is now proved offscreen.
                presenter.NotifyViewportChanged();
                Frame offscreen = geometry.Project(basis, new Point(8, 2), basis.Bounds);
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, offscreen); }),
                    "an unchanged old caret cannot pin a column after its cell has scrolled out of view");
                Check(presenter.HideCount == 0, "multi-cell pixel lead and catch-up need no hide or COM correction");
            }
        }
        private static void CheckIdleQueryBudget()
        {
            int reads = 0;
            Feed feed = new Feed();
            NativeScrollBars bars = new NativeScrollBars(delegate { Interlocked.Increment(ref reads); return feed.Read(); });
            NativeViewportGeometry geometry = new NativeViewportGeometry(bars, new Point(1, 1), 1, 1,
                new[] { new NativeAxisSpan(1, 32, 80) }, new[] { new NativeAxisSpan(1, 100, 20) });
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Frame basis = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle), NativeViewport = geometry };
                Rectangle clip = new Rectangle(20, 20, 440, 280);
                basis.PaneClips.Add(clip); basis.Bands.Add(new Band(clip, new Rectangle(260, 60, 80, 20), 4, 4, 3, 3));
                presenter.AttachCaret(delegate { return Rectangle.Empty; });
                Check(presenter.Render(basis, host.Handle), "idle-load fixture starts from confirmed geometry");
                Thread.Sleep(600);
                int before = Interlocked.CompareExchange(ref reads, 0, 0), paints = presenter.PaintCount;
                Thread.Sleep(1000);
                int idleReads = Interlocked.CompareExchange(ref reads, 0, 0) - before;
                Console.WriteLine("[NativeIdleLoad] queriesPerSecond=" + idleReads + "; extraPaints=" + (presenter.PaintCount - paints));
                Check(idleReads <= 16 && presenter.PaintCount == paints, "an unchanged visible highlight uses at most sixteen native samples per second and does not repaint");
                feed.Set(new Point(2, 1));
                Stopwatch response = Stopwatch.StartNew(); presenter.NotifyViewportChanged();
                Frame expected = geometry.Project(basis, new Point(2, 1), basis.Bounds);
                bool woke = Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, expected); });
                Console.WriteLine("[NativeWake] aligned=" + woke + "; responseMs=" + response.ElapsedMilliseconds);
                Check(woke && response.ElapsedMilliseconds < 80,
                    "a wheel notification wakes idle native tracking immediately without waiting for its idle timer");
                Check(Wait(delegate { return presenter.NativeViewportCurrent; }), "a verified current native viewport can defer redundant COM work");
                feed.Set(new Point(2, 10)); presenter.NotifyViewportChanged();
                expected = geometry.Project(basis, new Point(2, 10), basis.Bounds);
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, expected); }) && !presenter.NativeViewportCurrent,
                    "crossing row-number digit widths retains prompt geometry correction");
                presenter.InvalidateNativeViewport();
                Check(!presenter.NativeViewportCurrent, "zoom invalidation immediately revokes native-scroll deferral");
            }
        }
        private static void CheckHorizontalModifiers()
        {
            Check(WheelInput.IsZoomWheel(0x20A, true, false), "Ctrl-only vertical wheel remains a zoom gesture");
            Check(!WheelInput.IsZoomWheel(0x20A, true, true), "the captured Ctrl+Shift wheel combination is horizontal scrolling, not zoom");
            Check(!WheelInput.IsZoomWheel(0x20A, false, true) && !WheelInput.IsZoomWheel(0x20A, false, false),
                "Shift-only and ordinary wheel inputs do not invalidate scale");
            Check(!WheelInput.IsZoomWheel(0x20E, true, false), "native horizontal wheel messages do not request a zoom recalibration");
            int modifiers = 3, viewport = 0, zoom = 0;
            Feed feed = new Feed();
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false, readZoomModifiers: delegate
            {
                int state = Interlocked.CompareExchange(ref modifiers, 0, 0);
                return WheelInput.IsZoomModifiers((state & 1) != 0, (state & 2) != 0);
            }))
            using (MouseMonitor input = new MouseMonitor(delegate { }, delegate { viewport++; presenter.NotifyViewportChanged(); },
                delegate { zoom++; presenter.InvalidateNativeViewport(); presenter.NotifyViewportChanged(); }))
            {
                NativeViewportGeometry geometry = new NativeViewportGeometry(new NativeScrollBars(feed.Read), new Point(1, 1), 1, 1,
                    new[] { new NativeAxisSpan(1, 32, 80) }, new[] { new NativeAxisSpan(1, 100, 20) });
                Frame basis = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle), NativeViewport = geometry, Zoom = 100 };
                Rectangle clip = new Rectangle(20, 20, 440, 280);
                basis.PaneClips.Add(clip); basis.Bands.Add(new Band(clip, new Rectangle(260, 60, 80, 20), 4, 4, 3, 3));
                presenter.AttachCaret(delegate { return Rectangle.Empty; });
                Check(presenter.Render(basis, host.Handle), "Ctrl+Shift can start from confirmed worksheet geometry");
                foreach (int column in new[] { 2, 3, 4, 8, 3, 1 })
                {
                    feed.Set(new Point(column, 1)); input.ObserveWheel(0x20A, true, true);
                    Frame expected = geometry.Project(basis, new Point(column, 1), basis.Bounds);
                    Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, expected); }),
                        "holding Ctrl+Shift follows column " + column + " without any COM correction");
                }
                Check(zoom == 0 && viewport == 6 && presenter.HideCount == 0,
                    "horizontal modifier input never triggers the zoom-disable latch or hides the cross");
                Interlocked.Exchange(ref modifiers, 1);
                long nativeFrames = presenter.NativeScrollFrameCount;
                // The low-level wheel notification precedes Excel changing its
                // viewport. Publish the fake origin after that invalidation too.
                input.ObserveWheel(0x20A, true, false); feed.Set(new Point(2, 1));
                Check(Wait(delegate { return presenter.ScrollProjectionNeeded; })
                    && zoom == 1 && presenter.NativeScrollFrameCount == nativeFrames,
                    "a real Ctrl-only zoom invalidates native projection until fresh scale geometry arrives");
                Interlocked.Exchange(ref modifiers, 0);
                Frame confirmed = geometry.Project(basis, new Point(2, 1), basis.Bounds); confirmed.ViewportRevision = presenter.ViewportRevision;
                Check(presenter.Render(confirmed, host.Handle), "a verified geometry read resumes native tracking after zoom");
            }
        }
        private static void CheckCaretLeadingScrollBar()
        {
            object gate = new object(); Point first = new Point(1, 1); Rectangle caret = new Rectangle(260, 60, 81, 21);
            NativeScrollBars bars = new NativeScrollBars(delegate { lock (gate) return first; });
            NativeViewportGeometry geometry = new NativeViewportGeometry(bars, first, 1, 1, new NativeAxisSpan[0], new NativeAxisSpan[0]);
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Rectangle clip = new Rectangle(20, 20, 440, 280);
                Frame basis = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle),
                    Caret = caret, NativeViewport = geometry };
                basis.PaneClips.Add(clip); basis.Bands.Add(new Band(clip, new Rectangle(260, 60, 80, 20), 4, 4, 3, 3));
                presenter.AttachCaret(delegate { lock (gate) return caret; });
                Check(presenter.Render(basis, host.Handle), "scrollbar-lag fixture starts with confirmed column pixels");
                int hides = presenter.HideCount;
                // Excel's caret and scrollbar are separate observations. The
                // visible cell has moved two columns before the bar catches up.
                lock (gate) { first = new Point(2, 1); caret.X = 100; }
                presenter.NotifyViewportChanged();
                Frame actual = basis.CopyAt(basis.Bounds); actual.Bands[0].Cell.X = 100;
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, actual); }),
                    "cold scrolling initially follows the visible cell when scrollbar updates lag");
                basis.NativeViewport = geometry.WithMetrics(new[] { new NativeAxisSpan(1, 10, 80) }, new[] { new NativeAxisSpan(1, 100, 20) });
                presenter.UpdateNativeViewport(basis);
                lock (gate) first = new Point(3, 1);
                presenter.NotifyViewportChanged(); Thread.Sleep(80);
                Check(presenter.Visible && NativeSelectionTests.Matches(presenter.Handle, actual),
                    "a catching-up scrollbar cannot apply the same column movement twice and pin the band at a wrong X");
                Thread.Sleep(300);
                Check(presenter.HideCount == hides && NativeSelectionTests.Matches(presenter.Handle, actual),
                    "the correct column remains aligned without another caret movement or COM correction");
            }
        }
        private static void CheckScrollBarLeadingCaret()
        {
            object gate = new object(); Point first = new Point(1, 1); Rectangle caret = new Rectangle(260, 60, 81, 21);
            NativeViewportGeometry geometry = new NativeViewportGeometry(new NativeScrollBars(delegate { lock (gate) return first; }),
                first, 1, 1, new[] { new NativeAxisSpan(1, 10, 80) }, new[] { new NativeAxisSpan(1, 100, 20) });
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Rectangle clip = new Rectangle(20, 20, 440, 280);
                Frame basis = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle), Caret = caret, NativeViewport = geometry };
                basis.PaneClips.Add(clip); basis.Bands.Add(new Band(clip, new Rectangle(260, 60, 80, 20), 4, 4, 3, 3));
                presenter.AttachCaret(delegate { lock (gate) return caret; });
                Check(presenter.Render(basis, host.Handle), "fractional-scroll fixture starts with measured column widths");
                lock (gate) caret.X = 220;
                presenter.NotifyViewportChanged(); Frame expected = basis.CopyAt(basis.Bounds); expected.Bands[0].Cell.X = 220;
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, expected); }), "partial column movement follows the actual caret");
                lock (gate) first = new Point(2, 1);
                presenter.NotifyViewportChanged(); Thread.Sleep(80);
                Check(NativeSelectionTests.Matches(presenter.Handle, expected),
                    "an advanced column number cannot overwrite a still-current partial-column pixel position");
                lock (gate) caret.X = 180;
                expected.Bands[0].Cell.X = 180; presenter.NotifyViewportChanged();
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, expected); }) && presenter.HideCount == 0,
                    "pixel tracking continues when rendering catches up to the column number");
            }
        }
        private static void CheckReentrantTracking()
        {
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Rectangle clip = new Rectangle(20, 20, 440, 280);
                Frame basis = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle),
                    Caret = new Rectangle(140, 140, 81, 21) };
                basis.PaneClips.Add(clip); basis.Bands.Add(new Band(clip, new Rectangle(140, 140, 80, 20), 4, 4));
                object gate = new object(); Rectangle caret = basis.Caret; int nested = 0;
                System.Reflection.MethodInfo notification = typeof(OverlayPresenter).GetMethod("OnWindowEvent",
                    System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
                presenter.AttachCaret(delegate
                {
                    if (Interlocked.Exchange(ref nested, 0) != 0)
                        notification.Invoke(presenter, new object[] { IntPtr.Zero, (uint)0x800B, host.Handle, -8, 0, (uint)0, (uint)0 });
                    lock (gate) return caret;
                });
                Check(presenter.Render(basis, host.Handle), "reentrant-event fixture starts with confirmed selection pixels");
                int hides = presenter.HideCount;
                Point[] offsets = { new Point(-30, 0), new Point(-60, 0), new Point(0, -40), new Point(0, 20), new Point(20, 0) };
                foreach (Point offset in offsets)
                {
                    lock (gate) { caret = basis.Caret; caret.Offset(offset); }
                    Interlocked.Exchange(ref nested, 1);
                    presenter.NotifyViewportChanged();
                    Frame expected = basis.CopyAt(basis.Bounds); expected.Bands[0].Cell.Offset(offset);
                    Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, expected); }),
                        "nested caret notifications do not stop native scrolling at " + offset);
                }
                Thread.Sleep(350);
                Check(presenter.Visible && presenter.HideCount == hides,
                    "reentrant four-direction tracking stays visible while the COM publisher is blocked");
            }
        }
        private static void CheckColdVerticalAndRecovery()
        {
            Feed feed = new Feed(); NativeScrollBars bars = new NativeScrollBars(feed.Read);
            NativeViewportGeometry geometry = new NativeViewportGeometry(bars, new Point(1, 1), 1, 1,
                new NativeAxisSpan[0], new NativeAxisSpan[0]);
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Rectangle clip = new Rectangle(20, 20, 440, 280);
                Frame basis = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle), NativeViewport = geometry };
                basis.PaneClips.Add(clip); basis.Bands.Add(new Band(clip, new Rectangle(140, 180, 80, 20), 4, 4, 23, 23));
                presenter.AttachCaret(delegate { return Rectangle.Empty; });
                Check(presenter.Render(basis, host.Handle), "vertical cold-cache calibration starts without any row-height reads");
                int hides = presenter.HideCount;
                foreach (int row in new[] { 32, 96, 48, 24 })
                {
                    Frame expected = basis.CopyAt(basis.Bounds); expected.Bands[0].Cell.Y = clip.Top - 21;
                    feed.Set(new Point(1, row)); presenter.NotifyViewportChanged();
                    Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, expected); }),
                        "cold vertical scrolling retains the actual column at first row " + row);
                }
                Thread.Sleep(350);
                Check(presenter.Visible && presenter.HideCount == hides, "cold vertical reversals need no hide or COM publisher");
                feed.Set(new Point(1, 1)); presenter.NotifyViewportChanged();
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, basis); }), "cold vertical return restores both axes");
                Check(geometry.Project(basis, new Point(1, 20), basis.Bounds) == null,
                    "a potentially visible row still requires actual height or caret evidence");
                Frame after = basis.CopyAt(basis.Bounds);
                after.Bands[0].Cell.Y = clip.Bottom + 40;
                NativeViewportGeometry later = new NativeViewportGeometry(bars, new Point(1, 40), 1, 1,
                    new NativeAxisSpan[0], new NativeAxisSpan[0]);
                Frame above = later.Project(after, new Point(1, 1), basis.Bounds);
                Check(above != null && above.PartialViewport && above.Bands[0].Cell.Top >= clip.Bottom,
                    "scrolling farther above an already offscreen lower row preserves its visible column without guessing heights");

                // Make the expired-wait and a recovered native position arrive
                // in the same dispatcher pass. Recovery must win before Hide.
                feed.Set(null); presenter.NotifyViewportChanged();
                Check(Wait(delegate { return presenter.ScrollProjectionNeeded; }), "native read failure requests a bounded correction");
                System.Reflection.BindingFlags flags = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
                typeof(OverlayPresenter).GetMethod("Invoke", flags).Invoke(presenter, new object[] { (Action)delegate
                {
                    typeof(OverlayPresenter).GetField("_projectionDeadline", flags).SetValue(presenter, DateTime.UtcNow.AddMilliseconds(-1));
                    feed.Set(new Point(1, 32)); presenter.NotifyViewportChanged();
                } });
                Frame column = basis.CopyAt(basis.Bounds); column.Bands[0].Cell.Y = clip.Top - 21;
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, column); }) && presenter.HideCount == hides,
                    "a recovered native position is drawn before evaluating an expired wait, with zero hide/show transitions");
            }
        }
        private static void CheckCellReturningBeforeCaches()
        {
            Feed feed = new Feed(); feed.Set(new Point(16, 1));
            NativeViewportGeometry geometry = new NativeViewportGeometry(new NativeScrollBars(feed.Read), new Point(16, 1), 1, 1,
                new NativeAxisSpan[0], new NativeAxisSpan[0]);
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Rectangle clip = new Rectangle(20, 20, 440, 280); object gate = new object(); Rectangle caret = Rectangle.Empty;
                Frame basis = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle), NativeViewport = geometry };
                basis.PaneClips.Add(clip); basis.Bands.Add(new Band(clip, new Rectangle(-700, 180, 80, 20), 4, 4, 23, 23));
                presenter.AttachCaret(delegate { lock (gate) return caret; });
                Check(presenter.Render(basis, host.Handle), "the first frame can have no caret and an offscreen active cell");
                int hides = presenter.HideCount;
                Point[] positions = { new Point(140, 180), new Point(60, 180), new Point(60, 140), new Point(140, 160) };
                Point[] origins = { new Point(1, 2), new Point(2, 2), new Point(2, 4), new Point(1, 3) };
                for (int index = 0; index < positions.Length; index++)
                {
                    Point position = positions[index]; feed.Set(origins[index]);
                    lock (gate) caret = new Rectangle(position.X, position.Y, 81, 21);
                    presenter.NotifyViewportChanged();
                    Frame expected = basis.CopyAt(basis.Bounds); expected.Bands[0].Cell.Location = position;
                    Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, expected); }),
                        "a returning single cell follows its native pixels before either axis cache exists: " + position);
                }
                Thread.Sleep(350);
                Check(presenter.Visible && presenter.HideCount == hides,
                    "returning from offscreen does not wait for a COM baseline or hide at the old deadline");
                Frame late = basis.CopyAt(basis.Bounds);
                late.Caret = new Rectangle(-700, 180, 81, 21); late.ViewportProjection = true;
                late.ViewportRevision = presenter.ViewportRevision;
                Check(presenter.Render(late, host.Handle), "the fixture accepts a late projection with a logical offscreen caret");
                presenter.NotifyViewportChanged();
                Frame current = basis.CopyAt(basis.Bounds); current.Bands[0].Cell = new Rectangle(140, 160, 80, 20);
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, current); }),
                    "an unchanged current caret corrects a late logical projection without needing a second mouse movement");
                Thread.Sleep(350);
                Check(presenter.Visible && presenter.HideCount == hides,
                    "a duplicate viewport notification after returning does not hide already recoverable pixels");
                Frame multiple = basis.CopyAt(basis.Bounds); multiple.Bands.Clear();
                multiple.Bands.Add(new Band(clip, new Rectangle(-700, 180, 80, 20), 4, 5, 23, 24));
                Check(NativeSelection.Project(multiple, caret, basis.Bounds, true, false, 0) == null,
                    "a returning caret cannot replace the extent of an uncalibrated multi-cell selection");
                feed.Set(new Point(2, 2)); presenter.NotifyViewportChanged(); Thread.Sleep(350);
                Check(!presenter.Visible,
                    "a later unknown scroll cannot keep reusing the previous unchanged caret indefinitely");
            }
        }
    }
}
