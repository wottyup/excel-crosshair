using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal static class NativeSelectionTests
    {
        [DllImport("gdi32.dll")] private static extern IntPtr CreateRectRgn(int l, int t, int r, int b);
        [DllImport("user32.dll")] private static extern int GetWindowRgn(IntPtr window, IntPtr region);
        [DllImport("gdi32.dll")] private static extern bool PtInRegion(IntPtr region, int x, int y);
        private sealed class Host : NativeWindow, IDisposable
        {
            internal Host()
            {
                CreateHandle(new CreateParams { Caption = "Crosshair native caret regression", Style = unchecked((int)0x80000000),
                    ExStyle = 0x08000080, X = -25000, Y = -25000, Width = 500, Height = 340 });
                Native.ShowWindow(Handle, 4);
            }
            public void Dispose() { DestroyHandle(); }
        }
        private sealed class Feed
        {
            private readonly object _gate = new object(); private Rectangle _caret;
            internal Rectangle Read() { lock (_gate) return _caret; }
            internal void Set(Rectangle caret) { lock (_gate) _caret = caret; }
        }
        private static void Check(bool passed, string description)
        {
            if (!passed) throw new Exception("FAIL: " + description);
            Console.WriteLine("PASS: " + description);
        }
        internal static string LastMismatch;
        internal static bool Matches(IntPtr window, Frame expected, int edgeTolerance = 0, HighlightAppearance appearance = null)
        {
            if (!Native.IsWindowVisible(window)) return false;
            IntPtr native = CreateRectRgn(0, 0, 0, 0);
            try
            {
                if (GetWindowRgn(window, native) == 0) return false;
                using (Region region = OverlayWindow.CreateHighlightRegion(expected, appearance ?? HighlightAppearance.Default))
                using (Region actual = Region.FromHrgn(native))
                using (Bitmap pixel = new Bitmap(1, 1))
                using (Graphics graphics = Graphics.FromImage(pixel))
                {
                    // Compare every pixel of the window region using region
                    // algebra. Tens of thousands of per-point P/Invokes per
                    // sample made the latency observer itself miss frames.
                    region.Xor(actual);
                    region.Intersect(new Rectangle(Point.Empty, expected.Bounds.Size));
                    if (edgeTolerance > 0)
                    {
                        foreach (Band band in expected.Bands)
                        {
                            Rectangle cell = band.Cell; int width = edgeTolerance * 2 + 1;
                            region.Exclude(new Rectangle(cell.Left - edgeTolerance, 0, width, expected.Bounds.Height));
                            region.Exclude(new Rectangle(cell.Right - edgeTolerance, 0, width, expected.Bounds.Height));
                            region.Exclude(new Rectangle(0, cell.Top - edgeTolerance, expected.Bounds.Width, width));
                            region.Exclude(new Rectangle(0, cell.Bottom - edgeTolerance, expected.Bounds.Width, width));
                        }
                        // Pane's integer-point conversion also rounds its
                        // first visible cell origin at fractional zoom. Only
                        // those leading edges receive the same 1px tolerance;
                        // native bottom/right scrollbar boundaries stay exact.
                        foreach (Rectangle clip in expected.PaneClips)
                        {
                            int width = edgeTolerance * 2 + 1;
                            region.Exclude(new Rectangle(clip.Left - edgeTolerance, 0, width, expected.Bounds.Height));
                            region.Exclude(new Rectangle(0, clip.Top - edgeTolerance, expected.Bounds.Width, width));
                        }
                    }
                    bool empty = region.IsEmpty(graphics);
                    LastMismatch = empty ? null : "diff=" + region.GetBounds(graphics) + "; actualRegion=" + actual.GetBounds(graphics);
                    return empty;
                }
            }
            finally { Native.DeleteObject(native); }
        }
        internal static long AwaitMatch(OverlayPresenter presenter, Frame expected, int edgeTolerance = 0)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (clock.ElapsedMilliseconds < 500)
            {
                if (Matches(presenter.Handle, expected, edgeTolerance)) return clock.ElapsedMilliseconds;
                Thread.Sleep(2);
            }
            throw new Exception("Native highlight did not match the actual selection within 500ms; " + LastMismatch);
        }
        internal static string Describe(IntPtr window, Frame expected)
        {
            IntPtr region = CreateRectRgn(0, 0, 0, 0);
            try
            {
                GetWindowRgn(window, region);
                int top = Int32.MaxValue, bottom = -1, left = Int32.MaxValue, right = -1;
                Rectangle clip = expected.PaneClips[0];
                for (int y = clip.Top; y < clip.Bottom; y++)
                    if (PtInRegion(region, clip.Left + 1, y)) { top = Math.Min(top, y); bottom = y; }
                for (int x = clip.Left; x < clip.Right; x++)
                    if (PtInRegion(region, x, clip.Top + 1)) { left = Math.Min(left, x); right = x; }
                string mismatch = "none";
                using (Region pixels = OverlayWindow.CreateHighlightRegion(expected))
                    for (int y = 3; y < expected.Bounds.Height && mismatch == "none"; y += 11)
                        for (int x = 3; x < expected.Bounds.Width; x += 11)
                            if (PtInRegion(region, x, y) != pixels.IsVisible(x, y))
                            {
                                bool edge = false;
                                foreach (Band band in expected.Bands)
                                    edge |= Math.Abs(x - band.Cell.Left) <= 1 || Math.Abs(x - band.Cell.Right) <= 1
                                        || Math.Abs(y - band.Cell.Top) <= 1 || Math.Abs(y - band.Cell.Bottom) <= 1;
                                if (!edge) { mismatch = x + "," + y + ": actual=" + PtInRegion(region, x, y) + ", expected=" + pixels.IsVisible(x, y); break; }
                            }
                return "expected=" + expected.Bands[0].Cell + "; caret=" + expected.Caret + "; clip=" + clip
                    + "; visible=" + Native.IsWindowVisible(window) + "; mismatch=" + mismatch
                    + "; actualCross=" + left + "," + top + "," + (right + 1) + "," + (bottom + 1);
            }
            finally { Native.DeleteObject(region); }
        }
        internal static void Run()
        {
            double distance;
            NativeAxisSpan[] metric = { new NativeAxisSpan(1, 2, 18), new NativeAxisSpan(3, 3, 0), new NativeAxisSpan(4, 8, 24.5) };
            Check(NativeAxisSpan.Distance(metric, 1, 5, out distance) && Math.Abs(distance - 60.5) < .001,
                "native viewport offsets include actual variable sizes and hidden index gaps");
            Check(NativeAxisSpan.Distance(metric, 5, 1, out distance) && Math.Abs(distance + 60.5) < .001,
                "native viewport offsets reverse without accumulating pixel drift");
            Check(!NativeAxisSpan.Distance(metric, 1, 10, out distance), "unknown row or column sizes reject native approximation");
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Frame basis = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle),
                    Caret = new Rectangle(100, 160, 61, 21) };
                Rectangle clip = new Rectangle(20, 20, 460, 300);
                basis.PaneClips.Add(clip); basis.Bands.Add(new Band(clip, new Rectangle(100, 160, 60, 20)));
                Feed feed = new Feed(); feed.Set(basis.Caret); presenter.AttachCaret(feed.Read);
                presenter.AttachInput(delegate { return new MouseState(); }, delegate { return true; });
                Check(presenter.Render(basis, host.Handle), "native tracker calibrates against a committed worksheet frame");
                long slowest = 0;
                int[] offsets = { -40, -80, 20, -20, 0 };
                foreach (int offset in offsets)
                {
                    presenter.NotifyViewportChanged();
                    Rectangle caret = basis.Caret; caret.Offset(0, offset); feed.Set(caret);
                    Frame expected = basis.CopyAt(basis.Bounds); expected.Bands[0].Cell.Offset(0, offset);
                    slowest = Math.Max(slowest, AwaitMatch(presenter, expected));
                }
                Check(slowest < 120, "scrolling follows the latest native position without a COM frame; slowest=" + slowest + "ms");
                Check(!presenter.Render(basis, host.Handle), "a pre-scroll COM frame cannot restore the old location");
                basis.ViewportRevision = presenter.ViewportRevision;
                Check(presenter.Render(basis, host.Handle), "a matching post-scroll frame can commit");
                Rectangle movedCell = new Rectangle(220, 100, 121, 41); feed.Set(movedCell);
                Frame moved = basis.CopyAt(basis.Bounds); moved.Bands[0].Cell = new Rectangle(220, 100, 120, 40);
                Check(AwaitMatch(presenter, moved) < 150, "single-cell navigation follows variable-size and merged-cell native bounds");
                Check(!presenter.Render(basis, host.Handle), "a COM frame with an older caret cannot overwrite newer native navigation");

                feed.Set(basis.Caret); basis.Bands[0].Cell = new Rectangle(100, 160, 180, 80);
                Check(presenter.Render(basis, host.Handle), "multi-cell selection retains its full committed rectangle");
                presenter.NotifyViewportChanged(); Rectangle scrolled = basis.Caret; scrolled.Offset(-40, -60); feed.Set(scrolled);
                Frame multi = basis.CopyAt(basis.Bounds); multi.Bands[0].Cell.Offset(-40, -60);
                Check(AwaitMatch(presenter, multi) < 120, "scroll translation preserves full multi-cell selection instead of shrinking to active cell");
                feed.Set(Rectangle.Empty); presenter.NotifyViewportChanged(); Thread.Sleep(35);
                Check(presenter.Visible, "a short missing-caret interval during scrolling does not hide the current highlight");
                int beforeGapHides = presenter.HideCount;
                feed.Set(scrolled);
                Check(AwaitMatch(presenter, multi) < 150, "native position can resume after a transient caret gap without a hide/show cycle");
                Check(presenter.HideCount == beforeGapHides, "transient caret recovery records no native Hide call");
                feed.Set(Rectangle.Empty); presenter.NotifyViewportChanged();
                Stopwatch hidden = Stopwatch.StartNew(); while (presenter.Visible && hidden.ElapsedMilliseconds < 450) Thread.Sleep(2);
                Check(!presenter.Visible, "an offscreen caret removes stale scroll coordinates");
                presenter.SynchronizeZOrder(host.Handle); Check(!presenter.Visible, "window order updates cannot revive the stale scroll highlight");
                feed.Set(scrolled); Check(AwaitMatch(presenter, multi) < 150, "scrolling back restores the cached selection at its real native position");
                Frame split = basis.CopyAt(basis.Bounds); split.ViewportRevision = presenter.ViewportRevision; split.Caret = scrolled;
                split.PaneClips.Add(new Rectangle(240, 20, 240, 300));
                Check(presenter.Render(split, host.Handle), "split-pane coordinates can be committed by the full reader");
                presenter.NotifyViewportChanged(); Thread.Sleep(35);
                Check(presenter.Visible && presenter.ScrollProjectionNeeded, "split panes request a projection without an immediate blink");
                Stopwatch splitTimeout = Stopwatch.StartNew();
                while (presenter.Visible && splitTimeout.ElapsedMilliseconds < 450) Thread.Sleep(2);
                Check(!presenter.Visible, "an unresponsive projection cannot retain stale split-pane coordinates indefinitely");
                Check(!presenter.Render(split, host.Handle), "a stale split-pane frame is rejected after scrolling");
                presenter.Hide(); feed.Set(basis.Caret); presenter.NotifyViewportChanged(); Thread.Sleep(45);
                Check(!presenter.Visible, "native notifications do not re-enable a paused highlight");
            }
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Frame projection = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle),
                    Caret = new Rectangle(100, -60, 61, 21), ViewportProjection = true };
                projection.PaneClips.Add(new Rectangle(20, 20, 460, 300));
                projection.Bands.Add(new Band(projection.PaneClips[0], new Rectangle(100, -60, 60, 20)));
                presenter.AttachCaret(delegate { return Rectangle.Empty; });
                Check(presenter.Render(projection, host.Handle) && Matches(presenter.Handle, projection),
                    "validated pane-origin pixels commit while the native caret is absent");
                Check(presenter.Visible && presenter.HideCount == 0,
                    "offscreen caret calibration does not force a hide/show cycle");
                presenter.NotifyViewportChanged();
                Check(!presenter.Render(projection, host.Handle),
                    "pane-origin frames still reject an obsolete viewport version");
                projection.ViewportRevision = presenter.ViewportRevision;
                Check(presenter.Render(projection, host.Handle) && presenter.HideCount == 0,
                    "the latest pane-origin frame replaces the prior position without waiting for caret recreation");
            }
            int originRequests = 0;
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Feed feed = new Feed(); presenter.AttachCaret(feed.Read);
                Frame current = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle),
                    Caret = new Rectangle(245, 100, 61, 21), ViewportProjection = true };
                current.PaneClips.Add(new Rectangle(20, 20, 460, 300));
                current.Bands.Add(new Band(current.PaneClips[0], new Rectangle(245, 100, 60, 20)));
                feed.Set(new Rectangle(-259, 100, 61, 21));
                Check(presenter.Render(current, host.Handle) && Matches(presenter.Handle, current),
                    "current pane coordinates display even when the native caret still reports the previous scroll position");
                presenter.NotifyViewportChanged(); feed.Set(current.Caret);
                Thread.Sleep(90);
                Check(Matches(presenter.Handle, current),
                    "native caret catching up cannot translate the already-current column a second time");
                current.ViewportRevision = presenter.ViewportRevision;
                Check(presenter.Render(current, host.Handle), "matching caret and pane geometry can resume normal tracking");
            }
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Feed feed = new Feed();
                Frame held = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle),
                    Caret = new Rectangle(260, 100, 61, 21) };
                held.PaneClips.Add(new Rectangle(20, 20, 460, 300));
                held.Bands.Add(new Band(held.PaneClips[0], new Rectangle(260, 100, 60, 20)));
                feed.Set(held.Caret); presenter.AttachCaret(feed.Read);
                Check(presenter.Render(held, host.Handle), "H-column-like selection establishes visible native geometry");
                presenter.NotifyViewportChanged();
                Thread.Sleep(ExcelReadScheduler.ViewportGraceMs + 100);
                Check(!presenter.Visible, "scroll notifications with a stale unchanged native caret cannot leave the old column on screen indefinitely");
                presenter.SynchronizeZOrder(host.Handle);
                Check(!presenter.Visible, "Z-order maintenance cannot revive an expired unchanged scroll caret");
                Rectangle next = held.Caret; next.Offset(-120, 0); feed.Set(next);
                Frame expected = held.CopyAt(held.Bounds); expected.Bands[0].Cell.Offset(-120, 0);
                Check(AwaitMatch(presenter, expected) < 150, "new native scroll coordinates restore the translated column promptly");
                expected.Caret = next; expected.ViewportRevision = presenter.ViewportRevision;
                Check(presenter.Render(expected, host.Handle), "an authoritative current viewport ends the scroll wait");
                int paints = presenter.PaintCount; Thread.Sleep(350);
                Check(presenter.Visible && presenter.PaintCount == paints, "stopping a confirmed scroll keeps the highlight stable without further expiry");
            }
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(delegate { Interlocked.Increment(ref originRequests); }, false))
            {
                Feed feed = new Feed(); presenter.AttachCaret(feed.Read);
                Frame offscreen = new Frame { Bounds = Native.ClientBounds(host.Handle), Dpi = WindowEvents.Dpi(host.Handle),
                    ViewportProjection = true };
                offscreen.PaneClips.Add(new Rectangle(20, 20, 460, 300));
                offscreen.Bands.Add(new Band(offscreen.PaneClips[0], new Rectangle(-100, 100, 60, 20)));
                Check(presenter.Render(offscreen, host.Handle), "an initially offscreen selection can establish a frame without a native anchor");
                Frame returned = offscreen.CopyAt(offscreen.Bounds); returned.Bands[0].Cell = new Rectangle(100, 100, 60, 20);
                feed.Set(new Rectangle(100, 100, 61, 21));
                Check(presenter.Render(returned, host.Handle), "returning pane geometry commits even when its source had no native anchor");
                int requests = originRequests, paints = presenter.PaintCount;
                Thread.Sleep(450);
                Check(presenter.Visible && presenter.HideCount == 0 && originRequests == requests,
                    "stopping after an offscreen selection returns does not restart projection requests or hide the cross");
                returned.SelectionRevision++; returned.InputRevision++;
                Check(presenter.Render(returned, host.Handle) && presenter.PaintCount == paints,
                    "new frame metadata commits without repainting identical highlight pixels");
                feed.Set(new Rectangle(180, 100, 61, 21));
                Frame navigation = returned.CopyAt(returned.Bounds); navigation.Bands[0].Cell = new Rectangle(180, 100, 60, 20);
                Check(AwaitMatch(presenter, navigation) < 150,
                    "the recovered native anchor still follows subsequent cell navigation");
            }
        }
    }
}
