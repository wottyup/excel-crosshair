using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal static class DragRenderTests
    {
        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateRectRgn(int left, int top, int right, int bottom);
        [DllImport("gdi32.dll")]
        private static extern bool PtInRegion(IntPtr region, int x, int y);
        [DllImport("user32.dll")]
        private static extern int GetWindowRgn(IntPtr window, IntPtr region);

        private sealed class TestHost : NativeWindow, IDisposable
        {
            internal TestHost()
            {
                CreateParams parameters = new CreateParams { Caption = "Crosshair independent drag regression",
                    Style = unchecked((int)0x80000000), ExStyle = 0x08000000 | 0x80,
                    X = -25000, Y = -25000, Width = 500, Height = 340 };
                CreateHandle(parameters); Native.ShowWindow(Handle, 4);
            }
            public void Dispose() { DestroyHandle(); }
        }
        private sealed class InputFeed
        {
            private readonly object _gate = new object();
            private MouseState _state;
            private readonly IntPtr _root;
            private readonly Point _origin;
            internal InputFeed(IntPtr root, Point origin) { _root = root; _origin = origin; }
            internal MouseState Read() { lock (_gate) return _state; }
            internal void Down(Point local, bool modified = false)
            {
                lock (_gate)
                {
                    _state = new MouseState { Sequence = _state.Sequence + 1, Revision = _state.Revision + 1,
                        Root = _root, Down = true, GridHit = true, Modified = modified, Started = Stopwatch.GetTimestamp(),
                        Start = new Point(_origin.X + local.X, _origin.Y + local.Y), Current = new Point(_origin.X + local.X, _origin.Y + local.Y) };
                }
            }
            internal void Move(Point local) { lock (_gate) _state.Current = new Point(_origin.X + local.X, _origin.Y + local.Y); }
            internal void Up() { lock (_gate) { _state.Down = false; _state.Revision++; } }
        }
        private static void Check(bool condition, string message)
        {
            if (!condition) throw new Exception("FAIL: " + message);
            Console.WriteLine("PASS: " + message);
        }
        private static bool Wait(Func<bool> condition)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (clock.ElapsedMilliseconds < 1200)
            {
                if (condition()) return true;
                Thread.Sleep(4);
            }
            return false;
        }
        private static bool Matches(IntPtr window, Rectangle selected, Rectangle clip)
        {
            if (!Native.IsWindowVisible(window)) return false;
            IntPtr region = CreateRectRgn(0, 0, 0, 0);
            try
            {
                if (GetWindowRgn(window, region) == 0) return false;
                for (int y = 3; y < 340; y += 11)
                    for (int x = 3; x < 500; x += 11)
                    {
                        bool expected = clip.Contains(x, y) && !selected.Contains(x, y)
                            && ((selected.Left <= x && x < selected.Right) || (selected.Top <= y && y < selected.Bottom));
                        if (PtInRegion(region, x, y) != expected) return false;
                    }
                return true;
            }
            finally { Native.DeleteObject(region); }
        }
        private static Rectangle Expected(Point anchor, Point current)
        {
            int left = 20 + Math.Min((anchor.X - 20) / 40, (current.X - 20) / 40) * 40;
            int top = 20 + Math.Min((anchor.Y - 20) / 20, (current.Y - 20) / 20) * 20;
            int right = 60 + Math.Max((anchor.X - 20) / 40, (current.X - 20) / 40) * 40;
            int bottom = 40 + Math.Max((anchor.Y - 20) / 20, (current.Y - 20) / 20) * 20;
            return Rectangle.FromLTRB(left, top, right, bottom);
        }
        internal static void Run()
        {
            using (TestHost host = new TestHost())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false))
            {
                Rectangle bounds = Native.ClientBounds(host.Handle), clip = new Rectangle(20, 20, 440, 300);
                Frame original = new Frame { Bounds = bounds, Dpi = WindowEvents.Dpi(host.Handle) };
                original.Bands.Add(new Band(clip, new Rectangle(20, 20, 40, 20)));
                DragLayout layout = new DragLayout { Bounds = bounds, Dpi = original.Dpi };
                AxisCell[] rows = new AxisCell[15], columns = new AxisCell[11];
                for (int i = 0; i < rows.Length; i++) rows[i] = new AxisCell(i + 1, 20 + i * 20, 40 + i * 20);
                for (int i = 0; i < columns.Length; i++) columns[i] = new AxisCell(i + 1, 20 + i * 40, 60 + i * 40);
                layout.Panes.Add(new PaneLayout { Clip = clip, Rows = rows, Columns = columns });
                InputFeed input = new InputFeed(host.Handle, bounds.Location);
                presenter.AttachInput(input.Read, delegate { return true; });
                Check(presenter.Render(original, host.Handle), "drag renderer accepts the initial coherent frame");
                presenter.UpdateDragLayout(layout, 0);
                int publisher = Thread.CurrentThread.ManagedThreadId;
                Task actor = Task.Run(delegate
                {
                    Check(Thread.CurrentThread.ManagedThreadId != publisher, "drag input actor runs while the publishing thread is blocked");
                    Point anchor = new Point(240, 130);
                    input.Down(anchor); presenter.NotifyInput();
                    Point[] positions = { new Point(420, 290), new Point(300, 170), new Point(100, 70), new Point(380, 90), anchor };
                    long slowest = 0;
                    for (int i = 0; i < positions.Length; i++)
                    {
                        Stopwatch change = Stopwatch.StartNew();
                        input.Move(positions[i]); presenter.NotifyInput();
                        Rectangle expected = Expected(anchor, positions[i]);
                        Check(Wait(delegate { return Matches(presenter.Handle, expected, clip); }),
                            "native drag region follows expansion/shrink/reversal/origin step " + i + " with an empty selected block");
                        slowest = Math.Max(slowest, change.ElapsedMilliseconds);
                    }
                    Check(slowest < 200, "blocked-publisher drag updates reach the native region within 200ms (slowest sample=" + slowest + "ms)");
                    long beforeBurst = presenter.DragFrameCount;
                    for (int i = 0; i < 500; i++)
                    {
                        input.Move(new Point(35 + (i % 10) * 40, 35 + (i % 14) * 20)); presenter.NotifyInput();
                    }
                    Point final = new Point(340, 230); input.Move(final); presenter.NotifyInput();
                    Rectangle latest = Expected(anchor, final);
                    Check(Wait(delegate { return Matches(presenter.Handle, latest, clip); }), "500 queued mouse updates converge to the newest position without replaying old shapes");
                    Check(presenter.DragFrameCount - beforeBurst < 50, "high-rate mouse input is coalesced into rendered frames");
                    Check(!presenter.Render(original, host.Handle) && Matches(presenter.Handle, latest, clip), "an in-flight COM frame cannot replace the active preview");
                    DragLayout delayedLayout = layout.CopyAt(bounds); delayedLayout.SupportsPreview = false;
                    presenter.UpdateDragLayout(delayedLayout, input.Read().Revision); // Must not replace the in-progress gesture's scene.
                    Thread.Sleep(220);
                    input.Move(new Point(100, 90)); presenter.NotifyInput(); latest = Expected(anchor, new Point(100, 90));
                    Check(Wait(delegate { return Matches(presenter.Handle, latest, clip) && presenter.Previewing; }), "a held gesture continues past the old asynchronous-button timeout");
                    input.Up(); presenter.NotifyInput();
                    Check(Wait(delegate { return presenter.AwaitingCommit && !presenter.Previewing; }), "release keeps the final preview until a matching real frame arrives");
                    Check(!presenter.Render(original, host.Handle) && Matches(presenter.Handle, latest, clip), "a pre-release COM frame cannot restore stale geometry after release");

                    anchor = new Point(240, 190); input.Down(anchor); input.Move(new Point(360, 270)); presenter.NotifyInput();
                    latest = Expected(anchor, new Point(360, 270));
                    Check(Wait(delegate { return Matches(presenter.Handle, latest, clip); }), "a second gesture starts before the prior COM commit without freezing");
                    input.Move(new Point(80, 50)); presenter.NotifyInput(); latest = Expected(anchor, new Point(80, 50));
                    Check(Wait(delegate { return Matches(presenter.Handle, latest, clip); }), "the next gesture can reverse across its own anchor");
                    input.Up(); input.Down(new Point(400, 270)); input.Move(new Point(200, 90)); presenter.NotifyInput();
                    latest = Expected(new Point(400, 270), new Point(200, 90));
                    Check(Wait(delegate { return Matches(presenter.Handle, latest, clip); }), "a new sequence replaces the old gesture even when its release was coalesced");
                    input.Up(); presenter.NotifyInput();
                    Frame committed = original.CopyAt(bounds); committed.InputRevision = input.Read().Revision;
                    committed.Bands[0].Cell = new Rectangle(60, 40, 240, 120);
                    Check(presenter.Render(committed, host.Handle) && Matches(presenter.Handle, committed.Bands[0].Cell, clip)
                        && !presenter.AwaitingCommit, "only the matching post-release real frame replaces the preview");

                    input.Down(new Point(240, 130), true); input.Move(new Point(360, 230)); presenter.NotifyInput();
                    Check(Wait(delegate { return !presenter.Visible; }), "unsupported modified selection hides a known wrong cross");
                    input.Up(); presenter.NotifyInput(); Thread.Sleep(40); presenter.SynchronizeZOrder(host.Handle);
                    Check(!presenter.Visible && !presenter.Render(committed, host.Handle), "location maintenance and stale commits cannot revive an unsupported selection");
                    committed.InputRevision = input.Read().Revision;
                    Check(presenter.Render(committed, host.Handle), "fresh selection restores the cross after an unsupported gesture");
                    input.Down(new Point(240, 130)); input.Move(new Point(800, 800)); presenter.NotifyInput();
                    Check(Wait(delegate { return !presenter.Visible; }), "leaving the cached viewport clears the stale cross");
                    input.Up(); presenter.NotifyInput(); committed.InputRevision = input.Read().Revision;
                    presenter.Render(committed, host.Handle);
                    presenter.Hide(); input.Down(new Point(240, 130)); input.Move(new Point(360, 230)); presenter.NotifyInput(); Thread.Sleep(45);
                    Check(!presenter.Visible, "pausing cannot be undone by pending drag notifications");
                    input.Up(); presenter.NotifyInput();
                });
                if (!actor.Wait(20000)) throw new TimeoutException("Independent drag regression timed out.");
                Check(actor.IsCompleted, "continuous native-region regression completes without publisher message pumping or COM reads");
            }
        }
    }
}
