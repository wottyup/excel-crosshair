using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    internal static class FocusFeatureTests
    {
        [DllImport("user32.dll")] private static extern bool GetLayeredWindowAttributes(IntPtr window, out uint key, out byte alpha, out uint flags);
        [DllImport("user32.dll")] private static extern uint GetGuiResources(IntPtr process, uint flags);

        private sealed class Host : NativeWindow, IDisposable
        {
            internal Host()
            {
                CreateHandle(new CreateParams { Caption = "Crosshair focus feature regression", Style = unchecked((int)0x80000000),
                    ExStyle = 0x08000080, X = -29000, Y = -29000, Width = 480, Height = 320 });
                Native.ShowWindow(Handle, 4);
            }
            public void Dispose() { DestroyHandle(); }
        }
        private sealed class EditingFeed
        {
            private readonly object _sync = new object();
            private Rectangle? _edit;
            internal Rectangle? Read() { lock (_sync) return _edit; }
            internal void Set(Rectangle? edit) { lock (_sync) _edit = edit; }
        }
        private static void Check(bool passed, string description)
        {
            if (!passed) throw new Exception("FAIL: " + description);
            Console.WriteLine("PASS: " + description);
        }
        private static bool Wait(Func<bool> condition)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (clock.ElapsedMilliseconds < 700)
            {
                if (condition()) return true;
                Thread.Sleep(3);
            }
            return false;
        }
        private static Frame Example()
        {
            Frame frame = new Frame { Bounds = new Rectangle(-29000, -29000, 480, 320), Dpi = 96 };
            Rectangle clip = new Rectangle(20, 20, 440, 280);
            frame.PaneClips.Add(clip); frame.Bands.Add(new Band(clip, new Rectangle(150, 100, 100, 60)));
            return frame;
        }
        private static HighlightAppearance Profile(FocusShape shape, FocusStyle style, int thickness = 2,
            bool active = false, bool editing = false, byte alpha = 71)
        { return new HighlightAppearance(Color.FromArgb(55, 129, 144), alpha, shape, style, thickness, active, editing); }
        private static bool Opaque(IntPtr window, byte expected)
        {
            uint key, flags; byte alpha;
            return GetLayeredWindowAttributes(window, out key, out alpha, out flags) && (flags & 2) != 0 && alpha == expected;
        }
        private static void CheckModes()
        {
            Frame frame = Example();
            foreach (FocusShape shape in Enum.GetValues(typeof(FocusShape)))
                foreach (FocusStyle style in Enum.GetValues(typeof(FocusStyle)))
                {
                    HighlightAppearance profile = Profile(shape, style);
                    using (Bitmap bitmap = OverlayWindow.Draw(frame, profile))
                    {
                        int rowY = style == FocusStyle.Line ? 129 : 100;
                        int colX = style == FocusStyle.Line ? 199 : 150;
                        Check((bitmap.GetPixel(30, rowY).A != 0) == (shape != FocusShape.Vertical)
                            && (bitmap.GetPixel(colX, 40).A != 0) == (shape != FocusShape.Horizontal),
                            shape + "/" + style + " uses the requested axes");
                        Check(bitmap.GetPixel(200, 130).A == 0 && bitmap.GetPixel(30, 40).A == 0
                            && bitmap.GetPixel(10, rowY).A == 0 && bitmap.GetPixel(colX, 10).A == 0,
                            shape + "/" + style + " preserves the selected block and worksheet clipping");
                        if (style == FocusStyle.WideStripe)
                            Check((shape == FocusShape.Vertical || (bitmap.GetPixel(30, 120).A == 71 && bitmap.GetPixel(30, 100).A == 255))
                                && (shape == FocusShape.Horizontal || (bitmap.GetPixel(170, 40).A == 71 && bitmap.GetPixel(150, 40).A == 255)),
                                shape + " wide stripe has translucent fill and an opaque one-pixel boundary");
                        else if (style == FocusStyle.Hollow)
                            Check(bitmap.GetPixel(30, 120).A == 0 && bitmap.GetPixel(170, 40).A == 0
                                && (shape == FocusShape.Vertical || bitmap.GetPixel(30, 159).A == 255)
                                && (shape == FocusShape.Horizontal || bitmap.GetPixel(249, 40).A == 255),
                                shape + " hollow style has no interior fill and opaque edges");
                        else
                            Check((shape == FocusShape.Vertical || bitmap.GetPixel(30, 129).A == 255)
                                && (shape == FocusShape.Horizontal || bitmap.GetPixel(199, 40).A == 255),
                                shape + " line style remains opaque regardless of stored transparency");
                    }
                }
            for (int thickness = 1; thickness <= 3; thickness++)
                using (Bitmap bitmap = OverlayWindow.Draw(frame, Profile(FocusShape.Cross, FocusStyle.Line, thickness)))
                {
                    int rows = 0, columns = 0;
                    for (int y = 90; y < 170; y++) if (bitmap.GetPixel(30, y).A != 0) rows++;
                    for (int x = 140; x < 260; x++) if (bitmap.GetPixel(x, 40).A != 0) columns++;
                    Check(rows == thickness && columns == thickness, "line thickness " + thickness + " controls both axes in actual pixels");
                }
            foreach (FocusStyle style in new[] { FocusStyle.WideStripe, FocusStyle.Hollow })
                using (Region thin = OverlayWindow.CreateHighlightRegion(frame, Profile(FocusShape.Cross, style, 1)))
                using (Region thick = OverlayWindow.CreateHighlightRegion(frame, Profile(FocusShape.Cross, style, 3)))
                using (Bitmap bitmap = new Bitmap(1, 1))
                using (Graphics graphics = Graphics.FromImage(bitmap))
                    Check(thin.Equals(thick, graphics), "disabled thickness does not alter " + style + " geometry");
            foreach (byte alpha in new byte[] { 0, 255 })
                using (Bitmap bitmap = OverlayWindow.Draw(frame, Profile(FocusShape.Cross, FocusStyle.WideStripe, alpha: alpha)))
                    Check(bitmap.GetPixel(30, 120).A == alpha && bitmap.GetPixel(30, 100).A == 255,
                        "wide stripe supports fill alpha " + alpha + " while preserving the opaque outline");
        }
        private static void CheckAreas()
        {
            Frame frame = Example(); frame.EditingRegion = new Rectangle(240, 130, 260, 210);
            using (Bitmap plain = OverlayWindow.Draw(frame, Profile(FocusShape.Cross, FocusStyle.WideStripe)))
            using (Bitmap active = OverlayWindow.Draw(frame, Profile(FocusShape.Cross, FocusStyle.WideStripe, active: true, editing: true)))
            using (Bitmap editing = OverlayWindow.Draw(frame, Profile(FocusShape.Cross, FocusStyle.WideStripe, editing: true)))
            {
                Check(plain.GetPixel(200, 130).A == 0 && plain.GetPixel(320, 180).A == 0,
                    "active and editing areas stay unfilled by default");
                Check(active.GetPixel(200, 130).A == 71 && active.GetPixel(320, 180).A == 0,
                    "active-area option fills the selection and takes precedence over editing-area filling");
                Check(editing.GetPixel(320, 180).A == 71 && editing.GetPixel(470, 180).A == 0
                    && editing.GetPixel(320, 310).A == 0 && editing.GetPixel(200, 130).A == 0,
                    "editing-area fill extends within the worksheet and preserves the unfilled selected block");
            }
            foreach (FocusStyle style in new[] { FocusStyle.Hollow, FocusStyle.Line })
                using (Region plain = OverlayWindow.CreateHighlightRegion(frame, Profile(FocusShape.Cross, style)))
                using (Region disabled = OverlayWindow.CreateHighlightRegion(frame, Profile(FocusShape.Cross, style, active: true, editing: true)))
                using (Bitmap bitmap = new Bitmap(1, 1))
                using (Graphics graphics = Graphics.FromImage(bitmap))
                    Check(plain.Equals(disabled, graphics), "stored disabled area options do not alter " + style);
        }
        private static void CheckNative()
        {
            Frame frame = Example(); IntPtr handle, outline;
            using (Host host = new Host())
            using (OverlayWindow window = new OverlayWindow())
            {
                frame.Bounds = Native.ClientBounds(host.Handle);
                window.SetAppearance(Profile(FocusShape.Cross, FocusStyle.WideStripe, alpha: 255));
                window.Render(frame, host.Handle); handle = window.Handle;
                Check(window.OutlineHandle == IntPtr.Zero, "opaque wide stripe needs only one native window");
                HighlightAppearance transparent = Profile(FocusShape.Cross, FocusStyle.WideStripe);
                window.SetAppearance(transparent); outline = window.OutlineHandle;
                Check(outline != IntPtr.Zero && Native.IsWindowVisible(outline) && Opaque(outline, 255) && Opaque(handle, 71)
                    && Native.GetWindow(outline, 4) == handle && Native.GetWindow(handle, 4) == host.Handle,
                    "changing opaque fill to translucent immediately creates its owned opaque outline");
                IntPtr foreground = Native.GetForegroundWindow();
                foreach (FocusShape shape in Enum.GetValues(typeof(FocusShape)))
                    foreach (FocusStyle style in Enum.GetValues(typeof(FocusStyle)))
                    {
                        HighlightAppearance profile = Profile(shape, style);
                        window.SetAppearance(profile);
                        Check(NativeSelectionTests.Matches(handle, frame, 0, profile) && Opaque(handle, profile.EffectiveAlpha),
                            "live native geometry and alpha switch immediately to " + shape + "/" + style);
                    }
                Check(!Native.IsWindow(outline) && Native.GetForegroundWindow() == foreground,
                    "leaving wide stripe releases its outline without changing focus");
                window.SetAppearance(transparent); outline = window.OutlineHandle;
                window.Hide(); window.SetAppearance(Profile(FocusShape.Vertical, FocusStyle.WideStripe, active: true));
                Check(!window.Visible && !Native.IsWindowVisible(outline), "changing options while paused keeps both layers hidden");
                window.Render(frame, host.Handle);
                Check(window.Visible && Native.IsWindowVisible(window.OutlineHandle), "resuming restores both native layers");
                Rectangle moved = frame.Bounds; moved.Offset(45, 27); window.FollowLocation(moved, host.Handle);
                Check(Native.ClientBounds(window.Handle) == moved && Native.ClientBounds(window.OutlineHandle) == moved,
                    "window movement translates fill and outline together");
                uint before = GetGuiResources(Process.GetCurrentProcess().Handle, 0);
                for (int index = 0; index < 90; index++)
                    window.SetAppearance(Profile((FocusShape)(index % 3), (FocusStyle)((index / 3) % 3), 1 + index % 3,
                        index % 2 == 0, index % 2 != 0, (byte)(index % 2 == 0 ? 255 : 35)));
                window.SetAppearance(transparent); outline = window.OutlineHandle;
                Check(GetGuiResources(Process.GetCurrentProcess().Handle, 0) <= before + 2,
                    "repeated native style and opacity changes do not accumulate GDI resources");
            }
            Check(!Native.IsWindow(handle) && !Native.IsWindow(outline), "disposing the focus destroys both native windows");
        }
        private static void CheckEditing()
        {
            EditingFeed feed = new EditingFeed(); int completed = 0;
            using (Host host = new Host())
            using (OverlayPresenter presenter = new OverlayPresenter(null, false, null, delegate { Interlocked.Increment(ref completed); }))
            {
                Frame frame = Example(); frame.Bounds = Native.ClientBounds(host.Handle); frame.Dpi = WindowEvents.Dpi(host.Handle);
                frame.Caret = new Rectangle(150, 100, 101, 61);
                presenter.AttachCaret(delegate { return frame.Caret; });
                presenter.AttachEditingRegion(feed.Read);
                HighlightAppearance profile = Profile(FocusShape.Cross, FocusStyle.WideStripe, editing: true);
                presenter.SetAppearance(profile); Check(presenter.Render(frame, host.Handle), "editing starts from a committed calibrated frame");
                string originalKey = frame.Key;
                Rectangle edit = new Rectangle(frame.Bounds.X + 240, frame.Bounds.Y + 130, 150, 90);
                Frame expected = frame.CopyAt(frame.Bounds); expected.EditingRegion = new Rectangle(240, 130, 150, 90);
                feed.Set(edit); presenter.SynchronizeZOrder(host.Handle);
                Check(Wait(delegate { return presenter.Editing && NativeSelectionTests.Matches(presenter.Handle, expected, 0, profile); }),
                    "editing uses a temporary display region before the edit is committed");
                Check(frame.Key == originalKey && frame.EditingRegion.IsEmpty && !presenter.NativeReady,
                    "editing does not mutate committed selection or advertise its caret as scroll calibration");
                edit.Width = 190; feed.Set(edit); expected.EditingRegion = new Rectangle(240, 130, 190, 90);
                Check(Wait(delegate { return NativeSelectionTests.Matches(presenter.Handle, expected, 0, profile); }),
                    "editing-region expansion follows natively without a new worksheet frame");
                presenter.SetAppearance(Profile(FocusShape.Cross, FocusStyle.WideStripe, active: true, editing: true));
                Check(NativeSelectionTests.Matches(presenter.Handle, frame, 0, Profile(FocusShape.Cross, FocusStyle.WideStripe, active: true)),
                    "changing active-area precedence removes only temporary editing pixels");
                feed.Set(null); presenter.SynchronizeZOrder(host.Handle);
                Check(Wait(delegate { return !presenter.Editing && completed == 1 && !presenter.Visible; }),
                    "ending editing requests one authoritative refresh and removes temporary pixels");
                Thread.Sleep(140); Check(completed == 1, "an ended edit does not repeatedly invalidate the selection");
                presenter.SetAppearance(profile); Check(presenter.Render(frame, host.Handle) && presenter.NativeReady,
                    "a fresh worksheet frame restores calibrated tracking after editing");
                feed.Set(edit); presenter.SynchronizeZOrder(host.Handle); presenter.Hide();
                Check(!presenter.Visible && !presenter.Editing, "pausing during editing hides the highlight and clears fast edit tracking");
                Check(presenter.ResumeEditing() && presenter.Visible && presenter.Editing,
                    "resuming during an existing edit restores native pixels without waiting for COM");
            }
        }
        private static void SaveModes()
        {
            string folder = Environment.GetEnvironmentVariable("CROSSHAIR_FOCUS_PREVIEW_DIR");
            if (String.IsNullOrEmpty(folder)) return;
            Directory.CreateDirectory(folder);
            string path = Path.Combine(folder, "focus-nine-modes.png");
            if (File.Exists(path)) return;
            using (Bitmap sheet = new Bitmap(1050, 840))
            using (Graphics graphics = Graphics.FromImage(sheet))
            using (Font font = new Font("Microsoft YaHei UI", 10))
            using (Pen grid = new Pen(Color.FromArgb(228, 233, 237)))
            {
                graphics.Clear(Color.FromArgb(244, 247, 248));
                int index = 0;
                foreach (FocusStyle style in Enum.GetValues(typeof(FocusStyle)))
                    foreach (FocusShape shape in Enum.GetValues(typeof(FocusShape)))
                    {
                        int x = (index % 3) * 350, y = (index / 3) * 280; index++;
                        graphics.DrawString(shape + " / " + style, font, Brushes.DarkSlateGray, x + 15, y + 8);
                        Rectangle panel = new Rectangle(x + 15, y + 38, 320, 220); graphics.FillRectangle(Brushes.White, panel);
                        for (int col = 0; col <= 8; col++) graphics.DrawLine(grid, panel.X + col * 40, panel.Y, panel.X + col * 40, panel.Bottom);
                        for (int row = 0; row <= 11; row++) graphics.DrawLine(grid, panel.X, panel.Y + row * 20, panel.Right, panel.Y + row * 20);
                        Frame frame = new Frame { Bounds = new Rectangle(0, 0, 320, 220) };
                        frame.Bands.Add(new Band(new Rectangle(0, 0, 320, 220), new Rectangle(120, 80, 80, 60)));
                        using (Bitmap highlight = OverlayWindow.Draw(frame, Profile(shape, style))) graphics.DrawImageUnscaled(highlight, panel.Location);
                    }
                using (FileStream stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write)) sheet.Save(stream, ImageFormat.Png);
            }
        }
        internal static void Run()
        { CheckModes(); CheckAreas(); CheckNative(); CheckEditing(); SaveModes(); }
    }
}
