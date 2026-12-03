using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;

namespace ExcelCrosshair
{
    // Excel exposes its row/column positions through ordinary scrollbar
    // controls. Read only these messages, with a short timeout, on the render
    // thread; it never calls the Excel object model.
    internal sealed class NativeScrollBars
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct Info { internal uint Size, Mask; internal int Min, Max; internal uint Page; internal int Position, Track; }
        [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW", SetLastError = true)]
        private static extern IntPtr ReadInfo(IntPtr window, uint message, IntPtr unused, ref Info info, uint flags, uint timeout, out IntPtr result);
        internal readonly IntPtr Horizontal, Vertical;
        private readonly IntPtr _root, _grid;
        private readonly bool _horizontalVisible, _verticalVisible;
        private readonly Func<Point?> _read;
        private NativeScrollBars(IntPtr root, IntPtr grid, IntPtr horizontal, IntPtr vertical)
        {
            _root = root; _grid = grid; Horizontal = horizontal; Vertical = vertical;
            _horizontalVisible = Native.IsWindowVisible(horizontal); _verticalVisible = Native.IsWindowVisible(vertical);
        }
        internal NativeScrollBars(Func<Point?> read) { _read = read; }
        internal static NativeScrollBars Find(IntPtr root, IntPtr grid = default(IntPtr))
        {
            if (grid == IntPtr.Zero) grid = Native.FindGrid(root);
            if (grid == IntPtr.Zero) return null;
            IntPtr horizontal = IntPtr.Zero, vertical = IntPtr.Zero;
            Native.EnumChildWindows(grid, delegate(IntPtr window, IntPtr unused)
            {
                if (Native.GetAncestor(window, 1) != grid || Native.ClassName(window) != "NUIScrollbar") return true;
                // Excel retains secondary controls after unfreezing/removing a
                // split. They are hidden and keep old positions. Prefer the
                // visible control; retain the FIRST hidden control only when
                // the user has explicitly hidden that entire scrollbar axis.
                bool isVertical = (Native.GetWindowLong(window, -16) & 1) != 0;
                IntPtr current = isVertical ? vertical : horizontal;
                if (current == IntPtr.Zero || (!Native.IsWindowVisible(current) && Native.IsWindowVisible(window)))
                { if (isVertical) vertical = window; else horizontal = window; }
                return true;
            }, IntPtr.Zero);
            return horizontal != IntPtr.Zero && vertical != IntPtr.Zero ? new NativeScrollBars(root, grid, horizontal, vertical) : null;
        }
        private bool Bound(IntPtr window, bool vertical, bool wasVisible)
        {
            return Native.IsWindow(window) && Native.GetAncestor(window, 1) == _grid && Native.ClassName(window) == "NUIScrollbar"
                && ((Native.GetWindowLong(window, -16) & 1) != 0) == vertical
                && (!wasVisible || Native.IsWindowVisible(window));
        }
        internal bool BindingValid
        {
            get { return _read != null || (Native.GetAncestor(_grid, 2) == _root
                && Bound(Horizontal, false, _horizontalVisible) && Bound(Vertical, true, _verticalVisible)); }
        }
        internal NativeScrollBars Refresh()
        {
            if (_read != null) return this;
            NativeScrollBars latest = Find(_root, _grid);
            return latest != null && latest.Horizontal == Horizontal && latest.Vertical == Vertical
                && latest._horizontalVisible == _horizontalVisible && latest._verticalVisible == _verticalVisible ? this : latest;
        }
        private static bool Position(IntPtr window, out int value)
        {
            value = 0; if (!Native.IsWindow(window)) return false;
            Info info = new Info { Size = (uint)Marshal.SizeOf(typeof(Info)), Mask = 0x17 };
            IntPtr result;
            if (ReadInfo(window, 0xEA, IntPtr.Zero, ref info, 1 | 2 | 0x20, 3, out result) == IntPtr.Zero
                || result == IntPtr.Zero || info.Position < 0) return false;
            value = info.Position + 1; return true;
        }
        internal bool TryRead(out Point cell)
        {
            if (_read != null) { Point? value = _read(); cell = value ?? Point.Empty; return value.HasValue; }
            int column, row; cell = Point.Empty;
            if (!BindingValid) return false;
            if (!Position(Horizontal, out column) || !Position(Vertical, out row)) return false;
            cell = new Point(column, row); return true;
        }
    }

    internal sealed class NativeAxisSpan
    {
        internal readonly int First, Last;
        internal readonly double Points;
        internal NativeAxisSpan(int first, int last, double points) { First = first; Last = last; Points = points; }
        internal static bool Distance(NativeAxisSpan[] spans, int from, int to, out double points)
        {
            points = 0; int at = Math.Min(from, to), end = Math.Max(from, to);
            while (at < end)
            {
                NativeAxisSpan found = null;
                foreach (NativeAxisSpan span in spans) if (span.First <= at && span.Last >= at) { found = span; break; }
                if (found == null) return false;
                int next = Math.Min(end, found.Last + 1); points += (next - at) * found.Points; at = next;
            }
            if (to < from) points = -points;
            return true;
        }
    }

    internal sealed class NativeViewportGeometry
    {
        internal readonly NativeScrollBars Bars;
        internal readonly Point First;
        internal readonly double ScaleX, ScaleY;
        internal readonly NativeAxisSpan[] Columns, Rows;
        internal NativeViewportGeometry(NativeScrollBars bars, Point first, double scaleX, double scaleY, NativeAxisSpan[] columns, NativeAxisSpan[] rows)
        { Bars = bars; First = first; ScaleX = scaleX; ScaleY = scaleY; Columns = columns; Rows = rows; }
        internal NativeViewportGeometry WithMetrics(NativeAxisSpan[] columns, NativeAxisSpan[] rows)
        { return new NativeViewportGeometry(Bars, First, ScaleX, ScaleY, columns, rows); }
        internal Frame Project(Frame basis, Point first, Rectangle bounds)
        {
            if (basis.PartialViewport || basis.PaneClips.Count != 1 || basis.Bounds.Size != bounds.Size) return null;
            double x, y;
            bool horizontalKnown = NativeAxisSpan.Distance(Columns, First.X, first.X, out x);
            bool verticalKnown = NativeAxisSpan.Distance(Rows, First.Y, first.Y, out y);
            foreach (Band band in basis.Bands)
            {
                if (!horizontalKnown && !BeforeViewport(band.LastColumn, first.X)
                    && !(first.X < First.X && band.Cell.Left >= band.Clip.Right)) return null;
                if (!verticalKnown && !BeforeViewport(band.LastRow, first.Y)
                    && !(first.Y < First.Y && band.Cell.Top >= band.Clip.Bottom)) return null;
            }
            int dx = horizontalKnown ? -(int)Math.Round(x * ScaleX) : 0;
            int dy = verticalKnown ? -(int)Math.Round(y * ScaleY) : 0;
            Frame projected = basis.CopyAt(bounds); projected.ViewportProjection = true;
            projected.PartialViewport = !horizontalKnown || !verticalKnown;
            projected.NativeSample = null; // A projected frame is not a new object-model observation.
            foreach (Band band in projected.Bands)
            {
                band.Cell.Offset(dx, dy);
                // Only omit an axis proved outside the viewport. The other
                // axis still follows its measured displacement. Never guess a
                // missing row height/column width or promote this to a basis.
                if (!horizontalKnown) band.Cell.X = BeforeViewport(band.LastColumn, first.X)
                    ? band.Clip.Left - band.Cell.Width - 1 : band.Clip.Right + 1;
                if (!verticalKnown) band.Cell.Y = BeforeViewport(band.LastRow, first.Y)
                    ? band.Clip.Top - band.Cell.Height - 1 : band.Clip.Bottom + 1;
            }
            if (projected.PartialViewport) projected.Caret = Rectangle.Empty;
            else if (!projected.Caret.IsEmpty) projected.Caret.Offset(dx, dy);
            projected.ViewportAnchors.Clear();
            if (!projected.PartialViewport) foreach (ViewportAnchor anchor in basis.ViewportAnchors)
                projected.ViewportAnchors.Add(new ViewportAnchor(anchor.Pane, anchor.X, anchor.Y,
                    new Point(anchor.Origin.X + dx, anchor.Origin.Y + dy), anchor.Clip));
            projected.NativeViewport = new NativeViewportGeometry(Bars, first, ScaleX, ScaleY, Columns, Rows);
            return projected;
        }
        private static bool BeforeViewport(int last, int first) { return last > 0 && last < first; }
        internal Frame RefineWithCaret(Frame basis, Frame coarse, Rectangle caret, int inputRevision)
        {
            if (basis == null || coarse == null || basis.Caret.IsEmpty || coarse.Caret.IsEmpty || caret.IsEmpty
                || Math.Abs(caret.Width - basis.Caret.Width) > 2 || Math.Abs(caret.Height - basis.Caret.Height) > 2) return null;
            int dx = caret.Left - coarse.Caret.Left, dy = caret.Top - coarse.Caret.Top;
            Point first = coarse.NativeViewport.First;
            double width, height;
            // A native cell-number sample cannot describe the fractional offset
            // within its first row/column. Accept only a bounded residual, never
            // use a whole-cell navigation jump as a scroll correction.
            if (dx != 0 && (!NativeAxisSpan.Distance(Columns, first.X, first.X + 1, out width)
                || Math.Abs(dx) >= Math.Ceiling(width * ScaleX))) return null;
            if (dy != 0 && (!NativeAxisSpan.Distance(Rows, first.Y, first.Y + 1, out height)
                || Math.Abs(dy) >= Math.Ceiling(height * ScaleY))) return null;
            Frame precise = NativeSelection.Project(basis, caret, coarse.Bounds, true, false, inputRevision);
            if (precise == null) return null;
            precise.ViewportProjection = true; precise.NativeViewport = coarse.NativeViewport;
            return precise;
        }
    }

    // Captured only after a coherent worksheet read. A notification counter can
    // change without changing these observed positions (for example, a wheel
    // message at the edge of a sheet). Never manufacture this proof from a
    // projected rectangle or a pre-read scrollbar position.
    internal sealed class NativeViewportSample
    {
        internal readonly Point First;
        internal readonly Rectangle Caret;
        private readonly string _pixels;
        private readonly int _zoom;
        internal NativeViewportSample(Point first, Rectangle caret, Frame frame)
        { First = first; Caret = caret; _pixels = frame.VisualKey; _zoom = frame.Zoom; }
        internal bool Matches(Point first, Rectangle caret) { return first == First && caret == Caret; }
        internal bool Describes(Frame frame) { return _zoom == frame.Zoom && _pixels == frame.VisualKey; }
    }

    internal static class NativeSelection
    {
        internal static Rectangle Read(IntPtr grid)
        {
            uint process;
            MouseNative.GuiInfo info = new MouseNative.GuiInfo { Size = (uint)Marshal.SizeOf(typeof(MouseNative.GuiInfo)) };
            return MouseNative.GetGUIThreadInfo(Native.GetWindowThreadProcessId(grid, out process), ref info)
                ? From(info, grid) : Rectangle.Empty;
        }
        internal static Rectangle From(MouseNative.GuiInfo info, IntPtr grid)
        {
            if (info.Caret != grid || (info.Flags & 0x1E) != 0 || Native.ClassName(info.Focus) == "EXCEL6") return Rectangle.Empty;
            Rectangle rect = Rectangle.FromLTRB(info.CaretBounds.Left, info.CaretBounds.Top, info.CaretBounds.Right, info.CaretBounds.Bottom);
            return rect.Width > 1 && rect.Height > 1 ? rect : Rectangle.Empty;
        }
        private static bool Near(int a, int b) { return Math.Abs(a - b) <= 2; }
        internal static bool MatchesCalibration(Frame frame, Rectangle caret)
        {
            if (frame == null || caret.IsEmpty || frame.PaneClips.Count != 1) return false;
            Rectangle expected = frame.Caret;
            if (expected.IsEmpty)
            {
                // An initial offscreen single cell can recover its native anchor.
                // A larger selection does not identify which cell is active;
                // leave that anchor for the full selection reader to establish.
                if (frame.Bands.Count != 1) return false;
                expected = frame.Bands[0].Cell;
                expected.Width++; expected.Height++;
            }
            return Near(expected.Left, caret.Left) && Near(expected.Top, caret.Top)
                && Near(expected.Right, caret.Right) && Near(expected.Bottom, caret.Bottom);
        }
        internal static bool IsSingleCell(Frame frame)
        {
            if (frame == null || frame.Caret.IsEmpty || frame.Bands.Count != 1 || frame.PaneClips.Count != 1) return false;
            Rectangle cell = frame.Bands[0].Cell, caret = frame.Caret;
            return Near(cell.Left, caret.Left) && Near(cell.Top, caret.Top)
                && Near(cell.Right, caret.Right - 1) && Near(cell.Bottom, caret.Bottom - 1);
        }
        internal static Frame Project(Frame basis, Rectangle caret, Rectangle bounds, bool scrolling, bool plainClick, int inputRevision)
        {
            if (basis == null || caret.IsEmpty || basis.PaneClips.Count != 1
                || basis.Bounds.Size != bounds.Size) return null;
            if (basis.Caret.IsEmpty)
            {
                // A selection read can start while the active cell is offscreen.
                // When that same single cell returns, its native rectangle is
                // direct position evidence even if width/height caches are cold.
                if (!scrolling || basis.Bands.Count != 1) return null;
                Band band = basis.Bands[0];
                if (band.FirstColumn <= 0 || band.FirstColumn != band.LastColumn
                    || band.FirstRow <= 0 || band.FirstRow != band.LastRow
                    || !Near(band.Cell.Width, caret.Width - 1) || !Near(band.Cell.Height, caret.Height - 1)) return null;
                Frame recovered = basis.CopyAt(bounds); recovered.NativeSample = null;
                recovered.Bands[0].Cell = new Rectangle(caret.X, caret.Y, caret.Width - 1, caret.Height - 1);
                recovered.Caret = caret; recovered.InputRevision = inputRevision;
                return recovered;
            }
            Frame projected = basis.CopyAt(bounds);
            projected.NativeSample = null;
            if (scrolling)
            {
                // A caret describes the active cell, not the whole RangeSelection.
                // Translation preserves every confirmed selected area when scrolling.
                if (!Near(caret.Width, basis.Caret.Width) || !Near(caret.Height, basis.Caret.Height)) return null;
                int dx = caret.X - basis.Caret.X, dy = caret.Y - basis.Caret.Y;
                foreach (Band band in projected.Bands) band.Cell.Offset(dx, dy);
            }
            else
            {
                if (!plainClick && !IsSingleCell(basis)) return null;
                projected.Bands.Clear();
                projected.Bands.Add(new Band(basis.PaneClips[0], new Rectangle(caret.X, caret.Y, caret.Width - 1, caret.Height - 1)));
            }
            projected.Caret = caret; projected.InputRevision = inputRevision;
            return projected;
        }
    }
}
