using System;
using System.Drawing;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Canvas
{
    /// <summary>
    /// The window that takes the drag for a box selection.
    ///
    /// It cannot also BE the marquee. A window that is hit-tested has to be opaque
    /// enough to be a window -- PanOverlay found 2% is the floor, and a fully
    /// transparent layered window is not reliably hit-tested at all. Opacity applies to
    /// the WHOLE form, so anything painted on this one is 2% visible too, which is to
    /// say invisible. TransparencyKey does not rescue it either: a keyed-out region
    /// stops being hit-tested, which is the one thing this window exists to do.
    ///
    /// So the visible rectangle is Marquee, below, in windows of its own.
    /// </summary>
    internal class BoxOverlay : Form
    {
        private const int WsExNoActivate = 0x08000000;
        private const int WsExToolWindow = 0x00000080;

        /// <summary>Raised when the button goes down, with the screen point.</summary>
        internal event Action<Point> Started;

        /// <summary>Raised on each move, with the rectangle from the press to here.</summary>
        internal event Action<Rectangle> Dragged;

        /// <summary>Raised on release, with the final rectangle.</summary>
        internal event Action<Rectangle> Finished;

        private bool _dragging;
        private Point _origin;

        internal BoxOverlay()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            TopMost = true;
            AllowTransparency = true;
            Opacity = 0.02;
            BackColor = Color.Black;
            Cursor = Cursors.Cross;
        }

        /// <summary>Keeps PowerPoint the active window when this appears over it.</summary>
        protected override bool ShowWithoutActivation { get { return true; } }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= WsExNoActivate | WsExToolWindow;
                return cp;
            }
        }

        /// <summary>The rectangle between two screen points, whichever way round they are.</summary>
        internal static Rectangle Between(Point a, Point b)
        {
            return Rectangle.FromLTRB(Math.Min(a.X, b.X), Math.Min(a.Y, b.Y),
                                      Math.Max(a.X, b.X), Math.Max(a.Y, b.Y));
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            _dragging = true;
            _origin = PointToScreen(e.Location);
            Capture = true;
            var started = Started;
            if (started != null) started(_origin);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (!_dragging) return;
            var dragged = Dragged;
            if (dragged != null) dragged(Between(_origin, PointToScreen(e.Location)));
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (!_dragging) return;
            _dragging = false;
            Capture = false;
            var finished = Finished;
            if (finished != null) finished(Between(_origin, PointToScreen(e.Location)));
        }

        internal bool Dragging { get { return _dragging; } }

        internal void Stop()
        {
            _dragging = false;
            Capture = false;
        }
    }

    /// <summary>
    /// One pane of the marquee: a click-through window of a single color, shaped by
    /// its Region. WS_EX_TRANSPARENT lets every mouse message fall through it to the
    /// capture window underneath, so neither of these ever has to be hit-tested.
    /// </summary>
    internal class MarqueePane : Form
    {
        private const int WsExNoActivate = 0x08000000;
        private const int WsExToolWindow = 0x00000080;
        private const int WsExTransparent = 0x00000020;

        internal MarqueePane(Color color, double opacity)
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            TopMost = true;
            BackColor = color;
            if (opacity < 1)
            {
                AllowTransparency = true;
                Opacity = opacity;
            }
        }

        protected override bool ShowWithoutActivation { get { return true; } }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= WsExNoActivate | WsExToolWindow | WsExTransparent;
                return cp;
            }
        }

        /// <summary>Moves the window and reshapes it, disposing the region it replaces.</summary>
        internal void Shape(Rectangle screen, Region region)
        {
            Bounds = screen;
            Region old = Region;
            Region = region;
            if (old != null) old.Dispose();
        }
    }

    /// <summary>
    /// The rectangle you can see while dragging: a shaded interior with a crisp border,
    /// the way PowerPoint draws its own.
    ///
    /// TWO WINDOWS, AND THEY DO NOT OVERLAP. Opacity is a property of a whole form, so
    /// one window cannot hold a 20% fill and a solid edge at the same time -- the edge
    /// would be 20% too, which is the faint single line this replaced. Per-pixel alpha
    /// through UpdateLayeredWindow could do it in one window, at the cost of painting
    /// the bitmap by hand.
    ///
    /// Instead the fill window is shaped to the INTERIOR and the border window to the
    /// RING, so the two are disjoint. Nothing is drawn twice, neither tints the other,
    /// and their z-order stops mattering -- which is worth having, because both are
    /// topmost and the order of topmost windows is not something to depend on.
    /// </summary>
    internal sealed class Marquee : IDisposable
    {
        private const int Thickness = 1;

        /// <summary>
        /// Below this there is no interior left to shade, and a one or two pixel
        /// rectangle reads better as a plain outline.
        /// </summary>
        private const int SmallestWithFill = 2 * Thickness + 2;

        private readonly MarqueePane _fill;
        private readonly MarqueePane _border;

        internal Marquee()
        {
            // Neutral and mid-toned on purpose: a gray this light disappears on a white
            // slide and a dark one disappears on the canvas, so the shade has to sit
            // between the two and lean on opacity rather than color.
            _fill = new MarqueePane(Color.FromArgb(120, 140, 170), 0.28);
            _border = new MarqueePane(Color.FromArgb(70, 70, 70), 1);
        }

        /// <summary>Puts the marquee round this screen rectangle.</summary>
        internal void Frame(Rectangle screen)
        {
            if (screen.Width < 2 * Thickness + 1 || screen.Height < 2 * Thickness + 1)
            {
                Hide();
                return;
            }

            var outer = new Rectangle(0, 0, screen.Width, screen.Height);
            var inner = Rectangle.Inflate(outer, -Thickness, -Thickness);

            var ring = new Region(outer);
            ring.Exclude(inner);
            _border.Shape(screen, ring);
            if (!_border.Visible) _border.Show();

            if (screen.Width >= SmallestWithFill && screen.Height >= SmallestWithFill)
            {
                _fill.Shape(screen, new Region(inner));
                if (!_fill.Visible) _fill.Show();
            }
            else if (_fill.Visible) _fill.Hide();
        }

        /// <summary>
        /// Builds both windows now rather than when the gesture first fires. See
        /// BoxSelect.Warm for why that matters.
        /// </summary>
        internal void Warm()
        {
            try { IntPtr ignored = _fill.Handle; ignored = _border.Handle; } catch { }
        }

        internal void Hide()
        {
            try { if (_fill.Visible) _fill.Hide(); } catch { }
            try { if (_border.Visible) _border.Hide(); } catch { }
        }

        public void Dispose()
        {
            try { _fill.Dispose(); } catch { }
            try { _border.Dispose(); } catch { }
        }
    }
}
