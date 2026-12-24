using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>One stop, as the pane holds it. Position is 0 to 1, the way PowerPoint does.</summary>
    internal class GradientStopInfo
    {
        internal double Position;
        internal Color Rgb;
        internal double Transparency;   // 0 to 1

        /// <summary>
        /// Which GradientStops.Item this is, 1-based, or 0 for one PowerPoint has not been
        /// given yet.
        ///
        /// PowerPoint KEEPS STOPS IN THE ORDER THEY WERE ADDED, NOT ALONG THE GRADIENT
        /// (measured 2026-12-24: a stop appended at 0.5 is item 3 of 3). The bar draws them
        /// in order of position, so its own index is not the item to write to.
        /// </summary>
        internal int Item;

        internal GradientStopInfo Copy()
        {
            return new GradientStopInfo
                { Position = Position, Rgb = Rgb, Transparency = Transparency, Item = Item };
        }

        /// <summary>Along the gradient, and by item where two stops share a position.</summary>
        internal static int Compare(GradientStopInfo a, GradientStopInfo b)
        {
            int order = a.Position.CompareTo(b.Position);
            return order != 0 ? order : a.Item.CompareTo(b.Item);
        }
    }

    /// <summary>
    /// The gradient and its stops, drawn and draggable.
    ///
    /// Everything about a gradient is spatial -- which color is where, how far along the
    /// change happens -- so a list of numbered rows is the wrong shape for it. This shows
    /// the gradient itself with the stops sitting under the point they control.
    ///
    /// It knows nothing about PowerPoint. The section reads the stops out, hands them here,
    /// and writes back whatever comes out, which is what makes the dragging testable
    /// without a deck open.
    /// </summary>
    internal class GradientBar : Control
    {
        private const int BarHeight = 22;
        private const int HandleWidth = 11;
        private const int HandleHeight = 14;
        private const int Side = 7;         // room for half a handle at each end

        private readonly List<GradientStopInfo> _stops = new List<GradientStopInfo>();
        private PaneTheme _theme;
        private int _selected;
        private int _dragging = -1;
        private int _hot = -1;

        /// <summary>A stop moved. Raised as it is dragged, and again when it is let go.</summary>
        internal event Action<GradientBar> Moved;

        /// <summary>A different stop is now selected.</summary>
        internal event Action<GradientBar> Selected;

        /// <summary>A stop was added; it is in <see cref="Stops"/> and has no Item yet.</summary>
        internal event Action<GradientBar, GradientStopInfo> Added;

        /// <summary>A stop was taken away, and has already left <see cref="Stops"/>.</summary>
        internal event Action<GradientBar, GradientStopInfo> Removed;

        /// <summary>PowerPoint refuses a gradient with fewer than two stops.</summary>
        internal const int FewestStops = 2;

        /// <summary>PowerPoint's own limit on how many one gradient holds.</summary>
        internal const int MostStops = 10;

        /// <summary>
        /// How far below the bar a stop is dragged before letting go removes it -- the
        /// gesture PowerPoint's own gradient bar uses, so it is already in people's hands.
        /// </summary>
        private const int PullOff = 24;
        private bool _pulledOff;

        /// <summary>True while a stop is held, when replacing the stops would drop it.</summary>
        internal bool Dragging { get { return _dragging >= 0; } }

        internal GradientBar(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Size = new Size(240, BarHeight + HandleHeight + 4);
            TabStop = true;
        }

        internal IList<GradientStopInfo> Stops { get { return _stops; } }

        internal int SelectedIndex
        {
            get { return _selected >= 0 && _selected < _stops.Count ? _selected : -1; }
            set { _selected = value; Invalidate(); }
        }

        internal GradientStopInfo SelectedStop
        {
            get { return SelectedIndex >= 0 ? _stops[SelectedIndex] : null; }
        }

        internal void ApplyTheme(PaneTheme theme) { _theme = theme; Invalidate(); }

        /// <summary>Replaces the stops without raising anything.</summary>
        internal void Show(IEnumerable<GradientStopInfo> stops, int selected)
        {
            _stops.Clear();
            foreach (GradientStopInfo stop in stops) _stops.Add(stop.Copy());
            _stops.Sort(GradientStopInfo.Compare);
            _selected = Math.Max(0, Math.Min(selected, _stops.Count - 1));
            Invalidate();
        }

        private Rectangle Bar
        {
            get { return new Rectangle(Side, 0, Math.Max(20, Width - 2 * Side), BarHeight); }
        }

        private int XFor(double position)
        {
            Rectangle bar = Bar;
            return bar.Left + (int)Math.Round(position * bar.Width);
        }

        private double PositionFor(int x)
        {
            Rectangle bar = Bar;
            double value = (double)(x - bar.Left) / Math.Max(1, bar.Width);
            return value < 0 ? 0 : value > 1 ? 1 : value;
        }

        private Rectangle HandleAt(int index)
        {
            int x = XFor(_stops[index].Position);
            return new Rectangle(x - HandleWidth / 2, BarHeight + 2, HandleWidth, HandleHeight);
        }

        private int HitHandle(Point where)
        {
            // Backwards, so the one drawn last -- on top -- is the one you grab.
            for (int i = _stops.Count - 1; i >= 0; i--)
            {
                Rectangle handle = HandleAt(i);
                handle.Inflate(3, 3);
                if (handle.Contains(where)) return i;
            }
            return -1;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_dragging >= 0)
            {
                bool off = _stops.Count > FewestStops && e.Y > Height + PullOff;
                if (off != _pulledOff) { _pulledOff = off; Invalidate(); }
                if (off) return;            // about to go, so there is nowhere to move it to
                _stops[_dragging].Position = PositionFor(e.X);
                Invalidate();
                Raise(Moved);
                return;
            }
            int hot = HitHandle(e.Location);
            if (hot != _hot)
            {
                _hot = hot;
                Cursor = hot >= 0 ? Cursors.SizeWE : Cursors.Default;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            if (_hot >= 0) { _hot = -1; Cursor = Cursors.Default; Invalidate(); }
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (!Enabled) return;
            Focus();

            int hit = HitHandle(e.Location);
            if (hit >= 0)
            {
                if (hit != _selected) { _selected = hit; Raise(Selected); }
                _dragging = hit;
                Capture = true;
                Invalidate();
                return;
            }

            // Clicking the bar itself adds a stop there, taking the color the gradient
            // already shows at that point -- so adding one never changes how it looks.
            if (e.Button == MouseButtons.Left && Bar.Contains(e.Location))
                AddAt(PositionFor(e.X));
        }

        /// <summary>Adds a stop that changes nothing about how the gradient looks, and picks it.</summary>
        internal void AddAt(double position)
        {
            if (_stops.Count == 0 || _stops.Count >= MostStops) return;
            var stop = new GradientStopInfo
            {
                Position = position,
                Rgb = ColorAt(position),
                Transparency = TransparencyAt(position)
            };
            _stops.Add(stop);
            _stops.Sort(GradientStopInfo.Compare);
            _selected = _stops.IndexOf(stop);
            Invalidate();
            var added = Added;
            if (added != null) added(this, stop);
        }

        /// <summary>
        /// Adds one for the button, which has no place to point at: half way along the
        /// widest gap, where a new handle has the most room and lands on no other.
        /// </summary>
        internal void AddInWidestGap()
        {
            double at = 0.5, widest = -1;
            for (int i = 1; i < _stops.Count; i++)
            {
                double gap = _stops[i].Position - _stops[i - 1].Position;
                if (gap <= widest) continue;
                widest = gap;
                at = _stops[i - 1].Position + gap / 2;
            }
            AddAt(at);
        }

        /// <summary>Takes away the stop that is picked, unless that would leave too few.</summary>
        internal void RemoveSelected()
        {
            GradientStopInfo stop = SelectedStop;
            if (stop == null || _stops.Count <= FewestStops) return;
            _stops.Remove(stop);
            _selected = Math.Min(_selected, _stops.Count - 1);
            Invalidate();
            var removed = Removed;
            if (removed != null) removed(this, stop);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (_dragging < 0) return;
            _dragging = -1;
            Capture = false;
            if (_pulledOff) { _pulledOff = false; RemoveSelected(); return; }
            // Dragging past a neighbor reorders them, which only matters when the drag ends.
            GradientStopInfo kept = SelectedStop;
            _stops.Sort(GradientStopInfo.Compare);
            _selected = _stops.IndexOf(kept);
            Invalidate();
            Raise(Moved);
        }

        protected override bool IsInputKey(Keys key)
        {
            return key == Keys.Delete || key == Keys.Left || key == Keys.Right || base.IsInputKey(key);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            // PowerPoint will not accept fewer than two stops, so the last two are safe.
            if (e.KeyCode == Keys.Delete)
            {
                RemoveSelected();
                e.Handled = true;
            }
            else if ((e.KeyCode == Keys.Left || e.KeyCode == Keys.Right) && SelectedIndex >= 0)
            {
                double step = e.Control ? 0.1 : 0.01;
                GradientStopInfo stop = _stops[_selected];
                stop.Position = Math.Max(0, Math.Min(1, stop.Position + (e.KeyCode == Keys.Right ? step : -step)));
                Invalidate();
                Raise(Moved);
                e.Handled = true;
            }
        }

        private Color ColorAt(double position)
        {
            if (_stops.Count == 0) return Color.Gray;
            GradientStopInfo before = _stops[0], after = _stops[_stops.Count - 1];
            foreach (GradientStopInfo stop in _stops)
            {
                if (stop.Position <= position && stop.Position >= before.Position) before = stop;
                if (stop.Position >= position && stop.Position <= after.Position) after = stop;
            }
            double span = after.Position - before.Position;
            double t = span <= 0 ? 0 : (position - before.Position) / span;
            return Color.FromArgb(
                (int)(before.Rgb.R + (after.Rgb.R - before.Rgb.R) * t),
                (int)(before.Rgb.G + (after.Rgb.G - before.Rgb.G) * t),
                (int)(before.Rgb.B + (after.Rgb.B - before.Rgb.B) * t));
        }

        private double TransparencyAt(double position)
        {
            if (_stops.Count == 0) return 0;
            // BLENDED, LIKE THE COLOR. It took the nearest stop's value, so the bar drew a
            // fade as two flat halves, and a stop added in the middle of one would have
            // been given one end's transparency and changed how the shape looked.
            GradientStopInfo before = _stops[0], after = _stops[_stops.Count - 1];
            foreach (GradientStopInfo stop in _stops)
            {
                if (stop.Position <= position && stop.Position >= before.Position) before = stop;
                if (stop.Position >= position && stop.Position <= after.Position) after = stop;
            }
            double span = after.Position - before.Position;
            double t = span <= 0 ? 0 : Math.Max(0, Math.Min(1, (position - before.Position) / span));
            return before.Transparency + (after.Transparency - before.Transparency) * t;
        }

        private void Raise(Action<GradientBar> handler)
        {
            if (handler != null) handler(this);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(_theme.Background);

            Rectangle bar = Bar;
            if (bar.Width < 4) return;

            // A chequerboard behind it, so a transparent stop reads as transparent rather
            // than as whatever the pane's background happens to be.
            using (var light = new SolidBrush(GlyphButton.Blend(Color.White, _theme.Background, 0.55f)))
            using (var dark = new SolidBrush(GlyphButton.Blend(Color.Black, _theme.Background, 0.25f)))
                for (int x = bar.Left; x < bar.Right; x += 6)
                    for (int y = bar.Top; y < bar.Bottom; y += 6)
                        g.FillRectangle(((x - bar.Left) / 6 + (y - bar.Top) / 6) % 2 == 0 ? light : dark,
                                        x, y, Math.Min(6, bar.Right - x), Math.Min(6, bar.Bottom - y));

            // Drawn a column at a time rather than with a LinearGradientBrush: the brush
            // takes two colors or a blend, and this has any number of stops each with its
            // own transparency.
            for (int x = bar.Left; x < bar.Right; x++)
            {
                double position = PositionFor(x);
                Color color = ColorAt(position);
                int alpha = (int)Math.Round(255 * (1 - TransparencyAt(position)));
                using (var pen = new Pen(Color.FromArgb(Math.Max(0, Math.Min(255, alpha)), color)))
                    g.DrawLine(pen, x, bar.Top, x, bar.Bottom - 1);
            }

            using (var pen = new Pen(_theme.FieldBorder))
                g.DrawRectangle(pen, bar.Left, bar.Top, bar.Width - 1, bar.Height - 1);

            for (int i = 0; i < _stops.Count; i++)
            {
                Rectangle handle = HandleAt(i);
                bool chosen = i == _selected;
                if (i == _dragging && _pulledOff) continue;     // drawn gone before it is

                // A house shape: the point marks the exact position, the body shows the color.
                var outline = new[]
                {
                    new Point(handle.Left + handle.Width / 2, handle.Top),
                    new Point(handle.Right, handle.Top + 5),
                    new Point(handle.Right, handle.Bottom),
                    new Point(handle.Left, handle.Bottom),
                    new Point(handle.Left, handle.Top + 5)
                };
                using (var fill = new SolidBrush(_stops[i].Rgb))
                using (var pen = new Pen(chosen ? _theme.Accent : (i == _hot ? _theme.Text : _theme.FieldBorder),
                                         chosen ? 2f : 1f))
                {
                    g.FillPolygon(fill, outline);
                    g.DrawPolygon(pen, outline);
                }
            }
        }
    }
}
