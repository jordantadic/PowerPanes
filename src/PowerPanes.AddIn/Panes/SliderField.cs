using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// A percentage, as a track you can drag and a number you can type.
    ///
    /// Transparency is the one value in this pane that is genuinely better dragged than
    /// typed -- nobody knows they want 37%, they want "a bit more" -- so unlike the
    /// dimensions it keeps a slider. The number is still editable, because "exactly 50"
    /// does come up.
    /// </summary>
    internal class SliderField : Panel
    {
        private const int TrackHeight = 4;
        private const int ThumbRadius = 6;
        private const int NumberWidth = 46;

        private readonly TextBox _box;
        private PaneTheme _theme;
        private double _value;
        private bool _dragging;
        private bool _blank;
        private int _lastLive;

        /// <summary>Milliseconds between writes while the thumb is moving.</summary>
        private const int LiveEveryMs = 40;

        /// <summary>Raised when the value has settled: a release, a typed value, or a wheel.</summary>
        internal event Action<SliderField> Committed;

        internal SliderField(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Size = new Size(180, 22);

            _box = new TextBox
            {
                BorderStyle = BorderStyle.None,
                TextAlign = HorizontalAlignment.Center,
                BackColor = theme.FieldBack,
                ForeColor = theme.Text,
                Font = new Font("Segoe UI", 9f)
            };
            Controls.Add(_box);
            _box.KeyDown += OnKeyDown;
            _box.Enter += delegate { _box.SelectAll(); };
            _box.Leave += delegate { Accept(); };
            _box.MouseWheel += OnWheel;
            MouseWheel += OnWheel;

            LayoutBox();
        }

        /// <summary>Percent, 0 to 100. Blank when the shapes disagree.</summary>
        internal double Value
        {
            get { return _value; }
            set
            {
                // Never while somebody is working the control. The pane re-reads the shape
                // several times a second, and the shape does not change until the drag ends
                // -- so every poll was yanking the thumb back to where it started, which
                // reads as the slider snapping to one value and refusing to leave it.
                if (_dragging || _box.Focused) return;
                _value = Clamp(value);
                _blank = false;
                if (!_box.Focused) _box.Text = Shown();
                Invalidate();
            }
        }

        internal void ShowMixed()
        {
            _blank = true;
            if (!_box.Focused) _box.Text = string.Empty;
            Invalidate();
        }

        internal void SetEnabled(bool enabled)
        {
            _box.Enabled = enabled;
            _box.ForeColor = enabled ? _theme.Text : _theme.Muted;
            Enabled = enabled;
            Invalidate();
        }

        internal void ApplyTheme(PaneTheme theme)
        {
            _theme = theme;
            _box.BackColor = theme.FieldBack;
            _box.ForeColor = _box.Enabled ? theme.Text : theme.Muted;
            Invalidate();
        }

        private string Shown()
        {
            return Math.Round(_value).ToString("0", CultureInfo.CurrentCulture) + "%";
        }

        private static double Clamp(double value)
        {
            return value < 0 ? 0 : value > 100 ? 100 : value;
        }

        protected override void OnResize(EventArgs e) { base.OnResize(e); LayoutBox(); }

        private void LayoutBox()
        {
            if (_box == null) return;
            int h = _box.PreferredHeight;
            _box.SetBounds(Width - NumberWidth + 4, Math.Max(0, (Height - h) / 2), NumberWidth - 8, h);
        }

        private Rectangle Track
        {
            get { return new Rectangle(ThumbRadius, Height / 2 - TrackHeight / 2,
                                       Math.Max(10, Width - NumberWidth - 2 * ThumbRadius - 6), TrackHeight); }
        }

        private void SetFromX(int x)
        {
            Rectangle track = Track;
            double fraction = (double)(x - track.Left) / Math.Max(1, track.Width);
            _value = Clamp(fraction * 100.0);
            _blank = false;
            _box.Text = Shown();
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (!Enabled || e.X > Width - NumberWidth) return;
            _dragging = true;
            Capture = true;
            SetFromX(e.X);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (!_dragging) return;
            SetFromX(e.X);

            // Report WHILE dragging, not only on release. A transparency that only
            // arrives at the end is a guess followed by a reveal; PowerPoint's own
            // slider redraws the shape as it moves, and that is the whole reason to
            // drag rather than type. Throttled, because each one is a COM write and a
            // repaint of the slide: a mouse reports about 125 moves a second and
            // PowerPoint cannot keep up with that.
            int now = Environment.TickCount;
            if (now - _lastLive < LiveEveryMs) return;
            _lastLive = now;
            Raise();
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (!_dragging) return;
            _dragging = false;
            Capture = false;
            Raise();
        }

        private void OnWheel(object sender, MouseEventArgs e)
        {
            if (!Enabled || e.Delta == 0) return;
            // ONE notch has to mean ONE step. A wheel message the text box does not use
            // is passed to its parent by the default window procedure, so this control
            // saw every notch twice -- once from the box and once from the panel -- and
            // silently doubled every step. Marking it handled stops the forwarding.
            var handled = e as HandledMouseEventArgs;
            if (handled != null) handled.Handled = true;
            double step = (Control.ModifierKeys & Keys.Control) != 0 ? 10 : 1;
            _value = Clamp(_value + (e.Delta > 0 ? step : -step));
            _blank = false;
            _box.Text = Shown();
            Invalidate();
            Raise();
        }

        private void OnKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Return) { Accept(); e.Handled = e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Escape) { _box.Text = Shown(); e.Handled = e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Up || e.KeyCode == Keys.Down)
            {
                double step = e.Control ? 10 : 1;
                _value = Clamp(_value + (e.KeyCode == Keys.Up ? step : -step));
                _blank = false;
                _box.Text = Shown();
                Invalidate();
                Raise();
                e.Handled = e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.A && e.Control) { _box.SelectAll(); e.Handled = e.SuppressKeyPress = true; }
        }

        private void Accept()
        {
            double typed;
            string text = (_box.Text ?? string.Empty).Trim().TrimEnd('%').Trim();
            if (double.TryParse(text, NumberStyles.Float, CultureInfo.CurrentCulture, out typed)
                || double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out typed))
            {
                _value = Clamp(typed);
                _blank = false;
                _box.Text = Shown();
                Invalidate();
                Raise();
            }
            else _box.Text = _blank ? string.Empty : Shown();
        }

        private void Raise()
        {
            var handler = Committed;
            if (handler != null) handler(this);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(_theme.Background);

            Rectangle track = Track;
            Color dim = Enabled ? _theme.FieldBorder : GlyphButton.Blend(_theme.FieldBorder, _theme.Background, 0.5f);
            Color live = Enabled ? _theme.Accent : _theme.Muted;

            using (var rest = new SolidBrush(dim))
                g.FillRectangle(rest, track);

            if (!_blank)
            {
                int filled = (int)Math.Round(track.Width * _value / 100.0);
                using (var done = new SolidBrush(live))
                    g.FillRectangle(done, track.Left, track.Top, filled, track.Height);

                var thumb = new Rectangle(track.Left + filled - ThumbRadius, Height / 2 - ThumbRadius,
                                          ThumbRadius * 2, ThumbRadius * 2);
                using (var fill = new SolidBrush(_theme.Background))
                using (var pen = new Pen(live, 2f))
                {
                    g.FillEllipse(fill, thumb);
                    g.DrawEllipse(pen, thumb);
                }
            }

            var box = new Rectangle(Width - NumberWidth, Height / 2 - 10, NumberWidth - 1, 20);
            using (var fill = new SolidBrush(_theme.FieldBack))
            using (var pen = new Pen(_theme.FieldBorder))
            {
                g.FillRectangle(fill, box);
                g.DrawRectangle(pen, box);
            }
        }
    }
}
