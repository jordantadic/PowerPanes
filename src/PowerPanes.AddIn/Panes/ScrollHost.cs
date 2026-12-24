using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// A scrolling area with a thin drawn bar instead of the system one.
    ///
    /// WinForms' AutoScroll gives you the NATIVE scrollbar, and a native scrollbar is
    /// painted by the system theme -- so in Office's dark mode a pale gray slab arrived
    /// down the edge of a dark pane, 17 pixels wide, looking like a control that had
    /// failed to load. There is no way to color it: it is not drawn by this process.
    ///
    /// It was also taking its 17 pixels OUT OF THE ROW LAYOUT, which is why the character
    /// spacing box read "0 p" and the transparency slider lost its last digit -- the
    /// sections were laid out at the full width and then had their right-hand end covered.
    /// </summary>
    internal class ScrollHost : Panel
    {
        private const int BarWidth = 7;

        /// <summary>Put the content in here. Its height is what is scrolled through.</summary>
        internal readonly Panel Content;

        private readonly ThinScrollBar _bar;
        private int _contentHeight;

        /// <summary>
        /// Whether the bar BELONGS on screen, which is not the same question as
        /// _bar.Visible. That property reports EFFECTIVE visibility, so while the pane
        /// itself is not yet shown it answers false whatever the flag says -- and the
        /// width calculation below then never reserved the bar's slot, so no bar ever
        /// appeared and the sections were laid out as though there were none. The same
        /// trap LabeledSection documents, one control along.
        /// </summary>
        private bool _barWanted;

        internal ScrollHost(PaneTheme theme)
        {
            BackColor = theme.Background;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);

            Content = new Panel { BackColor = theme.Background, Location = Point.Empty };
            Controls.Add(Content);

            _bar = new ThinScrollBar(theme) { Width = BarWidth, Visible = false };
            _bar.Scrolled += delegate { Apply(); };
            Controls.Add(_bar);
            _bar.BringToFront();

            MouseWheel += OnWheel;
        }

        internal void ApplyTheme(PaneTheme theme)
        {
            BackColor = Content.BackColor = theme.Background;
            _bar.ApplyTheme(theme);
        }

        /// <summary>How wide the content may be: the whole width, less the bar if it shows.</summary>
        internal int ContentWidth
        {
            get { return Math.Max(40, ClientSize.Width - (_barWanted ? BarWidth : 0)); }
        }

        /// <summary>Tells the host how tall the content has become, after a re-layout.</summary>
        internal void SetContentHeight(int height)
        {
            _contentHeight = Math.Max(0, height);
            Arrange();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            Arrange();
        }

        private void Arrange()
        {
            int viewport = ClientSize.Height;
            bool needed = _contentHeight > viewport;
            _barWanted = needed;
            _bar.Visible = needed;

            _bar.SetBounds(ClientSize.Width - BarWidth, 0, BarWidth, Math.Max(1, viewport));
            _bar.SetRange(_contentHeight, viewport);

            Content.SetBounds(0, -_bar.Value, ContentWidth, Math.Max(viewport, _contentHeight));
        }

        private void Apply()
        {
            Content.Top = -_bar.Value;
        }

        /// <summary>
        /// The wheel, including when the pointer is over a child.
        ///
        /// Children that do not use the wheel pass it up by the ordinary route, so this is
        /// reached from anywhere in the pane -- but a DimField or a slider under the
        /// pointer marks it handled, which is right: the wheel over a number changes the
        /// number, and over everything else it scrolls.
        /// </summary>
        private void OnWheel(object sender, MouseEventArgs e)
        {
            if (!_barWanted || e.Delta == 0) return;
            _bar.Value = _bar.Value - Math.Sign(e.Delta) * 3 * SystemInformation.MouseWheelScrollDelta / 4;
            Apply();
        }

        /// <summary>Scrolls a rectangle of the CONTENT into view, for a row that grows.</summary>
        internal void EnsureVisible(int top, int height)
        {
            if (!_barWanted) return;
            int offset = _bar.Value;
            if (top < offset) _bar.Value = top;
            else if (top + height > offset + ClientSize.Height)
                _bar.Value = top + height - ClientSize.Height;
            Apply();
        }
    }

    /// <summary>
    /// A scrollbar as a thin bar in the pane's own colors: no arrows, no track buttons,
    /// no border. Seven pixels, which is what a bar needs to be grabbable and no more.
    /// </summary>
    internal class ThinScrollBar : Control
    {
        private const int MinThumb = 24;

        private PaneTheme _theme;
        private int _content;
        private int _viewport;
        private int _value;
        private bool _hot;
        private bool _dragging;
        private int _grabOffset;

        internal event Action<ThinScrollBar> Scrolled;

        internal ThinScrollBar(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = theme.Background;
            TabStop = false;
        }

        internal void ApplyTheme(PaneTheme theme)
        {
            _theme = theme;
            BackColor = theme.Background;
            Invalidate();
        }

        internal int Value
        {
            get { return _value; }
            set
            {
                int clamped = Math.Max(0, Math.Min(Max, value));
                if (clamped == _value) return;
                _value = clamped;
                Invalidate();
                var handler = Scrolled;
                if (handler != null) handler(this);
            }
        }

        private int Max { get { return Math.Max(0, _content - _viewport); } }

        internal void SetRange(int content, int viewport)
        {
            _content = content;
            _viewport = viewport;
            if (_value > Max) { _value = Max; Invalidate(); }
        }

        private Rectangle Thumb
        {
            get
            {
                if (_content <= 0 || _viewport <= 0 || Max <= 0) return Rectangle.Empty;
                int track = Height;
                int size = Math.Max(MinThumb, (int)((long)track * _viewport / _content));
                int travel = track - size;
                int top = travel <= 0 ? 0 : (int)((long)travel * _value / Max);
                return new Rectangle(1, top, Math.Max(1, Width - 2), size);
            }
        }

        protected override void OnMouseEnter(EventArgs e) { _hot = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hot = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Rectangle thumb = Thumb;
            if (thumb.IsEmpty) return;
            if (thumb.Contains(e.Location)) _grabOffset = e.Y - thumb.Top;
            else { _grabOffset = thumb.Height / 2; SetFromY(e.Y); }
            _dragging = true;
            Capture = true;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_dragging) SetFromY(e.Y);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            _dragging = false;
            Capture = false;
        }

        private void SetFromY(int y)
        {
            Rectangle thumb = Thumb;
            int travel = Height - thumb.Height;
            if (travel <= 0) return;
            Value = (int)((long)Max * Math.Max(0, Math.Min(travel, y - _grabOffset)) / travel);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(_theme.Background);
            Rectangle thumb = Thumb;
            if (thumb.IsEmpty) return;

            g.SmoothingMode = SmoothingMode.AntiAlias;
            // Faint at rest and plainer when the pointer is near, which is how a modern
            // scrollbar reads: present enough to find, quiet enough to ignore.
            Color ink = GlyphButton.Blend(_theme.Text, _theme.Background,
                                          _dragging ? 0.55f : _hot ? 0.42f : 0.26f);
            using (var brush = new SolidBrush(ink))
            using (var path = Rounded(thumb, Math.Max(1f, (Width - 2) / 2f)))
                g.FillPath(brush, path);
        }

        private static GraphicsPath Rounded(Rectangle r, float radius)
        {
            float d = radius * 2f;
            var path = new GraphicsPath();
            if (d <= 0 || r.Height <= d) { path.AddRectangle(r); return path; }
            path.AddArc(r.Left, r.Top, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Top, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.Left, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }
}
