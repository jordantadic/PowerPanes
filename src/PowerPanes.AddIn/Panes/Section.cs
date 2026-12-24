using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using Microsoft.Win32;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// One collapsible block of the Format pane: a header you click, and a body that folds
    /// away.
    ///
    /// Folding is not decoration. Size, Text Box, Fill and Line together are far taller than
    /// a task pane, and PowerPoint's own Format pane solves that by showing one subject at a
    /// time behind a set of icons -- which costs a click to find out what is even there.
    /// Collapsing keeps every heading in view and lets somebody who only ever adjusts fills
    /// leave the other three shut.
    /// </summary>
    internal class Section : Panel
    {
        /// <summary>
        /// The clickable title bar. Scaled with the buttons, because the header carries one
        /// of them -- the Animations section puts the Animation Pane button here -- and a
        /// 30px glyph in a 26px bar would be cropped top and bottom.
        /// </summary>
        private int HeaderHeight { get { return _theme.S(26); } }
        private const string SettingsKey = @"Software\PowerPanes\Panes";

        private readonly string _name;
        private readonly Control _body;
        private Control _header;
        private ToolTip _titleTip;
        private PaneTheme _theme;
        private bool _expanded;
        private bool _hot;

        /// <summary>Raised when the section folds or unfolds, so the pane can restack.</summary>
        internal event Action<Section> Toggled;

        internal Section(PaneTheme theme, string name, string title, Control body, bool expandedByDefault)
        {
            _theme = theme;
            _name = name;
            _body = body;
            Title = title;

            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = theme.Background;

            _expanded = ReadRemembered(expandedByDefault);
            Controls.Add(_body);
            _body.Visible = _expanded;
        }

        internal string Title { get; private set; }

        /// <summary>
        /// A control that lives in the HEADER, beside the title, and stays on show when
        /// the section is folded away.
        ///
        /// Fill and Line each spent a whole row on what kind they are, and that row is
        /// the first thing folding hides -- so a collapsed Fill section said nothing at
        /// all about the fill. Three little buttons in the header cost no height, because
        /// the header is there either way, and they answer the question from across the
        /// pane.
        /// </summary>
        internal void SetHeader(Control header)
        {
            if (header == null) return;
            _header = header;
            Controls.Add(header);
            header.BringToFront();
            PerformLayout();
        }

        internal Control Body { get { return _body; } }

        /// <summary>
        /// A tooltip on the section's own HEADER, for a title that needs explaining.
        ///
        /// "PowerPause" is a word this add-in invented, so unlike Transition or Animations
        /// it cannot be looked up or guessed -- and the four buttons under it each explain
        /// themselves without explaining what the whole thing is FOR. The owner asked for
        /// this on the title specifically, and the title is the only part of a collapsed
        /// section still on screen.
        ///
        /// IT ATTACHES TO THE SECTION PANEL, which works because the header is the only
        /// part of that panel not covered by a child: the body fills the rest, and every
        /// control in it carries its own tip.
        /// </summary>
        internal void SetTitleTip(string text)
        {
            if (string.IsNullOrEmpty(text)) return;
            if (_titleTip == null) _titleTip = Tips.New(_theme);
            _titleTip.SetToolTip(this, text);
        }

        internal bool Expanded
        {
            get { return _expanded; }
            set
            {
                if (_expanded == value) return;
                _expanded = value;
                _body.Visible = value;
                Remember(value);
                PerformLayout();
                Invalidate();
                var handler = Toggled;
                if (handler != null) handler(this);
            }
        }

        /// <summary>The height this section wants, which is the header plus its body if open.</summary>
        internal int PreferredHeight
        {
            get { return HeaderHeight + (_expanded ? _body.Height : 0); }
        }

        internal void ApplyTheme(PaneTheme theme)
        {
            _theme = theme;
            BackColor = theme.Background;
            Invalidate();
        }

        protected override void OnLayout(LayoutEventArgs e)
        {
            base.OnLayout(e);
            _body.SetBounds(0, HeaderHeight, Width, _body.Height);
            if (_header != null)
                _header.SetBounds(Math.Max(0, Width - _header.Width - 10),
                                  Math.Max(0, (HeaderHeight - _header.Height) / 2),
                                  _header.Width, _header.Height);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            bool hot = e.Y < HeaderHeight;
            if (hot != _hot) { _hot = hot; Cursor = hot ? Cursors.Hand : Cursors.Default; Invalidate(); }
            base.OnMouseMove(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            if (_hot) { _hot = false; Cursor = Cursors.Default; Invalidate(); }
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Y < HeaderHeight) Expanded = !Expanded;
            base.OnMouseDown(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(_theme.Background);

            var header = new Rectangle(0, 0, Width, HeaderHeight);
            if (_hot)
                using (var fill = new SolidBrush(GlyphButton.Blend(_theme.Text, _theme.Background, 0.07f)))
                    g.FillRectangle(fill, header);

            // The chevron points down when the section is open, which is the direction the
            // content went.
            using (var pen = new Pen(_theme.Muted, 1.6f))
            {
                float cx = 13f, cy = HeaderHeight / 2f;
                if (_expanded)
                {
                    g.DrawLine(pen, cx - 4f, cy - 2f, cx, cy + 2.5f);
                    g.DrawLine(pen, cx + 4f, cy - 2f, cx, cy + 2.5f);
                }
                else
                {
                    g.DrawLine(pen, cx - 2f, cy - 4f, cx + 2.5f, cy);
                    g.DrawLine(pen, cx - 2f, cy + 4f, cx + 2.5f, cy);
                }
            }

            // NoPrefix, or "Size & Position" renders as "Size _Position". TextRenderer
            // treats & as an accelerator exactly as a task pane title does -- the same trap
            // twice, in two unrelated APIs, and silent both times.
            int titleRoom = Width - 30 - (_header == null ? 0 : _header.Width + 10);
            TextRenderer.DrawText(g, Title, Font, new Rectangle(24, 0, Math.Max(20, titleRoom), HeaderHeight),
                _theme.Text, TextFormatFlags.VerticalCenter | TextFormatFlags.Left
                             | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);

            using (var rule = new Pen(GlyphButton.Blend(_theme.Text, _theme.Background, 0.18f)))
                g.DrawLine(rule, 8, HeaderHeight - 1, Width - 8, HeaderHeight - 1);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _titleTip != null) { try { _titleTip.Dispose(); } catch { } }
            base.Dispose(disposing);
        }

        // ---- remembering which sections somebody keeps open ----

        private bool ReadRemembered(bool fallback)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(SettingsKey))
                {
                    if (key == null) return fallback;
                    object value = key.GetValue("Section." + _name);
                    if (value == null) return fallback;
                    return Convert.ToInt32(value) != 0;
                }
            }
            catch (Exception ex) { Log.Error("reading the section state", ex); return fallback; }
        }

        private void Remember(bool expanded)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(SettingsKey))
                {
                    if (key != null) key.SetValue("Section." + _name, expanded ? 1 : 0, RegistryValueKind.DWord);
                }
            }
            catch (Exception ex) { Log.Error("remembering the section state", ex); }
        }
    }
}
