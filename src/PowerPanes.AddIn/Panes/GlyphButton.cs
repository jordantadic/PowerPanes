using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    internal enum Glyph
    {
        LockClosed,
        LockOpen,
        TextTop,
        TextMiddle,
        TextBottom
    }

    /// <summary>
    /// A small square toggle carrying a drawn symbol rather than a word. Drawn rather than
    /// taken from an icon set so it stays sharp at any scaling and follows the theme -- and
    /// so the add-in ships nothing it would have to be licensed to ship.
    /// </summary>
    internal class GlyphButton : Control
    {
        private PaneTheme _theme;
        private bool _checked;
        private bool _hot;

        internal event Action<GlyphButton> Toggled;

        internal Glyph Symbol;
        internal Glyph CheckedSymbol;
        internal bool HasCheckedSymbol;

        /// <summary>Color to use when checked, where the theme's accent is not the right one.</summary>
        internal Color CheckedInk = Color.Empty;

        internal GlyphButton(PaneTheme theme, Glyph symbol)
        {
            _theme = theme;
            Symbol = symbol;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint
                     | ControlStyles.SupportsTransparentBackColor, true);
            Size = new Size(24, 24);
            BackColor = Color.Transparent;
            TabStop = false;
        }

        internal bool Checked
        {
            get { return _checked; }
            set { _checked = value; Invalidate(); }
        }

        internal void ApplyTheme(PaneTheme theme) { _theme = theme; Invalidate(); }

        protected override void OnMouseEnter(EventArgs e) { _hot = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hot = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnClick(EventArgs e)
        {
            base.OnClick(e);
            _checked = !_checked;
            Invalidate();
            var handler = Toggled;
            if (handler != null) handler(this);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            Color accent = CheckedInk.IsEmpty ? _theme.Accent : CheckedInk;
            var box = new Rectangle(0, 0, Width - 1, Height - 1);
            if (_checked || _hot)
            {
                using (var fill = new SolidBrush(_checked ? Blend(accent, _theme.Background, 0.22f)
                                                          : Blend(_theme.Text, _theme.Background, 0.10f)))
                    g.FillRectangle(fill, box);
            }
            using (var pen = new Pen(_checked ? accent
                                              : (_hot ? _theme.FieldBorder : Color.Transparent)))
                g.DrawRectangle(pen, box);

            Color ink = _checked ? accent : _theme.Text;
            Glyph symbol = (_checked && HasCheckedSymbol) ? CheckedSymbol : Symbol;
            Draw(g, symbol, box, ink);
        }

        private static void Draw(Graphics g, Glyph symbol, Rectangle box, Color ink)
        {
            using (var pen = new Pen(ink, 1.4f))
            using (var brush = new SolidBrush(ink))
            {
                int cx = box.Width / 2;
                int cy = box.Height / 2;

                switch (symbol)
                {
                    case Glyph.TextTop:
                    case Glyph.TextMiddle:
                    case Glyph.TextBottom:
                    {
                        // A box with the text pushed to one end of it. Three bars rather
                        // than a letter, because at this size a letter is a smudge.
                        var frame = new Rectangle(cx - 7, cy - 7, 14, 14);
                        using (var faint = new Pen(Color.FromArgb(110, ink)))
                            g.DrawRectangle(faint, frame);

                        int top = symbol == Glyph.TextTop ? frame.Top + 2
                                : symbol == Glyph.TextMiddle ? cy - 4
                                : frame.Bottom - 9;
                        for (int i = 0; i < 3; i++)
                            g.FillRectangle(brush, frame.Left + 3, top + i * 3,
                                            i == 2 ? 5 : 9, 1.6f);
                        break;
                    }

                    case Glyph.LockClosed:
                    case Glyph.LockOpen:
                    {
                        var body = new Rectangle(cx - 5, cy - 1, 10, 8);
                        g.FillRectangle(brush, body);
                        // The shackle: upright when locked, tilted open when not.
                        if (symbol == Glyph.LockClosed)
                            g.DrawArc(pen, cx - 3.5f, cy - 7.5f, 7f, 8f, 180f, 180f);
                        else
                            g.DrawArc(pen, cx - 0.5f, cy - 8.5f, 7f, 8f, 160f, 160f);
                        break;
                    }

                }
            }
        }

        internal static Color Blend(Color front, Color back, float amount)
        {
            return Color.FromArgb(
                (int)(front.R * amount + back.R * (1 - amount)),
                (int)(front.G * amount + back.G * (1 - amount)),
                (int)(front.B * amount + back.B * (1 - amount)));
        }
    }
}
