using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// A small drawn button that opens a menu -- and, when it is a SPLIT button, does
    /// something on its own face as well.
    ///
    /// ## WHY NOT IconStrip OR GlyphButton
    ///
    /// <see cref="IconStrip"/> is a row of CHOICES: pressing one makes it the current
    /// value. <see cref="GlyphButton"/> is a TOGGLE, which is right for the padlock beside
    /// these two and wrong for both of them. Neither has anywhere to put a chevron, and a
    /// drop-down with no chevron is a button nobody opens.
    ///
    /// ## THE SPLIT IS A REAL SPLIT
    ///
    /// The owner asked for PowerPoint's Crop button, and said what he meant by it
    /// (2026-12-04): "which acts as a quick crop button, but also a drop-down menu with
    /// more options". That is two targets on one control, so the chevron strip at the
    /// bottom is a hit area of its own; a press anywhere above it runs the command. The
    /// aspect-ratio button is the same control with <see cref="Split"/> off, where the
    /// whole face opens the menu.
    /// </summary>
    internal sealed class MenuButton : Control
    {
        private PaneTheme _theme;
        private bool _hot;
        private bool _hotMenu;
        private bool _open;

        internal Icon Symbol;

        /// <summary>True for a command with a menu under it; false when the face IS the menu.</summary>
        internal bool Split;

        /// <summary>The face was pressed. Never raised when <see cref="Split"/> is off.</summary>
        internal event Action<MenuButton> Pressed;

        /// <summary>The menu was asked for, from the chevron or from the whole face.</summary>
        internal event Action<MenuButton> Opening;

        internal MenuButton(PaneTheme theme, Icon symbol)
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

        internal void ApplyTheme(PaneTheme theme) { _theme = theme; Invalidate(); }

        /// <summary>Held while the menu is down, so the button reads as the thing that opened it.</summary>
        internal bool MenuIsOpen
        {
            get { return _open; }
            set { if (_open != value) { _open = value; Invalidate(); } }
        }

        /// <summary>The strip along the bottom that belongs to the chevron.</summary>
        private int ChevronBand { get { return Split ? _theme.S(7) : 0; } }

        private bool InMenu(Point where)
        {
            return !Split || where.Y >= Height - ChevronBand;
        }

        protected override void OnMouseEnter(EventArgs e) { _hot = true; Invalidate(); base.OnMouseEnter(e); }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hot = _hotMenu = false; Invalidate(); base.OnMouseLeave(e);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            bool menu = InMenu(e.Location);
            if (menu != _hotMenu) { _hotMenu = menu; Invalidate(); }
            base.OnMouseMove(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (!Enabled) return;
            if (InMenu(e.Location))
            {
                var open = Opening;
                if (open != null) open(this);
            }
            else
            {
                var press = Pressed;
                if (press != null) press(this);
            }
        }

        protected override void OnEnabledChanged(EventArgs e) { base.OnEnabledChanged(e); Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            var box = new Rectangle(0, 0, Width - 1, Height - 1);
            bool lit = _open || (_hot && Enabled);

            if (lit)
            {
                // ON A SPLIT BUTTON ONLY THE HALF UNDER THE POINTER LIGHTS. That is what
                // says the two halves do different things, before anything is pressed.
                Rectangle half = !Split ? box
                               : _hotMenu
                                   ? new Rectangle(0, Height - ChevronBand, Width - 1, ChevronBand - 1)
                                   : new Rectangle(0, 0, Width - 1, Height - ChevronBand - 1);
                using (var fill = new SolidBrush(
                           GlyphButton.Blend(_open ? _theme.Accent : _theme.Text,
                                             _theme.Background, _open ? 0.22f : 0.10f)))
                    g.FillRectangle(fill, _open ? box : half);
            }

            using (var pen = new Pen(GlyphButton.Blend(_theme.Text, _theme.Background,
                                                       Enabled ? 0.22f : 0.10f)))
                g.DrawRectangle(pen, box);

            Color ink = Enabled ? _theme.Text : _theme.FieldBorder;

            // THE CHEVRON BAND IS A HIT AREA, NOT A MARGIN. Reserving all of it for the
            // drawing left a 14px cell holding a 6px mark -- the crop icon came out as a
            // squiggle. The glyph gets the whole button less half the band, which is the
            // same 22-to-14 proportion every IconStrip cell in the pane uses.
            var art = new Rectangle(0, 0, Width, Height - ChevronBand / 2);
            Icons.Draw(g, Symbol, art, ink, _theme);

            // The chevron: three pixels of a triangle, which is all a 24px button has room
            // for and all anybody needs to know there is a list under it.
            float cx = Width / 2f;
            float cy = Split ? Height - ChevronBand / 2f - 1f : Height - 4f;
            using (var brush = new SolidBrush(ink))
                g.FillPolygon(brush, new[]
                {
                    new PointF(cx - 3f, cy - 1.5f),
                    new PointF(cx + 3f, cy - 1.5f),
                    new PointF(cx, cy + 2f)
                });
        }
    }
}
