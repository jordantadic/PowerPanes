using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using Microsoft.Win32;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// A color, said the way PowerPoint stores it: either a theme slot with a tint or
    /// shade on it, or a fixed value.
    ///
    /// The difference matters and is not cosmetic. A theme color follows the deck when the
    /// theme changes; a fixed one does not. Writing `ForeColor.RGB` for a swatch the user
    /// picked out of the theme row would silently break that link, and the shape would stop
    /// following the design for no reason anybody could see.
    /// </summary>
    internal struct ColorChoice
    {
        internal bool IsTheme;
        internal int ThemeColor;      // MsoThemeColorIndex, for ObjectThemeColor
        internal double Brightness;    // the tint or shade on top of it
        internal Color Rgb;

        internal static ColorChoice Fixed(Color color)
        {
            return new ColorChoice { IsTheme = false, Rgb = color };
        }

        internal static ColorChoice Theme(int themeColor, double brightness, Color shown)
        {
            return new ColorChoice { IsTheme = true, ThemeColor = themeColor,
                                      Brightness = brightness, Rgb = shown };
        }
    }

    /// <summary>
    /// The grid itself: the deck's ten theme colors with PowerPoint's own five tints and
    /// shades under each, the ten standard colors, and a way out to the full dialog.
    /// </summary>
    internal class ColorGrid : Control
    {
        private const int Swatch = 17;
        private const int Gap = 2;
        private const int Columns = 10;
        private const int LabelHeight = 16;
        private const int MoreHeight = 24;

        // UI column -> (MsoThemeColorIndex for writing, MsoThemeColorSchemeIndex for reading).
        // The two enums do NOT agree: Background 1 is 14 to a shape and 2 to the scheme.
        private static readonly int[] ThemeWrite = { 14, 13, 16, 15, 5, 6, 7, 8, 9, 10 };
        private static readonly int[] ThemeRead = { 2, 1, 4, 3, 5, 6, 7, 8, 9, 10 };

        // PowerPoint's own ladders: backgrounds only darken, text colors only lighten,
        // accents do both. Copying these is what makes the grid recognizable.
        private static readonly double[] BackgroundSteps = { -0.05, -0.15, -0.25, -0.35, -0.50 };
        private static readonly double[] TextSteps = { 0.50, 0.35, 0.25, 0.15, 0.05 };
        private static readonly double[] AccentSteps = { 0.80, 0.60, 0.40, -0.25, -0.50 };

        private static readonly Color[] Standard =
        {
            Color.FromArgb(0xC0, 0x00, 0x00), Color.FromArgb(0xFF, 0x00, 0x00),
            Color.FromArgb(0xFF, 0xC0, 0x00), Color.FromArgb(0xFF, 0xFF, 0x00),
            Color.FromArgb(0x92, 0xD0, 0x50), Color.FromArgb(0x00, 0xB0, 0x50),
            Color.FromArgb(0x00, 0xB0, 0xF0), Color.FromArgb(0x00, 0x70, 0xC0),
            Color.FromArgb(0x00, 0x20, 0x60), Color.FromArgb(0x70, 0x30, 0xA0)
        };

        private readonly PaneTheme _theme;
        private Point _hot = new Point(-1, -1);
        private bool _hotMore;

        internal event Action<ColorChoice> Chosen;

        /// <summary>The deck's ten theme colors, refreshed by the section on every read.</summary>
        internal Color[] ThemeColors;

        /// <summary>
        /// What the thing being edited is colored NOW. Used to open the More Colors
        /// dialog on that color, so a small adjustment starts from where you are
        /// instead of from black.
        /// </summary>
        internal Color Current = Color.Empty;

        /// <summary>
        /// The last colors chosen, newest first, shared by every grid in the pane and
        /// remembered between sessions. PowerPoint has had a Recent Colors row forever
        /// and it is the one part of its picker people actually aim at.
        /// </summary>
        private static readonly List<Color> Recent = LoadRecent();

        private const int RecentMax = 10;
        private const string SettingsKey = @"Software\PowerPanes\Panes";
        private const string RecentValue = "RecentColors";

        private static List<Color> LoadRecent()
        {
            var found = new List<Color>();
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(SettingsKey))
                {
                    object raw = key == null ? null : key.GetValue(RecentValue);
                    if (raw == null) return found;
                    foreach (string part in Convert.ToString(raw).Split(','))
                    {
                        int argb;
                        if (int.TryParse(part, out argb)) found.Add(Color.FromArgb(argb));
                        if (found.Count == RecentMax) break;
                    }
                }
            }
            catch (Exception ex) { Log.Error("reading the recent colors", ex); }
            return found;
        }

        /// <summary>
        /// Puts a color at the front, with no duplicates. Every pick goes through here,
        /// theme colors included -- what is remembered is the color that RESULTED, not
        /// how it was asked for, because that is what somebody wants back.
        /// </summary>
        private static void Remember(Color color)
        {
            if (color.IsEmpty) return;
            try
            {
                Recent.RemoveAll(delegate (Color c) { return c.ToArgb() == color.ToArgb(); });
                Recent.Insert(0, color);
                while (Recent.Count > RecentMax) Recent.RemoveAt(Recent.Count - 1);

                var parts = new List<string>();
                foreach (Color c in Recent) parts.Add(c.ToArgb().ToString());
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(SettingsKey))
                    if (key != null) key.SetValue(RecentValue, string.Join(",", parts.ToArray()));
            }
            catch (Exception ex) { Log.Error("remembering a color", ex); }
        }

        internal ColorGrid(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.UserPaint, true);
            Font = new Font("Segoe UI", 8.25f);
            BackColor = theme.FieldBack;
            Size = new Size(Columns * (Swatch + Gap) + 2 * Gap + 6,
                            LabelHeight + (Swatch + Gap) + 4 + 5 * (Swatch + Gap)
                            + LabelHeight + (Swatch + Gap)
                            + LabelHeight + (Swatch + Gap) + MoreHeight + 8);
        }

        /// <summary>Which scheme index the pane must read to show column <paramref name="column"/>.</summary>
        internal static int SchemeIndexFor(int column) { return ThemeRead[column]; }
        internal static int ColumnCount { get { return Columns; } }

        /// <summary>
        /// Office brightness: positive walks the color toward white, negative toward
        /// black, in a straight line. Needed here because the grid has to DRAW the result of
        /// a tint it has not applied to anything yet.
        /// </summary>
        internal static Color Shade(Color color, double brightness)
        {
            if (brightness > 0)
                return Color.FromArgb(
                    (int)(color.R + (255 - color.R) * brightness),
                    (int)(color.G + (255 - color.G) * brightness),
                    (int)(color.B + (255 - color.B) * brightness));
            if (brightness < 0)
            {
                double keep = 1 + brightness;
                return Color.FromArgb((int)(color.R * keep), (int)(color.G * keep), (int)(color.B * keep));
            }
            return color;
        }

        private static double[] StepsFor(int column)
        {
            if (column == 0 || column == 2) return BackgroundSteps;
            if (column == 1 || column == 3) return TextSteps;
            return AccentSteps;
        }

        private int ThemeTop { get { return LabelHeight; } }
        private int VariantsTop { get { return ThemeTop + Swatch + Gap + 4; } }
        private int StandardLabelTop { get { return VariantsTop + 5 * (Swatch + Gap) + 4; } }
        private int StandardTop { get { return StandardLabelTop + LabelHeight; } }
        private int RecentLabelTop { get { return StandardTop + Swatch + Gap + 4; } }
        private int RecentTop { get { return RecentLabelTop + LabelHeight; } }
        private int MoreTop { get { return RecentTop + Swatch + Gap + 4; } }

        private Rectangle Cell(int column, int row)
        {
            int top = row == 0 ? ThemeTop
                    : row <= 5 ? VariantsTop + (row - 1) * (Swatch + Gap)
                    : row == 6 ? StandardTop
                    : RecentTop;
            return new Rectangle(Gap + 3 + column * (Swatch + Gap), top, Swatch, Swatch);
        }

        private Rectangle MoreButton
        {
            get { return new Rectangle(Gap + 3, MoreTop, Columns * (Swatch + Gap) - Gap, MoreHeight - 4); }
        }

        /// <summary>row 0 is the theme row, 1-5 its tints and shades, 6 the standard colors.</summary>
        private bool HitTest(Point where, out int column, out int row)
        {
            column = row = -1;
            for (int r = 0; r <= 7; r++)
                for (int c = 0; c < Columns; c++)
                {
                    // An empty recents slot is not a color and must not answer a click.
                    if (r == 7 && c >= Recent.Count) break;
                    if (Cell(c, r).Contains(where)) { column = c; row = r; return true; }
                }
            return false;
        }

        private Color ColorAt(int column, int row)
        {
            if (row == 6) return Standard[column];
            Color baseColor = ThemeColors != null && column < ThemeColors.Length
                               ? ThemeColors[column] : Color.Gray;
            if (row == 0) return baseColor;
            return Shade(baseColor, StepsFor(column)[row - 1]);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            int column, row;
            Point hot = HitTest(e.Location, out column, out row) ? new Point(column, row) : new Point(-1, -1);
            bool more = MoreButton.Contains(e.Location);
            if (hot != _hot || more != _hotMore)
            {
                _hot = hot; _hotMore = more;
                Cursor = hot.X >= 0 || more ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }
            base.OnMouseMove(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hot = new Point(-1, -1); _hotMore = false; Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            var handler = Chosen;
            if (handler == null) return;

            int column, row;
            if (HitTest(e.Location, out column, out row))
            {
                if (row == 7) { Remember(Recent[column]); handler(ColorChoice.Fixed(Recent[column])); }
                else if (row == 6) { Remember(Standard[column]); handler(ColorChoice.Fixed(Standard[column])); }
                else
                {
                    Remember(ColorAt(column, row));
                    handler(ColorChoice.Theme(ThemeWrite[column],
                                              row == 0 ? 0 : StepsFor(column)[row - 1],
                                              ColorAt(column, row)));
                }
                Invalidate();
                return;
            }

            if (MoreButton.Contains(e.Location))
            {
                using (var dialog = new ColorDialog { FullOpen = true, AnyColor = true })
                {
                    // OPENS ON THE COLOR YOU ALREADY HAVE. The dialog defaults to black,
                    // so nudging a color meant finding it again from scratch. The recents
                    // go into the custom slots for the same reason.
                    if (!Current.IsEmpty) dialog.Color = Current;
                    var custom = new List<int>();
                    foreach (Color c in Recent)
                        custom.Add(c.R | (c.G << 8) | (c.B << 16));   // COLORREF, not ARGB
                    if (custom.Count > 0) dialog.CustomColors = custom.ToArray();

                    if (dialog.ShowDialog(this) == DialogResult.OK)
                    {
                        Remember(dialog.Color);
                        handler(ColorChoice.Fixed(dialog.Color));
                        Invalidate();
                    }
                }
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(_theme.FieldBack);

            TextRenderer.DrawText(g, "Theme Colors", Font, new Rectangle(Gap + 3, 0, Width, LabelHeight),
                _theme.Muted, TextFormatFlags.VerticalCenter | TextFormatFlags.Left);
            TextRenderer.DrawText(g, "Standard Colors", Font,
                new Rectangle(Gap + 3, StandardLabelTop, Width, LabelHeight),
                _theme.Muted, TextFormatFlags.VerticalCenter | TextFormatFlags.Left);
            TextRenderer.DrawText(g, "Recent Colors", Font,
                new Rectangle(Gap + 3, RecentLabelTop, Width, LabelHeight),
                _theme.Muted, TextFormatFlags.VerticalCenter | TextFormatFlags.Left);

            for (int row = 0; row <= 6; row++)
                for (int column = 0; column < Columns; column++)
                {
                    Rectangle cell = Cell(column, row);
                    bool hot = _hot.X == column && _hot.Y == row;
                    using (var fill = new SolidBrush(ColorAt(column, row)))
                        g.FillRectangle(fill, cell);
                    using (var pen = new Pen(hot ? _theme.Accent : _theme.FieldBorder, hot ? 2f : 1f))
                        g.DrawRectangle(pen, cell);
                }

            // The recents row is as long as the list, not ten wide. An empty slot is
            // drawn as an outline so the row keeps its shape as it fills up.
            for (int column = 0; column < Columns; column++)
            {
                Rectangle cell = Cell(column, 7);
                bool filled = column < Recent.Count;
                bool hot = filled && _hot.X == column && _hot.Y == 7;
                if (filled)
                    using (var fill = new SolidBrush(Recent[column]))
                        g.FillRectangle(fill, cell);
                using (var pen = new Pen(hot ? _theme.Accent
                                             : filled ? _theme.FieldBorder
                                             : GlyphButton.Blend(_theme.FieldBorder, _theme.FieldBack, 0.5f),
                                         hot ? 2f : 1f))
                    g.DrawRectangle(pen, cell);
            }

            Rectangle more = MoreButton;
            using (var fill = new SolidBrush(_hotMore
                       ? GlyphButton.Blend(_theme.Accent, _theme.FieldBack, 0.25f) : _theme.FieldBack))
            using (var pen = new Pen(_theme.FieldBorder))
            {
                g.FillRectangle(fill, more);
                g.DrawRectangle(pen, more);
            }
            TextRenderer.DrawText(g, "More Colors...", Font, more, _theme.Text,
                TextFormatFlags.VerticalCenter | TextFormatFlags.HorizontalCenter);
        }
    }

    /// <summary>
    /// The swatch in the pane. Clicking it opens the grid as a ROW UNDERNEATH, not as a
    /// popup.
    ///
    /// A popup was tried twice and failed twice: a ToolStripDropDown hosting the grid
    /// renders it and then swallows its mouse input, and a borderless top-level Form put
    /// the grid on screen but never delivered a mouse message to it either -- no hover, no
    /// click, nothing. A pane docked against the edge of the screen is a bad place for a
    /// popup anyway: there is no room to the right of it. An inline row is a plain child
    /// control, which is the one arrangement in this pane that is already known to work.
    /// </summary>
    internal class ColorButton : Control
    {
        private PaneTheme _theme;
        private Color _color = Color.Gray;
        private bool _mixed;
        private bool _hot;
        private bool _open;

        /// <summary>Raised when the swatch is clicked; the section shows or hides its grid.</summary>
        internal event Action<ColorButton> Clicked;

        internal ColorButton(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Size = new Size(54, 22);
        }

        /// <summary>The color shown on the button. Not called Color: a member of type
        /// Color named Color makes every bare Color.X in this class resolve by a special
        /// rule, which is legal and horrible.</summary>
        internal Color Swatch
        {
            get { return _color; }
            set { _color = value; _mixed = false; Invalidate(); }
        }

        /// <summary>Whether its grid is showing, so the chevron can point the right way.</summary>
        internal bool Open
        {
            get { return _open; }
            set { _open = value; Invalidate(); }
        }

        internal void ShowMixed() { _mixed = true; Invalidate(); }

        internal void ApplyTheme(PaneTheme theme) { _theme = theme; Invalidate(); }

        protected override void OnMouseEnter(EventArgs e) { _hot = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hot = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnEnabledChanged(EventArgs e) { base.OnEnabledChanged(e); Invalidate(); }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (!Enabled) return;
            var handler = Clicked;
            if (handler != null) handler(this);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            var box = new Rectangle(0, 0, Width - 1, Height - 1);
            using (var fill = new SolidBrush(_theme.FieldBack))
            using (var pen = new Pen(Enabled && (_hot || _open) ? _theme.Accent : _theme.FieldBorder))
            {
                g.FillRectangle(fill, box);
                g.DrawRectangle(pen, box);
            }

            var swatch = new Rectangle(3, 3, Width - 20, Height - 7);
            if (_mixed)
            {
                // Nothing honest to show when the shapes disagree, and a color here would
                // be a lie that one click turns into a change nobody asked for.
                using (var hatch = new HatchBrush(HatchStyle.LightUpwardDiagonal, _theme.Muted, _theme.FieldBack))
                    g.FillRectangle(hatch, swatch);
            }
            else
            {
                using (var fill = new SolidBrush(Enabled ? _color
                           : GlyphButton.Blend(_color, _theme.Background, 0.4f)))
                    g.FillRectangle(fill, swatch);
            }
            using (var pen = new Pen(_theme.FieldBorder))
                g.DrawRectangle(pen, swatch);

            using (var pen = new Pen(Enabled ? _theme.Muted : _theme.FieldBorder, 1.5f))
            {
                float cx = Width - 9f, cy = Height / 2f - 1f;
                if (_open)
                {
                    g.DrawLine(pen, cx - 3f, cy + 1.5f, cx, cy - 1.5f);
                    g.DrawLine(pen, cx + 3f, cy + 1.5f, cx, cy - 1.5f);
                }
                else
                {
                    g.DrawLine(pen, cx - 3f, cy - 1.5f, cx, cy + 1.5f);
                    g.DrawLine(pen, cx + 3f, cy - 1.5f, cx, cy + 1.5f);
                }
            }
        }
    }

    /// <summary>
    /// A color row: the swatch that opens the grid, and an eyedropper beside it.
    ///
    /// They belong together -- both answer "what color" -- and keeping them in one row
    /// costs no height, which is the whole currency of a task pane.
    /// </summary>
    internal class ColorRow : Panel
    {
        private const int DropperWidth = 24;

        internal readonly ColorButton Button;
        internal readonly Eyedropper Dropper;
        private readonly IconStrip _clear;

        /// <summary>
        /// The no-color button was pressed.
        ///
        /// It is OPTIONAL, and that is deliberate. "No color" has a real meaning for a fill
        /// and for a line -- PowerPoint offers No Fill and No Line itself -- but none at all
        /// for a gradient stop, where every stop must have a color, and none for text, where
        /// colorless text is invisible text rather than default text. A button that quietly
        /// did nothing, or did something surprising, would be worse than no button.
        /// </summary>
        internal event Action Cleared;

        internal ColorRow(PaneTheme theme) : this(theme, null, null) { }

        internal ColorRow(PaneTheme theme, ToolTip tip, string clearTip)
        {
            Button = new ColorButton(theme);
            Dropper = new Eyedropper(theme);
            Controls.Add(Button);
            Controls.Add(Dropper);
            if (tip != null && clearTip != null)
            {
                _clear = new IconStrip(theme) { ShowsSelection = false };
                _clear.SetItems(tip, Icon.NoColor, clearTip);
                _clear.Picked += delegate { var handler = Cleared; if (handler != null) handler(); };
                Controls.Add(_clear);
            }
            Height = 22;
            BackColor = theme.Background;
        }

        internal void SetEnabled(bool enabled)
        {
            Button.Enabled = Dropper.Enabled = enabled;
            if (_clear != null) _clear.Enabled = enabled;
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (Button == null) return;
            // Right to left: the dropper, then the no-color button if there is one, then
            // the swatch takes whatever is left.
            int right = Width;
            Dropper.SetBounds(right - DropperWidth, 0, DropperWidth - 2, Height);
            right -= DropperWidth;
            if (_clear != null)
            {
                // IconStrip sizes itself from its cell, so only its position is ours to set.
                _clear.Location = new Point(right - _clear.Width - 2, 0);
                right -= _clear.Width + 4;
            }
            Button.SetBounds(0, 0, Math.Max(30, right - 4), Height);
        }
    }
}
