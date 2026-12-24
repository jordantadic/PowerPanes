using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// A dropdown that follows the pane's theme.
    ///
    /// Not a <see cref="ComboBox"/>. A DropDownList combo paints its button and its edge
    /// from system colors whatever you set, so in Office's dark theme it arrives as a pale
    /// slab in the middle of a dark pane -- the same thing that would make a white task pane
    /// look like a control that failed to load. This draws the closed state itself and hands
    /// the open state to a ToolStripDropDown, which CAN be themed, and which brings keyboard
    /// navigation and sensible placement with it.
    /// </summary>
    internal class ThemedCombo : Control
    {
        private readonly List<string> _items = new List<string>();
        private readonly ContextMenuStrip _menu;
        private PaneTheme _theme;
        private int _selected = -1;
        private bool _hot;
        private bool _menuBuilt;

        /// <summary>Raised when the user picks something -- never when the pane sets it.</summary>
        internal event Action<ThemedCombo> Picked;

        internal ThemedCombo(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Size = new Size(140, 22);
            Font = new Font("Segoe UI", 9f);

            _menu = new ContextMenuStrip
            {
                Renderer = new PaneMenuRenderer(theme),
                ShowImageMargin = false,
                BackColor = theme.FieldBack,
                ForeColor = theme.Text,
                Font = Font
            };
            _menu.Closed += delegate { _hot = false; Invalidate(); };
        }

        internal IList<string> Items { get { return _items; } }

        internal int SelectedIndex
        {
            get { return _selected; }
            set
            {
                int clamped = value < 0 || value >= _items.Count ? -1 : value;
                if (_selected == clamped) return;
                _selected = clamped;
                Invalidate();
            }
        }

        internal string SelectedItem
        {
            get { return _selected >= 0 ? _items[_selected] : string.Empty; }
        }

        /// <summary>
        /// Replaces the list without raising Picked. Used when the choices themselves depend
        /// on the selection -- a shape carrying a picture fill needs that as an option, and
        /// only then, so the pane never shows a fill type the shape does not have.
        /// </summary>
        internal void SetItems(IEnumerable<string> items, int selected)
        {
            _items.Clear();
            _items.AddRange(items);
            _menu.Items.Clear();
            _menuBuilt = false;
            _selected = selected >= 0 && selected < _items.Count ? selected : -1;
            Invalidate();
        }

        internal void ApplyTheme(PaneTheme theme)
        {
            _theme = theme;
            _menu.Renderer = new PaneMenuRenderer(theme);
            _menu.BackColor = theme.FieldBack;
            _menu.ForeColor = theme.Text;
            Invalidate();
        }

        /// <summary>
        /// Builds the menu the first time it is opened, not when the list is handed over.
        ///
        /// The font list is every font on the machine -- about three hundred -- and three
        /// panes are made at startup. Building nine hundred menu items before anything is
        /// on screen took FOUR SECONDS, during which PowerPoint simply has no pane. Almost
        /// nobody opens the font list at all, and the one who does will not notice the
        /// fraction of a second it costs then.
        /// </summary>
        private void BuildMenu()
        {
            if (_menuBuilt) return;
            _menuBuilt = true;
            _menu.SuspendLayout();
            for (int i = 0; i < _items.Count; i++)
            {
                int index = i;
                var entry = new ToolStripMenuItem(_items[i]);
                entry.Click += delegate { Choose(index); };
                _menu.Items.Add(entry);
            }
            _menu.ResumeLayout();
        }

        private void Choose(int index)
        {
            if (index == _selected) return;
            _selected = index;
            Invalidate();
            var handler = Picked;
            if (handler != null) handler(this);
        }

        protected override void OnMouseEnter(EventArgs e) { _hot = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hot = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (!Enabled || _items.Count == 0) return;
            BuildMenu();
            for (int i = 0; i < _menu.Items.Count; i++)
                ((ToolStripMenuItem)_menu.Items[i]).Checked = i == _selected;
            _menu.MinimumSize = new Size(Width, 0);
            // The font list is every font on the machine, and a ToolStripDropDown sizes
            // itself to the SCREEN -- so on a tall monitor it opened as a column of three
            // hundred names running from the top of the display to the bottom, past
            // PowerPoint on both ends. Capped to the host window, it scrolls instead.
            _menu.MaximumSize = new Size(Math.Max(Width, 200), HostHeight());
            _menu.Show(this, new Point(0, Height));
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr handle, uint flags);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr handle, out RECT rect);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        /// <summary>
        /// How tall the list may be: PowerPoint's own window, less a little.
        ///
        /// The pane is hosted by PowerPoint, not by a Form of ours, so FindForm answers
        /// null and there is nothing managed to ask. GA_ROOT walks the parent chain to the
        /// top-level window, which IS PowerPoint. Falls back to the screen if that fails,
        /// which is the behavior being replaced -- never worse than before.
        /// </summary>
        private int HostHeight()
        {
            const uint GaRoot = 2;
            const int Margin = 48;
            try
            {
                IntPtr root = GetAncestor(Handle, GaRoot);
                RECT rect;
                if (root != IntPtr.Zero && GetWindowRect(root, out rect))
                {
                    int height = rect.Bottom - rect.Top - Margin;
                    if (height > 120) return height;
                }
            }
            catch (Exception ex) { Log.Error("measuring the host window", ex); }
            return Math.Max(200, Screen.FromControl(this).WorkingArea.Height - Margin);
        }

        protected override void OnEnabledChanged(EventArgs e) { base.OnEnabledChanged(e); Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            var box = new Rectangle(0, 0, Width - 1, Height - 1);
            using (var fill = new SolidBrush(_theme.FieldBack))
            using (var pen = new Pen(Enabled && _hot ? _theme.Accent : _theme.FieldBorder))
            {
                g.FillRectangle(fill, box);
                g.DrawRectangle(pen, box);
            }

            Color ink = Enabled ? _theme.Text : _theme.Muted;
            TextRenderer.DrawText(g, SelectedItem, Font,
                new Rectangle(6, 0, Width - 24, Height), ink,
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis
                | TextFormatFlags.NoPrefix);

            using (var pen = new Pen(Enabled ? _theme.Muted : _theme.FieldBorder, 1.5f))
            {
                float cx = Width - 11f, cy = Height / 2f - 1f;
                g.DrawLine(pen, cx - 3.5f, cy - 1.5f, cx, cy + 2f);
                g.DrawLine(pen, cx + 3.5f, cy - 1.5f, cx, cy + 2f);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { try { _menu.Dispose(); } catch { } }
            base.Dispose(disposing);
        }
    }

    /// <summary>
    /// Paints a ToolStripDropDown in the pane's colors rather than the system's.
    ///
    /// The selection background is painted HERE rather than left to the color table. Set
    /// through ProfessionalColorTable it came out as the Windows accent -- a pale blue with
    /// near-white text on it, which is unreadable -- and no combination of MenuItemSelected,
    /// the gradient pair and UseSystemColors changed that. Overriding the render call is the
    /// one way to be certain what lands on screen.
    /// </summary>
    internal class PaneMenuRenderer : ToolStripProfessionalRenderer
    {
        private readonly PaneTheme _theme;

        internal PaneMenuRenderer(PaneTheme theme) : base(new PaneColorTable(theme))
        {
            _theme = theme;
            RoundedEdges = false;
        }

        private Color Highlight
        {
            get { return GlyphButton.Blend(_theme.Accent, _theme.FieldBack, 0.35f); }
        }

        /// <summary>
        /// Black or white, whichever can actually be read on that background. A fixed text
        /// color cannot serve both themes, and picking by eye is how the unreadable pairing
        /// got there in the first place.
        /// </summary>
        internal static Color InkOn(Color background)
        {
            double luminance = (0.299 * background.R + 0.587 * background.G + 0.114 * background.B) / 255.0;
            return luminance > 0.55 ? Color.FromArgb(0x20, 0x20, 0x20) : Color.FromArgb(0xF2, 0xF2, 0xF2);
        }

        protected override void OnRenderMenuItemBackground(ToolStripItemRenderEventArgs e)
        {
            var box = new Rectangle(Point.Empty, e.Item.Size);
            using (var fill = new SolidBrush(e.Item.Selected && e.Item.Enabled ? Highlight : _theme.FieldBack))
                e.Graphics.FillRectangle(fill, box);

            // The current value gets a bar down its left edge rather than a tick, which
            // would need an image margin this menu does not have.
            var item = e.Item as ToolStripMenuItem;
            if (item != null && item.Checked)
                using (var bar = new SolidBrush(_theme.Accent))
                    e.Graphics.FillRectangle(bar, 0, 1, 3, box.Height - 2);
        }

        protected override void OnRenderItemText(ToolStripItemTextRenderEventArgs e)
        {
            e.TextColor = !e.Item.Enabled ? _theme.Muted
                        : e.Item.Selected ? InkOn(Highlight)
                        : _theme.Text;
            base.OnRenderItemText(e);
        }

        protected override void OnRenderToolStripBorder(ToolStripRenderEventArgs e)
        {
            using (var pen = new Pen(_theme.FieldBorder))
                e.Graphics.DrawRectangle(pen, 0, 0, e.AffectedBounds.Width - 1, e.AffectedBounds.Height - 1);
        }
    }

    internal class PaneColorTable : ProfessionalColorTable
    {
        private readonly PaneTheme _theme;

        internal PaneColorTable(PaneTheme theme) { _theme = theme; UseSystemColors = false; }

        public override Color ToolStripDropDownBackground { get { return _theme.FieldBack; } }
        public override Color ImageMarginGradientBegin { get { return _theme.FieldBack; } }
        public override Color ImageMarginGradientMiddle { get { return _theme.FieldBack; } }
        public override Color ImageMarginGradientEnd { get { return _theme.FieldBack; } }
        public override Color MenuBorder { get { return _theme.FieldBorder; } }
        public override Color SeparatorDark { get { return _theme.FieldBorder; } }
        public override Color SeparatorLight { get { return _theme.FieldBorder; } }
    }
}
