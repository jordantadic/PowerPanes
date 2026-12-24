using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// A drop-down of drawn icons WITH their names beside them, opened from any rectangle
    /// on any control.
    ///
    /// WHY IT EXISTS SEPARATELY FROM AnimationPicker, which the PowerMove pane's
    /// Animations section used until both were removed on 2026-12-04. That control was one
    /// dropdown welded to one row: it owned the list, the entries and the chevron. The
    /// PowerPlay list needs three dropdowns on every row and a fresh set of entries each
    /// time one opens, so the menu had to stop being a control that lives somewhere and
    /// become something a cell can summon. The owner's words for what it is for: "the
    /// Effect Icon (which is a drop-down list of all the options with text to the side of
    /// each option within the list)".
    ///
    /// THE ICON AND THE WORD TOGETHER, NOT ONE OR THE OTHER. The list is where the
    /// vocabulary is learnt. A grid of pictures is fast to read only once you know what the
    /// pictures mean, and the only place to learn that is the menu you open to choose one.
    /// So the cell in the pane is a picture, and the row in this menu is that same picture
    /// with its name beside it.
    ///
    /// ONE INSTANCE, REUSED. A ToolStripDropDown built and thrown away per click leaks a
    /// window handle per click, and these are opened constantly.
    /// </summary>
    internal class IconMenu : IDisposable
    {
        internal class Item
        {
            internal Icon? Glyph;

            /// <summary>Overrides the ordinary ink -- green for entrances, red for exits.</summary>
            internal Color? Tint;

            internal string Text;

            /// <summary>
            /// A caption rather than a choice: drawn muted and bold, and the mouse goes
            /// straight through it.
            ///
            /// The aspect-ratio list is the reason -- the owner's screenshot of
            /// PowerPoint's own groups it under Square, Portrait, and Landscape, and
            /// twelve ratios in one column is a list you have to read rather than scan.
            /// </summary>
            internal bool Header;

            /// <summary>
            /// This row describes something that is ON, as against SELECTED.
            ///
            /// Selection is one row out of several; this is a per-row fact, and several
            /// rows can carry it at once. The panes menu is why (see PaneMenu): four panes,
            /// any number of them open, and no such thing as "the current pane".
            /// </summary>
            internal bool Lit;
        }

        private readonly ToolStripDropDown _drop;
        private readonly ToolStripControlHost _host;
        private readonly MenuList _list;
        private PaneTheme _theme;
        private Action<int> _picked;

        internal IconMenu(PaneTheme theme)
        {
            _theme = theme;
            _list = new MenuList(this);
            _drop = new ToolStripDropDown
            {
                AutoSize = false,
                Padding = Padding.Empty,
                DropShadowEnabled = true,
                BackColor = theme.FieldBack
            };
            _host = new ToolStripControlHost(_list)
            {
                Margin = Padding.Empty,
                Padding = Padding.Empty,
                AutoSize = false
            };
            _drop.Items.Add(_host);
            _drop.Closed += delegate
            {
                var closed = Closed;
                if (closed != null) closed();
            };
        }

        /// <summary>
        /// The menu has gone away, picked from or not.
        ///
        /// A button that lights itself while its menu is down needs telling when the menu
        /// closes for any other reason -- Escape, or a click somewhere else -- or it stays
        /// lit over nothing.
        /// </summary>
        internal event Action Closed;

        internal bool IsOpen { get { return _drop.Visible; } }

        internal void ApplyTheme(PaneTheme theme)
        {
            _theme = theme;
            _drop.BackColor = theme.FieldBack;
            _list.Rebuild();
        }

        /// <summary>
        /// Opens under <paramref name="cell"/>, which is in <paramref name="owner"/>'s own
        /// coordinates.
        ///
        /// ALL THREE SIZES ARE SET -- the hosted control, the host, and the dropdown. A
        /// ToolStripControlHost with AutoSize off does NOT adopt the size of the control it
        /// hosts, so setting two of the three gives an empty dropdown that looks exactly
        /// like a painting failure. Learnt once already on the old AnimationPicker, and written
        /// down here so it is not learnt a third time.
        /// </summary>
        internal void Show(Control owner, Rectangle cell, IList<Item> items, int selected,
                           Action<int> picked)
        {
            if (owner == null || items == null || items.Count == 0) return;
            _picked = picked;
            _list.Set(items, selected);

            Size size = _list.Measure();
            _list.Size = size;
            _host.Size = size;
            _drop.Size = size;

            _drop.Show(owner, new Point(cell.Left, cell.Bottom));
        }

        /// <summary>
        /// How big this menu would be, before showing it.
        ///
        /// Needed only by a caller that wants to place the drop-down itself: the panes menu
        /// hangs off a button at the right edge of a narrow pane, so it has to be
        /// right-aligned, and that cannot be worked out without the width.
        /// </summary>
        internal Size MeasureFor(IList<Item> items)
        {
            if (items == null || items.Count == 0) return Size.Empty;
            _list.Set(items, -1);
            return _list.Measure();
        }

        internal void Close()
        {
            try { _drop.Close(); }
            catch { }
        }

        private void Choose(int index)
        {
            _drop.Close();
            Action<int> handler = _picked;
            if (handler != null && index >= 0) handler(index);
        }

        public void Dispose()
        {
            try { _drop.Dispose(); }
            catch { }
        }

        private class MenuList : Control
        {
            private readonly IconMenu _menu;
            private readonly List<Item> _items = new List<Item>();
            private Font _font;
            private int _selected = -1;
            private int _hot = -1;

            internal MenuList(IconMenu menu)
            {
                _menu = menu;
                SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                         | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
                _font = new Font("Segoe UI", menu._theme.Points(9f));
            }

            private int RowHeight { get { return _menu._theme.S(22); } }
            private int Cell { get { return _menu._theme.S(18); } }

            internal void Rebuild()
            {
                Font old = _font;
                _font = new Font("Segoe UI", _menu._theme.Points(9f));
                if (old != null) old.Dispose();
                Invalidate();
            }

            internal void Set(IList<Item> items, int selected)
            {
                _items.Clear();
                _items.AddRange(items);
                _selected = selected;
                _hot = -1;
                Invalidate();
            }

            /// <summary>Whether any row is lit, which is what buys the tick column.</summary>
            private bool AnyLit()
            {
                foreach (Item item in _items) if (item.Lit) return true;
                return false;
            }

            internal Size Measure()
            {
                int widest = 0;
                foreach (Item item in _items)
                {
                    int w = TextRenderer.MeasureText(item.Text ?? string.Empty, _font).Width;
                    if (w > widest) widest = w;
                }
                int pad = _menu._theme.S(10);
                // The tick column is only paid for when something is ticked, so every menu
                // that has never heard of Lit measures exactly as it did before.
                int tick = AnyLit() ? Cell + pad : 0;
                return new Size(Cell + pad * 3 + widest + tick,
                                Math.Max(RowHeight, _items.Count * RowHeight) + 2);
            }

            protected override void OnMouseMove(MouseEventArgs e)
            {
                int hot = (e.Y - 1) / Math.Max(1, RowHeight);
                if (hot < 0 || hot >= _items.Count || _items[hot].Header) hot = -1;
                if (hot != _hot) { _hot = hot; Invalidate(); }
                base.OnMouseMove(e);
            }

            protected override void OnMouseLeave(EventArgs e)
            {
                if (_hot != -1) { _hot = -1; Invalidate(); }
                base.OnMouseLeave(e);
            }

            protected override void OnMouseDown(MouseEventArgs e)
            {
                int index = (e.Y - 1) / Math.Max(1, RowHeight);
                if (index >= 0 && index < _items.Count && !_items[index].Header)
                    _menu.Choose(index);
                base.OnMouseDown(e);
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                PaneTheme theme = _menu._theme;
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;

                using (var fill = new SolidBrush(theme.FieldBack))
                using (var pen = new Pen(theme.FieldBorder))
                {
                    g.FillRectangle(fill, ClientRectangle);
                    g.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
                }

                for (int i = 0; i < _items.Count; i++)
                {
                    var area = new Rectangle(1, 1 + i * RowHeight, Width - 2, RowHeight);
                    if (_items[i].Header)
                    {
                        using (var bold = new Font(_font, FontStyle.Bold))
                            TextRenderer.DrawText(g, _items[i].Text ?? string.Empty, bold,
                                Rectangle.FromLTRB(area.Left + theme.S(8), area.Top,
                                                   area.Right - 4, area.Bottom),
                                theme.Muted,
                                TextFormatFlags.VerticalCenter | TextFormatFlags.Left
                                | TextFormatFlags.NoPrefix);
                        continue;
                    }
                    if (i == _selected || _items[i].Lit)
                    {
                        using (var fill = new SolidBrush(
                                   GlyphButton.Blend(theme.Accent, theme.FieldBack, 0.30f)))
                            g.FillRectangle(fill, area);
                    }
                    else if (i == _hot)
                    {
                        using (var fill = new SolidBrush(
                                   GlyphButton.Blend(theme.Text, theme.FieldBack, 0.10f)))
                            g.FillRectangle(fill, area);
                    }

                    Item item = _items[i];
                    int pad = theme.S(10);
                    int x = area.Left + pad;
                    if (item.Glyph.HasValue)
                    {
                        int top = area.Top + (area.Height - Cell) / 2;
                        Icons.Draw(g, item.Glyph.Value, new Rectangle(x, top, Cell, Cell),
                                   item.Tint.HasValue ? item.Tint.Value : theme.Text, theme);
                    }
                    x += Cell + pad;

                    TextRenderer.DrawText(g, item.Text ?? string.Empty, _font,
                        Rectangle.FromLTRB(x, area.Top, area.Right - 4, area.Bottom),
                        theme.Text,
                        TextFormatFlags.VerticalCenter | TextFormatFlags.Left
                        | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);

                    // A TICK AS WELL AS THE WASH. The wash alone is the same mark the row
                    // under the pointer wears, so on a menu where several rows are on at
                    // once there would be no way to tell "this one is open" from "this one
                    // is where the mouse is".
                    if (!item.Lit) continue;
                    float ty = area.Top + area.Height / 2f;
                    float tx = area.Right - pad - Cell / 2f;
                    float arm = Cell * 0.28f;
                    using (var mark = new Pen(theme.Accent, 1.8f))
                    {
                        g.DrawLine(mark, tx - arm, ty, tx - arm * 0.25f, ty + arm * 0.7f);
                        g.DrawLine(mark, tx - arm * 0.25f, ty + arm * 0.7f, tx + arm, ty - arm * 0.7f);
                    }
                }
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing && _font != null) _font.Dispose();
                base.Dispose(disposing);
            }
        }
    }
}
