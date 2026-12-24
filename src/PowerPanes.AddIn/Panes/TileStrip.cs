using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// A row of RIBBON-SIZED buttons: the drawing on top, its name underneath.
    ///
    /// WHY NOT <see cref="IconStrip"/>. A 22px cell is right for a row of eight dash
    /// patterns, where the picture IS the name and nobody needs telling what a dotted line
    /// is. It is wrong for the four PowerPause commands, which are infrequent, two of them
    /// rewrite slides, and none has a natural picture -- Split at Bookmarks and Merge
    /// Videos/Slides are sentences, not symbols, so a 22px glyph for each means hovering to
    /// find out which is which every single time. The owner asked for these to look like a
    /// large ribbon button, and a large ribbon button is exactly an icon with its label
    /// beneath it.
    ///
    /// THE TILES SHARE THE WIDTH RATHER THAN CLAIMING A FIXED ONE. A task pane is resizable
    /// and the owner does resize it, so two tiles are each half of whatever there is. A
    /// fixed width would either leave a gap at 400px or clip at 240px.
    /// </summary>
    internal class TileStrip : Control
    {
        /// <summary>
        /// Tall enough for a 24px drawing and TWO FULL LINES of label.
        ///
        /// Measured against the longest labels PowerPause carries: 24 for the drawing, 26
        /// for the words, and the rest is margin. The first cut gave the words 22px, which
        /// is exactly two lines at 8.25pt and therefore clips a descender -- the one pixel
        /// that makes "Split at Bookmarks" read as cropped rather than as wrapped.
        /// </summary>
        internal const int Height2Line = 58;

        private const int GapLogical = 4;
        private const int IconBoxLogical = 24;

        /// <summary>Both through the owner's button scale -- see <see cref="PaneTheme.Scale"/>.</summary>
        private int Gap { get { return _theme.S(GapLogical); } }
        private int IconBox { get { return _theme.S(IconBoxLogical); } }

        private class Tile
        {
            internal Icon Icon;
            internal string Label;
            internal string Tip;
        }

        private readonly List<Tile> _tiles = new List<Tile>();
        private readonly HashSet<int> _off = new HashSet<int>();

        /// <summary>
        /// The tiles that are ON and stay on, as against <see cref="_flash"/>, which fades
        /// after 170ms, and <see cref="_nudge"/>, which is the add-in asking for a press.
        ///
        /// A tile strip is a row of COMMANDS, and a command has no state to show -- but
        /// PowerPause's bookmark tiles do, so one tile being held on is a thing a strip has
        /// to be able to say.
        /// </summary>
        private readonly HashSet<int> _on = new HashSet<int>();

        private PaneTheme _theme;
        private ToolTip _tip;
        private string _shownTip;
        private int _hot = -1;
        private int _flash = -1;

        /// <summary>
        /// A tile held lit until something clears it, as against <see cref="_flash"/>,
        /// which is the 170ms acknowledgement of a press.
        ///
        /// It is how PowerPath points at the next step. The three presses are a sequence
        /// and the middle one belongs to PowerPoint, so after a build the add-in has to
        /// say "now that one" -- and lighting the button says it where somebody is already
        /// looking, which a message box does not.
        /// </summary>
        private int _nudge = -1;
        private Timer _flashOff;
        private readonly Font _labelFont;

        internal event Action<TileStrip, int> Picked;

        internal TileStrip(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint
                     | ControlStyles.SupportsTransparentBackColor
                     | ControlStyles.StandardClick, true);
            BackColor = Color.Transparent;
            TabStop = false;
            _labelFont = new Font("Segoe UI", theme.Points(8.25f));
        }

        /// <summary>Icon, label, tooltip -- three per tile, in that order.</summary>
        internal void SetItems(ToolTip tip, params object[] iconLabelTip)
        {
            _tip = tip;
            _tiles.Clear();
            _off.Clear();
            for (int i = 0; i + 2 < iconLabelTip.Length; i += 3)
                _tiles.Add(new Tile
                {
                    Icon = (Icon)iconLabelTip[i],
                    Label = (string)iconLabelTip[i + 1],
                    Tip = (string)iconLabelTip[i + 2]
                });
            Invalidate();
        }

        internal int Count { get { return _tiles.Count; } }

        /// <summary>
        /// Grays one tile and stops it answering the mouse. Cheap to call every poll: it
        /// repaints only when the answer actually changed.
        /// </summary>
        internal void SetItemEnabled(int index, bool enabled)
        {
            if (index < 0 || index >= _tiles.Count) return;
            bool was = !_off.Contains(index);
            if (was == enabled) return;
            if (enabled) _off.Remove(index); else _off.Add(index);
            Invalidate();
        }

        /// <summary>
        /// Lights a tile and leaves it lit. Cheap to call on every poll: it repaints only
        /// when the answer actually changed, which is what lets the pane toggles simply
        /// ask PowerPoint three times a second rather than subscribe to anything.
        /// </summary>
        internal void SetItemOn(int index, bool on)
        {
            if (index < 0 || index >= _tiles.Count) return;
            if (_on.Contains(index) == on) return;
            if (on) _on.Add(index); else _on.Remove(index);
            Invalidate();
        }

        internal bool IsItemOn(int index) { return _on.Contains(index); }

        internal void ApplyTheme(PaneTheme theme) { _theme = theme; Invalidate(); }

        /// <summary>Holds one tile lit as the suggested next step, or -1 for none.</summary>
        internal int Nudge
        {
            get { return _nudge; }
            set
            {
                if (_nudge == value) return;
                _nudge = value;
                Invalidate();
            }
        }

        /// <summary>Where a tile is, so a caller can put a tooltip under it.</summary>
        internal Rectangle TileBounds(int index) { return TileAt(index); }

        private Rectangle TileAt(int index)
        {
            if (_tiles.Count == 0) return Rectangle.Empty;
            int span = Width - Gap * Math.Max(0, _tiles.Count - 1);
            int each = Math.Max(10, span / _tiles.Count);
            return new Rectangle(index * (each + Gap), 0, each, Height);
        }

        private int HitTest(Point where)
        {
            for (int i = 0; i < _tiles.Count; i++)
                if (TileAt(i).Contains(where)) return i;
            return -1;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            int hot = Enabled ? HitTest(e.Location) : -1;
            if (hot != _hot)
            {
                _hot = hot;
                Cursor = hot >= 0 && !_off.Contains(hot) ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }

            // One control, several buttons, so the tooltip is retargeted as the pointer
            // moves rather than set once -- the same arrangement IconStrip uses.
            string tip = hot >= 0 ? _tiles[hot].Tip : null;
            if (_tip != null && tip != _shownTip)
            {
                _shownTip = tip;
                _tip.SetToolTip(this, tip ?? string.Empty);
            }
            base.OnMouseMove(e);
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
            int hit = HitTest(e.Location);
            if (hit < 0 || _off.Contains(hit)) return;
            Flash(hit);
            var handler = Picked;
            if (handler != null) handler(this, hit);
        }

        /// <summary>
        /// Lights a tile for a moment. Split and Merge both show a report afterwards, but
        /// Add Bookmark finishes invisibly, and a button that gives no sign it was pressed
        /// reads as broken -- the same reason IconStrip flashes.
        /// </summary>
        private void Flash(int index)
        {
            _flash = index;
            Invalidate();
            if (_flashOff == null)
            {
                _flashOff = new Timer { Interval = 170 };
                _flashOff.Tick += delegate { _flashOff.Stop(); _flash = -1; Invalidate(); };
            }
            _flashOff.Stop();
            _flashOff.Start();
        }

        protected override void OnEnabledChanged(EventArgs e) { base.OnEnabledChanged(e); Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            for (int i = 0; i < _tiles.Count; i++)
            {
                Rectangle tile = TileAt(i);
                bool available = Enabled && !_off.Contains(i);
                bool hot = i == _hot && available;
                // TWO KINDS OF LIT, AND THEY ARE NOT THE SAME EVENT. _flash is the 170ms
                // acknowledgement that a button was pressed, so it speaks in the pane's own
                // Accent. _nudge is the add-in asking for a press that has not happened
                // yet, and the owner wanted that louder -- orange, a heavier border, a
                // stronger wash. Sharing one color made the next step look like something
                // that had already been done.
                bool nudged = i == _nudge;
                bool on = _on.Contains(i);
                bool lit = i == _flash || nudged || on;
                Color mark = nudged ? _theme.Nudge : _theme.Accent;

                // UNFRAMED STILL FILLS, because the wash is how a bare symbol says it is
                // hovered or switched on. What goes is the outline, which is the part that
                // was costing the glyph its room.
                if (hot || lit)
                    using (var fill = new SolidBrush(lit
                               ? GlyphButton.Blend(mark, _theme.Background, nudged ? 0.34f : 0.25f)
                               : GlyphButton.Blend(_theme.Text, _theme.Background, 0.10f)))
                        g.FillRectangle(fill, tile);

                if (nudged || on)
                    using (var edge = new Pen(mark, 2f))
                        g.DrawRectangle(edge, tile.Left + 1, tile.Top + 1,
                                        tile.Width - 3, tile.Height - 3);
                else
                    using (var edge = new Pen(GlyphButton.Blend(_theme.Text, _theme.Background,
                                                                available ? 0.22f : 0.10f)))
                        g.DrawRectangle(edge, tile.Left, tile.Top, tile.Width - 1, tile.Height - 1);

                Color ink = !available ? _theme.FieldBorder : lit ? mark : _theme.Text;

                int iconBox = Math.Min(IconBox, tile.Width - _theme.S(2));
                var box = new Rectangle(tile.Left + (tile.Width - iconBox) / 2,
                                        tile.Top + _theme.S(4), iconBox, iconBox);
                Icons.Draw(g, _tiles[i].Icon, box, ink, _theme);

                // WordBreak, so "Split at Bookmarks" becomes two lines instead of an
                // ellipsis. NoPrefix for the same reason every other label in this pane
                // carries it: an ampersand would otherwise render as an accelerator.
                var words = new Rectangle(tile.Left + 2, box.Bottom + 1,
                                          tile.Width - 4, Math.Max(10, tile.Bottom - box.Bottom - 3));
                TextRenderer.DrawText(g, _tiles[i].Label, _labelFont, words, ink,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.Top
                    | TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix
                    | TextFormatFlags.WordEllipsis);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { if (_flashOff != null) _flashOff.Dispose(); } catch { }
                try { _labelFont.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }
    }
}
