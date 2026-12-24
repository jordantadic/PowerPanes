using System;
using System.Drawing;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// The tooltip that says what to do NEXT, in the same orange as the button it points at.
    ///
    /// ## WHY IT IS A SEPARATE ToolTip
    ///
    /// A WinForms ToolTip can only be colored by taking its drawing over wholesale
    /// (`OwnerDraw`), and that setting belongs to the ToolTip, not to the call. Setting it
    /// on the shared `Tip` would repaint all 114 hover tips in the pane -- so the loud one
    /// is its own instance, used only by <see cref="PathSection"/>, and every ordinary tip
    /// still looks exactly like PowerPoint's.
    ///
    /// The owner, 2026-12-03: "It might be good to change the color of the tooltip too so
    /// it's more eye catching." A hover tip is something you went looking for; this one
    /// arrives unasked, after a command finishes, and has to be read before it fades.
    ///
    /// ## OWNER DRAWING MEANS MEASURING TOO
    ///
    /// `OwnerDraw` hands over the paint but not the size, so a tip wider than Windows
    /// guessed is simply clipped -- and the text here is two lines of instruction. `Popup`
    /// is where the size is settled, measured from the real text with the real font, which
    /// is why both events are wired rather than just `Draw`.
    /// </summary>
    internal sealed class LoudTip : ToolTip
    {
        /// <summary>Breathing room around the text, in device pixels at this pane's scale.</summary>
        private readonly int _pad;

        private readonly Color _fill;
        private readonly Color _edge;
        private readonly Color _ink;
        private readonly Font _font;

        /// <summary>
        /// The text of the tip now showing.
        ///
        /// `Show(text, ...)` does NOT go through SetToolTip, so `GetToolTip` answers empty
        /// in Popup -- and Popup is the only place the size can be set. Nothing else knows
        /// the string at that moment, so it is kept here.
        /// </summary>
        private string _showing = string.Empty;

        internal LoudTip(PaneTheme theme)
        {
            _pad = theme.S(7);

            // THE SAME ORANGE IN BOTH THEMES, AND NEAR-BLACK TEXT ON IT.
            //
            // This is the one piece of the pane that does not follow the theme, and the
            // reason is contrast arithmetic rather than taste. The theme's Nudge orange is
            // chosen to be read as a thin line and a glyph ON THE PANE'S BACKGROUND; it is
            // the wrong color to fill a surface with. White text on the dark theme's
            // orange measures 2.5:1, and darkening it far enough to carry white text turns
            // it brown -- which is the opposite of "more eye catching".
            //
            // So the tip is the PANE'S OWN orange with dark text, which measures 6.0:1
            // and still looks like a warning. A tooltip is an overlay rather than part of
            // the pane, so it is allowed to look the same in both themes; check-play.ps1
            // measures the contrast rather than trusting this paragraph.
            //
            // It used to be a brighter orange of its own (0xF59B2E, 7.9:1). The owner set
            // one orange for the whole add-in on 2026-12-04, so this now reads from the
            // theme and the only thing hand-picked here is the darker edge.
            _fill = theme.Nudge;
            _edge = Color.FromArgb(0xB3, 0x4B, 0x00);
            _ink = Color.FromArgb(0x2B, 0x16, 0x00);

            // ONE FONT FOR MEASURING AND DRAWING. Popup has no font to offer and Draw
            // does, so taking each event's own would size the tip with one font and paint
            // it with another -- a clipped last word, intermittently.
            _font = new Font("Segoe UI", theme.Points(9f));

            OwnerDraw = true;
            // No InitialDelay or ReshowDelay: this tip is only ever shown explicitly, by
            // Show(), so the hover timings never come into it.
            AutoPopDelay = 20000;
            Popup += OnPopup;
            Draw += OnDraw;
        }

        private static readonly TextFormatFlags Format =
            TextFormatFlags.NoPrefix | TextFormatFlags.WordBreak | TextFormatFlags.Left
            | TextFormatFlags.Top;

        /// <summary>Shows it under something, for a while. The only way this tip appears.</summary>
        internal void Say(string text, Control near, int x, int y, int milliseconds)
        {
            // WRAPPED TO THE SAME COLUMN AS EVERY OTHER TIP IN THE ADD-IN. See
            // Tips.Columns: measuring against a pixel width of its own is what made this
            // one half as wide again as the hover tip on the button beside it.
            _showing = Tips.Wrap(text ?? string.Empty, Tips.Columns);
            Show(_showing, near, x, y, milliseconds);
        }

        /// <summary>How long a next-step instruction stays up before it fades.</summary>
        private const int Linger = 9000;

        /// <summary>
        /// Lights a tile and says, under it, what to do next.
        ///
        /// THIS REPLACES A PARAGRAPH IN A MESSAGE BOX, twice over now. The owner asked for
        /// it on PowerPath first -- "a tooltip that pops up under the Insert Zooms command
        /// while the button is highlighted to draw attention to it as the next step" -- and
        /// then on Spotlight, where he asked for the reports to go entirely: "I feel like
        /// the tooltips are good enough." Instructions belong next to the control they are
        /// about, not in a dialog that has to be dismissed before you can follow them.
        ///
        /// The tooltip is shown for a while and then left alone; the LIGHT is what stays,
        /// until the button is pressed. A prompt that will not go away is worse than no
        /// prompt, and a light that quietly persists is easy to ignore.
        ///
        /// IT LIVES HERE RATHER THAN IN EACH SECTION because the second caller is where a
        /// copy would have drifted: PowerPath lights its tile and shows a tip at a quarter
        /// of the tile's width, and PowerPause would have grown its own slightly different
        /// version of the same four lines.
        /// </summary>
        internal void PointAt(TileStrip strip, int index, string what)
        {
            try
            {
                strip.Nudge = index;
                Rectangle tile = strip.TileBounds(index);
                if (tile.IsEmpty) return;
                Say(what, strip, tile.Left + tile.Width / 4, tile.Bottom + 2, Linger);
            }
            catch (Exception ex) { Log.Error("pointing at the next step", ex); }
        }

        private void OnPopup(object sender, PopupEventArgs e)
        {
            try
            {
                if (_showing.Length == 0) return;
                // THE TEXT ARRIVES ALREADY BROKEN (see Say), so this measures rather than
                // wraps: the proposed width is deliberately far wider than any line can be,
                // and the answer comes back as the longest line. Proposing a pixel width
                // here instead is what let this tip set its own width and drift away from
                // the rest of the add-in.
                Size measured = TextRenderer.MeasureText(_showing, _font,
                                                         new Size(4000, 4000), Format);
                e.ToolTipSize = new Size(measured.Width + _pad * 2, measured.Height + _pad * 2);
            }
            catch (Exception ex) { Log.Error("sizing the next-step tooltip", ex); }
        }

        private void OnDraw(object sender, DrawToolTipEventArgs e)
        {
            try
            {
                using (var back = new SolidBrush(_fill)) e.Graphics.FillRectangle(back, e.Bounds);
                using (var pen = new Pen(_edge, 2f))
                    e.Graphics.DrawRectangle(pen, e.Bounds.Left + 1, e.Bounds.Top + 1,
                                             e.Bounds.Width - 3, e.Bounds.Height - 3);

                Rectangle words = Rectangle.Inflate(e.Bounds, -_pad, -_pad);
                TextRenderer.DrawText(e.Graphics, e.ToolTipText, _font, words, _ink, Format);
            }
            catch (Exception ex) { Log.Error("drawing the next-step tooltip", ex); }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { try { _font.Dispose(); } catch { } }
            base.Dispose(disposing);
        }
    }
}
