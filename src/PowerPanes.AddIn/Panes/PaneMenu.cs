using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// One small drop-down, at the right end of every pane's caption row, holding all four
    /// panes.
    ///
    /// ## WHY IT IS NOT IN OFFICE'S OWN MENU
    ///
    /// The owner, 2026-12-04: "Would it be possible to add Pane toggle buttons to the 'Task
    /// Pane Options' drop-down menu? If that one can't be edited, can you add a second
    /// drop-down next to it?"
    ///
    /// IT CANNOT BE EDITED. The chevron beside the X belongs to the task pane FRAME, which
    /// Office draws outside our window entirely -- a custom task pane hands Office a
    /// control and Office wraps it. Move, Resize and Close are the whole menu and there is
    /// no API to add a fifth item, no CommandBar behind it to extend, and nothing in the
    /// CTP object model that mentions it. So this is the second drop-down he asked for,
    /// one row down from the chevron, which is as near to "next to it" as a window we do
    /// not own allows.
    ///
    /// ## ALL FOUR, ON ALL FOUR
    ///
    /// "All four panes should be in each drop-down on each pane - that way, no matter which
    /// ones are open/closed, the user can toggle all panes." That includes the pane the
    /// menu is drawn on, which is the one case the old switch strip could not offer: a
    /// switch that puts away the pane it is standing on cannot be pressed twice, but a MENU
    /// item can, because the menu is somewhere else next time.
    ///
    /// ## IT STILL PUTS THE RIBBON RIGHT
    ///
    /// <see cref="Sync"/> is what the strip of switches was really for, and it survives it:
    /// it reads which panes are open on the poll each pane already runs, and invalidates
    /// the ribbon when one has appeared or vanished behind everybody's back. A ribbon
    /// toggle does not hold its own state -- it answers getPressed when Office decides to
    /// ask, and closing a pane with its own X calls nothing of ours -- so without this the
    /// Home tab stays lit describing a pane that is gone. That was the complaint this
    /// started as, and the answer is a poll rather than a second COM event sink.
    /// </summary>
    internal sealed class PaneMenu : Control
    {
        private static readonly string[] Panes =
        {
            FormatPane.ProgIdName, SelectionPane.ProgIdName,
            MovePane.ProgIdName, PlayPane.ProgIdName
        };

        private static readonly string[] Titles =
        {
            "PowerProperties", "PowerLayers", "PowerMove", "PowerPlay"
        };

        private static readonly Icon[] Glyphs =
        {
            Icon.PaneProperties, Icon.PaneLayers, Icon.PaneMove, Icon.PanePlay
        };

        /// <summary>
        /// The button, in logical pixels: WIDER THAN IT IS TALL, and both numbers matter.
        ///
        /// The height is bounded by the caption row it sits in -- PowerLayers and PowerPlay
        /// give that row 24 logical pixels, so 20 is as tall as it can be. The width is the
        /// height again for a SQUARE glyph plus a strip for the chevron: drawn in a square
        /// button the glyph had 15 pixels less the chevron's 5, and the page it is supposed
        /// to be came out as a slab one pixel wide.
        /// </summary>
        internal const int Wide = 26;
        internal const int High = 20;

        private PaneTheme _theme;
        private readonly IconMenu _menu;
        private bool _hot;
        private bool _open;
        private bool[] _lastSeen;

        /// <summary>The update row's words when the menu was last opened, or null for no row.</summary>
        private string _update;

        /// <summary>Whether the button was last drawn in orange for a waiting update.</summary>
        private bool _drewUpdate;

        internal PaneMenu(PaneTheme theme, ToolTip tip)
        {
            _theme = theme;
            _menu = new IconMenu(theme);
            _menu.Closed += delegate { _open = false; Invalidate(); };

            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint
                     | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
            TabStop = false;
            Size = new Size(theme.S(Wide), theme.S(High));

            if (tip != null)
                tip.SetToolTip(this, Tips.Write("Panes",
                    "Opens and closes any of the four PowerPanes panes.",
                    "Every pane carries this menu and every menu lists all four, so"
                    + " whichever ones are open you can reach the ones that are not.",
                    "A tick means that pane is on screen now."));
        }

        internal void ApplyTheme(PaneTheme theme)
        {
            _theme = theme;
            _menu.ApplyTheme(theme);
            Size = new Size(theme.S(Wide), theme.S(High));
            Invalidate();
        }

        // ---------------- opening and toggling ----------------

        protected override void OnMouseEnter(EventArgs e) { _hot = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hot = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Open();
        }

        /// <summary>Drops the list. Public to the pane so a keyboard route could reach it.</summary>
        internal void Open()
        {
            try
            {
                var items = new List<IconMenu.Item>();
                for (int i = 0; i < Panes.Length; i++)
                    items.Add(new IconMenu.Item
                    {
                        Glyph = Glyphs[i],
                        Text = Titles[i],
                        Lit = Shown(i)
                    });
                // Only while there is one, so the menu is four panes on every other day.
                _update = Updates.Waiting;
                if (_update != null)
                    items.Add(new IconMenu.Item { Glyph = Icon.PaneSwitch, Tint = _theme.Nudge, Text = _update });

                _open = true;
                Invalidate();

                // RIGHT-ALIGNED UNDER THE BUTTON. The button sits at the right edge of a
                // pane that is 285 pixels wide at its narrowest, and the list is wider than
                // the button -- dropped from the left corner it would hang off the pane and
                // over the slide.
                Size size = _menu.MeasureFor(items);
                var cell = new Rectangle(Width - size.Width, 0, size.Width, Height);
                _menu.Show(this, cell, items, -1, Chose);
            }
            catch (Exception ex) { Log.Error("opening the panes menu", ex); }
        }

        private void Chose(int index)
        {
            try
            {
                if (index == Panes.Length && _update != null)
                {
                    // After the menu has gone: the question this opens is a dialog, and a
                    // dialog opened from inside a closing drop-down comes up behind it.
                    BeginInvoke((Action)Updates.PressWaiting);
                    return;
                }
                if (index < 0 || index >= Panes.Length) return;
                Action<string, bool> show = Connect.ShowPane;
                if (show == null) return;

                // ASKED, NOT REMEMBERED. The tick in the menu was a picture of what the
                // last poll saw, and between that poll and this click the pane may have
                // been closed from its own X -- so the new state comes from what is on
                // screen RIGHT NOW. Reading it from the tick would toggle the wrong way
                // exactly once after every manual close.
                show(Panes[index], !Shown(index));
                Sync();
            }
            catch (Exception ex) { Log.Error("toggling a pane", ex); }
        }

        private static bool Shown(int index)
        {
            Func<string, bool> shown = Connect.PaneShown;
            return shown != null && shown(Panes[index]);
        }

        /// <summary>
        /// Reads which panes are open and tells the ribbon when that has changed. Cheap
        /// enough for the 300ms poll every pane already runs; see the class note.
        /// </summary>
        internal void Sync()
        {
            try
            {
                if (_drewUpdate != (Updates.Waiting != null)) Invalidate();
                bool moved = false;
                if (_lastSeen == null) { _lastSeen = new bool[Panes.Length]; moved = true; }
                for (int i = 0; i < Panes.Length; i++)
                {
                    bool open = Shown(i);
                    if (open != _lastSeen[i]) { _lastSeen[i] = open; moved = true; }
                }
                if (moved && Connect.RefreshRibbon != null) Connect.RefreshRibbon();
            }
            catch (Exception ex) { Log.Error("reading which panes are open", ex); }
        }

        // ---------------- painting ----------------

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            if (_open || _hot)
                using (var fill = new SolidBrush(
                           GlyphButton.Blend(_open ? _theme.Accent : _theme.Text,
                                             _theme.Background, _open ? 0.22f : 0.10f)))
                    g.FillRectangle(fill, 0, 0, Width, Height);

            // NO BORDER UNTIL IT IS POINTED AT. This sits in a caption row beside a shape's
            // name, not in a toolbar; an outlined box up there reads as a field somebody
            // should type in.
            // THE GLYPH GETS A SQUARE AND THE CHEVRON GETS WHAT IS LEFT. Handing the
            // drawing the whole button stretches a page into a letterbox; handing it the
            // button less the chevron stretches it the other way.
            // ORANGE MEANS AN UPDATE IS WAITING, the add-in's one color for "press this next".
            // It is the whole announcement: a box at startup would land in front of somebody
            // about to present.
            _drewUpdate = Updates.Waiting != null;
            Color ink = _drewUpdate ? _theme.Nudge : _theme.Text;
            Icons.Draw(g, Icon.PaneSwitch, new Rectangle(0, 0, Height, Height), ink, _theme);

            float cx = Height + (Width - Height) / 2f;
            float cy = Height / 2f;
            using (var brush = new SolidBrush(ink))
                g.FillPolygon(brush, new[]
                {
                    new PointF(cx - 3f, cy - 1.5f),
                    new PointF(cx + 3f, cy - 1.5f),
                    new PointF(cx, cy + 2f)
                });
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { try { _menu.Dispose(); } catch { } }
            base.Dispose(disposing);
        }
    }
}
