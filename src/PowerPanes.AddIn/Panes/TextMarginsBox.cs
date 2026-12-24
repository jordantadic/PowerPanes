using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// A picture of a text box with each internal margin written in the gap it controls, and
    /// the vertical alignment down the side it moves the text along.
    ///
    /// Pulled out of the Text section so that section can be an ordinary stack of labeled
    /// rows like Fill and Line, with this as its first row. It reads and writes PowerPoint
    /// itself, because everything it needs is the text frame.
    /// </summary>
    internal class TextMarginsBox : Control
    {
        private const int Pad = 10;
        // Tall enough that the bottom of the drawing lines up with the bottom of the
        // line-spacing box beside it: 2 (top) + 64 (three 20px anchor buttons and their
        // gaps) + 6 + 21 = 93, less the 2 the box starts at.
        private const int BoxHeight = 91;
        private const int SideGap = 60;      // room for a margin box either side, inside the box
        private const int EndGap = 28;       // and above and below, clear of the outline
        // The column to the right of the drawing: the vertical alignment buttons, and the
        // line spacing under them. Both are about where text sits DOWN the shape, which is
        // the axis this edge of the picture stands for.
        private const int StripGutter = 58;
        private const int AnchorCell = 20;
        private const int FieldW = 54;
        private const int FieldH = 21;
        private const int LockCell = 22;

        // MsoVerticalAnchor. 2 and 5 are the baseline variants, which PowerPoint's own pane
        // does not offer either.
        private static readonly int[] AnchorValues = { 1, 3, 4 };

        private readonly PaneTheme _theme;
        private readonly DimField _left;
        private readonly DimField _right;
        private readonly DimField _top;
        private readonly DimField _bottom;
        private readonly IconStrip _anchor;

        /// <summary>
        /// THE FOUR MARGIN LOCKS: Full Symmetry in the box's top-left corner, Zero Margin
        /// in the top-right, and the two pair locks side by side at the bottom right,
        /// bottom-justified with the bottom box (owner, 2026-11-27).
        ///
        /// The first cut put each pair lock next to the field it leaves editable, so the
        /// adjacency said which way the pair was driven. The horizontal one then overlapped
        /// its neighbour, and the owner chose the tidier pair over the hint -- the tooltips
        /// carry it instead. Bottom drives top; right drives left; Full drives all three
        /// from bottom. THE DIMMED BOX IS STILL THE SIGNAL: whichever box grays out is the
        /// follower.
        /// </summary>
        private readonly IconStrip _lockV;
        private readonly IconStrip _lockH;
        private readonly IconStrip _lockAll;
        private readonly IconStrip _lockZero;

        /// <summary>
        /// The selection the locks were set on. A LOCK IS A STATEMENT ABOUT ONE SHAPE, so
        /// it is dropped when the selection moves -- switching a lock on rewrites the
        /// mirrored side at once, so a lock that survived would silently rewrite the
        /// margins of every shape the owner merely clicked through.
        /// </summary>
        private string _lockedOn;
        private readonly DimField _spacing;
        private readonly Font _sample;

        private ShapeContext _context = ShapeContext.Empty();
        private bool _writing;
        private int _anchorValue = 1;
        private bool _live;

        private Rectangle _box;
        private Rectangle _inner;

        internal TextMarginsBox(PaneTheme theme, ToolTip tips)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = theme.Background;
            Font = new Font("Segoe UI", 9f);
            _sample = new Font("Segoe UI", 8f);
            Height = BoxHeight + 10;

            _left = NewMargin(tips, "Left margin", "The gap between the shape's left edge and its text.");
            _right = NewMargin(tips, "Right margin", "The gap between the shape's right edge and its text.");
            _top = NewMargin(tips, "Top margin", "The gap between the shape's top edge and its text.");
            _bottom = NewMargin(tips, "Bottom margin", "The gap between the shape's bottom edge and its text.");

            _anchor = new IconStrip(theme) { Vertical = true, Cell = AnchorCell };
            _anchor.SetItems(tips,
                Icon.TextTop, Tips.Write("Align top", "The text sits at the top of the shape."),
                Icon.TextMiddle, Tips.Write("Align middle", "The text sits in the middle of the shape."),
                Icon.TextBottom, Tips.Write("Align bottom", "The text sits at the bottom of the shape."));
            _anchor.Picked += delegate (IconStrip strip, int index) { SetAnchor(AnchorValues[index]); };
            Controls.Add(_anchor);

            // 0.01 a notch: line spacing lives in the second decimal, and a tenth of a line
            // is a visible jump rather than a nudge.
            _spacing = new DimField(theme) { IsPlain = true, Step = 0.01, StepFine = 0.01, StepCoarse = 0.1 };
            _spacing.Committed += OnSpacingCommitted;
            _spacing.SetTip(tips, Tips.Write("Line spacing",
                "A multiple of the line height: 1 is single, 1.5 is one and a half.",
                "Scroll the wheel or press the arrow keys to change it by 0.01. Hold Ctrl"
                + " for 0.1."));
            Controls.Add(_spacing);

            _lockV = NewLock(tips, Icon.SymmetryVertical, Tips.Write("Vertical Symmetry Lock",
                "Keeps the TOP margin equal to the bottom one.",
                "The bottom box stays yours to edit and the top one follows it, which is"
                + " why this button sits beside the bottom box.",
                "Switching it on copies the bottom margin over the top one straight away."));
            _lockH = NewLock(tips, Icon.SymmetryHorizontal, Tips.Write("Horizontal Symmetry Lock",
                "Keeps the LEFT margin equal to the right one.",
                "The right box stays yours to edit and the left one follows it.",
                "Switching it on copies the right margin over the left one straight away."));
            _lockAll = NewLock(tips, Icon.SymmetryAll, Tips.Write("Full Symmetry Lock",
                "Keeps all four margins equal, driven by the bottom box.",
                "It takes over from the other two symmetry locks and grays them out, along"
                + " with every box except the bottom one.",
                "Switching it on copies the bottom margin over the other three."));
            _lockZero = NewLock(tips, Icon.MarginZero, Tips.Write("Zero Margin Lock",
                "Sets all four margins to 0.00 and holds them there.",
                "Every box and every other lock grays out while it is on.",
                "Switching it OFF leaves the margins at zero and simply makes them"
                + " editable again -- it does not put the old numbers back."));
        }

        private IconStrip NewLock(ToolTip tips, Icon icon, string tip)
        {
            var strip = new IconStrip(_theme) { MultiToggle = true, Cell = LockCell };
            strip.SetItems(tips, icon, tip);
            strip.Picked += delegate (IconStrip which, int index) { OnLockPicked(which); };
            Controls.Add(strip);
            return strip;
        }

        private DimField NewMargin(ToolTip tips, string title, string what)
        {
            var field = new DimField(_theme) { IsSizeDimension = false };
            field.Step = Units.Step;
            field.StepFine = Units.Step / 5.0;
            field.StepCoarse = Units.Step * 10.0;
            field.Committed += OnMarginCommitted;
            field.SetTip(tips, Tips.Write(title, what,
                "Scroll the wheel or press the arrow keys to change it. Enter accepts, Esc"
                + " reverts."));
            Controls.Add(field);
            return field;
        }

        internal void Read(ShapeContext context, dynamic frame)
        {
            if (_writing) return;
            _context = context;
            _live = frame != null;

            string now = SelectionTag(context);
            if (now != _lockedOn)
            {
                _lockedOn = now;
                _lockV.SetOn(0, false);
                _lockH.SetOn(0, false);
                _lockAll.SetOn(0, false);
                _lockZero.SetOn(0, false);
            }

            SetEnabled(_live);
            if (!_live) { Invalidate(); return; }

            ShowMargin(_left, delegate { return frame.MarginLeft; });
            ShowMargin(_right, delegate { return frame.MarginRight; });
            ShowMargin(_top, delegate { return frame.MarginTop; });
            ShowMargin(_bottom, delegate { return frame.MarginBottom; });

            double spacing;
            _spacing.Value = Om.TryNumber(delegate { return frame.TextRange.ParagraphFormat.SpaceWithin; },
                                          out spacing) ? Units.FormatPlain(spacing) : string.Empty;

            double anchor;
            if (Om.TryNumber(delegate { return frame.VerticalAnchor; }, out anchor))
            {
                _anchorValue = (int)anchor;
                _anchor.SelectedIndex = Array.IndexOf(AnchorValues, _anchorValue);
                Invalidate();
            }
            else _anchor.SelectedIndex = -1;
        }

        /// <summary>
        /// Blank rather than zero when the shapes disagree. A ShapeRange answers the mixed
        /// sentinel, and showing that as a margin would be showing -29826 inches.
        /// </summary>
        private static void ShowMargin(DimField field, Func<object> read)
        {
            double points;
            field.Value = Om.TryNumber(read, out points) ? Units.Format(points) : string.Empty;
        }

        private void SetEnabled(bool on)
        {
            _anchor.Enabled = on;
            _spacing.SetEnabled(on);
            SyncLocks();   // owns the four margin boxes, because a lock dims one
        }

        /// <summary>Enough of the selection to notice it changing.</summary>
        private static string SelectionTag(ShapeContext context)
        {
            if (context == null || !context.HasSelection) return "none";
            try { return context.Count + ":" + context.Range.Item(1).Name; }
            catch { return context.Count + ":?"; }
        }

        /// <summary>
        /// Who is lit and who is gray. PRECEDENCE IS Zero > Full > the two pair locks, and
        /// an overruled lock is switched OFF as well as grayed: a lit button that does
        /// nothing is worse than no button at all.
        /// </summary>
        private void SyncLocks()
        {
            bool zero = _lockZero.IsOn(0);
            bool all = !zero && _lockAll.IsOn(0);
            bool v = !zero && !all && _lockV.IsOn(0);
            bool h = !zero && !all && _lockH.IsOn(0);

            _lockZero.SetItemEnabled(0, _live);
            _lockAll.SetItemEnabled(0, _live && !zero);
            _lockV.SetItemEnabled(0, _live && !zero && !all);
            _lockH.SetItemEnabled(0, _live && !zero && !all);

            // The bottom box is the master under every lock, so it is the last to go gray.
            _bottom.SetEnabled(_live && !zero);
            _right.SetEnabled(_live && !zero && !all);
            _top.SetEnabled(_live && !zero && !all && !v);
            _left.SetEnabled(_live && !zero && !all && !h);
        }

        /// <summary>
        /// Switching a lock ON applies it at once. The alternative -- waiting for the next
        /// edit -- leaves the pane showing a locked pair holding two different numbers,
        /// which reads as the lock not working.
        /// </summary>
        private void OnLockPicked(IconStrip which)
        {
            double master;
            if (which == _lockZero && _lockZero.IsOn(0))
            {
                _lockAll.SetOn(0, false);
                _lockV.SetOn(0, false);
                _lockH.SetOn(0, false);
                Mirror(0, true, true, true, true);
            }
            else if (which == _lockAll && _lockAll.IsOn(0))
            {
                _lockV.SetOn(0, false);
                _lockH.SetOn(0, false);
                if (MasterMargin(true, out master))
                    Mirror(master, true, true, true, false);
            }
            else if (which == _lockV && _lockV.IsOn(0))
            {
                if (MasterMargin(true, out master))
                    Mirror(master, true, false, false, false);
            }
            else if (which == _lockH && _lockH.IsOn(0))
            {
                if (MasterMargin(false, out master))
                    Mirror(master, false, true, false, false);
            }
            SyncLocks();
        }

        /// <summary>
        /// The master margin, READ FROM THE SHAPE rather than from the box that displays
        /// it. Measured: taking it from the box instead turned a bottom margin of 15.00pt
        /// into a top margin of 15.12 -- the box shows 0.21", two decimals of an inch, and
        /// 0.21 x 72 is 15.12. Both read "0.21" on screen, so nothing looks wrong, and
        /// every further toggle walks the number further out.
        /// </summary>
        private bool MasterMargin(bool bottom, out double points)
        {
            points = 0;
            if (_context.Range == null) return false;
            dynamic frame = null;
            try { frame = _context.Range.TextFrame2; }
            catch (Exception ex) { Log.Error("reading TextFrame2 for a margin lock", ex); return false; }
            if (frame == null) return false;
            // A ShapeRange whose shapes disagree answers the mixed sentinel, which
            // Om.TryNumber rejects -- so a lock over a mixed selection lights up and
            // waits for a number, rather than writing -29826 inches to every shape.
            return bottom ? Om.TryNumber(delegate { return frame.MarginBottom; }, out points)
                          : Om.TryNumber(delegate { return frame.MarginRight; }, out points);
        }

        /// <summary>Writes one number into whichever margins the flags name.</summary>
        private void Mirror(double points, bool top, bool left, bool right, bool bottom)
        {
            if (_context.Range == null) return;
            if (points < 0) points = 0;
            try
            {
                _writing = true;
                dynamic frame = _context.Range.TextFrame2;
                if (top) { frame.MarginTop = (float)points; Settled(_top, points); }
                if (left) { frame.MarginLeft = (float)points; Settled(_left, points); }
                if (right) { frame.MarginRight = (float)points; Settled(_right, points); }
                if (bottom) { frame.MarginBottom = (float)points; Settled(_bottom, points); }
            }
            catch (Exception ex) { Log.Error("applying a margin lock", ex); }
            finally { _writing = false; }
        }

        /// <summary>
        /// A mirrored field has to be MARKED COMMITTED, not just filled in. Setting Value
        /// alone leaves the field looking edited, so Esc would revert it to the number it
        /// held before the lock -- undoing the lock while the lock is still lit.
        /// </summary>
        private static void Settled(DimField field, double points)
        {
            field.Value = Units.Format(points);
            field.MarkCommitted();
        }

        // ---------------- writing ----------------

        private void OnMarginCommitted(DimField field)
        {
            if (_context.Range == null) return;
            double points;
            if (!Units.TryParse(field.Value, out points)) { field.Revert(); return; }
            if (points < 0) points = 0;

            string name = field == _left ? "the left margin"
                        : field == _right ? "the right margin"
                        : field == _top ? "the top margin" : "the bottom margin";

            try
            {
                _writing = true;
                dynamic frame = _context.Range.TextFrame2;
                if (field == _left) frame.MarginLeft = (float)points;
                else if (field == _right) frame.MarginRight = (float)points;
                else if (field == _top) frame.MarginTop = (float)points;
                else frame.MarginBottom = (float)points;
                field.MarkCommitted();

                // A LOCKED PAIR FOLLOWS ITS MASTER, inside the same write, so the pane is
                // never showing a locked pair with two different numbers in it.
                if (_lockZero.IsOn(0)) { }
                else if (_lockAll.IsOn(0))
                {
                    if (field == _bottom)
                    {
                        frame.MarginTop = (float)points; Settled(_top, points);
                        frame.MarginLeft = (float)points; Settled(_left, points);
                        frame.MarginRight = (float)points; Settled(_right, points);
                    }
                }
                else
                {
                    if (_lockV.IsOn(0) && field == _bottom)
                    {
                        frame.MarginTop = (float)points; Settled(_top, points);
                    }
                    if (_lockH.IsOn(0) && field == _right)
                    {
                        frame.MarginLeft = (float)points; Settled(_left, points);
                    }
                }
            }
            catch (Exception ex) { Log.Error("writing " + name, ex); field.Revert(); }
            finally
            {
                _writing = false;
                field.Value = Units.Format(points);
            }
        }

        private void OnSpacingCommitted(DimField field)
        {
            if (_context.Range == null) return;
            double lines;
            if (!Units.TryParsePlain(field.Value, out lines) || lines <= 0) { field.Revert(); return; }
            try
            {
                _writing = true;
                _context.Range.TextFrame2.TextRange.ParagraphFormat.SpaceWithin = (float)lines;
                field.MarkCommitted();
            }
            catch (Exception ex) { Log.Error("writing the line spacing", ex); field.Revert(); }
            finally { _writing = false; field.Value = Units.FormatPlain(lines); }
        }

        private void SetAnchor(int anchor)
        {
            if (_context.Range == null) return;
            try
            {
                _writing = true;
                _context.Range.TextFrame2.VerticalAnchor = anchor;
                _anchorValue = anchor;
                Invalidate();
            }
            catch (Exception ex) { Log.Error("writing VerticalAnchor", ex); }
            finally { _writing = false; }
        }

        // ---------------- layout ----------------

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            Arrange();
        }

        private void Arrange()
        {
            if (_left == null) return;

            int width = Math.Max(200, ClientSize.Width);
            _box = new Rectangle(Pad, 2, width - 2 * Pad - StripGutter, BoxHeight);
            _inner = Rectangle.FromLTRB(_box.Left + SideGap, _box.Top + EndGap,
                                        _box.Right - SideGap, _box.Bottom - EndGap);

            Place(_left, _box.Left + SideGap / 2, _box.Top + _box.Height / 2);
            Place(_right, _box.Right - SideGap / 2, _box.Top + _box.Height / 2);
            Place(_top, _box.Left + _box.Width / 2, _box.Top + EndGap / 2);
            Place(_bottom, _box.Left + _box.Width / 2, _box.Bottom - EndGap / 2);

            // The locks. The two whole-box ones tuck into the box's top corners, clear of
            // the dashed text area; the two pair locks sit beside the box each one leaves
            // editable, which is the only thing that says which way the pair is driven.
            _lockAll.Location = new Point(_box.Left + 4, _box.Top + 4);
            _lockZero.Location = new Point(_box.Right - 4 - LockCell, _box.Top + 4);
            // SIDE BY SIDE AND BOTTOM-JUSTIFIED, both beside the bottom box (owner,
            // 2026-11-27). Under the right box the horizontal one overlapped its
            // neighbour, and two buttons that touch read as one control.
            int lockTop = _bottom.Bottom - LockCell;
            _lockV.Location = new Point(_bottom.Right + 6, lockTop);
            _lockH.Location = new Point(_lockV.Right + 4, lockTop);

            // Down the right of the drawing, because that is the axis it moves the text on,
            // with the line spacing underneath for the same reason.
            int gx = _box.Right + 4;
            _anchor.Location = new Point(gx, _box.Top);
            _spacing.SetBounds(gx, _box.Top + _anchor.PreferredLength + 6, FieldW, FieldH);
            Invalidate();
        }

        private static void Place(Control control, int cx, int cy)
        {
            control.SetBounds(cx - FieldW / 2, cy - FieldH / 2, FieldW, FieldH);
        }

        // ---------------- painting ----------------

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(_theme.Background);

            Color edge = _live ? _theme.ShapeLine : _theme.SlideLine;
            Color dim = _live ? _theme.PositionDim : _theme.Muted;

            using (var fill = new SolidBrush(_live ? _theme.ShapeFill : _theme.SlideFill))
            using (var pen = new Pen(edge, 1.4f))
            {
                g.FillRectangle(fill, _box);
                g.DrawRectangle(pen, _box);
            }

            using (var pen = new Pen(Color.FromArgb(160, dim)) { DashStyle = DashStyle.Dash })
                g.DrawRectangle(pen, _inner);

            // The words say what the dashed rectangle is, and they sit where the vertical
            // alignment would put them -- so that setting shows its effect rather than
            // being three identical-looking buttons.
            var where = new Rectangle(_inner.Left + 2, _inner.Top, _inner.Width - 4, _inner.Height);
            TextFormatFlags vertical = _anchorValue == 4 ? TextFormatFlags.Bottom
                                     : _anchorValue == 3 ? TextFormatFlags.VerticalCenter
                                     : TextFormatFlags.Top;
            TextRenderer.DrawText(g, "margins", _sample, where, dim,
                vertical | TextFormatFlags.HorizontalCenter | TextFormatFlags.NoPrefix
                | TextFormatFlags.EndEllipsis);

            // NO DIMENSION LINES. The owner asked for them to go here too (2026-12-04:
            // "You can also remove the dimension lines with the arrows"), a fortnight after
            // the same thing happened to the Size & Position drawing, and for the same
            // reason: an arrow from each box to the edge it measures was a second statement
            // of what the box's POSITION already said. A number sitting between the outer
            // rectangle and the dashed one is the margin on that side; nothing else it
            // could be.
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { try { _sample.Dispose(); } catch { } }
            base.Dispose(disposing);
        }
    }
}
