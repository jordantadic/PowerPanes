using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Every animation on the slide, one per row, with each column editable in place.
    ///
    /// THIS IS PowerPoint's ANIMATION PANE, REBUILT, AND THAT WAS NOT THE PLAN. The
    /// Animations section of PowerMove carries a note saying so in as many words -- "it is
    /// not worth rebuilding one" -- and that was right at the time. What changed is the
    /// drop-down built for that section: a list of animations drawn as number, color,
    /// direction and trigger rather than spelled out in words. The owner's reaction is the
    /// whole reason this control exists: "I never thought we could build a better animation
    /// pane, but as soon as I saw your drop-down list, it's such a better visualization of
    /// the stack of operations with all the editing right at your fingertips where it would
    /// be most convenient."
    ///
    /// SO THE ICONS ARE NOT LABELS HERE, THEY ARE THE CONTROLS. In the picker an icon
    /// reports what an effect is; here, clicking it opens the list of what it could be
    /// instead. That is the one idea this control adds, and it is why there is no separate
    /// row of editors underneath: the thing you want to change and the thing you click are
    /// the same thing.
    ///
    /// NO HORIZONTAL TIMELINE. PowerPoint stacks colored bars along a time axis and the
    /// owner's verdict on it is "really clunky". A bar chart of durations answers a question
    /// nobody asks while building a deck -- what you want to know is where the CLICKS fall,
    /// because that is what you will be doing while presenting. So the grouping is a line
    /// between rows instead: solid where the build waits for a click, dotted where one
    /// animation follows another by itself, and nothing at all between animations that run
    /// together.
    ///
    /// ## SELECTION IS PowerPoint's RULE, NOT A CLEVERER ONE (owner, 2026-12-01)
    ///
    /// The first version selected the animation's SHAPE on the slide whenever a row was
    /// clicked, which is what "cross-highlighting" seemed to ask for. **It broke Delete.**
    /// Selecting a shape moves the keyboard focus to the slide, so the Delete key went to
    /// PowerPoint and removed the whole object with every animation on it -- and pressing
    /// Escape first left the focus nowhere, so Delete then did nothing at all. The owner
    /// found both, and asked to go back to what PowerPoint does: "One click on the object in
    /// the graphics area or the PowerLayers pane and it should select all the related
    /// animations in the PowerPlay pane. And one click on an animation within the PowerPlay
    /// pane should only select that animation."
    ///
    /// - A row click picks THAT ROW and touches the slide selection not at all, so the
    ///   focus stays here and Delete means this animation.
    /// - Selecting the shape lights up its rows through <see cref="HighlightShape"/>, which
    ///   is a highlight and never a pick. Delete cannot act on it, because at that moment
    ///   the focus is on the slide and Delete means the shape -- which is exactly what
    ///   PowerPoint does.
    ///
    /// **The two states are drawn differently on purpose.** A pick is the accent at full
    /// strength with a bar down the left edge; a highlight is a wash. If they looked alike,
    /// the difference between "Delete removes one animation" and "Delete removes the whole
    /// object" would be invisible, and that is not a difference to leave to memory.
    /// </summary>
    internal class AnimationList : Control
    {
        /// <summary>Which column a click landed in. Only five of these can be edited.</summary>
        internal enum Cell { None, Number, Object, Effect, From, Start, Delay, Duration }

        /// <summary>One animation, already reduced to what a row has to draw.</summary>
        internal class Row
        {
            internal int ShapeId;
            internal string Shape;

            internal Icon Effect;
            internal Motion.EffectClass Class;
            internal string EffectName;

            /// <summary>Null when the effect has no direction -- Appear and Fade have none.</summary>
            internal Icon? Direction;

            internal Icon Start;
            internal int Trigger;

            internal string Delay;
            internal string Duration;
        }

        /// <summary>How far the pointer must move before a press becomes a drag.</summary>
        private const int DragSlop = 4;

        /// <summary>What the wheel adds to or takes off a time, in seconds.</summary>
        private const double WheelStep = 0.1;

        private readonly List<Row> _rows = new List<Row>();
        private readonly List<bool> _picked = new List<bool>();
        private readonly TextBox _editor;

        private PaneTheme _theme;
        private Font _font;
        private int _hot = -1;
        private Cell _hotCell = Cell.None;
        private int _anchor = -1;
        private int _highlight = -1;        // the shape selected on the slide

        private int _editing = -1;
        private Cell _editingCell = Cell.None;

        private Point _pressed = Point.Empty;
        private int _pressedRow = -1;
        private int _dragFrom = -1;
        private int _dropAt = -1;

        /// <summary>
        /// A plain click on a row that is ALREADY PICKED, waiting to find out what it was.
        ///
        /// Collapsing the selection on mouse DOWN is what every list does, and it is wrong
        /// here for two reasons the owner asked for on 2026-12-01. Dragging five animations
        /// needs the five to still be picked when the drag starts; editing one of five
        /// durations and having it apply to all five needs the same. So a press on an
        /// already-picked row changes nothing yet, and the collapse happens on mouse UP --
        /// only if no drag happened, and only from the number or name column, because the
        /// editable columns act on the selection rather than replacing it.
        /// </summary>
        private int _pendingPick = -1;

        /// <summary>A cell was clicked that opens something. The pane decides what.</summary>
        internal event Action<AnimationList, int, Cell, Rectangle> CellClicked;

        /// <summary>The owner changed which rows are picked -- never raised by code.</summary>
        internal event Action<AnimationList> PickedChanged;

        /// <summary>
        /// Right-clicked a row: the row index and where, in this control's coordinates.
        ///
        /// The LIST raises it and the PANE answers, the same split as CellClicked -- this
        /// control knows about rows and pixels and nothing about PowerPoint.
        /// </summary>
        internal event Action<AnimationList, int, Point> RowMenu;

        /// <summary>Delete was pressed, or the toolbar's bin, with rows picked.</summary>
        internal event Action<AnimationList> DeleteRequested;

        /// <summary>A Delay or Duration was committed, with its new text.</summary>
        internal event Action<AnimationList, int, Cell, string> Committed;

        /// <summary>
        /// Rows were dragged to a new position: the sources ascending, then the BOUNDARY
        /// they were dropped on -- 0 is above the first row, Count is below the last.
        ///
        /// A boundary rather than a row index, because the whole point of dragging several
        /// at once is that they land as a block, and "which row did it land on" has no
        /// answer for a block.
        /// </summary>
        internal event Action<AnimationList, List<int>, int> Reordered;

        internal AnimationList(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = theme.Background;
            _font = new Font("Segoe UI", theme.Points(9f));

            _editor = new TextBox
            {
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = theme.FieldBack,
                ForeColor = theme.Text,
                Font = _font,
                Visible = false,

                // CENTERED, LIKE THE PAINTED TEXT UNDERNEATH IT. The box was right-aligned
                // because that is how a number field usually reads, and the owner caught
                // what that actually looks like: the value sits centered until you click
                // it and then jumps right. A control that moves its own content when you
                // reach for it is the kind of small wrongness that is felt before it is
                // noticed.
                TextAlign = HorizontalAlignment.Center
            };
            _editor.KeyDown += OnEditorKey;
            _editor.LostFocus += delegate { CommitEditor(true); };
            Controls.Add(_editor);
        }

        /// <summary>
        /// Tall enough for the glyphs at any button scale. The icon cell is 18 logical
        /// pixels and this clears it with room to spare -- a height written as a literal
        /// instead is exactly the defect the owner reported in the other panes, where a
        /// 26px row held a 39px icon at 150% and cut it off top and bottom.
        /// </summary>
        internal int RowHeight { get { return _theme.S(24); } }

        internal int Count { get { return _rows.Count; } }

        /// <summary>
        /// The rows the owner has picked, lowest index first. A copy: the pane deletes
        /// through this list, and deleting while holding the live one is how an index turns
        /// into a different animation half way through.
        /// </summary>
        internal List<int> PickedRows
        {
            get
            {
                var found = new List<int>();
                for (int i = 0; i < _picked.Count; i++) if (_picked[i]) found.Add(i);
                return found;
            }
        }

        internal Row At(int index)
        {
            return index >= 0 && index < _rows.Count ? _rows[index] : null;
        }

        /// <summary>
        /// Replaces every row. Raises nothing: the pane polls, and a poll that fired
        /// PickedChanged would make the pane act on its own reading three times a second.
        ///
        /// WHAT IS PICKED SURVIVES A REBUILD, BY POSITION. Rebuilds happen constantly and
        /// almost all of them change nothing the owner can see; dropping the picked rows on
        /// each one would make a multi-row selection impossible to hold on to. When the list
        /// genuinely gets shorter the surplus is simply lost, which is right -- those
        /// animations no longer exist.
        /// </summary>
        internal void SetRows(IList<Row> rows)
        {
            _rows.Clear();
            _rows.AddRange(rows);
            while (_picked.Count < _rows.Count) _picked.Add(false);
            while (_picked.Count > _rows.Count) _picked.RemoveAt(_picked.Count - 1);

            int wanted = Math.Max(RowHeight, _rows.Count * RowHeight + 2);
            if (Height != wanted) Height = wanted;
            Invalidate();
        }

        internal void ClearPicked()
        {
            for (int i = 0; i < _picked.Count; i++) _picked[i] = false;
            _anchor = -1;
            Invalidate();
        }

        /// <summary>Picks exactly one row without raising anything -- used after an insert.</summary>
        internal void PickOnly(int index)
        {
            PickRange(index, 1);
        }

        /// <summary>
        /// Picks a run of rows without raising anything, so a block that has just been
        /// dragged keeps its selection where it landed. Raising PickedChanged here would
        /// make the pane treat its own write as the owner clicking.
        /// </summary>
        internal void PickRange(int start, int count)
        {
            for (int i = 0; i < _picked.Count; i++)
                _picked[i] = i >= start && i < start + count;
            _anchor = start;
            Invalidate();
        }

        /// <summary>
        /// The shape selected on the slide, so its animations light up.
        ///
        /// A HIGHLIGHT, NEVER A PICK -- see the class note. Setting it cannot make Delete
        /// act on those rows, and that separation is the whole reason the Delete key works
        /// again.
        /// </summary>
        internal int HighlightShape
        {
            set
            {
                if (_highlight == value) return;
                _highlight = value;
                Invalidate();
            }
        }

        internal void ApplyTheme(PaneTheme theme)
        {
            _theme = theme;
            BackColor = theme.Background;
            Font old = _font;
            _font = new Font("Segoe UI", theme.Points(9f));
            _editor.Font = _font;
            _editor.BackColor = theme.FieldBack;
            _editor.ForeColor = theme.Text;
            if (old != null) old.Dispose();
            Invalidate();
        }

        // ---------------- columns ----------------

        /// <summary>
        /// Where every column starts, for a given width.
        ///
        /// ONE PLACE, USED BY THREE THINGS -- the rows, the header above them, and the hit
        /// test. A header whose columns are computed separately from the rows beneath it
        /// drifts by a pixel or two per change and ends up labeling the wrong column,
        /// which is worse than no header at all.
        /// </summary>
        internal struct Columns
        {
            internal Rectangle Number, Object, Effect, From, Start, Delay, Duration;
        }

        /// <summary>Named Geometry, not Layout: Control already has a Layout EVENT.</summary>
        internal Columns Geometry()
        {
            return LayoutFor(_theme, Width, RowHeight);
        }

        internal static Columns LayoutFor(PaneTheme theme, int width, int height)
        {
            int pad = theme.S(4);
            int glyph = theme.S(18);
            int number = theme.S(18);

            // WIDE ENOUGH FOR THE HEADER WORD, not just for the number. 38px held "0.75"
            // comfortably and could only label itself "Secs", which is true of BOTH these
            // columns and so distinguishes neither -- the one thing the owner asked these
            // headers to do.
            int time = theme.S(46);

            var c = new Columns();
            int x = pad;
            c.Number = new Rectangle(x, 0, number, height); x += number + pad;

            // The three icon columns and the two time boxes are measured from the RIGHT, so
            // the name column absorbs every change in width and the icons never move.
            int right = width - pad;
            c.Duration = new Rectangle(right - time, 0, time, height); right -= time + pad;
            c.Delay = new Rectangle(right - time, 0, time, height); right -= time + pad;
            c.Start = new Rectangle(right - glyph, 0, glyph, height); right -= glyph + pad;
            c.From = new Rectangle(right - glyph, 0, glyph, height); right -= glyph + pad;
            c.Effect = new Rectangle(right - glyph, 0, glyph, height); right -= glyph + pad;

            c.Object = Rectangle.FromLTRB(x, 0, Math.Max(x + theme.S(30), right), height);
            return c;
        }

        /// <summary>The narrowest this list is still readable at, for the pane's width.</summary>
        internal int PreferredWidth
        {
            get
            {
                int pad = _theme.S(4);
                return pad + _theme.S(18) + pad          // number
                     + _theme.S(90) + pad                // a usable object name
                     + 3 * (_theme.S(18) + pad)          // effect, from, start
                     + 2 * (_theme.S(46) + pad);         // delay, duration
            }
        }

        private Cell CellAt(Point where, out Rectangle bounds)
        {
            bounds = Rectangle.Empty;
            int index = (where.Y - 1) / Math.Max(1, RowHeight);
            if (index < 0 || index >= _rows.Count) return Cell.None;

            Columns c = Geometry();
            int top = 1 + index * RowHeight;

            if (c.Effect.Contains(where.X, 0)) { bounds = Shift(c.Effect, top); return Cell.Effect; }
            if (c.From.Contains(where.X, 0)) { bounds = Shift(c.From, top); return Cell.From; }
            if (c.Start.Contains(where.X, 0)) { bounds = Shift(c.Start, top); return Cell.Start; }
            if (c.Delay.Contains(where.X, 0)) { bounds = Shift(c.Delay, top); return Cell.Delay; }
            if (c.Duration.Contains(where.X, 0)) { bounds = Shift(c.Duration, top); return Cell.Duration; }
            if (c.Object.Contains(where.X, 0)) { bounds = Shift(c.Object, top); return Cell.Object; }
            return Cell.Number;
        }

        private static Rectangle Shift(Rectangle cell, int top)
        {
            return new Rectangle(cell.Left, top, cell.Width, cell.Height);
        }

        private int RowAt(int y)
        {
            int index = (y - 1) / Math.Max(1, RowHeight);
            return index >= 0 && index < _rows.Count ? index : -1;
        }

        private static bool Editable(Cell cell)
        {
            return cell == Cell.Effect || cell == Cell.From || cell == Cell.Start
                || cell == Cell.Delay || cell == Cell.Duration;
        }

        // ---------------- mouse ----------------

        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (_pressedRow >= 0 && e.Button == MouseButtons.Left && _dragFrom < 0
                && (Math.Abs(e.Y - _pressed.Y) > DragSlop || Math.Abs(e.X - _pressed.X) > DragSlop))
            {
                _dragFrom = _pressedRow;
                Cursor = Cursors.SizeNS;
            }

            if (_dragFrom >= 0)
            {
                // The drop goes BETWEEN rows, so the position is rounded to the nearest
                // boundary rather than to the row the pointer happens to be over. Dropping
                // "on" row 3 is ambiguous -- above it or below it? -- and the insertion
                // line has to answer that before the mouse comes up.
                int at = (int)Math.Round((e.Y - 1) / (double)Math.Max(1, RowHeight));
                _dropAt = Math.Max(0, Math.Min(_rows.Count, at));
                Invalidate();
                return;
            }

            Rectangle bounds;
            int row = RowAt(e.Y);
            Cell cell = CellAt(e.Location, out bounds);
            if (row != _hot || cell != _hotCell)
            {
                _hot = row;
                _hotCell = cell;
                Cursor = Editable(cell) && row >= 0 ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }
            base.OnMouseMove(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            if (_hot != -1) { _hot = -1; _hotCell = Cell.None; Invalidate(); }
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            Focus();
            CommitEditor(true);

            Rectangle bounds;
            int row = RowAt(e.Y);
            // PRESSING EMPTY SPACE LETS GO. The owner, 2026-12-03: "when I click off in
            // space, I would like the current selection of Animations to be deselected.
            // Right now, it seems that at least one is always highlighted - making it hard
            // to visualize the overall flow via the divider lines". A selection with no way
            // to drop it is a selection you have to work around, and the bar down the left
            // edge of a picked row competes with the dividers for exactly the glance the
            // dividers exist for. PlayPane clears it from the space BELOW the list too --
            // this control is only as tall as its rows, so most of "off in space" is not
            // its own.
            if (row < 0) { ClearPicked(); base.OnMouseDown(e); return; }

            // RIGHT-CLICK IS A MENU AND NOTHING ELSE. It picks the row under the pointer
            // first -- a menu that acted on a different row than the one you aimed at
            // would be indefensible -- and then stops, so none of the per-cell editors
            // below open behind it.
            if (e.Button == MouseButtons.Right)
            {
                PickRange(row, 1);
                Action<AnimationList, int, Point> menu = RowMenu;
                if (menu != null) menu(this, row, e.Location);
                return;
            }
            Cell cell = CellAt(e.Location, out bounds);
            Keys modifiers = Control.ModifierKeys;
            bool plain = (modifiers & (Keys.Control | Keys.Shift)) == 0;
            bool already = row < _picked.Count && _picked[row];

            // PICKING FIRST, UNLESS THE ROW IS ALREADY PICKED. Opening a dropdown on a row
            // that is not picked would leave the pane showing one animation and about to
            // edit another -- but collapsing a multi-row selection here would make it
            // impossible to drag five rows or to edit five durations at once, which are
            // the two things this press might be the start of. See _pendingPick.
            _pendingPick = -1;
            if (already && plain)
            {
                if (cell == Cell.Number || cell == Cell.Object) _pendingPick = row;
            }
            else Pick(row, modifiers);

            // A DRAG STARTS ONLY FROM THE NUMBER OR THE NAME. Every other column opens
            // something on press, and a control that both opens a menu and might be the
            // start of a drag has to guess which was meant. The name column is wide, so
            // there is always somewhere obvious to take hold of.
            if ((cell == Cell.Number || cell == Cell.Object) && e.Button == MouseButtons.Left)
            {
                _pressed = e.Location;
                _pressedRow = row;
            }

            if (cell == Cell.Delay || cell == Cell.Duration) BeginEdit(row, cell, bounds);
            else if (Editable(cell))
            {
                Action<AnimationList, int, Cell, Rectangle> handler = CellClicked;
                if (handler != null) handler(this, row, cell, bounds);
            }

            base.OnMouseDown(e);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            int from = _dragFrom, to = _dropAt;
            int pending = _pendingPick;
            _pressedRow = -1;
            _dragFrom = -1;
            _dropAt = -1;
            _pendingPick = -1;
            Cursor = Cursors.Default;
            Invalidate();

            if (from >= 0 && to >= 0)
            {
                List<int> sources = DragSources(from);

                // A DROP THAT DOES NOT MOVE THE BLOCK WRITES NOTHING. For a single row that
                // means the boundary either side of it; for a block it means the boundary
                // it already starts at. Renumbering a whole build for no change is not free,
                // and it would also put a pointless entry on the undo stack.
                if (!Settled(sources, to))
                {
                    Action<AnimationList, List<int>, int> handler = Reordered;
                    if (handler != null) handler(this, sources, to);
                    return;
                }
                base.OnMouseUp(e);
                return;
            }

            // No drag happened, so a plain press on an already-picked row collapses the
            // selection to it now -- the behavior that was deferred on mouse down.
            if (pending >= 0) Pick(pending, Keys.None);

            base.OnMouseUp(e);
        }

        /// <summary>
        /// Which rows a drag is carrying: the whole picked set when the row taken hold of
        /// is part of it, otherwise just that row.
        ///
        /// The owner asked for this directly -- "if multiple animations are selected they
        /// can all be dragged to a new position at once" -- and the rule is the one every
        /// file manager uses: grabbing something inside a selection moves the selection,
        /// grabbing something outside it moves only that.
        /// </summary>
        private List<int> DragSources(int from)
        {
            if (from < _picked.Count && _picked[from])
            {
                List<int> picked = PickedRows;
                if (picked.Count > 1) return picked;
            }
            return new List<int> { from };
        }

        /// <summary>Whether dropping this block at that boundary leaves it where it is.</summary>
        private static bool Settled(List<int> sources, int to)
        {
            int before = 0;
            foreach (int s in sources) if (s < to) before++;
            int start = to - before;

            // Already a contiguous block starting exactly there.
            for (int i = 0; i < sources.Count; i++)
                if (sources[i] != start + i) return false;
            return true;
        }

        /// <summary>
        /// The wheel nudges a time by a tenth of a second, which is the step the rest of
        /// these panes already use. The owner asked for "the consistent mouse hover and
        /// scroll" -- consistent is the operative word, and it is why the step is not
        /// chosen afresh here.
        ///
        /// IT DOES NOT SCROLL THE PANE WHEN THE POINTER IS OVER A TIME. Passing the event
        /// on as well would move the list under the pointer while the number changed, so
        /// the next notch would land on a different animation.
        /// </summary>
        protected override void OnMouseWheel(MouseEventArgs e)
        {
            if (_hot >= 0 && (_hotCell == Cell.Delay || _hotCell == Cell.Duration))
            {
                Row row = At(_hot);
                if (row != null)
                {
                    string text = _hotCell == Cell.Delay ? row.Delay : row.Duration;
                    double value;
                    if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture,
                                        out value))
                    {
                        value += e.Delta > 0 ? WheelStep : -WheelStep;
                        if (value < 0) value = 0;

                        // ROUNDED TO ONE DECIMAL. 0.1 added to 0.75 in binary floating
                        // point is 0.8500000000000001, and without this that is what gets
                        // written to the slide and read back for ever after.
                        string next = Math.Round(value, 1)
                                          .ToString("0.##", CultureInfo.InvariantCulture);
                        Action<AnimationList, int, Cell, string> handler = Committed;
                        if (handler != null) handler(this, _hot, _hotCell, next);
                        return;
                    }
                }
            }
            base.OnMouseWheel(e);
        }

        // ---------------- picking ----------------

        /// <summary>
        /// Plain click replaces, Ctrl toggles, Shift runs from the anchor. The owner asked
        /// for exactly this, and it is what every list in Windows does.
        /// </summary>
        private void Pick(int row, Keys modifiers)
        {
            if ((modifiers & Keys.Shift) != 0 && _anchor >= 0 && _anchor < _rows.Count)
            {
                for (int i = 0; i < _picked.Count; i++) _picked[i] = false;
                int from = Math.Min(_anchor, row), to = Math.Max(_anchor, row);
                for (int i = from; i <= to; i++) _picked[i] = true;
            }
            else if ((modifiers & Keys.Control) != 0)
            {
                _picked[row] = !_picked[row];
                _anchor = row;
            }
            else
            {
                for (int i = 0; i < _picked.Count; i++) _picked[i] = false;
                _picked[row] = true;
                _anchor = row;
            }

            Invalidate();
            Action<AnimationList> handler = PickedChanged;
            if (handler != null) handler(this);
        }

        protected override bool IsInputKey(Keys key)
        {
            return key == Keys.Delete || key == Keys.Up || key == Keys.Down || base.IsInputKey(key);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Delete && PickedRows.Count > 0)
            {
                Action<AnimationList> handler = DeleteRequested;
                if (handler != null) handler(this);
                e.Handled = true;
                return;
            }

            if ((e.KeyCode == Keys.Up || e.KeyCode == Keys.Down) && _rows.Count > 0)
            {
                int next = _anchor < 0 ? 0 : _anchor + (e.KeyCode == Keys.Down ? 1 : -1);
                if (next >= 0 && next < _rows.Count) Pick(next, e.Shift ? Keys.Shift : Keys.None);
                e.Handled = true;
                return;
            }
            base.OnKeyDown(e);
        }

        // ---------------- editing a time ----------------

        private void BeginEdit(int row, Cell cell, Rectangle bounds)
        {
            Row entry = At(row);
            if (entry == null) return;
            _editing = row;
            _editingCell = cell;
            _editor.Text = cell == Cell.Delay ? entry.Delay : entry.Duration;
            _editor.SetBounds(bounds.Left, bounds.Top + 2, bounds.Width, RowHeight - 5);
            _editor.Visible = true;
            _editor.BringToFront();
            _editor.Focus();
            _editor.SelectAll();
        }

        private void OnEditorKey(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter) { CommitEditor(true); e.Handled = true; e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Escape) { CommitEditor(false); e.Handled = true; e.SuppressKeyPress = true; }
        }

        /// <summary>
        /// REENTRANCY IS THE WHOLE RISK HERE. Committing hides the editor, which moves the
        /// focus, which raises LostFocus, which calls this again -- and the second call
        /// would write the same value to a row index that the first call may already have
        /// invalidated. The fields are cleared BEFORE the event is raised, so the second
        /// call has nothing to do.
        /// </summary>
        private void CommitEditor(bool keep)
        {
            if (_editing < 0) return;
            int row = _editing;
            Cell cell = _editingCell;
            string text = _editor.Text;

            _editing = -1;
            _editingCell = Cell.None;
            _editor.Visible = false;

            if (!keep) return;
            Action<AnimationList, int, Cell, string> handler = Committed;
            if (handler != null) handler(this, row, cell, text);
        }

        // ---------------- painting ----------------

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var fill = new SolidBrush(_theme.Background)) g.FillRectangle(fill, ClientRectangle);

            Columns c = Geometry();
            for (int i = 0; i < _rows.Count; i++) PaintRow(g, i, c);

            if (_dragFrom >= 0 && _dropAt >= 0)
            {
                int y = 1 + _dropAt * RowHeight;
                using (var pen = new Pen(_theme.Accent, 2f))
                    g.DrawLine(pen, _theme.S(4), y, Width - _theme.S(4), y);
            }
        }

        /// <summary>
        /// The color of an effect's icon is its FAMILY and nothing else -- the same four
        /// colors PowerPoint's own gallery uses, plus its blue for media. Which family an
        /// effect belongs to is measured, not guessed; see <see cref="Motion.ClassOf"/>.
        /// </summary>
        private Color InkFor(Motion.EffectClass family)
        {
            switch (family)
            {
                case Motion.EffectClass.Exit: return _theme.Exit;
                case Motion.EffectClass.Emphasis: return _theme.Emphasis;
                case Motion.EffectClass.Media: return _theme.Accent;
                case Motion.EffectClass.MotionPath: return _theme.Muted;
                default: return _theme.Entrance;
            }
        }

        private void PaintRow(Graphics g, int index, Columns c)
        {
            Row row = _rows[index];
            int top = 1 + index * RowHeight;
            var area = new Rectangle(0, top, Width, RowHeight);

            bool picked = index < _picked.Count && _picked[index];
            bool sibling = !picked && _highlight > 0 && row.ShapeId == _highlight;

            if (picked)
            {
                using (var fill = new SolidBrush(
                           GlyphButton.Blend(_theme.Accent, _theme.Background, 0.34f)))
                    g.FillRectangle(fill, area);

                // A BAR DOWN THE LEFT EDGE, so a pick is told from a highlight by SHAPE and
                // not only by how strong the tint is. The difference between them decides
                // whether Delete removes one animation or the whole object, which is too
                // much to hang on two shades of one blue.
                using (var bar = new SolidBrush(_theme.Accent))
                    g.FillRectangle(bar, 0, top, _theme.S(3), RowHeight);
            }
            else if (sibling)
            {
                using (var fill = new SolidBrush(
                           GlyphButton.Blend(_theme.Accent, _theme.Background, 0.16f)))
                    g.FillRectangle(fill, area);
            }
            else if (index == _hot && _dragFrom < 0)
            {
                using (var fill = new SolidBrush(
                           GlyphButton.Blend(_theme.Text, _theme.Background, 0.07f)))
                    g.FillRectangle(fill, area);
            }

            PaintSeparator(g, index, top);

            TextRenderer.DrawText(g, (index + 1).ToString(), _font, Shift(c.Number, top),
                _theme.Muted,
                TextFormatFlags.VerticalCenter | TextFormatFlags.Right | TextFormatFlags.NoPrefix);

            TextRenderer.DrawText(g, row.Shape ?? string.Empty, _font, Shift(c.Object, top),
                _theme.Text,
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left
                | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);

            PaintGlyph(g, row.Effect, Shift(c.Effect, top), InkFor(row.Class), index, Cell.Effect);

            // THE SLOT IS DRAWN EVEN WHEN THE EFFECT HAS NO DIRECTION, as a dash. An empty
            // cell and a cell that cannot be used look the same, and the owner would click
            // the empty one once per effect before learning which is which.
            if (row.Direction.HasValue)
                PaintGlyph(g, row.Direction.Value, Shift(c.From, top), _theme.Muted, index, Cell.From);
            else
                PaintDash(g, Shift(c.From, top));

            PaintGlyph(g, row.Start, Shift(c.Start, top), _theme.Muted, index, Cell.Start);

            PaintTime(g, row.Delay, Shift(c.Delay, top), index, Cell.Delay);
            PaintTime(g, row.Duration, Shift(c.Duration, top), index, Cell.Duration);
        }

        /// <summary>
        /// The line between two animations says what has to happen for the second one to
        /// run: a click, the one before finishing, or nothing at all.
        ///
        /// IT IS DRAWN ABOVE THE ROW IT DESCRIBES, so a run of animations that go together
        /// reads as one block with a line on top of it. There is no line above the first row
        /// whatever its trigger, because nothing precedes it to be separated from.
        /// </summary>
        private void PaintSeparator(Graphics g, int index, int top)
        {
            if (index == 0) return;
            int trigger = _rows[index].Trigger;
            if (trigger == Motion.TriggerWithPrevious) return;

            // ONE COLOR AND ONE WEIGHT; THE PATTERN IS WHAT DIFFERS. The owner, 2026-12-03:
            // "the same thickness and color line as the On click divider, but just make it
            // a [dashed] line". A fainter line for After Previous read as a lesser thing
            // when it is the same kind of thing -- both are a break in the build, and the
            // only question is whether the break waits for somebody.
            //
            // ANTIALIASING HAS TO COME OFF FOR THIS LINE, and measuring is what said so.
            // OnPaint turns it on for the whole row, and a 1px horizontal line at an
            // integer y is then spread over TWO scanlines at about half alpha each: the
            // On click line comes out soft rather than crisp, and any gap pattern smears
            // into a continuous line at half strength. So a broken line would have
            // rendered as a FAINTER SOLID one, which is the exact thing being fixed.
            //
            // THE PATTERN IS WRITTEN OUT RATHER THAN DashStyle.Dash, and the owner's own
            // fallback is why. He corrected dotted to dashed on 2026-12-03 and said what
            // he wanted if dashed were not available: "like 3 dots then 3 spaces and
            // repeat". DashStyle.Dash IS available -- but its pattern is 3 on and 1 OFF in
            // pen widths, so at a 1px pen it is a line with a pinhole every fourth pixel.
            // That reads as solid at arm's length and would have landed back where this
            // started. {3,3} was both a dash and exactly the fallback he described, so one
            // pattern satisfied both readings of the ask.
            //
            // IT IS {3,5} NOW -- "can you space out the gaps between the dashes in the
            // dashed lines a bit more" (owner, 2026-12-04). The dash length is what the
            // eye reads as "dashed", and the gap is what stops the row of them reading as
            // a line; lengthening the gap alone keeps the mark and widens the break.
            SmoothingMode was = g.SmoothingMode;
            g.SmoothingMode = SmoothingMode.None;
            using (var pen = new Pen(_theme.Muted))
            {
                if (trigger != Motion.TriggerOnClick) pen.DashPattern = new[] { 3f, 5f };
                g.DrawLine(pen, _theme.S(4), top, Width - _theme.S(4), top);
            }
            g.SmoothingMode = was;
        }

        private void PaintGlyph(Graphics g, Icon icon, Rectangle cell, Color ink, int row, Cell which)
        {
            if (row == _hot && which == _hotCell && _dragFrom < 0)
            {
                using (var fill = new SolidBrush(
                           GlyphButton.Blend(_theme.Text, _theme.Background, 0.14f)))
                    g.FillRectangle(fill, Inflate(cell));
            }
            Icons.Draw(g, icon, cell, ink, _theme);
        }

        private void PaintDash(Graphics g, Rectangle cell)
        {
            using (var pen = new Pen(_theme.FieldBorder, 1.4f))
            {
                float y = cell.Top + cell.Height / 2f;
                g.DrawLine(pen, cell.Left + cell.Width * 0.3f, y, cell.Right - cell.Width * 0.3f, y);
            }
        }

        private void PaintTime(Graphics g, string text, Rectangle cell, int row, Cell which)
        {
            bool hot = row == _hot && which == _hotCell && _dragFrom < 0;
            using (var pen = new Pen(hot ? _theme.FieldBorderHot : _theme.FieldBorder))
                g.DrawRectangle(pen, cell.Left, cell.Top + 2, cell.Width - 1, cell.Height - 5);

            TextRenderer.DrawText(g, text ?? string.Empty, _font, cell, _theme.Text,
                TextFormatFlags.VerticalCenter | TextFormatFlags.HorizontalCenter
                | TextFormatFlags.NoPrefix);
        }

        private static Rectangle Inflate(Rectangle cell)
        {
            var box = cell;
            box.Inflate(2, 0);
            return box;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _font != null) _font.Dispose();
            base.Dispose(disposing);
        }
    }

    /// <summary>
    /// The column titles, drawn above the list and sharing its geometry.
    ///
    /// THE OWNER ONLY ASKED FOR TWO: "Will need to somehow differentiate between Delay and
    /// Duration - maybe column headers for just those two things." Labeling two columns and
    /// leaving five bare would read as an unfinished table, and the other five cost nothing
    /// to name -- so all of them are named, in the smaller, dimmer type that says these are
    /// labels rather than content.
    /// </summary>
    internal class AnimationHeader : Control
    {
        private PaneTheme _theme;
        private Font _font;

        internal AnimationHeader(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = theme.Background;
            _font = new Font("Segoe UI", theme.Points(7.5f));
            Height = theme.S(16);
        }

        internal void ApplyTheme(PaneTheme theme)
        {
            _theme = theme;
            BackColor = theme.Background;
            Font old = _font;
            _font = new Font("Segoe UI", theme.Points(7.5f));
            Height = theme.S(16);
            if (old != null) old.Dispose();
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            using (var fill = new SolidBrush(_theme.Background)) g.FillRectangle(fill, ClientRectangle);

            AnimationList.Columns c = AnimationList.LayoutFor(_theme, Width, Height);
            Draw(g, "Object", c.Object, TextFormatFlags.Left);
            Draw(g, "Delay", c.Delay, TextFormatFlags.HorizontalCenter);
            Draw(g, "Duration", c.Duration, TextFormatFlags.HorizontalCenter);

            using (var pen = new Pen(_theme.FieldBorder))
                g.DrawLine(pen, _theme.S(4), Height - 1, Width - _theme.S(4), Height - 1);
        }

        private void Draw(Graphics g, string text, Rectangle cell, TextFormatFlags align)
        {
            TextRenderer.DrawText(g, text, _font, cell, _theme.Muted,
                align | TextFormatFlags.Bottom | TextFormatFlags.NoPrefix);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _font != null) _font.Dispose();
            base.Dispose(disposing);
        }
    }
}
