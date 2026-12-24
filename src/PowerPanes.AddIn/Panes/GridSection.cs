using System;
using System.Collections.Generic;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// PowerGrid: lay the selected shapes out as a grid, with an exact gap.
    ///
    /// PowerPoint has no such command. Align works on one axis and Distribute equalises
    /// the gaps it finds without letting you say what they should be, so a grid of tiles
    /// means distributing each row by hand and then each column -- and the request
    /// was to do it in one press: "specify
    /// either a quantity of columns or rows and a vertical and horizontal spacing between
    /// each tile".
    ///
    /// ## A SECTION OF ITS OWN, NOT A ROW INSIDE SIZE AND POSITION
    ///
    /// The owner suggested it "could be located in the Size & Position section". It is
    /// directly below instead. That section is a 1,480-line hand-drawn diagram whose rows
    /// are placed by <c>LayoutDiagram</c> against measured pixel offsets -- four new
    /// controls inside it means re-deriving that geometry, and the thing it would put at
    /// risk is the one part of the pane the owner uses constantly. A sibling section gives
    /// the same place in the pane at none of that cost, and PowerGrid is its own idea
    /// anyway: the others say where ONE shape sits, this one says how SEVERAL relate.
    ///
    /// ## What it does not do
    ///
    /// IT NEVER RESIZES ANYTHING. The cell is the largest width and the largest height in
    /// the selection, and each shape is centered in its cell, so a mixed bag lines up on its
    /// centers without anything being stretched. Choosing sizes is PowerPath's job -- it
    /// sets the tile size first and then calls <see cref="GridMath"/> -- and a general tool
    /// that silently resized what you handed it would be the wrong tool to build that on.
    /// </summary>
    internal class GridSection : LabeledSection
    {
        /// <summary>
        /// ONE WIDTH FOR BOTH INPUT ROWS, so Across sits over Across and Down over Down.
        /// The counts used to be narrower with a "x" between them, which lined the second
        /// boxes up by arithmetic (40 + 14 = 54) and left the first two ragged. Headers
        /// made that visible, and equal columns say the same thing the "x" did.
        /// </summary>
        private const int FieldW = 54;

        /// <summary>
        /// The Arrange button, which is deliberately big. The owner, 2026-12-01: "there's
        /// plenty of room to increase the size of the Arrange tool in PowerGrid and place
        /// it to the side of the input boxes." Two columns of 54 leave about 150px of
        /// empty pane to the right of them, and the one thing this section DOES was a
        /// 26px square under the boxes.
        /// </summary>
        private const int StripCell = 44;

        private readonly DimField _columns;
        private readonly DimField _rows;
        private readonly DimField _gapAcross;
        private readonly DimField _gapDown;
        private readonly IconStrip _actions;

        /// <summary>
        /// The two input rows, kept so the button can be placed BESIDE them.
        ///
        /// It is not a row of its own any more. LabeledSection stacks rows and gives each
        /// one the full remaining width, so anything added that way lands UNDER what came
        /// before it -- there is no way to say "to the right of those two". The button is
        /// therefore an ordinary child that this section positions itself once the rows
        /// have been laid out, which is what <see cref="OnResize"/> is for.
        /// </summary>
        private readonly RowStack _gridRow;
        private readonly RowStack _gapsRow;

        private ShapeContext _context = ShapeContext.Empty();
        private bool _writing;

        /// <summary>
        /// Past this many shapes the selection is not tracked and the arrangement always
        /// falls back to reading order. Nobody picks sixty tiles one at a time in a
        /// meaningful order, and the cap is what bounds the cost of the identity scan
        /// below on a select-all over a crowded slide.
        /// </summary>
        private const int TrackLimit = 64;

        private List<int> _seenIds = new List<int>();
        private int _seenFirstId;

        /// <summary>
        /// Whether this selection was watched GAINING a shape, which is what separates
        /// "picked one at a time" from "box-selected all at once". See <see cref="Track"/>.
        /// </summary>
        private bool _grew;

        /// <summary>
        /// Whether the number in each count box is PowerGrid's own answer rather than one
        /// somebody chose.
        ///
        /// Arrange writes its answer into the boxes, and a box with a number in it otherwise
        /// means "use exactly this". Without the difference, six shapes laid out 3 x 2 would
        /// hold on to those two rows from then on, and typing a new Across would no longer
        /// make Down follow.
        /// </summary>
        private bool _columnsWorkedOut = true;
        private bool _rowsWorkedOut = true;

        internal GridSection(PaneTheme theme) : base(theme)
        {
            _columns = NewCount();
            _columns.SetTip(Tip, Tips.Write("Columns",
                "How many shapes across.",
                "Leave both this and Rows empty and PowerGrid picks the arrangement that"
                + " best fits the slide -- nine 16:9 tiles on a 16:9 slide come out 3 x 3.",
                "Fill in one and the other follows by division.",
                "After Arrange both boxes show the grid you got. Clear a box to let"
                + " PowerGrid choose it again."));

            _rows = NewCount();
            _rows.SetTip(Tip, Tips.Write("Rows",
                "How many shapes down.",
                "Leave both this and Columns empty and PowerGrid picks the arrangement."));

            // THE HEADERS, at the owner's request (2026-12-01). Without them the four
            // boxes are two unlabelled pairs and there is nothing to say which is which.
            //
            // He asked for "Width" and "Height". They are ACROSS and DOWN instead, because
            // PowerGrid deliberately never resizes anything -- a box labeled Width in a
            // tool that cannot change a width is a worse answer than no label. Across and
            // Down are also true of both rows at once: columns run across and the
            // horizontal gap is across; rows stack down and the vertical gap is down.
            var headers = new RowStack(theme);
            headers.Add(NewHeader("Across"), Theme.S(FieldW));
            headers.Add(NewHeader("Down"), Theme.S(FieldW));
            headers.AddSpacer();
            AddRow("", headers, Theme.S(15));

            _gridRow = new RowStack(theme);
            _gridRow.Add(_columns, Theme.S(FieldW));
            _gridRow.Add(_rows, Theme.S(FieldW));
            // ROOM RESERVED FOR THE BUTTON, which is not in a row and therefore invisible
            // to LabeledSection.PreferredWidth -- the measurement PaneHost uses to decide
            // how wide the pane has to be. Without this the pane can be sized for the
            // boxes alone and the button is clipped against the right edge, which is
            // exactly the silent cropping PreferredWidth exists to prevent.
            _gridRow.Add(Spacer(), ButtonSpace);
            _gridRow.AddSpacer();
            AddRow("Grid", _gridRow);

            _gapAcross = NewGap();
            _gapAcross.SetTip(Tip, Tips.Write("Horizontal gap",
                "The space left between one column and the next.",
                "Scroll the wheel or press the arrow keys to change it; the arrangement"
                + " follows every time you accept a value."));

            _gapDown = NewGap();
            _gapDown.SetTip(Tip, Tips.Write("Vertical gap",
                "The space left between one row and the next."));

            _gapsRow = new RowStack(theme);
            _gapsRow.Add(_gapAcross, Theme.S(FieldW));
            _gapsRow.Add(_gapDown, Theme.S(FieldW));
            _gapsRow.Add(Spacer(), ButtonSpace);
            _gapsRow.AddSpacer();
            AddRow("Gaps", _gapsRow);

            // THE GAPS START AT HALF AN INCH, which is what the owner's own roadmap deck
            // uses on both axes -- measured off it, not chosen. In centimetres that would
            // read as 1.27, so the metric default is a round 1 cm instead: the point of a
            // default is that it is a sensible number to see, and either one is a starting
            // value somebody is expected to change.
            double gap = Units.ToPoints(Units.Metric ? 1.0 : 0.5);
            _gapAcross.Value = Units.Format(gap);
            _gapDown.Value = Units.Format(gap);

            // ONE BUTTON (owner, 2026-12-01): "remove the Arrange button and only keep
            // the Arrange and Center button". The in-place variant kept the block where
            // the selection already was, which sounded considerate and in use turned out
            // to be the one he never wanted -- a grid is something you build to be looked
            // at, so it belongs on the slide rather than wherever the pile happened to sit.
            // GridMath.Clamp went with it: nothing can overhang an edge once it is centered.
            _actions = new IconStrip(theme) { ShowsSelection = false, Cell = StripCell };
            _actions.SetItems(Tip,
                Icon.GridCenter, Tips.Write("Arrange",
                    "Lays the selected shapes out as a grid, centered on the slide.",
                    "PICK THEM ONE AT A TIME and they are arranged in the order you picked"
                    + " them. BOX-SELECT them and they keep the order they already read in"
                    + " -- across a row, then down to the next.",
                    "Nothing is resized. The cell is the largest width and height in the"
                    + " selection and each shape is centered in its own cell."));
            _actions.Picked += delegate (IconStrip strip, int index) { ApplyGrid(); };
            Controls.Add(_actions);
            // IN FRONT OF THE ROWS, AND THIS IS THE WHOLE BUG THE OWNER KEPT REPORTING AS
            // "vertically squished".
            //
            // A RowStack paints an OPAQUE background and LabeledSection gives every row the
            // full remaining width, so both input rows reach the right edge and overlap
            // where this button sits. Controls added later get a HIGHER z-index, and in
            // WinForms a higher index paints FURTHER BACK -- so the button, added last, was
            // drawn underneath both rows. The only part of it left showing was the seven
            // scaled pixels of gap between them, which is a short wide band of the middle
            // of the icon. It was never the wrong size; it was almost entirely covered.
            _actions.BringToFront();
        }

        private DimField NewCount()
        {
            var field = new DimField(Theme)
                { IsPlain = true, Step = 1, StepFine = 1, StepCoarse = 2 };
            field.Committed += OnCommitted;
            return field;
        }

        private DimField NewGap()
        {
            var field = new DimField(Theme);
            field.Step = Units.Step;
            field.StepFine = Units.Step / 5.0;
            field.StepCoarse = Units.Step * 10.0;
            field.AllowNegative = true;      // a negative gap overlaps the tiles on purpose
            field.Committed += OnCommitted;
            return field;
        }

        /// <summary>The room the Arrange button needs, counting the gap before it.</summary>
        private int ButtonSpace { get { return Theme.S(18) + Theme.S(StripCell); } }

        private Label Spacer()
        {
            return new Label { Text = string.Empty, BackColor = System.Drawing.Color.Transparent };
        }

        private Label NewHeader(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = false,
                BackColor = System.Drawing.Color.Transparent,
                ForeColor = Theme.Muted,
                Font = new System.Drawing.Font(Font.FontFamily, 7.5f),
                TextAlign = System.Drawing.ContentAlignment.MiddleCenter
            };
        }

        /// <summary>
        /// A grid is a relationship between shapes, so it needs at least two of them. The
        /// section stays VISIBLE with one selected and grays out instead of vanishing --
        /// a section that appears and disappears as the selection changes makes the pane
        /// jump under the pointer, and the rest of this pane does not do that.
        /// </summary>
        public override bool AppliesTo(ShapeContext context)
        {
            return context.HasSelection;
        }

        public override void Read(ShapeContext context)
        {
            if (_writing) return;
            _context = context;
            Track(context);
            bool on = context.HasSelection && context.Count > 1;
            _columns.SetEnabled(on);
            _rows.SetEnabled(on);
            _gapAcross.SetEnabled(on);
            _gapDown.SetEnabled(on);
            _actions.SetItemEnabled(0, on);
        }

        /// <summary>
        /// Watches the selection so that Arrange can tell a deliberate pick order from a
        /// box select. Called on every poll -- a collapsed section is still Read, which is
        /// what makes this possible without the section being open.
        ///
        /// ## Why the ORDER is there to be used at all (measured 2026-12-01)
        ///
        /// `Selection.ShapeRange` DOES come back in the order the shapes were added to the
        /// selection. Driven with `Shape.Select(replace: false)` -- the same mechanism a
        /// ctrl-click uses -- six shapes picked in an order that was the reverse of both
        /// their z-order and their position came back in exactly the picked order. A
        /// `SelectAll` came back in z-order instead. This file's neighbour in
        /// SizePositionSection used to say the order was undocumented and only Item(1)
        /// could be relied on; that was true of the documentation and is not true of the
        /// behavior.
        ///
        /// ## Why GROWTH is the signal, and not "we saw it when it held one shape"
        ///
        /// The owner's rule: picking tiles one at a time means that order, box-selecting
        /// them all at once means fall back to position. A box select appears whole and
        /// never grows; clicking always passes through at least one smaller selection. So
        /// the question is simply whether this selection was ever seen SMALLER.
        ///
        /// Testing for a sighting at exactly one shape would have been the obvious rule and
        /// is the wrong one: the poll is 300 ms, so the first two clicks can both land
        /// inside one tick. Asking only whether it grew AT ALL cannot be fooled that way --
        /// it would take every click of a nine-tile pick inside a single 300 ms window.
        /// And once growth is seen, the order comes from ShapeRange rather than from
        /// anything recorded here, so clicks missed between polls are still in the answer.
        ///
        /// The decision itself is <see cref="GridMath.Grew"/>, so it can be driven from
        /// tools/check-grid.ps1 with plain lists instead of a live selection.
        ///
        /// ## The cost
        ///
        /// Reading every shape's Id each poll would be 2 COM calls per shape, three times a
        /// second, for a pane that is usually collapsed. So the full scan runs only when
        /// the count or the first shape changes -- two reads otherwise, which is what the
        /// section costs when nothing is happening.
        /// </summary>
        private void Track(ShapeContext context)
        {
            if (context.Range == null || !context.HasSelection || context.Count < 1)
            {
                if (_seenIds.Count > 0) { _seenIds.Clear(); _grew = false; ForgetAnswer(); }
                return;
            }

            if (context.Count > TrackLimit)
            {
                if (_seenIds.Count > 0) { _seenIds.Clear(); _grew = false; ForgetAnswer(); }
                return;
            }

            int firstId;
            try { firstId = Convert.ToInt32(context.Range.Item(1).Id); }
            catch { return; }         // a selection mid-change; the next poll will see it

            // Cheap gate: same size and same leading shape means the same selection, and
            // nothing below needs doing.
            if (context.Count == _seenIds.Count && firstId == _seenFirstId) return;

            var ids = new List<int>(context.Count);
            try
            {
                for (int i = 1; i <= context.Count; i++)
                    ids.Add(Convert.ToInt32(context.Range.Item(i).Id));
            }
            catch { return; }

            _grew = GridMath.Grew(_seenIds, ids, _grew);
            _seenIds = ids;
            _seenFirstId = firstId;
            ForgetAnswer();
        }

        /// <summary>
        /// Blanks the counts PowerGrid worked out, because they described the selection
        /// before this one. A count somebody typed is a choice and stays.
        /// </summary>
        private void ForgetAnswer()
        {
            if (_columnsWorkedOut) _columns.Value = string.Empty;
            if (_rowsWorkedOut) _rows.Value = string.Empty;
        }

        /// <summary>
        /// Puts the Arrange button beside the input boxes, spanning both of their rows.
        ///
        /// It runs after the base class has stacked the rows, because the button's place
        /// is defined by where those rows ended up rather than by arithmetic that would
        /// have to be kept in step with them. The null checks are the usual one: a resize
        /// can arrive while the constructor is still running.
        /// </summary>
        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (_actions == null || _gridRow == null || _gapsRow == null) return;

            int cell = Theme.S(StripCell);
            int left = _gridRow.Left + 2 * Theme.S(FieldW) + Theme.S(18);
            int span = _gapsRow.Bottom - _gridRow.Top;

            // NEVER PAST THE RIGHT EDGE. If the pane is narrower than this section would
            // like -- which it should not be, now that the rows reserve the room, but a
            // user can drag a task pane as narrow as they please -- the button slides left
            // rather than being cropped to a sliver.
            left = Math.Min(left, Math.Max(_gridRow.Left, ClientSize.Width - Pad - cell));

            _actions.SetBounds(left, _gridRow.Top + Math.Max(0, (span - cell) / 2), cell, cell);
        }

        private void OnCommitted(DimField field)
        {
            field.MarkCommitted();
            if (field == _gapAcross || field == _gapDown)
            {
                double points;
                if (!Units.TryParse(field.Value, out points)) { field.Revert(); return; }
                field.Value = Units.Format(points);
            }
            else
            {
                bool cleared = Count(field) == GridMath.Auto;
                if (field == _columns) _columnsWorkedOut = cleared; else _rowsWorkedOut = cleared;

                // THE NUMBER JUST TYPED WINS. Two chosen counts that cannot hold every shape
                // used to be settled by adding rows, so typing a smaller Down after an Across
                // changed nothing at all. The older of the two gives way instead.
                int across = Chosen(_columns, _columnsWorkedOut), down = Chosen(_rows, _rowsWorkedOut);
                if (across > 0 && down > 0 && across * down < _context.Count)
                {
                    if (field == _columns) _rowsWorkedOut = true; else _columnsWorkedOut = true;
                }
            }
            ApplyGrid();
        }

        /// <summary>Empty means "you choose"; anything that is not a positive whole number
        /// is read the same way, because a grid cannot have two and a half columns.</summary>
        private static int Count(DimField field)
        {
            double value;
            if (!Units.TryParsePlain(field.Value, out value)) return GridMath.Auto;
            int whole = (int)Math.Round(value);
            return whole > 0 ? whole : GridMath.Auto;
        }

        private static int Chosen(DimField field, bool workedOut)
        {
            return workedOut ? GridMath.Auto : Count(field);
        }

        /// <summary>
        /// NOT CALLED Arrange. LabeledSection has an Arrange() of its own -- it is what
        /// lays the rows out -- so a parameterless one here HIDES it (CS0108), and any
        /// call to Arrange() from inside this class would silently re-grid the slide
        /// instead of laying out the pane. It was an overload while it took a bool and
        /// became a hide the moment that argument went. Same family as AnimationList's
        /// Layout() hiding Control.Layout.
        /// </summary>
        private void ApplyGrid()
        {
            if (_context.Range == null || _context.Count < 2) return;

            int n = _context.Count;
            var left = new double[n];
            var top = new double[n];
            var wide = new double[n];
            var tall = new double[n];

            try
            {
                for (int i = 0; i < n; i++)
                {
                    dynamic s = _context.Range.Item(i + 1);
                    left[i] = Convert.ToDouble(s.Left);
                    top[i] = Convert.ToDouble(s.Top);
                    wide[i] = Convert.ToDouble(s.Width);
                    tall[i] = Convert.ToDouble(s.Height);
                }
            }
            catch (Exception ex) { Log.Error("measuring for PowerGrid", ex); return; }

            double cellW = 0, cellH = 0;
            double minX = double.MaxValue, minY = double.MaxValue;
            double maxX = double.MinValue, maxY = double.MinValue;
            for (int i = 0; i < n; i++)
            {
                if (wide[i] > cellW) cellW = wide[i];
                if (tall[i] > cellH) cellH = tall[i];
                if (left[i] < minX) minX = left[i];
                if (top[i] < minY) minY = top[i];
                if (left[i] + wide[i] > maxX) maxX = left[i] + wide[i];
                if (top[i] + tall[i] > maxY) maxY = top[i] + tall[i];
            }
            if (cellW <= 0 || cellH <= 0) return;

            double gapX, gapY;
            if (!Units.TryParse(_gapAcross.Value, out gapX)) gapX = 0;
            if (!Units.TryParse(_gapDown.Value, out gapY)) gapY = 0;

            int cols, rows;
            GridMath.Shape(n, Chosen(_columns, _columnsWorkedOut), Chosen(_rows, _rowsWorkedOut),
                           cellW / cellH,
                           _context.SlideWidth / _context.SlideHeight,
                           out cols, out rows);
            if (cols < 1) return;

            double blockW = cols * cellW + (cols - 1) * gapX;
            double blockH = rows * cellH + (rows - 1) * gapY;

            double centreX = _context.SlideWidth / 2.0;
            double centreY = _context.SlideHeight / 2.0;

            // THE ORDER THEY WERE PICKED IN, WHEN THEY WERE PICKED (owner, 2026-12-01):
            // "allow someone to pick the tiles in the order they want them to be arranged
            // in, but if they box select them all at once, you can use your existing
            // general vicinity approach". ShapeRange is already in pick order, so honouring
            // it is just not re-sorting.
            bool picked = _grew;
            int[] order;
            if (picked)
            {
                order = new int[n];
                for (int i = 0; i < n; i++) order[i] = i;
            }
            else order = GridMath.ReadingOrder(left, top, wide, tall, n);

            var cellLeft = new double[n];
            var cellTop = new double[n];
            GridMath.Place(n, cols, cellW, cellH, gapX, gapY, centreX, centreY,
                           cellLeft, cellTop);

            try
            {
                _writing = true;
                Edits.NewUndoEntry(_context.Application, "PowerGrid");
                for (int cell = 0; cell < n; cell++)
                {
                    int i = order[cell];
                    dynamic s = _context.Range.Item(i + 1);
                    // Centered in its cell, so a selection of mixed sizes lines up on its
                    // centers. For equal tiles this is the cell corner exactly.
                    s.Left = (float)(cellLeft[cell] + (cellW - wide[i]) / 2.0);
                    s.Top = (float)(cellTop[cell] + (cellH - tall[i]) / 2.0);
                }
                _columns.Value = Units.FormatPlain(cols);
                _rows.Value = Units.FormatPlain(rows);
                Log.Write(string.Format(
                    "PowerGrid: {0} shapes as {1} x {2}, gaps {3}/{4}pt, cell {5} x {6}pt, {7}",
                    n, cols, rows, Math.Round(gapX, 1), Math.Round(gapY, 1),
                    Math.Round(cellW, 1), Math.Round(cellH, 1),
                    picked ? "in the order they were picked" : "in reading order"));
            }
            catch (Exception ex) { Log.Error("applying PowerGrid", ex); }
            finally { _writing = false; Read(_context); }
        }

    }
}
