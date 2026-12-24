using System;
using System.Drawing;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Line: none or solid, and when solid, what it looks like.
    ///
    /// TWO SETTINGS THE FORMAT SHAPE PANE HAS ARE NOT HERE, and not by choice. Measured
    /// 2026-11-26: PowerPoint's LineFormat exposes no Cap type and no Join type -- both
    /// return null rather than a value, which is what a late-bound read of a property that
    /// does not exist does. They live in the file format but not in the object model, so
    /// there is nothing an add-in can read or write. Compound type and Sketched style were
    /// excluded by the owner.
    ///
    /// EVERY NUMBER HERE IS -2147483648 WHEN THE LINE IS INVISIBLE. Weight, DashStyle and
    /// Transparency all answer the mixed sentinel on a shape with Line.Visible = 0, so the
    /// rows have to be hidden rather than merely grayed, or the pane shows a two-billion-
    /// point line.
    /// </summary>
    internal class LineSection : LabeledSection, ISectionHeader
    {
        private const string NoLine = "No line";
        private const string Solid = "Solid line";
        private const string GradientLine = "Gradient line";

        // MsoLineDashStyle, in the order the buttons are drawn. 5 (DashDot) and 8
        // (LongDashDot) were dropped at the owner's request; 6 (DashDotDot) was never
        // offered, because PowerPoint does not offer it either.
        // SQUARE DOT (2) WENT ON 2026-11-30 at the owner's request. Round dot already
        // says "dotted", and at a presentation's viewing distance the two are the same
        // line -- so the strip was spending a button on a distinction nobody can see.
        private static readonly int[] DashValues = { 1, 3, 4, 7, 9 };

        // MsoArrowheadStyle: 1 None, 2 Triangle, 3 Open, 6 Oval. STEALTH (4) AND DIAMOND
        // (5) WERE DROPPED on 2026-11-30, also at the owner's request. This strip is a
        // shortlist and not a mirror of PowerPoint's gallery: anything taken out is still
        // one trip to the Format Shape pane away, while every button left in costs width
        // in a narrow pane forever.
        private static readonly int[] ArrowValues = { 1, 2, 3, 6 };

        // PowerPoint offers nine arrow sizes, which are the nine pairings of three widths
        // and three lengths behind an unlabeled grid. Three honest ones carry the same
        // meaning in a pane this narrow.
        private static readonly int[] SizeLengths = { 1, 2, 3 };   // MsoArrowheadLength
        private static readonly int[] SizeWidths = { 1, 2, 3 };    // MsoArrowheadWidth

        private readonly IconStrip _kind;
        private readonly ColorRow _colorRow;
        private readonly ColorButton _color;
        private readonly ColorGrid _colorGrid;
        private readonly SliderField _transparency;
        private readonly DimField _weight;
        private readonly IconStrip _dash;
        private readonly IconStrip _beginArrow;
        private readonly IconStrip _beginSize;
        private readonly IconStrip _endArrow;
        private readonly IconStrip _endSize;

        private ShapeContext _context = ShapeContext.Empty();
        private bool _writing;
        private string _shown = NoLine;
        private bool _arrows;

        // Whether each size row is currently laid out. Visibility alone is not enough:
        // the rows below have to be moved up or down to match, and that only happens in
        // Arrange.
        private bool _beginSizeShown, _endSizeShown;

        internal LineSection(PaneTheme theme) : base(theme)
        {
            // In the header, for the same reason as Fill: a row that says what kind of
            // line this is costs height on every shape and disappears the moment the
            // section is folded, which is when it would be most useful.
            _kind = new IconStrip(theme) { Cell = 20 };
            _kind.SetItems(Tip,
                Icon.ShapeLine, Tips.Write("Solid line", "An outline around the shape."),
                Icon.NoColor, Tips.Write("No line", "Takes the outline away."));
            _kind.Picked += delegate (IconStrip strip, int index)
                { SetKind(index == 0 ? Solid : NoLine); };

            _colorRow = new ColorRow(theme, Tip, Tips.Write("No line",
                "Takes the outline away.",
                "The same thing the dropdown above calls No line -- here because a swatch"
                + " cannot show the absence of a color."));
            _colorRow.Cleared += delegate { SetKind(NoLine); };
            _color = _colorRow.Button;
            Tip.SetToolTip(_color, Tips.Write("Line color",
                "A color from the theme follows the deck if the theme changes. One from"
                + " More Colors does not."));
            Tip.SetToolTip(_colorRow.Dropper, Tips.Write("Eyedropper",
                "Click, then click anywhere on the screen to take the color that is there.",
                "Esc gives up."));
            _colorRow.Dropper.Previewing += delegate (Eyedropper d, Color c) { _color.Swatch = c; };
            _colorRow.Dropper.Picked += delegate (Eyedropper d, Color c)
                { OnColorChosen(ColorChoice.Fixed(c)); };
            AddRow("Color", _colorRow);

            _colorGrid = new ColorGrid(theme);
            _colorGrid.Chosen += OnColorChosen;
            _color.Clicked += delegate
            {
                _color.Open = !_color.Open;
                ShowRow(_colorGrid, _color.Open);
                Arrange();
            };
            AddRow(null, _colorGrid, _colorGrid.Height);

            _transparency = new SliderField(theme);
            _transparency.Committed += OnTransparencyCommitted;
            Tip.SetToolTip(_transparency, Tips.Write("Transparency",
                "How much of what is behind the line shows through."));
            AddRow("Trans", _transparency);

            _weight = new DimField(theme) { IsPoints = true, Step = 0.25, StepFine = 0.05, StepCoarse = 1 };
            _weight.Committed += OnWeightCommitted;
            _weight.SetTip(Tip, Tips.Write("Width",
                "The thickness of the line, in points -- which is what PowerPoint uses for"
                + " a line whatever the ruler is set to.",
                "Scroll the wheel or press the arrow keys to change it by 0.25 pt."));
            AddRow("Width", _weight);

            // A dash style IS a picture, and the words "Long dash dot dot" are wider than
            // all eight pictures that replace them.
            _dash = new IconStrip(theme) { Cell = 24 };
            _dash.SetItems(Tip,
                Icon.DashSolid, Tips.Write("Solid", "An unbroken line."),
                Icon.DashRoundDot, Tips.Write("Round dot", "Short round dots."),
                Icon.DashDash, Tips.Write("Dash", "Even dashes."),
                Icon.DashLongDash, Tips.Write("Long dash", "Longer dashes."),
                Icon.DashLongDashDotDot, Tips.Write("Long dash dot dot", "A long dash then two dots."));
            _dash.Picked += delegate (IconStrip strip, int index) { OnDashPicked(index); };
            AddRow("Type", _dash, Theme.S(24));

            _beginArrow = NewArrows(theme, "at the start of the line");
            _beginArrow.Picked += delegate { WriteArrows(); };
            AddRow("Begin", _beginArrow);

            _beginSize = NewArrowSizes(theme);
            _beginSize.Picked += delegate { WriteArrows(); };
            AddRow("Begin size", _beginSize);

            _endArrow = NewArrows(theme, "at the end of the line");
            _endArrow.Picked += delegate { WriteArrows(); };
            AddRow("End", _endArrow);

            _endSize = NewArrowSizes(theme);
            _endSize.Picked += delegate { WriteArrows(); };
            AddRow("End size", _endSize);

            ShowRowsFor(NoLine);
        }

        private IconStrip NewArrows(PaneTheme theme, string where)
        {
            var strip = new IconStrip(theme);
            strip.SetItems(Tip,
                Icon.ArrowNone, Tips.Write("No arrow", "A plain end " + where + "."),
                Icon.ArrowTriangle, Tips.Write("Triangle", "A filled triangle " + where + "."),
                Icon.ArrowOpen, Tips.Write("Open", "Two strokes " + where + "."),
                Icon.ArrowOval, Tips.Write("Oval", "A filled circle " + where + "."));
            return strip;
        }

        private IconStrip NewArrowSizes(PaneTheme theme)
        {
            var strip = new IconStrip(theme) { Cell = 26 };
            strip.SetItems(Tip,
                Icon.ArrowSmall, Tips.Write("Small", "A narrow, short arrowhead."),
                Icon.ArrowMedium, Tips.Write("Medium", "The middle size."),
                Icon.ArrowLarge, Tips.Write("Large", "A wide, long arrowhead."));
            return strip;
        }

        public Control HeaderControl { get { return _kind; } }

        public override bool AppliesTo(ShapeContext context) { return context.HasSelection; }

        // ---------------- reading ----------------

        public override void Read(ShapeContext context)
        {
            if (_writing) return;
            _context = context;
            if (!context.HasSelection) { SetEnabled(false); return; }
            SetEnabled(true);

            dynamic line;
            try { line = context.Range.Line; }
            catch (Exception ex) { Log.Error("reading Line", ex); SetEnabled(false); return; }
            if (line == null) { SetEnabled(false); return; }

            _colorGrid.ThemeColors = context.ThemeColors;

            double visible;
            bool hasLine = Om.TryNumber(delegate { return line.Visible; }, out visible) && visible != 0;

            string kind = NoLine;
            if (hasLine)
            {
                double type;
                kind = Om.TryNumber(delegate { return line.Fill.Type; }, out type) && (int)type == 3
                       ? GradientLine : Solid;
            }

            // A gradient line lights nothing: the pane does not edit one, and saying
            // "solid" about it would be wrong rather than merely approximate.
            _kind.SelectedIndex = kind == Solid ? 0 : kind == NoLine ? 1 : -1;
            if (kind != _shown || context.CanHaveArrowheads != _arrows)
            {
                _shown = kind;
                _arrows = context.CanHaveArrowheads;
                ShowRowsFor(kind);
                Arrange();
            }
            if (kind == NoLine) return;

            Color color;
            if (Om.TryColor(delegate { return line.ForeColor.RGB; }, out color)) { _color.Swatch = color; _colorGrid.Current = color; }
            else _color.ShowMixed();

            double transparency;
            if (Om.TryNumber(delegate { return line.Transparency; }, out transparency))
                _transparency.Value = transparency * 100.0;
            else _transparency.ShowMixed();

            double weight;
            _weight.Value = Om.TryNumber(delegate { return line.Weight; }, out weight)
                            ? Units.FormatPoints(weight) : string.Empty;

            Pick(_dash, DashValues, delegate { return line.DashStyle; });
            Pick(_beginArrow, ArrowValues, delegate { return line.BeginArrowheadStyle; });
            Pick(_endArrow, ArrowValues, delegate { return line.EndArrowheadStyle; });
            Pick(_beginSize, SizeLengths, delegate { return line.BeginArrowheadLength; });
            Pick(_endSize, SizeLengths, delegate { return line.EndArrowheadLength; });

            // A SIZE ROW APPEARING HAS TO RE-ARRANGE THE SECTION. These two lines used
            // to set visibility and stop there, while Arrange ran only when the line
            // KIND changed -- so picking an arrow for Begin made the Begin size row
            // visible on top of a layout that still had no room for it. The owner saw
            // exactly that: Begin size arrived cropped, End vanished underneath it, and
            // End size could not be reached at all.
            bool wantBegin = _arrows && _beginArrow.SelectedIndex > 0;
            bool wantEnd = _arrows && _endArrow.SelectedIndex > 0;
            if (wantBegin == _beginSizeShown && wantEnd == _endSizeShown) return;

            _beginSizeShown = wantBegin;
            _endSizeShown = wantEnd;
            ShowRow(_beginSize, wantBegin);
            ShowRow(_endSize, wantEnd);
            Arrange();
        }

        private static void Pick(IconStrip strip, int[] values, Func<object> read)
        {
            double value;
            strip.SelectedIndex = Om.TryNumber(read, out value) ? Array.IndexOf(values, (int)value) : -1;
        }

        private void ShowRowsFor(string kind)
        {
            bool on = kind != NoLine;
            ShowRow(_colorRow, on);
            ShowRow(_colorGrid, on && _color.Open);
            ShowRow(_transparency, on);
            ShowRow(_weight, on);
            ShowRow(_dash, on);
            ShowRow(_beginArrow, on && _arrows);
            _beginSizeShown = on && _arrows && _beginArrow.SelectedIndex > 0;
            _endSizeShown = on && _arrows && _endArrow.SelectedIndex > 0;
            ShowRow(_beginSize, _beginSizeShown);
            ShowRow(_endArrow, on && _arrows);
            ShowRow(_endSize, _endSizeShown);
        }

        private void SetEnabled(bool on)
        {
            _kind.Enabled = _dash.Enabled = on;
            _colorRow.SetEnabled(on);
            _beginArrow.Enabled = _beginSize.Enabled = _endArrow.Enabled = _endSize.Enabled = on;
            _transparency.SetEnabled(on);
            _weight.SetEnabled(on);
            Invalidate();
        }

        // ---------------- writing ----------------

        private void Apply(string what, Action<dynamic> write)
        {
            if (_context.Range == null) return;
            try
            {
                _writing = true;
                write(_context.Range.Line);
            }
            catch (Exception ex) { Log.Error("writing " + what, ex); }
            finally { _writing = false; Read(_context); }
        }

        private void SetKind(string kind)
        {
            Apply("the line type", delegate (dynamic line)
            {
                if (kind == NoLine) { line.Visible = 0; return; }
                line.Visible = -1;
                // A line that has never been visible carries the mixed sentinel for every
                // one of its own settings, so give it something real to start from.
                double weight;
                if (!Om.TryNumber(delegate { return line.Weight; }, out weight) || weight <= 0)
                    line.Weight = 1f;
                double dash;
                if (!Om.TryNumber(delegate { return line.DashStyle; }, out dash)) line.DashStyle = 1;
            });
        }

        private void OnColorChosen(ColorChoice choice)
        {
            _color.Swatch = choice.Rgb;
            _color.Open = false;
            ShowRow(_colorGrid, false);
            Arrange();
            Apply("the line color", delegate (dynamic line)
            {
                line.Visible = -1;
                if (choice.IsTheme)
                {
                    line.ForeColor.ObjectThemeColor = choice.ThemeColor;
                    line.ForeColor.Brightness = (float)choice.Brightness;
                }
                else line.ForeColor.RGB = Om.ToOle(choice.Rgb);
            });
        }

        private void OnTransparencyCommitted(SliderField slider)
        {
            float value = (float)(slider.Value / 100.0);
            Apply("the line transparency", delegate (dynamic line) { line.Transparency = value; });
        }

        private void OnWeightCommitted(DimField field)
        {
            double points;
            if (!Units.TryParsePoints(field.Value, out points) || points <= 0) { field.Revert(); return; }
            Apply("the line width", delegate (dynamic line) { line.Weight = (float)points; });
            field.Value = Units.FormatPoints(points);
        }

        private void OnDashPicked(int index)
        {
            if (index < 0) return;
            int value = DashValues[index];
            Apply("the dash style", delegate (dynamic line) { line.DashStyle = value; });
        }

        private void WriteArrows()
        {
            int beginStyle = Value(_beginArrow, ArrowValues, 1);
            int endStyle = Value(_endArrow, ArrowValues, 1);
            int beginLength = Value(_beginSize, SizeLengths, 2);
            int beginWidth = Value(_beginSize, SizeWidths, 2);
            int endLength = Value(_endSize, SizeLengths, 2);
            int endWidth = Value(_endSize, SizeWidths, 2);

            Apply("the arrowheads", delegate (dynamic line)
            {
                line.BeginArrowheadStyle = beginStyle;
                line.EndArrowheadStyle = endStyle;
                // Setting length or width on a "None" arrowhead is rejected, and the error
                // would take the whole write with it.
                if (beginStyle != 1) { line.BeginArrowheadLength = beginLength; line.BeginArrowheadWidth = beginWidth; }
                if (endStyle != 1) { line.EndArrowheadLength = endLength; line.EndArrowheadWidth = endWidth; }
            });
        }

        private static int Value(IconStrip strip, int[] values, int fallback)
        {
            int index = strip.SelectedIndex;
            return index >= 0 && index < values.Length ? values[index] : fallback;
        }
    }
}
