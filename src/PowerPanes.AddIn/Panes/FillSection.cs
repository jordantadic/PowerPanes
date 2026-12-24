using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Fill: no fill, a solid color, or a gradient, with only the rows that apply on show.
    ///
    /// NO FILL IS NOT A FILL TYPE. Measured 2026-11-26: setting Fill.Visible to 0 leaves
    /// Fill.Type reading 1 (solid), so a section that reads Type alone reports a shape with
    /// no fill as a solid one -- and the first thing anybody does to such a shape is give it
    /// a color it did not have. Visible is read first, always.
    /// </summary>
    internal class FillSection : LabeledSection, ISectionHeader
    {
        // MsoFillType.
        private const int FillSolid = 1, FillPatterned = 2, FillGradient = 3,
                          FillTextured = 4, FillBackground = 5, FillPicture = 6;

        // What the dropdown offers, plus read-only entries for the kinds this pane does not
        // edit. They appear only when the shape already has one, so the pane never claims a
        // picture fill is a solid color -- and switching away from one still works.
        private const string NoFill = "No fill";
        private const string Solid = "Solid fill";
        private const string Gradient = "Gradient fill";

        private static readonly string[] GradientKinds = { "Linear", "Radial", "Rectangular", "Path" };

        // MsoGradientStyle for each kind above. Linear carries its direction in
        // GradientAngle rather than in the style, which is why only it shows an angle.
        private static readonly int[] GradientStyles = { 1, 7, 5, 6 };

        private readonly IconStrip _kind;
        private readonly ColorRow _colorRow;
        private readonly ColorButton _color;
        private readonly ColorGrid _colorGrid;
        private readonly SliderField _transparency;
        private readonly IconStrip _gradientKind;
        private readonly DimField _angle;
        private readonly GradientBar _bar;
        private readonly IconStrip _stopTools;
        private readonly Control _stopRow;
        private readonly ColorRow _stopColorRow;
        private readonly ColorButton _stopColor;
        private readonly ColorGrid _stopColorGrid;
        private readonly SliderField _stopPosition;
        private readonly SliderField _stopTransparency;

        private ShapeContext _context = ShapeContext.Empty();
        private bool _writing;
        private string _shown = NoFill;
        private bool _angleShown;

        internal FillSection(PaneTheme theme) : base(theme)
        {
            // THREE BUTTONS IN THE HEADER rather than a dropdown in a row of its own.
            // The row cost height that every shape paid for, and it was the first thing
            // folding the section hid -- so a collapsed Fill section said nothing about
            // the fill. Up here it costs nothing: the header is drawn either way.
            _kind = new IconStrip(theme) { Cell = 20 };
            _kind.SetItems(Tip,
                Icon.FillSolid, Tips.Write("Solid fill", "One color over the whole shape."),
                Icon.GradientLinear, Tips.Write("Gradient fill",
                    "Two or more colors blending across the shape."),
                Icon.NoColor, Tips.Write("No fill",
                    "Takes the fill away, so whatever is behind the shape shows through."));
            _kind.Picked += delegate (IconStrip strip, int index)
                { SetKind(index == 0 ? Solid : index == 1 ? Gradient : NoFill); };

            _colorRow = new ColorRow(theme, Tip, Tips.Write("No fill",
                "Takes the fill away, so whatever is behind the shape shows through.",
                "The same thing the dropdown above calls No fill -- here because a swatch"
                + " cannot show the absence of a color."));
            _colorRow.Cleared += delegate { SetKind(NoFill); };
            _color = _colorRow.Button;
            Tip.SetToolTip(_color, Tips.Write("Fill color",
                "A color from the theme follows the deck if the theme changes. One from"
                + " More Colors does not."));
            Tip.SetToolTip(_colorRow.Dropper, Tips.Write("Eyedropper",
                "Click, then click anywhere on the screen to take the color that is there.",
                "Esc gives up. It samples what is DRAWN, so a transparent shape samples as"
                + " the blend rather than as its own fill."));
            _colorRow.Dropper.Previewing += delegate (Eyedropper d, Color c) { _color.Swatch = c; };
            _colorRow.Dropper.Picked += delegate (Eyedropper d, Color c)
                { OnColorChosen(ColorChoice.Fixed(c)); };
            AddRow("Color", _colorRow);

            _colorGrid = new ColorGrid(theme);
            _colorGrid.Chosen += OnColorChosen;
            _color.Clicked += delegate { Toggle(_color, _colorGrid); };
            AddRow(null, _colorGrid, _colorGrid.Height);

            _transparency = new SliderField(theme);
            _transparency.Committed += OnTransparencyCommitted;
            Tip.SetToolTip(_transparency, Tips.Write("Transparency",
                "How much of what is behind the shape shows through. Drag, or type a number."));
            AddRow("Trans", _transparency);

            // Four shapes, drawn. The words "Rectangular" and "Path" say less than the
            // pictures do and take a dropdown's worth of width to say it.
            _gradientKind = new IconStrip(theme);
            _gradientKind.SetItems(Tip,
                Icon.GradientLinear, Tips.Write("Linear", "The colors run along a line, at the angle below."),
                Icon.GradientRadial, Tips.Write("Radial", "The colors run out from a point."),
                Icon.GradientRectangular, Tips.Write("Rectangular", "The colors run out as rectangles."),
                Icon.GradientPath, Tips.Write("Path", "The colors follow the outline of the shape."));
            _gradientKind.Picked += delegate (IconStrip strip, int index) { OnGradientKindPicked(index); };
            AddRow("Type", _gradientKind);

            _angle = new DimField(theme) { IsDegrees = true, Step = 5, StepFine = 1, StepCoarse = 45 };
            _angle.Committed += OnAngleCommitted;
            _angle.SetTip(Tip, Tips.Write("Angle",
                "Which way a linear gradient runs.",
                "Scroll the wheel or press the arrow keys to turn it 5°; Ctrl for 45°."));
            AddRow("Angle", _angle);

            _bar = new GradientBar(theme);
            _bar.Moved += delegate { WriteStopPositions(); };
            _bar.Added += delegate (GradientBar bar, GradientStopInfo stop) { WriteAdded(stop); };
            _bar.Removed += delegate (GradientBar bar, GradientStopInfo stop) { WriteRemoved(stop); };
            _bar.Selected += delegate { ShowSelectedStop(); };
            Tip.SetToolTip(_bar, Tips.Write("Gradient stops",
                "Drag a stop to move it. Click the bar to add one where you click.",
                "To remove one, drag it down off the bar, or select it and press Delete.",
                "The arrow keys nudge the stop that is selected."));
            AddRow(null, _bar, 40);

            _stopColorRow = new ColorRow(theme);
            _stopColor = _stopColorRow.Button;
            Tip.SetToolTip(_stopColor, Tips.Write("Stop color", "The color of the stop selected."));
            Tip.SetToolTip(_stopColorRow.Dropper, Tips.Write("Eyedropper",
                "Click, then click anywhere on the screen to take the color that is there."));
            _stopColorRow.Dropper.Previewing += delegate (Eyedropper d, Color c) { _stopColor.Swatch = c; };
            _stopColorRow.Dropper.Picked += delegate (Eyedropper d, Color c)
                { OnStopColorChosen(ColorChoice.Fixed(c)); };

            // BUTTONS AS WELL AS THE GESTURES (owner, 2026-12-24: "there's no way to add or
            // remove color stops with our gradient bar"). The click was broken rather than
            // missing, but a bar gives no sign that it can be clicked, and Delete works
            // only once somebody has thought to try it.
            _stopTools = new IconStrip(theme) { ShowsSelection = false };
            _stopTools.SetItems(Tip,
                Icon.StopAdd, Tips.Write("Add a stop",
                    "Puts a new stop in the widest gap, in the color already showing there,"
                    + " so nothing changes until you change it.",
                    "Clicking the bar adds one exactly where you click."),
                Icon.StopRemove, Tips.Write("Remove this stop",
                    "Takes away the stop selected on the bar. A gradient needs two, so the"
                    + " last two stay."));
            _stopTools.Picked += delegate (IconStrip strip, int index)
                { if (index == 0) _bar.AddInWidestGap(); else _bar.RemoveSelected(); };
            var stopRow = new RowStack(theme);
            stopRow.Add(_stopColorRow, 0);         // 0 is "what is left"
            stopRow.Add(_stopTools, _stopTools.PreferredLength);
            _stopRow = stopRow;
            AddRow("Stop", stopRow);

            _stopColorGrid = new ColorGrid(theme);
            _stopColorGrid.Chosen += OnStopColorChosen;
            _stopColor.Clicked += delegate { Toggle(_stopColor, _stopColorGrid); };
            AddRow(null, _stopColorGrid, _stopColorGrid.Height);

            _stopPosition = new SliderField(theme);
            _stopPosition.Committed += OnStopPositionCommitted;
            Tip.SetToolTip(_stopPosition, Tips.Write("Stop position",
                "How far along the gradient this stop sits."));
            AddRow("Position", _stopPosition);

            _stopTransparency = new SliderField(theme);
            _stopTransparency.Committed += OnStopTransparencyCommitted;
            Tip.SetToolTip(_stopTransparency, Tips.Write("Stop transparency",
                "A gradient can fade out as well as change color: each stop carries its own."));
            AddRow("Trans", _stopTransparency);

            ShowRowsFor(NoFill);
        }

        public Control HeaderControl { get { return _kind; } }

        public override bool AppliesTo(ShapeContext context) { return context.HasSelection; }

        /// <summary>Opens one grid and shuts the other, so only ever one is on screen.</summary>
        private void Toggle(ColorButton button, ColorGrid grid)
        {
            bool open = !button.Open;
            _color.Open = _stopColor.Open = false;
            ShowRow(_colorGrid, false);
            ShowRow(_stopColorGrid, false);
            button.Open = open;
            ShowRow(grid, open);
            Arrange();
        }

        private void CloseGrids()
        {
            _color.Open = _stopColor.Open = false;
            ShowRow(_colorGrid, false);
            ShowRow(_stopColorGrid, false);
            Arrange();
        }

        // ---------------- reading ----------------

        public override void Read(ShapeContext context)
        {
            if (_writing) return;
            _context = context;
            if (!context.HasSelection) { SetEnabled(false); return; }
            SetEnabled(true);

            dynamic fill;
            try { fill = context.Range.Fill; }
            catch (Exception ex) { Log.Error("reading Fill", ex); SetEnabled(false); return; }
            if (fill == null) { SetEnabled(false); return; }

            _colorGrid.ThemeColors = context.ThemeColors;
            _stopColorGrid.ThemeColors = context.ThemeColors;

            double visible;
            bool hasFill = Om.TryNumber(delegate { return fill.Visible; }, out visible) && visible != 0;

            double type;
            bool knownType = Om.TryNumber(delegate { return fill.Type; }, out type);

            string kind = !hasFill ? NoFill
                        : !knownType ? Solid
                        : (int)type == FillGradient ? Gradient
                        : (int)type == FillPicture ? "Picture or texture fill"
                        : (int)type == FillTextured ? "Picture or texture fill"
                        : (int)type == FillPatterned ? "Pattern fill"
                        : (int)type == FillBackground ? "Slide background fill"
                        : Solid;

            // Nothing lit for a picture, pattern or background fill. The pane does not
            // edit those, and lighting the nearest button would be a claim about the
            // shape that is not true -- switching to one of the three still works.
            _kind.SelectedIndex = kind == Solid ? 0 : kind == Gradient ? 1 : kind == NoFill ? 2 : -1;
            if (kind != _shown) { _shown = kind; ShowRowsFor(kind); Arrange(); }

            if (kind == Solid) ReadSolid(fill);
            else if (kind == Gradient) ReadGradient(fill);
        }

        private void ReadSolid(dynamic fill)
        {
            Color color;
            if (Om.TryColor(delegate { return fill.ForeColor.RGB; }, out color)) { _color.Swatch = color; _colorGrid.Current = color; }
            else _color.ShowMixed();

            double transparency;
            if (Om.TryNumber(delegate { return fill.Transparency; }, out transparency))
                _transparency.Value = transparency * 100.0;
            else _transparency.ShowMixed();
        }

        private void ReadGradient(dynamic fill)
        {
            double style;
            if (Om.TryNumber(delegate { return fill.GradientStyle; }, out style))
            {
                int index = Array.IndexOf(GradientStyles, (int)style);
                _gradientKind.SelectedIndex = index < 0 ? 0 : index;
            }
            // Only a linear gradient has an angle. Showing or hiding a row has to be
            // followed by an Arrange: ShowRow only flips Visible, and a row that becomes
            // visible without being laid out sits at 0,0 -- which drew the angle box on
            // top of the fill dropdown.
            bool wantAngle = _gradientKind.SelectedIndex == 0;
            if (wantAngle != _angleShown)
            {
                _angleShown = wantAngle;
                ShowRow(_angle, wantAngle);
                Arrange();
            }

            double angle;
            _angle.Value = Om.TryNumber(delegate { return fill.GradientAngle; }, out angle)
                           ? Units.FormatDegrees(angle) : string.Empty;

            var stops = new List<GradientStopInfo>();
            try
            {
                dynamic all = fill.GradientStops;
                int count = (int)all.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic stop = all.Item(i);
                    double position = 0, transparency = 0;
                    Om.TryNumber(delegate { return stop.Position; }, out position);
                    Om.TryNumber(delegate { return stop.Transparency; }, out transparency);
                    Color color;
                    if (!Om.TryColor(delegate { return stop.Color.RGB; }, out color)) color = Color.Gray;
                    stops.Add(new GradientStopInfo { Position = position, Rgb = color,
                                                     Transparency = transparency, Item = i });
                }
            }
            catch (Exception ex) { Log.Error("reading the gradient stops", ex); }

            if (stops.Count == 0 || _bar.Dragging) return;
            stops.Sort(GradientStopInfo.Compare);
            if (!SameStops(stops)) _bar.Show(stops, _bar.SelectedIndex < 0 ? 0 : _bar.SelectedIndex);
            ShowSelectedStop();
        }

        /// <summary>
        /// Leaves the bar alone when nothing has moved. Rebuilding it on every poll would
        /// drop the stop somebody is in the middle of dragging.
        /// </summary>
        private bool SameStops(List<GradientStopInfo> stops)
        {
            if (stops.Count != _bar.Stops.Count) return false;
            for (int i = 0; i < stops.Count; i++)
            {
                GradientStopInfo mine = _bar.Stops[i];
                if (mine.Item != stops[i].Item) return false;
                if (Math.Abs(mine.Position - stops[i].Position) > 0.002) return false;
                if (Math.Abs(mine.Transparency - stops[i].Transparency) > 0.002) return false;
                if (mine.Rgb.ToArgb() != stops[i].Rgb.ToArgb()) return false;
            }
            return true;
        }

        private void ShowSelectedStop()
        {
            GradientStopInfo stop = _bar.SelectedStop;
            bool any = stop != null;
            _stopColorRow.SetEnabled(any);
            _stopPosition.Enabled = _stopTransparency.Enabled = any;
            _stopTools.SetItemEnabled(0, _bar.Stops.Count > 0
                                         && _bar.Stops.Count < GradientBar.MostStops);
            _stopTools.SetItemEnabled(1, any && _bar.Stops.Count > GradientBar.FewestStops);
            if (!any) return;
            _stopColor.Swatch = stop.Rgb;
            _stopPosition.Value = stop.Position * 100.0;
            _stopTransparency.Value = stop.Transparency * 100.0;
        }

        private void ShowRowsFor(string kind)
        {
            bool solid = kind == Solid;
            bool gradient = kind == Gradient;
            ShowRow(_colorRow, solid);
            ShowRow(_colorGrid, solid && _color.Open);
            ShowRow(_transparency, solid);
            ShowRow(_gradientKind, gradient);
            _angleShown = gradient && _gradientKind.SelectedIndex == 0;
            ShowRow(_angle, _angleShown);
            ShowRow(_bar, gradient);
            ShowRow(_stopRow, gradient);
            ShowRow(_stopColorGrid, gradient && _stopColor.Open);
            ShowRow(_stopPosition, gradient);
            ShowRow(_stopTransparency, gradient);
        }

        private void SetEnabled(bool on)
        {
            _kind.Enabled = on;
            _colorRow.SetEnabled(on);
            _stopColorRow.SetEnabled(on);
            _gradientKind.Enabled = _bar.Enabled = _stopTools.Enabled = on;
            _transparency.SetEnabled(on);
            _stopPosition.SetEnabled(on);
            _stopTransparency.SetEnabled(on);
            _angle.SetEnabled(on);
            Invalidate();
        }

        // ---------------- writing ----------------

        private void Apply(string what, Action<dynamic> write)
        {
            if (_context.Range == null) return;
            try
            {
                _writing = true;
                write(_context.Range.Fill);
            }
            catch (Exception ex) { Log.Error("writing " + what, ex); }
            finally { _writing = false; Read(_context); }
        }

        private void SetKind(string kind)
        {
            Apply("the fill type", delegate (dynamic fill)
            {
                if (kind == NoFill) { fill.Visible = 0; return; }
                if (kind == Solid) { fill.Solid(); fill.Visible = -1; return; }
                if (kind == Gradient)
                {
                    // ALWAYS BLACK TO WHITE, WHATEVER THE SHAPE WAS (owner, 2026-12-01).
                    //
                    // This used to start from the color the shape already had, on the
                    // reasoning that keeping it was the polite thing to do. MEASURED: on a
                    // shape already filled white, TwoColorGradient produces stops of
                    // 16777215 and 16777215 -- white to white, which renders as a flat fill
                    // and tells you nothing at all about the angle or the direction you are
                    // about to set. The owner's words: "impossible-to-interpret".
                    //
                    // A GRADIENT IS APPLIED IN ORDER TO SHAPE IT, so the first thing it has
                    // to be is legible. Black to white is the maximum contrast available and
                    // makes the direction obvious at a glance; any color that matters comes
                    // from the stops below, one click away. Preserving a color that makes
                    // the control it feeds unreadable is not politeness.
                    //
                    // The colors go on BEFORE the call: TwoColorGradient builds its pair
                    // from ForeColor and BackColor, so setting the stops afterwards would be
                    // a second write undoing the first.
                    //
                    // SWITCHING BETWEEN GRADIENT KINDS IS A DIFFERENT PATH and still keeps
                    // its stops -- see OnGradientKindPicked. That one is a shape that
                    // already has a gradient the owner has worked on.
                    fill.ForeColor.RGB = 0;                 // black
                    fill.BackColor.RGB = 16777215;          // white
                    fill.TwoColorGradient(GradientStyles[Math.Max(0, _gradientKind.SelectedIndex)], 1);
                    fill.Visible = -1;
                }
            });
        }

        private void OnColorChosen(ColorChoice choice)
        {
            _color.Swatch = choice.Rgb;
            CloseGrids();
            Apply("the fill color", delegate (dynamic fill)
            {
                fill.Solid();
                fill.Visible = -1;
                SetColor(fill.ForeColor, choice);
            });
        }

        /// <summary>
        /// A theme color has to be written as a theme color. Writing its RGB instead
        /// looks identical and quietly severs the shape from the deck's theme.
        /// </summary>
        private static void SetColor(dynamic target, ColorChoice choice)
        {
            if (choice.IsTheme)
            {
                target.ObjectThemeColor = choice.ThemeColor;
                target.Brightness = (float)choice.Brightness;
            }
            else target.RGB = Om.ToOle(choice.Rgb);
        }

        private void OnTransparencyCommitted(SliderField slider)
        {
            float value = (float)(slider.Value / 100.0);
            Apply("the fill transparency", delegate (dynamic fill) { fill.Transparency = value; });
        }

        /// <summary>
        /// Changes a gradient from linear to radial and so on.
        ///
        /// GRADIENTSTYLE IS READ-ONLY. Writing it does nothing whatever -- the pane showed
        /// the button pressed, the shape stayed linear, and the next poll put the button
        /// back. The style can only be set by RE-CREATING the gradient, through
        /// TwoColorGradient, which throws the existing stops away and replaces them with a
        /// default pair. So the stops are read first and written back afterwards, or
        /// picking a different shape for the gradient would also silently discard its
        /// colors.
        /// </summary>
        private void OnGradientKindPicked(int index)
        {
            int style = GradientStyles[Math.Max(0, index)];
            var keep = new List<GradientStopInfo>(_bar.Stops);

            Apply("the gradient type", delegate (dynamic fill)
            {
                // Variant 1 is the only one every style accepts: Path has no others.
                fill.TwoColorGradient(style, 1);
                fill.Visible = -1;
                if (keep.Count < 2) return;

                dynamic all = fill.GradientStops;
                int existing = (int)all.Count;
                foreach (GradientStopInfo stop in keep) Insert(all, stop, AtTheEnd);
                for (int i = existing; i >= 1; i--) all.Delete(i);
            });
        }

        private void OnAngleCommitted(DimField field)
        {
            double degrees;
            if (!Units.TryParseDegrees(field.Value, out degrees)) { field.Revert(); return; }
            Apply("the gradient angle",
                  delegate (dynamic fill) { fill.GradientAngle = (float)Units.Normalize(degrees); });
        }

        private void OnStopColorChosen(ColorChoice choice)
        {
            _stopColor.Swatch = choice.Rgb;
            CloseGrids();
            GradientStopInfo stop = _bar.SelectedStop;
            if (stop == null || stop.Item < 1) return;
            Apply("a gradient stop's color",
                  delegate (dynamic fill) { SetColor(fill.GradientStops.Item(stop.Item).Color, choice); });
        }

        private void OnStopPositionCommitted(SliderField slider)
        {
            GradientStopInfo stop = _bar.SelectedStop;
            if (stop == null) return;
            stop.Position = slider.Value / 100.0;
            _bar.Invalidate();
            WriteStopPositions();
        }

        private void OnStopTransparencyCommitted(SliderField slider)
        {
            GradientStopInfo stop = _bar.SelectedStop;
            if (stop == null || stop.Item < 1) return;
            float value = (float)(slider.Value / 100.0);
            stop.Transparency = value;
            _bar.Invalidate();
            Apply("a gradient stop's transparency",
                  delegate (dynamic fill) { fill.GradientStops.Item(stop.Item).Transparency = value; });
        }

        private void WriteStopPositions()
        {
            Apply("the gradient stops", delegate (dynamic fill)
            {
                dynamic all = fill.GradientStops;
                int count = (int)all.Count;
                foreach (GradientStopInfo stop in _bar.Stops)
                    if (stop.Item >= 1 && stop.Item <= count)
                        all.Item(stop.Item).Position = (float)stop.Position;
            });
        }

        /// <summary>
        /// THE INDEX THAT MEANS "AT THE END". IT IS -1, AND IT WAS WRITTEN HERE AS 0.
        ///
        /// Measured 2026-12-24: Insert with an index of 0 raises "The index into the
        /// specified collection is out of bounds" every time and adds nothing, while -1
        /// appends and a real position inserts there. That one digit was the whole of the
        /// owner's report that clicking the bar did not add a stop. Changing the KIND of a
        /// gradient made the same call, so it threw the stops away and never put them back.
        /// </summary>
        private const int AtTheEnd = -1;

        private static void Insert(dynamic all, GradientStopInfo stop, int index)
        {
            all.Insert(Om.ToOle(stop.Rgb), (float)stop.Position, (float)stop.Transparency, index);
        }

        /// <summary>
        /// Gives PowerPoint ONE new stop and leaves the others alone. It used to rebuild
        /// the whole set from plain colors, which would have turned every stop that
        /// follows the deck's theme into a fixed color.
        /// </summary>
        private void WriteAdded(GradientStopInfo stop)
        {
            Apply("a new gradient stop",
                  delegate (dynamic fill) { Insert(fill.GradientStops, stop, AtTheEnd); });
        }

        private void WriteRemoved(GradientStopInfo stop)
        {
            if (stop.Item < 1) return;
            Apply("removing a gradient stop",
                  delegate (dynamic fill) { fill.GradientStops.Delete(stop.Item); });
        }
    }
}
