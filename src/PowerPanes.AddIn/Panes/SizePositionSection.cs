using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Size and position: a picture of a slide with a shape on it, and the four numbers
    /// written where they belong on it.
    ///
    /// Everything lives INSIDE the drawing. The number lying across the shape IS the width;
    /// the one standing in the margin IS the distance from the slide's edge. Nothing needs
    /// a label, which is what lets this say as much as PowerPoint's own Size pane in a
    /// third of the height.
    ///
    /// ## SIMPLIFIED 2026-12-04, AT THE OWNER'S REQUEST
    ///
    /// "I'd like to greatly simplify the Size &amp; Position UI graphics. No more dimension
    /// lines. Rotate the horizontal width inputs 90 degrees to save space." Three things
    /// went, and each had been earning its place less than it looked:
    ///
    /// - **The dimension lines.** Every box had an arrow drawn through it to the edge it
    ///   measured from, and the arithmetic keeping boxes off each other's lines was the
    ///   most intricate thing in this file. A number INSIDE the shape is its size and a
    ///   number OUTSIDE it is its position -- the arrows were re-stating what the position
    ///   already said.
    /// - **The horizontal position and the height stood on end for a day, and lie flat
    ///   again.** The owner, 2026-12-04: "Can you rotate the two input fields back to
    ///   horizontal? At 285 pixels wide, we didn't save any room by rotating them." He is
    ///   right, and the reason is that the pane has a floor now (see
    ///   <see cref="FormatPane.FloorWidth"/>): a 21-pixel gutter instead of a 58-pixel one
    ///   gave the slide 37 more pixels it had no use for, while the two numbers were
    ///   turned on their sides and had to be read with your head tilted. Rotation buys
    ///   something only where width is actually scarce, and 285 is not scarce.
    /// - **The padlock left the shape's corner** for that row, where the owner asked for
    ///   it: "The aspect ratio lock button can move to the left of the new aspect ratio
    ///   selector."
    /// </summary>
    internal class SizePositionSection : UserControl, IFormatSection
    {
        private readonly PaneTheme _theme;
        private ShapeContext _context = ShapeContext.Empty();

        private readonly DimField _width;
        private readonly DimField _height;
        private readonly DimField _x;
        private readonly DimField _y;
        private readonly DimField _rotation;

        /// <summary>
        /// PowerSpace: the exact gap. Its two buttons live at the end of the align
        /// strips -- the horizontal one after PowerSpread (Horizontal), the vertical one
        /// under PowerSpread (Vertical) -- because a gap belongs with its own axis
        /// rather than in a group of its own.
        /// </summary>
        private readonly DimField _gap;

        /// <summary>
        /// PowerSpace (Horizontal), alone. Its vertical twin lives at the foot of the
        /// vertical align strip, where it has the room; this one would have to sit
        /// shoulder to shoulder with Align left if it stayed in that strip.
        /// </summary>
        private readonly IconStrip _gapH;

        /// <summary>
        /// PowerSpace (Vertical), bottom-justified to the foot of the slide box in the
        /// diagram (owner, 2026-11-27) rather than tucked under the three aligns. It
        /// lines up with the bottom edge of the thing it spaces shapes inside.
        /// </summary>
        private readonly IconStrip _gapV;

        /// <summary>Said once: the two gaps, so the layout can be checked from the log.</summary>
        private bool _loggedGaps;

        // Neither PowerSpace button lives in an align strip any more: see _gapH and
        // _gapV. The align strips are the three aligns and nothing else.

        /// <summary>Space between the PowerSpace button and the box it reads.</summary>
        private const int GapBoxPad = 8;

        /// <summary>
        /// THE AIR BETWEEN THE ALIGN BUTTONS AND POWERSPACE, on both axes, as one
        /// number so the two cannot drift apart.
        ///
        /// It was derived rather than declared at first -- the horizontal gap fell out
        /// of right-justifying the box, and the vertical one out of bottom-justifying
        /// the button -- and the two came out different, which is exactly what the owner
        /// saw. Deriving one from the other did not fix it either: a strip's Width is
        /// whatever it was last laid out at, so the measurement read a stale edge and
        /// landed on the floor value. Two positions that must agree should share a
        /// number, not each infer it.
        /// </summary>
        private const int PowerSpaceGap = 16;
        private readonly GlyphButton _lock;

        /// <summary>
        /// The aspect-ratio chooser and PowerPoint's own Crop, in the row above the shape.
        /// See <see cref="MenuButton"/> for why neither is a GlyphButton.
        /// </summary>
        private readonly MenuButton _ratio;
        private readonly MenuButton _crop;
        private readonly IconMenu _menu;

        /// <summary>Which button the open menu belongs to, so Chose knows what was chosen.</summary>
        private MenuButton _menuOwner;
        private readonly IconStrip _alignH;
        private readonly IconStrip _alignV;
        private readonly IconStrip _transform;
        private readonly ToolTip _tips;

        private MeasureFrom _anchor = MeasureFrom.TopLeft;
        private bool _hasSelection;
        private bool _writing;
        private ShapeBox _last;
        private bool _lastLocked;

        // --- the drawing, recomputed on every resize ---
        private Rectangle _slide;
        private Rectangle _shape;
        private Rectangle _dotTopLeft;
        private Rectangle _dotCenter;
        private Rectangle _hitTopLeft;
        private Rectangle _hitCenter;
        private Rectangle _rotateMark;
        private int _hotDot;
        private string _hotTip;
        private double _slideAspect = 9.0 / 16.0;

        private const int Pad = 10;
        // The two anchor handles are drawn centered ON the slide's top edge, so the
        // diagram has to start at least their radius below the top of the control or
        // they ride up into the section header. At 6 they did.
        private const int DiagramTop = 15;

        /// <summary>
        /// How much shorter the drawn slide is than its true aspect. This is a diagram,
        /// not a preview -- nothing is measured off it -- and the owner asked for the
        /// height back, which is the scarcest thing in a task pane.
        ///
        /// IT WENT BACK UP FROM 0.86, because 0.86 bought height the drawing did not
        /// have to give. The padlock is centered ON the shape's bottom edge, so the
        /// shape can only come down to within half a padlock of the slide's own bottom
        /// -- and everything else inside the shape is stacked against that ceiling: the
        /// width box has to clear the padlock below it and the height box above it, and
        /// both boxes are a fixed 21 pixels whatever the diagram does. At 0.86 the three
        /// of them were touching, which is what the owner saw.
        /// </summary>
        private const double DiagramSquash = 0.92;

        /// <summary>
        /// The narrowest the diagram is ever laid out for. Below this the pane scrolls
        /// sideways rather than the drawing being squeezed into something unreadable.
        ///
        /// 196, DOWN FROM 232 (owner, 2026-12-04: "ensure when the pane is shrunken in
        /// width that the graphic collapses around the horizontal position input field").
        /// 232 was not a measurement, it was the width at which the old DIMENSION LINES
        /// stopped having room; with those gone the drawing is a slide, a shape and four
        /// boxes, and the first thing that actually breaks is the vertical position box
        /// running into the padlock -- which now has a clamp of its own, see below. What
        /// sets 196 is the horizontal position box: the gutter it stands in collapses to
        /// its own width and the shape gives up the rest, and past that the shape has no
        /// room left for the width box inside it.
        /// </summary>
        private const int MinWidth = 196;
        private const int DotRadius = 9;

        // A handle drawn 18 pixels across is a 9-pixel target, and on a 4K screen at 100%
        // that is about two millimeters of glass. Measured by missing it twice by three
        // pixels. The drawn circle stays small because the drawing has no room for a big
        // one; what grows is the area that answers to the mouse.
        private const int DotHitPad = 7;

        private const int FieldW = 58;
        private const int FieldH = 21;
        private const int StripGutter = 28;   // the vertical align strip, right of the slide

        // Where the shape sits inside the slide. This is a schematic, not a preview: a
        // full-bleed shape at 0,0 would collapse all four dimensions to nothing and leave
        // nowhere to put the numbers.
        //
        // ShapeB is pinned just above (slide bottom - half a padlock): the padlock is
        // drawn centered on this edge and must stay inside the slide. Raising it is not a
        // free choice -- it is the tallest the shape can be for a given slide.
        private const double ShapeL = 0.33, ShapeT = 0.30, ShapeR = 0.975, ShapeB = 0.905;

        /// <summary>Clear air either side of the horizontal position box in its gutter.</summary>
        private const int XGutterMargin = 5;

        /// <summary>The shortest the slide is ever drawn -- see where it is used.</summary>
        private const int SlideLeastH = 96;

        /// <summary>
        /// The narrowest the shape may be drawn: both boxes inside it are 58 wide now, so
        /// it has to hold one of them with air at each edge.
        ///
        /// IT NO LONGER HAS TO HOLD THEM SIDE BY SIDE, which is what 112 was for while the
        /// height box stood on end. Flat, the two cannot share a row at any width, so they
        /// are stacked instead -- see the clamp in <see cref="LayoutDiagram"/>.
        /// </summary>
        private const int ShapeLeast = FieldW + 2 * XGutterMargin;

        private static readonly string CornerTip = Tips.Write("Measure from the corner",
            "Positions are taken from the slide's top left corner to the shape's top left"
            + " corner.");

        private static readonly string CenterTip = Tips.Write("Measure from the center",
            "Positions are taken from the center of the slide to the center of the shape,"
            + " so they go negative above and left of it.");

        internal SizePositionSection(PaneTheme theme)
        {
            _theme = theme;

            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = theme.Background;
            Font = new Font("Segoe UI", 9f);
            _tips = Tips.New(theme);

            _width = NewField(true);
            _height = NewField(true);
            _x = NewField(false);
            _y = NewField(false);

            _rotation = NewField(false);
            _rotation.IsDegrees = true;
            _rotation.Step = 1;
            _rotation.StepFine = 0.1;
            _rotation.StepCoarse = 15;

            // A size dimension, because a gap is a length and should read in the same
            // units as Width does rather than as a position on the slide.
            _gap = NewField(true);

            _gap.SetTip(_tips, Tips.Write("PowerSpace",
                "The gap BETWEEN the selected shapes.",
                "SCROLL THE WHEEL over this box and the shapes move as you scroll, so you"
                + " can see the spacing rather than guess the number. Typing one and"
                + " pressing Enter does the same thing in one step.",
                "Which way it goes is set by the two PowerSpace buttons at the ends of"
                + " the align rows -- or, until you press one, by whichever way the"
                + " shapes are already arranged.",
                "Blank means the gaps are not all the same yet. Press either PowerSpace"
                + " button and it evens them up and fills this in."));

            _lock = new GlyphButton(theme, Glyph.LockOpen)
            {
                CheckedSymbol = Glyph.LockClosed,
                HasCheckedSymbol = true,
                // BLUE WHEN LOCKED, NOT RED (owner, 2026-12-04: "can you make the aspect
                // ratio blue when it's locked rather than red"). Red reads as a warning,
                // and a locked aspect ratio is not one -- it is the state most people want
                // most of the time. It took SizeDim for a reason that looked good on paper
                // (it locks the two SIZE dimensions together) and said the wrong thing on
                // screen.
                CheckedInk = theme.Accent,
                Size = new Size(22, 22)
            };
            _lock.Toggled += OnLockToggled;

            _menu = new IconMenu(theme);
            _menu.Closed += delegate
            {
                if (_menuOwner != null) _menuOwner.MenuIsOpen = false;
            };

            _ratio = new MenuButton(theme, Icon.AspectRatio);
            _ratio.Opening += delegate { OpenMenu(_ratio); };
            Controls.Add(_ratio);

            _crop = new MenuButton(theme, Icon.CropMarks) { Split = true };
            _crop.Pressed += delegate { Command(Mso.PictureCrop); };
            _crop.Opening += delegate { OpenMenu(_crop); };
            Controls.Add(_crop);

            Controls.Add(_lock);

            // The alignment controls sit on the axis they act on: left-center-right under
            // the slide, top-middle-bottom down its side. Putting them anywhere else would
            // mean reading the icon to find out which way it pushes.
            _alignH = new IconStrip(theme) { ShowsSelection = false };
            _alignH.SetItems(_tips,
                Icon.AlignLefts, AlignTip("Align left", "left edges"),
                Icon.AlignCenters, AlignTip("Align center", "centers, left to right"),
                Icon.AlignRights, AlignTip("Align right", "right edges"));
            _alignH.Picked += delegate (IconStrip strip, int index) { Align(index, true); };
            Controls.Add(_alignH);

            // A STRIP OF ITS OWN, not a fifth item in the align row. The owner wants a
            // clear space between the align buttons and this one -- a strip lays its
            // items out shoulder to shoulder, so the only way to put air in the middle
            // is to make it a separate control.
            _gapH = new IconStrip(theme) { ShowsSelection = false };
            _gapH.SetItems(_tips,
                Icon.GapHorizontal, Tips.Write("PowerSpace (Horizontal)",
                    "Sets the gap BETWEEN the shapes, left to right, to exactly the"
                    + " number in the box beside this one.",
                    "PowerSpread shares the room out evenly; this makes the gap a"
                    + " specific size, which is what a layout with a set gutter needs.",
                    "Press it with the box empty and it evens them up first, the same"
                    + " way PowerSpread would, and fills in the gap it arrived at.",
                    "THEN SCROLL THE WHEEL over the box: the shapes move as you scroll,"
                    + " which is the quickest way to see the spacing you want.",
                    "The first shape stays where it is and the rest move up behind it."));
            _gapH.Picked += delegate { UseGap(true); };
            Controls.Add(_gapH);

            _alignV = new IconStrip(theme) { ShowsSelection = false, Vertical = true };
            _alignV.SetItems(_tips,
                Icon.AlignTops, AlignTip("Align top", "top edges"),
                Icon.AlignMiddles, AlignTip("Align middle", "centers, top to bottom"),
                Icon.AlignBottoms, AlignTip("Align bottom", "bottom edges"));
            _alignV.Picked += delegate (IconStrip strip, int index) { Align(index, false); };
            Controls.Add(_alignV);

            // A STRIP OF ITS OWN, for the same reason as its horizontal twin: a strip
            // lays its items shoulder to shoulder, so the only way to drop this one to
            // the foot of the diagram -- away from the three aligns -- is to make it a
            // control in its own right.
            _gapV = new IconStrip(theme) { ShowsSelection = false, Vertical = true };
            _gapV.SetItems(_tips,
                Icon.GapVertical, Tips.Write("PowerSpace (Vertical)",
                    "The same thing top to bottom, using the same box.",
                    "Press it with the box empty and it evens the shapes up first and"
                    + " fills in the gap it arrived at.",
                    "THEN SCROLL THE WHEEL over the box: the shapes move as you scroll,"
                    + " which is the quickest way to see the spacing you want.",
                    "If one of the shapes you select CONTAINS all the others it becomes"
                    + " a boundary, the gaps and both paddings come out equal, and the"
                    + " box grays out -- there is only one gap that does that.",
                    "Whichever of the two you pressed last is the one the box keeps"
                    + " applying. The shape you selected FIRST stays where it is."));
            _gapV.Picked += delegate { UseGap(false); };
            Controls.Add(_gapV);

            // Turning and flipping belong beside aligning rather than with size: all five
            // change where the shape SITS without changing what it is.
            _transform = new IconStrip(theme) { ShowsSelection = false };
            _transform.SetItems(_tips,
                Icon.RotateRight, Tips.Write("Rotate right 90°",
                    "Turns each selected shape a quarter turn clockwise."),
                Icon.RotateLeft, Tips.Write("Rotate left 90°",
                    "Turns each selected shape a quarter turn counterclockwise."),
                Icon.FlipVertical, Tips.Write("Flip vertical",
                    "Mirrors the shape top to bottom. Its position does not move."),
                Icon.FlipHorizontal, Tips.Write("Flip horizontal",
                    "Mirrors the shape left to right. Its position does not move."));
            _transform.Picked += delegate (IconStrip strip, int index)
            {
                if (index < 2) Rotate(index == 0);
                else Flip(index == 3);
            };
            Controls.Add(_transform);

            UpdateTips();
        }

        /// <summary>
        /// POWERSPACE. The gap between the selected shapes as a NUMBER, which is the one
        /// thing Distribute cannot say. Distribute answers "share the room out evenly";
        /// this answers "make it a quarter inch", which is what a layout with a specified
        /// gutter actually needs.
        ///
        /// THE AXIS IS REMEMBERED, NOT ASKED FOR EVERY TIME. It starts as whichever way
        /// the shapes are actually arranged -- the wider spread of their centers wins --
        /// and the two buttons override that when the guess is wrong, which it will be
        /// for a grid. Once a button has been pressed the box keeps applying along that
        /// axis, so the wheel behaves like a slider.
        ///
        /// THE FIRST SHAPE DOES NOT MOVE. Something has to be the anchor or the whole row
        /// walks across the slide every time the number changes, and the first one in
        /// slide order is the one people think of as the start.
        /// </summary>
        private bool? _gapAxis;

        /// <summary>
        /// A PowerSpace button: remember the axis, then space the shapes.
        ///
        /// A BLANK BOX MEANS "EVEN THEM UP FIRST", which is the fix for a trap of the
        /// first build: the box is deliberately blank while the gaps differ, the buttons
        /// applied whatever was in the box, so on unevenly spaced shapes they did
        /// NOTHING and PowerSpread had to be pressed first to get a number in there.
        /// Nothing said so. Now the first click computes the gap an even distribution
        /// would give and applies that -- the same answer PowerSpread reaches -- which
        /// fills the box and leaves the wheel ready to take it from there.
        /// </summary>
        private void UseGap(bool across)
        {
            _gapAxis = across;

            // A BOUNDARY DECIDES EVERYTHING, so it is asked first and the box is ignored
            // -- there is only one gap that makes the padding match the gaps, and it is
            // not a matter of opinion. The box grays out to say so.
            if (SpreadInside(across)) return;

            double points;
            if (!Units.TryParse(_gap.Value, out points))
            {
                double? even = EvenGap(across);
                if (!even.HasValue) { Read(_context); return; }
                points = even.Value;
            }
            ApplyGap(points, across);
        }

        /// <summary>
        /// The gap an even distribution would produce: the room between the first
        /// shape's start and the last one's end, less the shapes themselves, shared out.
        /// This is what PowerPoint's own Distribute arrives at, computed rather than
        /// asked for, so the first PowerSpace click lands exactly where PowerSpread
        /// would and the box then shows that number.
        /// </summary>
        private double? EvenGap(bool across)
        {
            try
            {
                int n = _context.Count;
                if (n < 2) return null;

                var start = new double[n];
                var length = new double[n];
                for (int i = 0; i < n; i++)
                {
                    dynamic s = _context.Range.Item(i + 1);
                    start[i] = Convert.ToDouble(across ? s.Left : s.Top);
                    length[i] = Convert.ToDouble(across ? s.Width : s.Height);
                }
                Array.Sort(start, length);

                double filled = 0;
                for (int i = 0; i < n; i++) filled += length[i];
                double span = (start[n - 1] + length[n - 1]) - start[0];
                return (span - filled) / (n - 1);
            }
            catch { return null; }
        }

        private bool GapAcross()
        {
            if (_gapAxis.HasValue) return _gapAxis.Value;
            try
            {
                int n = _context.Count;
                if (n < 2) return true;
                double minX = 0, maxX = 0, minY = 0, maxY = 0;
                for (int i = 1; i <= n; i++)
                {
                    dynamic s = _context.Range.Item(i);
                    double mx = Convert.ToDouble(s.Left) + Convert.ToDouble(s.Width) / 2;
                    double my = Convert.ToDouble(s.Top) + Convert.ToDouble(s.Height) / 2;
                    if (i == 1) { minX = maxX = mx; minY = maxY = my; }
                    else
                    {
                        if (mx < minX) minX = mx; if (mx > maxX) maxX = mx;
                        if (my < minY) minY = my; if (my > maxY) maxY = my;
                    }
                }
                return (maxX - minX) >= (maxY - minY);
            }
            catch { return true; }
        }

        /// <summary>
        /// The gap the shapes have now, or null when it is not the same between every
        /// pair -- the box then shows nothing rather than one of several answers.
        /// </summary>
        private double? CurrentGap(bool across)
        {
            try
            {
                int n = _context.Count;
                if (n < 2) return null;

                var start = new double[n];
                var end = new double[n];
                for (int i = 0; i < n; i++)
                {
                    dynamic s = _context.Range.Item(i + 1);
                    double a = Convert.ToDouble(across ? s.Left : s.Top);
                    double len = Convert.ToDouble(across ? s.Width : s.Height);
                    start[i] = a;
                    end[i] = a + len;
                }
                Array.Sort(start, end);          // both, in slide order

                double first = start[1] - end[0];
                for (int i = 1; i + 1 < n; i++)
                    if (Math.Abs((start[i + 1] - end[i]) - first) > 0.5) return null;
                return first;
            }
            catch { return null; }
        }

        /// <summary>
        /// Re-lays the shapes with an exact gap.
        ///
        /// THE SHAPE THAT DOES NOT MOVE IS THE ONE SELECTED FIRST, not the leftmost
        /// (owner, 2026-11-27). Every other command in this section already works that
        /// way -- Center and Middle move the row onto the first shape rather than onto
        /// the bounding box -- so anchoring on the leftmost made PowerSpace the odd one
        /// out. Shapes before the anchor walk left and shapes after it walk right, so
        /// the anchor really does stay put rather than merely starting the row.
        ///
        /// WHAT "FIRST SELECTED" IS WORTH KNOWING. Selection.ShapeRange is not
        /// documented as having an order, and this note used to say Item(1) was all it
        /// offered. MEASURED 2026-12-01 and that was too pessimistic: the range comes
        /// back in the order the shapes were ADDED to the selection, so for a ctrl-click
        /// pick the whole order is there, not just the first. See GridMath.Grew.
        ///
        /// For a rubber-band selection the order is PowerPoint's own -- a SelectAll comes
        /// back in z-order -- so the anchor may be a shape in the middle and the row will
        /// shift around it. That is already true of Center and Middle, which is the point:
        /// consistently odd beats inconsistently sensible.
        /// </summary>
        private void ApplyGap(double points, bool across)
        {
            if (_context.Range == null || _context.Count < 2) return;

            int n = _context.Count;
            var start = new double[n];
            var length = new double[n];
            var order = new int[n];
            try
            {
                for (int i = 0; i < n; i++)
                {
                    dynamic s = _context.Range.Item(i + 1);
                    start[i] = Convert.ToDouble(across ? s.Left : s.Top);
                    length[i] = Convert.ToDouble(across ? s.Width : s.Height);
                    order[i] = i;
                }
            }
            catch (Exception ex) { Log.Error("measuring for PowerSpace", ex); return; }

            Array.Sort((double[])start.Clone(), order);   // order: left to right on the slide

            // Where the first-selected shape -- index 0 -- sits in that left-to-right run.
            int anchor = 0;
            for (int k = 0; k < n; k++) if (order[k] == 0) { anchor = k; break; }

            var wanted = new double[n];
            wanted[0] = start[0];
            for (int k = anchor + 1; k < n; k++)
                wanted[order[k]] = wanted[order[k - 1]] + length[order[k - 1]] + points;
            for (int k = anchor - 1; k >= 0; k--)
                wanted[order[k]] = wanted[order[k + 1]] - points - length[order[k]];

            try
            {
                _writing = true;
                for (int i = 0; i < n; i++)
                {
                    if (i == 0) continue;                 // the anchor does not move
                    dynamic s = _context.Range.Item(i + 1);
                    if (across) s.Left = (float)wanted[i]; else s.Top = (float)wanted[i];
                }
                Log.Write(string.Format("PowerSpace: {0} shapes, {1} gap of {2}pt, anchored on the first selected",
                                        n, across ? "horizontal" : "vertical",
                                        Math.Round(points, 2)));
            }
            catch (Exception ex) { Log.Error("applying PowerSpace", ex); }
            finally { _writing = false; Read(_context); }
        }

        // ---------------- the aspect ratio and the crop ----------------

        /// <summary>
        /// PowerPoint's own list, from the owner's screenshot of it, in its order and
        /// under its three headings.
        ///
        /// A ratio of 0 is a HEADING -- see <see cref="IconMenu.Item.Header"/>.
        /// </summary>
        private static readonly double[,] Ratios =
        {
            { 0, 0 },                                     // Square
            { 1, 1 },
            { 0, 0 },                                     // Portrait
            { 2, 3 }, { 3, 4 }, { 3, 5 }, { 4, 5 },
            { 0, 0 },                                     // Landscape
            { 3, 2 }, { 4, 3 }, { 5, 3 }, { 5, 4 }, { 16, 9 }, { 16, 10 }
        };

        private static readonly string[] RatioNames =
        {
            "Square", "1:1",
            "Portrait", "2:3", "3:4", "3:5", "4:5",
            "Landscape", "3:2", "4:3", "5:3", "5:4", "16:9", "16:10"
        };

        /// <summary>What the crop button's own menu offers, after the ratios.</summary>
        private static readonly string[] CropExtras = { "Reset Picture & Size", "Reset Picture" };

        private void OpenMenu(MenuButton owner)
        {
            try
            {
                if (_menu.IsOpen) { _menu.Close(); return; }

                var items = new List<IconMenu.Item>();
                for (int i = 0; i < RatioNames.Length; i++)
                    items.Add(new IconMenu.Item
                    {
                        Text = RatioNames[i],
                        Header = Ratios[i, 0] == 0
                    });

                // THE CROP BUTTON'S MENU IS THE RATIO MENU PLUS TWO. That is where
                // PowerPoint keeps Aspect Ratio as well, so a reader who knows the ribbon
                // finds it in the place they expect; the ratio button beside it is the
                // shortcut, because the owner asked for one.
                if (owner == _crop)
                {
                    items.Add(new IconMenu.Item { Text = "Picture", Header = true });
                    foreach (string extra in CropExtras)
                        items.Add(new IconMenu.Item { Text = extra });
                }

                _menuOwner = owner;
                owner.MenuIsOpen = true;
                _menu.Show(owner, new Rectangle(0, 0, owner.Width, owner.Height), items, -1,
                           Chose);
            }
            catch (Exception ex) { Log.Error("opening the size menu", ex); }
        }

        private void Chose(int index)
        {
            try
            {
                if (_menuOwner != null) _menuOwner.MenuIsOpen = false;
                if (index < 0) return;

                if (index < RatioNames.Length)
                {
                    if (Ratios[index, 0] == 0) return;      // a heading; cannot be reached
                    ApplyRatio(Ratios[index, 0], Ratios[index, 1]);
                    return;
                }

                int extra = index - RatioNames.Length - 1;  // the "Picture" heading sits between
                if (extra == 0) Command(Mso.PictureResetAndSize);
                else if (extra == 1) Command(Mso.PictureReset);
            }
            catch (Exception ex) { Log.Error("choosing from the size menu", ex); }
        }

        /// <summary>Presses one of PowerPoint's own buttons on the current selection.</summary>
        private void Command(string idMso)
        {
            try
            {
                dynamic app = _context.Application;
                if (app == null) return;
                if (!Mso.Execute(app, idMso))
                    Log.Write("PowerPoint would not run " + idMso + " just now");
            }
            catch (Exception ex) { Log.Error("running " + idMso, ex); }
        }

        /// <summary>
        /// Gives every selected shape the chosen ratio, FITTED INSIDE the box it already
        /// occupies and keeping its center.
        ///
        /// FIT RATHER THAN FILL, so nothing ever grows. A rule that kept the width and
        /// derived the height would turn a slide-wide banner into a 2:3 portrait taller
        /// than the slide, which is a surprising amount of damage for one menu click.
        /// Shrinking is always safe and always undoable.
        ///
        /// A PICTURE IS CROPPED, NOT STRETCHED. PictureFormat.Crop measures the picture's
        /// own width and height inside the frame, and its offsets from the frame's CENTER
        /// -- so putting all four back after the frame has shrunk about that same center
        /// is exactly a center crop. Probed on this build 2026-12-04: setting
        /// Crop.PictureWidth leaves Shape.Width alone, which is what makes this work.
        ///
        /// CROP TO FILL AND CROP TO FIT ARE DELIBERATELY ABSENT. Both need the picture's
        /// NATURAL aspect, which nothing in the object model reports once the shape has
        /// been resized, and neither has an idMso on this build (see <see cref="Mso"/>).
        /// Guessing it by resetting the picture and measuring would undo the user's own
        /// formatting to answer a question.
        /// </summary>
        private void ApplyRatio(double wide, double tall)
        {
            if (_writing || !_hasSelection || _context.Range == null) return;
            _writing = true;
            try
            {
                dynamic app = _context.Application;
                try { if (app != null) app.StartNewUndoEntry(); } catch { }

                int count = (int)_context.Range.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic shape = _context.Range.Item(i);
                    double w = Convert.ToDouble(shape.Width), h = Convert.ToDouble(shape.Height);
                    if (w <= 0 || h <= 0) continue;

                    double want = wide / tall;
                    double newW = want >= w / h ? w : h * want;
                    double newH = want >= w / h ? w / want : h;

                    // The crop state has to be read BEFORE the frame moves: resizing the
                    // shape scales the picture inside it, so these are the numbers that
                    // say what the picture looked like at the old size.
                    dynamic crop = null;
                    double picW = 0, picH = 0, offX = 0, offY = 0;
                    try
                    {
                        crop = shape.PictureFormat.Crop;
                        picW = Convert.ToDouble(crop.PictureWidth);
                        picH = Convert.ToDouble(crop.PictureHeight);
                        offX = Convert.ToDouble(crop.PictureOffsetX);
                        offY = Convert.ToDouble(crop.PictureOffsetY);
                    }
                    catch { crop = null; }   // not a picture, which is the ordinary case

                    // THE LOCK HAS TO COME OFF FIRST. Choosing a ratio is the one command
                    // whose entire purpose is to change the ratio, so a padlock that
                    // silently dragged the other dimension along would make every entry in
                    // this menu do nothing.
                    int wasLocked = 0;
                    try { wasLocked = (int)shape.LockAspectRatio; shape.LockAspectRatio = 0; }
                    catch { }

                    try
                    {
                        double cx = Convert.ToDouble(shape.Left) + w / 2;
                        double cy = Convert.ToDouble(shape.Top) + h / 2;
                        shape.Width = (float)newW;
                        shape.Height = (float)newH;
                        shape.Left = (float)(cx - newW / 2);
                        shape.Top = (float)(cy - newH / 2);

                        if (crop != null)
                        {
                            crop.PictureWidth = (float)picW;
                            crop.PictureHeight = (float)picH;
                            crop.PictureOffsetX = (float)offX;
                            crop.PictureOffsetY = (float)offY;
                        }
                    }
                    finally
                    {
                        try { shape.LockAspectRatio = wasLocked; } catch { }
                    }
                }

                Log.Write(string.Format("aspect ratio {0}:{1} applied to {2} shape(s)",
                                        wide, tall, count));
            }
            catch (Exception ex) { Log.Error("applying an aspect ratio", ex); }
            finally { _writing = false; Read(_context); }
        }

        private DimField NewField(bool size)
        {
            var field = new DimField(_theme) { IsSizeDimension = size };
            field.Step = Units.Step;
            field.StepFine = Units.Step / 5.0;
            field.StepCoarse = Units.Step * 10.0;
            field.Committed += OnFieldCommitted;
            Controls.Add(field);
            return field;
        }

        /// <summary>
        /// The drawing says WHICH dimension each box is; the tooltip says it in words and
        /// explains the wheel, which is the one thing a picture cannot show. The position
        /// two change wording with the anchor, because they genuinely measure something else.
        /// </summary>
        private void UpdateTips()
        {
            string nudge = "Scroll the wheel or press the arrow keys to change it by "
                           + Nice(Units.Step) + "; Ctrl for " + Nice(Units.Step * 10.0)
                           + ", Shift for " + Nice(Units.Step / 5.0)
                           + ". Enter accepts, Esc reverts.";

            _width.SetTip(_tips, Tips.Write("Width", "The width of the shape.", nudge));
            _height.SetTip(_tips, Tips.Write("Height", "The height of the shape.", nudge));

            _x.SetTip(_tips, Tips.Write("Horizontal position", _anchor == MeasureFrom.TopLeft
                ? "The slide's left edge to the shape's left edge."
                : "The center of the slide to the center of the shape.", nudge));
            _y.SetTip(_tips, Tips.Write("Vertical position", _anchor == MeasureFrom.TopLeft
                ? "The slide's top edge to the shape's top edge."
                : "The center of the slide to the center of the shape.", nudge));

            _rotation.SetTip(_tips, Tips.Write("Rotation", "Clockwise from upright.",
                "Scroll the wheel or press the arrow keys to turn it 1°; Ctrl for 15°,"
                + " Shift for 0.1°. Enter accepts, Esc reverts.",
                "PowerPoint's own Alt+Right and Alt+Left turn the shape 15° without"
                + " this box."));

            _tips.SetToolTip(_lock, Tips.Write("Lock aspect ratio",
                "Closed, changing the width changes the height to match, and the other way"
                + " round."));

            _tips.SetToolTip(_ratio, Tips.Write("Aspect ratio",
                "Gives the shape one of PowerPoint's standard ratios.",
                "It FITS the ratio inside the size the shape already has, keeping its"
                + " center, so nothing ever grows. A picture is cropped rather than"
                + " stretched.",
                "This is the one command that ignores the padlock, since changing the"
                + " ratio is the whole point of it."));

            _tips.SetToolTip(_crop, Tips.Write("Crop",
                "PowerPoint's own Crop: the handles appear and the next drag crops.",
                "The arrow underneath opens the same ratios plus Reset Picture."));
        }

        private static string AlignTip(string title, string what)
        {
            return Tips.Write(title,
                "Lines up the " + what + ".",
                "With one shape selected this is relative to the SLIDE; with several it is"
                + " relative to each other, which is what PowerPoint does by default.");
        }

        private static string Nice(double value)
        {
            return value.ToString("0.###", CultureInfo.CurrentCulture) + Units.Suffix;
        }

        // ---------------- IFormatSection ----------------

        public bool AppliesTo(ShapeContext context) { return true; }

        public void Read(ShapeContext context)
        {
            if (_writing) return;
            _context = context;

            if (!context.HasSelection)
            {
                if (_hasSelection) { _hasSelection = false; ShowEmpty(); Invalidate(); }
                return;
            }

            try
            {
                ShapeBox box;
                bool locked;
                if (!TryReadGeometry(context, out box, out locked)) return;

                // The lock has to be part of this. Leave it out and the pane only notices a
                // change to it when the geometry happens to move as well -- which is exactly
                // how it sat showing an open padlock on a shape whose aspect ratio was
                // locked, after the lock was turned off and on again at the same size.
                bool changed = !_hasSelection || !box.Matches(_last) || locked != _lastLocked;
                _hasSelection = true;
                _last = box;
                _lastLocked = locked;

                double aspect = box.SlideWidth > 0 ? box.SlideHeight / box.SlideWidth : 9.0 / 16.0;
                if (Math.Abs(aspect - _slideAspect) > 0.001)
                {
                    _slideAspect = aspect;
                    LayoutDiagram();
                }

                // THE GAP IS READ BEFORE THE "nothing changed" GATE, and it has to be.
                // That gate compares the FIRST shape's geometry, which is right for
                // Width, Height and the position boxes because those describe the first
                // shape -- but the gap describes the shapes BETWEEN each other, and
                // PowerSpace deliberately never moves the first one. So applying a gap,
                // or dragging any shape but the first, left this box showing the
                // previous answer: measured, gaps re-spaced to 120 while the box still
                // read 1.39 inches, which is 100.
                //
                // It costs two property reads per selected shape per poll, which is the
                // same order as the geometry read directly above it.
                bool manyShapes = context.Count > 1;
                bool across = GapAcross();

                // A BOUNDARY MAKES THE BOX READ-ONLY RATHER THAN BLANK. The number is
                // still worth seeing -- "this came out at 62 points" tells you something
                // -- and the graying is what says a container was recognized, which is
                // the only signal there is that PowerSpace has switched behavior.
                double? computed = manyShapes ? BoundaryGap(across) : null;
                double? gap = computed ?? (manyShapes ? CurrentGap(across) : null);

                _gap.SetEnabled(manyShapes && !computed.HasValue);
                _gapH.Enabled = manyShapes;
                _gapV.Enabled = manyShapes;
                string gapText = gap.HasValue ? Units.Format(gap.Value) : string.Empty;
                if (_gap.Value != gapText) _gap.Value = gapText;

                if (!changed) return;

                SetEnabled(true);
                _width.Value = Units.Format(box.Width);
                _height.Value = Units.Format(box.Height);
                _x.Value = Units.Format(box.DisplayLeft(_anchor));
                _y.Value = Units.Format(box.DisplayTop(_anchor));
                _rotation.Value = Units.FormatDegrees(box.Rotation);

                _lock.Checked = locked;
                Invalidate();
            }
            catch (Exception ex) { Log.Error("SizePositionSection.Read", ex); }
        }

        private static bool TryReadGeometry(ShapeContext context, out ShapeBox box, out bool locked)
        {
            box = new ShapeBox();
            locked = false;
            dynamic first = context.First;
            if (first == null) return false;

            box.Left = (double)(float)first.Left;
            box.Top = (double)(float)first.Top;
            box.Width = (double)(float)first.Width;
            box.Height = (double)(float)first.Height;
            box.Rotation = (double)(float)first.Rotation;
            box.SlideWidth = context.SlideWidth;
            box.SlideHeight = context.SlideHeight;
            locked = (int)first.LockAspectRatio != 0;
            return true;
        }

        private void ShowEmpty()
        {
            SetEnabled(false);
            _width.Value = _height.Value = _x.Value = _y.Value = string.Empty;
            _rotation.Value = string.Empty;
            _gap.Value = string.Empty;
            _lock.Checked = false;
        }

        private void SetEnabled(bool on)
        {
            _width.SetEnabled(on);
            _height.SetEnabled(on);
            _x.SetEnabled(on);
            _y.SetEnabled(on);
            _rotation.SetEnabled(on);
            // The gap pair is driven by Read, which knows how many shapes there are --
            // one shape has nothing to be spaced against.
            if (!on) _gap.SetEnabled(false);
            _lock.Enabled = on;
            _ratio.Enabled = _crop.Enabled = on;
            _alignH.Enabled = _alignV.Enabled = _transform.Enabled = on;
        }

        // ---------------- writing ----------------

        private void OnFieldCommitted(DimField field)
        {
            if (!_hasSelection || _context.Range == null) return;

            try
            {
                _writing = true;
                dynamic range = _context.Range;

                if (field == _rotation)
                {
                    double degrees;
                    if (!Units.TryParseDegrees(field.Value, out degrees)) { field.Revert(); return; }
                    range.Rotation = (float)Units.Normalize(degrees);
                }
                else
                {
                    double points;
                    if (!Units.TryParse(field.Value, out points)) { field.Revert(); return; }

                    if (field == _gap)
                    {
                        // Its own path: a gap is not a property of the range, it is a
                        // relationship between its members.
                        _writing = false;
                        ApplyGap(points, GapAcross());
                        field.MarkCommitted();
                        return;
                    }

                    if (field == _width) range.Width = (float)Math.Max(1.0, points);
                    else if (field == _height) range.Height = (float)Math.Max(1.0, points);
                    else if (field == _x) range.Left = (float)_last.LeftFromDisplay(points, _anchor);
                    else if (field == _y) range.Top = (float)_last.TopFromDisplay(points, _anchor);
                }

                field.MarkCommitted();
            }
            catch (Exception ex)
            {
                Log.Error("writing " + (field == _rotation ? "rotation" : "a measurement"), ex);
                field.Revert();
            }
            finally
            {
                _writing = false;
                // Read it straight back. PowerPoint may not have done what was asked -- a
                // locked aspect ratio changes the other dimension, and a shape cannot go
                // below its minimum size -- and the boxes should show what is true.
                Read(_context);
                Reformat(field);
            }
        }

        /// <summary>
        /// Puts the authoritative value back in the box somebody just typed into, so "20"
        /// becomes 20.00" and a value PowerPoint declined to honour corrects itself at once.
        /// </summary>
        private void Reformat(DimField field)
        {
            if (!_hasSelection) return;
            if (field == _width) field.Value = Units.Format(_last.Width);
            else if (field == _height) field.Value = Units.Format(_last.Height);
            else if (field == _x) field.Value = Units.Format(_last.DisplayLeft(_anchor));
            else if (field == _y) field.Value = Units.Format(_last.DisplayTop(_anchor));
            else if (field == _rotation) field.Value = Units.FormatDegrees(_last.Rotation);
        }

        private void OnLockToggled(GlyphButton button)
        {
            if (_context.Range == null) return;
            try
            {
                _writing = true;
                _context.Range.LockAspectRatio = button.Checked ? -1 : 0;
            }
            catch (Exception ex) { Log.Error("LockAspectRatio", ex); }
            finally { _writing = false; Read(_context); }
        }

        /// <summary>
        /// MsoAlignCmd is lefts/centers/rights then tops/middles/bottoms; index 3 of each
        /// strip is the distribute, which is a different call.
        ///
        /// RelativeTo is the judgement here. One shape has nothing to line up WITH, so it
        /// goes against the slide; several line up against each other. That is what
        /// PowerPoint does unless its own Align to Slide is switched on, and it is what
        /// somebody reaching for these buttons almost always means.
        /// </summary>
        private void Align(int index, bool horizontal)
        {
            if (_context.Range == null || !_hasSelection) return;

            // DISTRIBUTE IS NOT HERE ANY MORE. PowerSpread was retired into PowerSpace
            // (owner, 2026-11-27): with an empty box PowerSpace already produced exactly
            // what Distribute does -- measured, 80 and 120 became 100 and 100 -- so the
            // only thing PowerSpread added was the boundary rule, and that moved too.
            // This strip is now the three aligns and nothing else.

            // CENTER AND MIDDLE ANCHOR ON THE FIRST SHAPE rather than on the bounding
            // box of the selection, which is what PowerPoint does and what the owner
            // asked to change: centering a row of shapes on a title should move the row,
            // not the title. The edge commands keep PowerPoint's behavior, because
            // "align left" already names the edge it is going to.
            if (index == 1 && _context.Count > 1)
            {
                CenterOnFirst(horizontal);
                return;
            }

            int relativeTo = _context.Count > 1 ? 0 : -1;

            try
            {
                _writing = true;
                _context.Range.Align(horizontal ? index : index + 3, relativeTo);
            }
            catch (Exception ex) { Log.Error("aligning", ex); }
            finally { _writing = false; Read(_context); }
        }

        /// <summary>
        /// Even gaps INSIDE a container, padding included -- the gap between each pair
        /// of shapes and the gap to each edge of the container all come out the same.
        /// PowerPoint's own Distribute only ever equalises the gaps BETWEEN shapes and
        /// leaves the two end shapes exactly where they were, so the padding is whatever
        /// it happened to be.
        ///
        /// THE BOUNDARY IS NOT CHOSEN, IT IS RECOGNIZED: exactly one of the selected
        /// shapes must contain all the others. That needs no extra button, no modifier
        /// and no mode -- and it is the shape of the problem anyway, because a container
        /// is a thing you can see. Anything else (nothing contains everything, or two
        /// shapes both do, which happens when two are the same size and stacked) is not
        /// an answer this can guess at, so it falls through to PowerPoint's distribute
        /// and behaves exactly as it did before.
        ///
        /// Returns true when it did the work.
        /// </summary>
        /// <summary>
        /// Reads every selected shape's box. False when it cannot, which is treated as
        /// "no boundary" rather than an error -- the caller then falls back to a plain
        /// gap, which is the harmless answer.
        /// </summary>
        private bool ReadBoxes(out double[] left, out double[] top,
                               out double[] wide, out double[] tall)
        {
            left = top = wide = tall = null;
            if (_context.Range == null || _context.Count < 2) return false;

            int n = _context.Count;
            left = new double[n]; top = new double[n];
            wide = new double[n]; tall = new double[n];
            try
            {
                for (int i = 0; i < n; i++)
                {
                    dynamic shape = _context.Range.Item(i + 1);
                    left[i] = Convert.ToDouble(shape.Left);
                    top[i] = Convert.ToDouble(shape.Top);
                    wide[i] = Convert.ToDouble(shape.Width);
                    tall[i] = Convert.ToDouble(shape.Height);
                }
            }
            catch (Exception ex) { Log.Error("measuring the selection", ex); return false; }
            return true;
        }

        /// <summary>
        /// The one selected shape that contains all the others, or -1 when there is no
        /// such shape or more than one.
        ///
        /// THE BOUNDARY IS RECOGNIZED, NOT CHOSEN. It needs no extra button, no modifier
        /// and no mode -- a container is a thing you can see, and it is already in the
        /// selection. Two containers happens when two shapes are the same size and
        /// stacked; neither that nor "none" has an answer worth guessing at, so both
        /// mean no boundary and PowerSpace behaves as an ordinary gap.
        /// </summary>
        private static int ContainerOf(double[] left, double[] top, double[] wide, double[] tall)
        {
            // A hair of tolerance: shapes drawn to touch an edge are a boundary too, and
            // a stray hundredth of a point should not change the answer.
            const double Slack = 0.05;
            int found = -1;
            int n = left.Length;
            for (int i = 0; i < n; i++)
            {
                bool holdsAll = true;
                for (int j = 0; j < n && holdsAll; j++)
                {
                    if (j == i) continue;
                    holdsAll = left[i] <= left[j] + Slack
                            && top[i] <= top[j] + Slack
                            && left[i] + wide[i] >= left[j] + wide[j] - Slack
                            && top[i] + tall[i] >= top[j] + tall[j] - Slack;
                }
                if (!holdsAll) continue;
                if (found >= 0) return -1;          // ambiguous: treat as none
                found = i;
            }
            return found;
        }

        /// <summary>
        /// The gap a boundary layout gives: the room inside the container, less the
        /// shapes, shared between the gaps AND the two paddings. Null when there is no
        /// boundary.
        ///
        /// This is the whole of what PowerSpread used to be. PowerPoint's own distribute
        /// pins the two end shapes and equalises only what is between them, so the
        /// container's own padding -- two more gaps that matter just as much -- is left
        /// at whatever it happened to be, and evenly spaced boxes with uneven margins
        /// read as crooked.
        /// </summary>
        private double? BoundaryGap(bool across)
        {
            double[] left, top, wide, tall;
            if (!ReadBoxes(out left, out top, out wide, out tall)) return null;
            if (left.Length < 3) return null;       // a container plus one is not a row

            int boundary = ContainerOf(left, top, wide, tall);
            if (boundary < 0) return null;

            double span = across ? wide[boundary] : tall[boundary];
            double filled = 0;
            int inner = 0;
            for (int i = 0; i < left.Length; i++)
            {
                if (i == boundary) continue;
                filled += across ? wide[i] : tall[i];
                inner++;
            }
            if (inner < 1) return null;
            return (span - filled) / (inner + 1);
        }

        /// <summary>
        /// Lays the inner shapes out inside their container with that gap everywhere,
        /// padding included. True when there was a boundary and it did the work.
        /// </summary>
        private bool SpreadInside(bool across)
        {
            double[] left, top, wide, tall;
            if (!ReadBoxes(out left, out top, out wide, out tall)) return false;
            if (left.Length < 3) return false;

            int boundary = ContainerOf(left, top, wide, tall);
            if (boundary < 0) return false;

            double? gap = BoundaryGap(across);
            if (!gap.HasValue) return false;
            double step = gap.Value;
            if (step < 0)
                Log.Write("PowerSpace: the shapes are wider than the boundary, so the gaps come out negative");

            // The inner shapes in the order they already read on the slide.
            var order = new List<int>();
            for (int i = 0; i < left.Length; i++) if (i != boundary) order.Add(i);
            var keys = new double[order.Count];
            var items = new int[order.Count];
            for (int k = 0; k < order.Count; k++)
            {
                keys[k] = across ? left[order[k]] : top[order[k]];
                items[k] = order[k];
            }
            Array.Sort(keys, items);

            try
            {
                _writing = true;
                double at = (across ? left[boundary] : top[boundary]) + step;
                foreach (int i in items)
                {
                    dynamic shape = _context.Range.Item(i + 1);
                    if (across) shape.Left = (float)at; else shape.Top = (float)at;
                    at += (across ? wide[i] : tall[i]) + step;
                }
                Log.Write(string.Format("PowerSpace: {0} shapes inside a boundary, gap {1}",
                                        items.Length, Math.Round(step, 2)));
            }
            catch (Exception ex) { Log.Error("spreading inside the boundary", ex); return false; }
            finally { _writing = false; Read(_context); }

            return true;
        }

        private static string NameOf(dynamic shape)
        {
            try { return (string)shape.Name; }
            catch { return "?"; }
        }

        /// <summary>
        /// Moves every shape but the first onto the first one's center line.
        ///
        /// WHICH SHAPE IS "FIRST" IS POWERPOINT'S ANSWER, NOT OURS. Selection.ShapeRange
        /// has no documented ordering and exposes nothing about the order things were
        /// clicked; Item(1) is what it offers and, for the ctrl-click selection this
        /// feature is for, it is the one clicked first. For a rubber-band selection it
        /// is whichever PowerPoint lists first, so the anchor is still predictable --
        /// it is simply not chosen.
        ///
        /// Left and Top are the UNROTATED bounding box, which is the same frame
        /// ShapeRange.Align uses, so a rotated shape behaves here exactly as it does
        /// under PowerPoint's own command.
        /// </summary>
        private void CenterOnFirst(bool horizontal)
        {
            try
            {
                _writing = true;
                dynamic range = _context.Range;
                dynamic first = range.Item(1);
                double center = horizontal
                    ? Convert.ToDouble(first.Left) + Convert.ToDouble(first.Width) / 2.0
                    : Convert.ToDouble(first.Top) + Convert.ToDouble(first.Height) / 2.0;

                for (int i = 2; i <= _context.Count; i++)
                {
                    dynamic shape = range.Item(i);
                    if (horizontal)
                        shape.Left = (float)(center - Convert.ToDouble(shape.Width) / 2.0);
                    else
                        shape.Top = (float)(center - Convert.ToDouble(shape.Height) / 2.0);
                }
            }
            catch (Exception ex) { Log.Error("centering on the first shape", ex); }
            finally { _writing = false; Read(_context); }
        }

        /// <summary>
        /// A quarter turn, SHAPE BY SHAPE.
        ///
        /// Setting Rotation on the ShapeRange would give every selected shape the same
        /// angle rather than turning each by ninety degrees from wherever it was, so a
        /// mixed selection would snap into alignment instead of rotating.
        /// </summary>
        private void Rotate(bool clockwise)
        {
            if (_context.Range == null || !_hasSelection) return;
            try
            {
                _writing = true;
                for (int i = 1; i <= _context.Count; i++)
                {
                    dynamic shape = _context.Range.Item(i);
                    double angle;
                    if (!Om.TryNumber(delegate { return shape.Rotation; }, out angle)) angle = 0;
                    double turned = angle + (clockwise ? 90 : -90);
                    shape.Rotation = (float)((turned % 360 + 360) % 360);
                }
            }
            catch (Exception ex) { Log.Error("rotating", ex); }
            finally { _writing = false; Read(_context); }
        }

        /// <summary>msoFlipHorizontal is 0 and msoFlipVertical is 1. Flip mirrors in place,
        /// so Left and Top do not move -- which is what makes it safe on a selection.</summary>
        private void Flip(bool horizontal)
        {
            if (_context.Range == null || !_hasSelection) return;
            try
            {
                _writing = true;
                _context.Range.Flip(horizontal ? 0 : 1);
            }
            catch (Exception ex) { Log.Error("flipping", ex); }
            finally { _writing = false; Read(_context); }
        }

        private void SetAnchor(MeasureFrom anchor)
        {
            if (_anchor == anchor) return;
            _anchor = anchor;
            UpdateTips();
            if (_hasSelection)
            {
                _x.Value = Units.Format(_last.DisplayLeft(_anchor));
                _y.Value = Units.Format(_last.DisplayTop(_anchor));
            }
            Invalidate();
        }

        // ---------------- the anchor handles ----------------

        protected override void OnMouseMove(MouseEventArgs e)
        {
            int hot = _hitTopLeft.Contains(e.Location) ? 1
                    : _hitCenter.Contains(e.Location) ? 2 : 0;

            if (hot != _hotDot)
            {
                _hotDot = hot;
                Cursor = hot == 0 ? Cursors.Default : Cursors.Hand;
                Invalidate();
            }

            // A drawn handle is not a control, so it has nowhere of its own to hang a
            // tooltip. Retargeting the section's own is what gives it one.
            string tip = hot == 1 ? CornerTip : hot == 2 ? CenterTip : null;
            if (tip != _hotTip)
            {
                _hotTip = tip;
                _tips.SetToolTip(this, tip ?? string.Empty);
            }

            base.OnMouseMove(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            if (_hotDot != 0) { _hotDot = 0; Cursor = Cursors.Default; Invalidate(); }
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (_hitTopLeft.Contains(e.Location)) SetAnchor(MeasureFrom.TopLeft);
            else if (_hitCenter.Contains(e.Location)) SetAnchor(MeasureFrom.Center);
            base.OnMouseDown(e);
        }

        // ---------------- layout ----------------

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            LayoutDiagram();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            LayoutDiagram();
        }

        /// <summary>
        /// Works out where everything goes.
        ///
        /// The boxes are placed FIRST and the dimension lines are then drawn through their
        /// centers, rather than the other way round. That inverts the dependency and is what
        /// makes a collision impossible: a box clamped away from the center handle takes its
        /// dimension line with it, and the line still measures the same thing.
        /// </summary>
        private void LayoutDiagram()
        {
            int width = Math.Max(MinWidth, ClientSize.Width);
            int slideW = width - 2 * Pad - StripGutter;
            // THE SLIDE STOPS GETTING SHORTER BEFORE THE ROW ABOVE THE SHAPE RUNS OUT.
            // This is the half of "collapses around the horizontal position input field"
            // that is not about width at all. The drawing's height follows its width, so a
            // narrow pane gives a short slide -- and the band between the slide's top edge
            // and the shape is 30% of that, while everything standing in it (the vertical
            // position box, the padlock, the ratio and crop buttons) is a fixed 21 to 22
            // pixels tall whatever the drawing does. At 200 pixels wide the band came to 24
            // and all four were drawn across the top of the shape. A floor of 96 keeps it
            // at 29 and up.
            //
            // It costs the aspect ratio at narrow widths, and that is the right thing to
            // spend: this is a schematic of a slide, not a preview of one. Nothing is
            // measured off it.
            int slideH = Math.Max(SlideLeastH,
                                  (int)Math.Round(slideW * _slideAspect * DiagramSquash));

            _slide = new Rectangle(Pad, DiagramTop, slideW, slideH);

            // THE GUTTER COLLAPSES AROUND THE HORIZONTAL POSITION BOX, it does not stay a
            // fixed share of the slide (owner, 2026-12-04). ShapeL puts the shape a third
            // of the way across, which is the right proportion in a pane of ordinary width
            // and the wrong one in a narrow pane: a third of a small slide is a wide empty
            // gutter holding a 21-pixel box, and the shape -- which has to carry the width
            // box, the height box and the padlock -- pays for all of it. So the gutter
            // keeps its proportion until the shape would stop fitting what it holds, and
            // then gives its space back, down to the width of the box standing in it.
            // IT IS A FLOOR AS WELL AS A CEILING NOW. The horizontal position box lies
            // flat in this gutter again, so a third of a narrow slide can be too LITTLE as
            // easily as it can be too much -- at the pane's 285px floor ShapeL gives 68 and
            // the box needs exactly 68, and at anything narrower it would hang off the left
            // edge of the drawing.
            int shapeRight = _slide.Left + (int)(ShapeR * slideW);
            int gutterLeast = FieldW + 2 * XGutterMargin;
            int gutter = Math.Max(gutterLeast, (int)(ShapeL * slideW));
            if (shapeRight - (_slide.Left + gutter) < ShapeLeast)
                gutter = Math.Max(gutterLeast, shapeRight - _slide.Left - ShapeLeast);

            _shape = Rectangle.FromLTRB(
                _slide.Left + gutter,
                _slide.Top + (int)(ShapeT * slideH),
                shapeRight,
                _slide.Top + (int)(ShapeB * slideH));

            _dotTopLeft = Dot(_slide.Left, _slide.Top);
            _dotCenter = Dot(_slide.Left + slideW / 2, _slide.Top);
            _hitTopLeft = _dotTopLeft; _hitTopLeft.Inflate(DotHitPad, DotHitPad);
            _hitCenter = _dotCenter; _hitCenter.Inflate(DotHitPad, DotHitPad);

            // ROTATION IS NO LONGER IN THE DIAGRAM. It used to take the one corner of
            // the slide the shape does not reach, which worked but spent the diagram's
            // scarcest space on the field least related to it -- rotation has no
            // dimension to sit on, so it was only ever parked there. It now shares a
            // centered row with the turn and mirror buttons, which is what it belongs
            // with.
            int topRow = (_slide.Top + _shape.Top) / 2;
            _rotateMark = Rectangle.Empty;

            // THE BAND ABOVE THE SHAPE IS NOW A ROW, not a place to park a number.
            // Vertical position on the left, and the three buttons right-justified to the
            // slide's own right edge: padlock, aspect ratio, crop -- the order the owner
            // asked for, with the padlock to the LEFT of the ratio selector.
            int bw = _theme.S(22);
            int cropLeft = _slide.Right - bw;
            int ratioLeft = cropLeft - bw - 3;
            int lockLeft = ratioLeft - bw - 3;
            int buttonTop = topRow - bw / 2;

            _lock.SetBounds(lockLeft, buttonTop, bw, bw);
            _ratio.SetBounds(ratioLeft, buttonTop, bw, bw);
            _crop.SetBounds(cropLeft, buttonTop, bw, bw);

            // The vertical position box starts at the shape's left edge, so it reads as
            // belonging to the shape below it, and is clamped off the two anchor handles
            // on the slide's top edge and off the padlock.
            // CLAMPED OFF THE PADLOCK AS WELL AS OFF THE SLIDE EDGE. In a narrow pane the
            // three buttons come left to meet it, and without the upper clamp the vertical
            // position box was drawn underneath the padlock -- the first thing that broke
            // when MinWidth came down.
            int yLeft = Math.Min(_shape.Left, lockLeft - FieldW - 6);
            int yCx = Math.Min(yLeft + FieldW / 2, lockLeft - 4 - FieldW / 2);
            Place(_y, Math.Max(yCx, _slide.Left + FieldW / 2 + 2), topRow);

            // Horizontal position: lying in the gutter left of the shape, level with the
            // shape's middle. The gutter is sized to hold it -- see gutterLeast above.
            Place(_x, (_slide.Left + _shape.Left) / 2, _shape.Top + _shape.Height / 2);

            // Size: both inside the shape, the width along the bottom and the height at
            // the right.
            Place(_width, _shape.Left + _shape.Width / 2, _shape.Bottom - (FieldH / 2 + 5));

            // THE HEIGHT BOX IS CLAMPED OFF THE WIDTH BOX, and this is what flat costs.
            // Standing on end it was 21 wide and the two could share the shape's lower
            // right corner; lying flat they are both 58, so in a shape of any ordinary
            // size they overlap. It keeps the right edge it belongs on -- that is what
            // says it measures the vertical -- and gives up the vertical centre when it
            // has to, rising just clear of the width box.
            int heightCx = _shape.Right - FieldW / 2 - 5;
            int heightCy = _shape.Top + _shape.Height / 2;
            int clash = _shape.Bottom - (FieldH / 2 + 5) - FieldH - 4;
            if (heightCx + FieldW / 2 > _width.Left - 4 && heightCy > clash)
                heightCy = Math.Max(_shape.Top + FieldH / 2 + 2, clash);
            Place(_height, heightCx, heightCy);

            // ---- laid out in dependency order, which it was not before ----
            //
            // Everything on the right-hand side hangs off one chain: the vertical
            // PowerSpace button is pinned to the slide box, the vertical aligns sit
            // above it, the PowerSpace box is right-justified to that strip, the
            // horizontal button tucks in beside the box, the horizontal aligns sit left
            // of that, and the rotation row goes under the lot. Read in that order
            // nothing is stale. The previous version placed the rotation row from
            // _alignH.Bottom BEFORE _alignH had been moved, and the whole row collapsed
            // onto one line.

            // 1. The vertical button keeps its bottom edge on the slide box's bottom
            //    edge, and the three aligns move up to sit PowerSpaceGap above it. Only
            //    the aligns move; that is the owner's call and it is what makes the two
            //    gaps equal.
            int alignVLeft = _slide.Right + 4;
            _gapV.Location = new Point(alignVLeft, _slide.Bottom - _gapV.PreferredLength);
            _alignV.Location = new Point(alignVLeft,
                                         _gapV.Top - PowerSpaceGap - _alignV.PreferredLength);
            int alignVRight = alignVLeft + _alignV.Width;

            // 2. The horizontal row: box right-justified to the vertical strip, button
            //    beside it, aligns PowerSpaceGap to the left of that. Same air both ways.
            int alignRowTop = _slide.Bottom + 10;
            _gap.SetBounds(alignVRight - FieldW,
                           alignRowTop + (_gapH.Height - FieldH) / 2,
                           FieldW, FieldH);
            _gapH.Location = new Point(_gap.Left - GapBoxPad - _gapH.PreferredLength,
                                       alignRowTop);
            _alignH.Location = new Point(_gapH.Left - PowerSpaceGap - _alignH.PreferredLength,
                                         alignRowTop);

            // 3. The rotation box and the turn and mirror buttons, centered together as
            //    one group under everything else. A clear gap between them, not the
            //    strip's own 2px, because a number and a row of buttons are different
            //    kinds of thing.
            const int RowGap = 10;
            int rowWidth = FieldW + RowGap + _transform.PreferredLength;
            int rowLeft = _slide.Left + (_slide.Width - rowWidth) / 2;
            int rowTop = Math.Max(_alignH.Bottom, _gap.Bottom) + 8;

            _rotation.SetBounds(rowLeft, rowTop + (_transform.Height - FieldH) / 2,
                                FieldW, FieldH);
            _transform.Location = new Point(rowLeft + FieldW + RowGap, rowTop);

            if (!_loggedGaps)
            {
                _loggedGaps = true;
                Log.Write(string.Format(
                    "PowerSpace layout: {0}px of air each way -- horizontal {1} to {2},"
                    + " vertical {3} to {4}; the vertical button ends {5}px from the"
                    + " slide box bottom",
                    PowerSpaceGap,
                    _alignH.Left + _alignH.PreferredLength, _gapH.Left,
                    _alignV.Top + _alignV.PreferredLength, _gapV.Top,
                    _gapV.Bottom - _slide.Bottom));
            }

            int wanted = Math.Max(Math.Max(_alignH.Bottom, _transform.Bottom),
                                  Math.Max(Math.Max(_gap.Bottom, _gapH.Bottom),
                                           _gapV.Bottom)) + Pad;
            if (Height != wanted) Height = wanted;
            Invalidate();
        }

        private static Rectangle Dot(int cx, int cy)
        {
            return new Rectangle(cx - DotRadius, cy - DotRadius, DotRadius * 2, DotRadius * 2);
        }

        private static void Place(Control control, int cx, int cy)
        {
            control.SetBounds(cx - FieldW / 2, cy - FieldH / 2, FieldW, FieldH);
        }

        private static Point CenterOf(Control control)
        {
            return new Point(control.Left + control.Width / 2, control.Top + control.Height / 2);
        }

        // ---------------- painting ----------------

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(_theme.Background);

            Color size = _hasSelection ? _theme.SizeDim : _theme.Muted;
            Color position = _hasSelection ? _theme.PositionDim : _theme.Muted;

            using (var fill = new SolidBrush(_theme.SlideFill))
            using (var pen = new Pen(_theme.SlideLine))
            {
                g.FillRectangle(fill, _slide);
                g.DrawRectangle(pen, _slide);
            }

            using (var fill = new SolidBrush(_hasSelection ? _theme.ShapeFill : _theme.SlideFill))
            using (var pen = new Pen(_hasSelection ? _theme.ShapeLine : _theme.SlideLine, 1.4f))
            {
                g.FillRectangle(fill, _shape);
                g.DrawRectangle(pen, _shape);
            }

            // AFTER the shape, not before. Drawn first, the shape's own fill paints over
            // them -- and since the slide's center lines survive outside the shape while the
            // shape's own center lines are entirely inside it, the result is that exactly
            // the half that matters disappears, which reads as "the guides are not drawn".
            DrawAnchorGuides(g, position, size);

            if (_hasSelection) DrawHandles(g);

            // NO DIMENSION LINES. The owner asked for them to go (2026-12-04) and the
            // drawing says the same thing without them: a number inside the shape is its
            // size, a number outside it is its distance from the slide. What the arrows
            // added was a second statement of that, plus the collision arithmetic that
            // kept each box off every other box's line.
            DrawRotateMark(g, size);
            DrawDot(g, _dotTopLeft, _anchor == MeasureFrom.TopLeft, _hotDot == 1, position);
            DrawDot(g, _dotCenter, _anchor == MeasureFrom.Center, _hotDot == 2, position);
        }

        /// <summary>
        /// Shows where the measurements start from. Both numbers go negative above and left
        /// of the slide's center, so without this the center anchor reads as nonsense.
        /// </summary>
        private void DrawAnchorGuides(Graphics g, Color position, Color size)
        {
            if (_anchor == MeasureFrom.TopLeft)
            {
                using (var pen = new Pen(Color.FromArgb(170, position), 1.6f) { DashStyle = DashStyle.Dash })
                {
                    g.DrawLine(pen, _slide.Left, _slide.Top, _slide.Right, _slide.Top);
                    g.DrawLine(pen, _slide.Left, _slide.Top, _slide.Left, _slide.Bottom);
                }
                return;
            }

            int scx = _slide.Left + _slide.Width / 2, scy = _slide.Top + _slide.Height / 2;
            using (var pen = new Pen(Color.FromArgb(150, position)) { DashStyle = DashStyle.Dash })
            {
                g.DrawLine(pen, scx, _slide.Top, scx, _slide.Bottom);
                g.DrawLine(pen, _slide.Left, scy, _slide.Right, scy);
            }

            int hcx = _shape.Left + _shape.Width / 2, hcy = _shape.Top + _shape.Height / 2;
            // Only across the shape now. It used to run out to the vertical position's
            // dimension line, which no longer exists.
            using (var pen = new Pen(Color.FromArgb(190, size)) { DashStyle = DashStyle.Dash })
            {
                g.DrawLine(pen, hcx, _shape.Top, hcx, _shape.Bottom);
                g.DrawLine(pen, _shape.Left, hcy, _shape.Right, hcy);
            }
        }

        /// <summary>The handles a selected shape wears, so the drawing reads as "this one".</summary>
        private void DrawHandles(Graphics g)
        {
            int[] xs = { _shape.Left, _shape.Left + _shape.Width / 2, _shape.Right };
            int[] ys = { _shape.Top, _shape.Top + _shape.Height / 2, _shape.Bottom };

            using (var fill = new SolidBrush(_theme.Background))
            using (var pen = new Pen(_theme.Muted, 1.2f))
            {
                for (int i = 0; i < 3; i++)
                    for (int j = 0; j < 3; j++)
                    {
                        if (i == 1 && j == 1) continue;
                        var dot = new Rectangle(xs[i] - 3, ys[j] - 3, 6, 6);
                        g.FillEllipse(fill, dot);
                        g.DrawEllipse(pen, dot);
                    }
            }

            // NO ROTATION HANDLE. It reached 17 pixels above the shape's top edge, which
            // was empty space when it was drawn and is now the row holding the padlock,
            // the aspect ratio and the crop -- so its stem came out from behind the
            // padlock looking like a rendering fault. It was pointing at the wrong place
            // anyway: rotation left this drawing for a row of its own at the bottom, and
            // a grab handle for a control that is somewhere else is worse than none.
        }

        private void DrawDot(Graphics g, Rectangle dot, bool active, bool hot, Color color)
        {
            Rectangle box = dot;
            if (!active && !hot) box.Inflate(-2, -2);

            using (var fill = new SolidBrush(active ? color : _theme.Background))
            using (var pen = new Pen(active ? _theme.Background : (hot ? color : _theme.SlideLine),
                                     active ? 2f : 1.6f))
            {
                g.FillEllipse(fill, box);
                g.DrawEllipse(pen, box);
            }
        }

        private void DrawRotateMark(Graphics g, Color ink)
        {
            // Empty since the rotation box left the diagram.
            if (_rotateMark.IsEmpty) return;
            using (var pen = new Pen(ink, 1.5f))
            using (var brush = new SolidBrush(ink))
            {
                float cx = _rotateMark.Left + _rotateMark.Width / 2f;
                float cy = _rotateMark.Top + _rotateMark.Height / 2f;
                g.DrawArc(pen, cx - 7f, cy - 7f, 14f, 14f, 40f, 280f);
                g.FillPolygon(brush, new[]
                {
                    new PointF(cx + 5.0f, cy - 8.5f),
                    new PointF(cx + 10f, cy - 2.5f),
                    new PointF(cx + 2.0f, cy - 1.0f)
                });
            }
        }

        /// <summary>
        /// A dimension from a to b, with its number's box already sitting on the axis.
        ///
        /// When the box fits inside the span the line is drawn in two pieces either side of
        /// it, the way a drawing does it. When the span is too short for the box -- which is
        /// what measuring from the center does to both positions -- the span is drawn on its
        /// own and a leader runs out to wherever the box could fit.
        /// </summary>
        private static void DimLine(Graphics g, Color color, Point a, Point b, Rectangle box, bool horizontal)
        {
            int lo = horizontal ? Math.Min(a.X, b.X) : Math.Min(a.Y, b.Y);
            int hi = horizontal ? Math.Max(a.X, b.X) : Math.Max(a.Y, b.Y);
            if (hi - lo < 3) return;

            int axis = horizontal ? a.Y : a.X;
            int near = horizontal ? box.Left : box.Top;
            int far = horizontal ? box.Right : box.Bottom;

            using (var pen = new Pen(color, 1.2f))
            using (var brush = new SolidBrush(color))
            {
                if (near - 4 > lo && far + 4 < hi)
                {
                    Line(g, pen, horizontal, axis, lo, near - 3);
                    Line(g, pen, horizontal, axis, far + 3, hi);
                }
                else
                {
                    Line(g, pen, horizontal, axis, lo, hi);
                    if (far < lo) Line(g, pen, horizontal, axis, far + 3, lo);
                    else if (near > hi) Line(g, pen, horizontal, axis, hi, near - 3);
                }

                Point one = horizontal ? new Point(lo, axis) : new Point(axis, lo);
                Point two = horizontal ? new Point(hi, axis) : new Point(axis, hi);
                Head(g, brush, one, two);
                Head(g, brush, two, one);
            }
        }

        private static void Line(Graphics g, Pen pen, bool horizontal, int axis, int from, int to)
        {
            if (to - from < 1) return;
            if (horizontal) g.DrawLine(pen, from, axis, to, axis);
            else g.DrawLine(pen, axis, from, axis, to);
        }

        private static void Head(Graphics g, Brush brush, Point tip, Point from)
        {
            const float Length = 5f;
            const float Half = 3f;
            float dx = tip.X - from.X, dy = tip.Y - from.Y;
            float len = (float)Math.Sqrt(dx * dx + dy * dy);
            if (len < 1) return;
            dx /= len; dy /= len;
            float bx = tip.X - dx * Length, by = tip.Y - dy * Length;
            g.FillPolygon(brush, new[]
            {
                new PointF(tip.X, tip.Y),
                new PointF(bx - dy * Half, by + dx * Half),
                new PointF(bx + dy * Half, by - dx * Half)
            });
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _tips.Dispose(); } catch { }
                try { _menu.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }
    }
}
