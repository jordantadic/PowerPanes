using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>Everything the pane draws in a button, in one switch.</summary>
    internal enum Icon
    {
        // gradient kinds
        GradientLinear, GradientRadial, GradientRectangular, GradientPath,

        // dash patterns, in PowerPoint's own gallery order
        DashSolid, DashSquareDot, DashRoundDot, DashDash, DashDashDot,
        DashLongDash, DashLongDashDot, DashLongDashDotDot,

        // arrowheads
        ArrowNone, ArrowTriangle, ArrowOpen, ArrowStealth, ArrowDiamond, ArrowOval,
        ArrowSmall, ArrowMedium, ArrowLarge,

        // where a shape goes on the slide, or against the other selected shapes
        AlignLefts, AlignCenters, AlignRights, AlignTops, AlignMiddles, AlignBottoms,
        DistributeHorizontally, DistributeVertically,

        // what a shape does in place
        RotateRight, RotateLeft, FlipHorizontal, FlipVertical,

        // where the text goes inside the shape
        TextLeft, TextCenter, TextRight, TextJustify, TextDistributed,
        TextTop, TextMiddle, TextBottom,
        TextColumns,

        // how the text looks
        Bold, Italic, Underline, Strikethrough, TextShadow, AllCaps, SmallCaps,
        FontLarger, FontSmaller,

        // lists
        Bullets, Numbering, Outdent, Indent,

        PickUpTool, PaintTool, PasteInPlace, SwapObjects, TextToShape,
        GapHorizontal, GapVertical, GridArrange, GridCenter, Roadmap, ZoomInsert, Visited,
        MorphPrefix, BoxSelect,
        SymmetryVertical, SymmetryHorizontal, SymmetryAll, MarginZero,

        // PowerMove. The effect icons are shared between the Transition and Animation
        // sections wherever the effect is the same idea in both -- a fade is a fade -- so
        // the two sections read as one vocabulary rather than two.
        BookmarkAdd, BookmarkRemove, SplitScenes, MergeScenes, PosterFrame,
        EffectNone, EffectMorph, EffectFade, EffectPush, EffectWipe,
        EffectAppear, EffectFly, EffectFloat,
        FromLeft, FromTop, FromRight, FromBottom,
        SpotlightAim, SpotlightMake,
        AnimationAdd, AnimationEdit, AnimationPane, Trash, PlayPreview,
        EffectPlay, EffectPause, EffectStop, EffectStar,
        StartOnClick, StartWith, StartAfter,
        Eyedropper, NoColor,

        // What a fill or a line IS. These live in the section HEADER, so they are also
        // the only thing a collapsed Fill or Line section can say for itself.
        FillSolid,

        // the drawing tools, and the five boolean merges
        ShapeLine, ShapeCurve, ShapeOval, ShapeRounded, ShapeRect, ShapeFreeform,
        EditPoints, ShapeTextBox,
        MergeUnion, MergeCombine, MergeFragment, MergeIntersect, MergeSubtract,

        // the selection pane: the two columns, the two group buttons, and one glyph per
        // kind of object. Office will not lend its own -- CommandBars.GetImageMso answers
        // E_UNEXPECTED for every id -- so these are drawn.
        Eye, EyeOff, Locked, Unlocked, CollapseAll, ExpandAll,
        ObjShape, ObjGroup, ObjText, ObjPicture, ObjChart, ObjTable,
        ObjMedia, ObjLine, ObjSmartArt, ObjPlaceholder,

        // Size & Position: the aspect-ratio chooser and PowerPoint's own Crop.
        AspectRatio, CropMarks,

        // The four panes, as they appear in every pane's drop-down (see PaneMenu), plus
        // the mark on the button that opens it. PaneSwitch is the docked-panel silhouette
        // that the four themselves deliberately do NOT carry -- on a list OF panes it is
        // the one drawing whose whole subject is a pane.
        PaneProperties, PaneLayers, PaneMove, PanePlay, PaneSwitch,

        // PowerPan: a gesture with no button of its own, drawn so that the feature list and
        // the demo have the same mark the pointer turns into while it is being used
        Pan,

        // adding and removing a gradient stop
        StopAdd, StopRemove
    }

    /// <summary>
    /// A row or column of little drawn buttons, one of which may be the current value.
    ///
    /// A dash style, a gradient shape and an alignment are all PICTURES. Spelling them out
    /// in a dropdown costs a click to find out what the words mean and then costs the width
    /// of the longest one forever -- "Long dash dot dot" is wider than the eight pictures
    /// that replace it.
    /// </summary>
    internal class IconStrip : Control
    {
        private readonly List<Icon> _icons = new List<Icon>();
        private readonly List<string> _tips = new List<string>();
        private PaneTheme _theme;
        private ToolTip _tip;
        private string _shownTip;
        private int _selected = -1;
        private int _hot = -1;

        /// <summary>
        /// The cell lit for a moment after it is clicked. A momentary button otherwise
        /// gives no sign it did anything -- Copy and Paste both looked dead.
        /// </summary>
        private int _flash = -1;
        private Timer _flashOff;

        /// <summary>
        /// A cell held lit because the command it ran is still ARMED on the slide --
        /// a drawing tool waiting for a drag. PowerPoint lights its own buttons this
        /// way and it is the only sign that a tool is waiting for you.
        /// </summary>
        private int _armed = -1;
        private readonly List<bool> _on = new List<bool>();

        /// <summary>
        /// Indices that are present but currently unavailable. STRIP-WIDE Enabled was
        /// the only thing here before, and it is the wrong grain for a strip that mixes
        /// commands: Swap needs exactly two shapes while Copy and Paste do not, so
        /// without this it either lies about being clickable or takes Copy down with it.
        /// Empty for every other strip in the pane, so nothing else changes.
        /// </summary>
        private readonly HashSet<int> _off = new HashSet<int>();

        internal event Action<IconStrip, int> Picked;

        /// <summary>A second click on the same cell. Used for a paste that stays on.</summary>
        internal event Action<IconStrip, int> PickedTwice;

        /// <summary>False for a strip of actions, where nothing stays pressed.</summary>
        internal bool ShowsSelection = true;

        /// <summary>
        /// Each button carries its own on/off instead of one being the current value.
        /// Bold and Italic are not alternatives -- text can be both, or neither -- so a
        /// single-selection strip would be a lie about what the buttons do.
        /// </summary>
        internal bool MultiToggle;

        /// <summary>
        /// The cell size this strip ASKS for, which is not necessarily the size it gets.
        ///
        /// Every size here is logical: <see cref="Pixels"/> puts it through the theme's
        /// scale. Keeping the two apart is what lets the sixteen places that say
        /// "Cell = 20" or "Cell = 26" stay exactly as they are and still follow the owner's
        /// button-size choice -- the alternative was sixteen call sites each remembering to
        /// scale, which is sixteen chances to forget.
        /// </summary>
        internal int Cell = 22;
        internal int Gap = 2;
        internal bool Vertical;

        /// <summary>
        /// Draws an outline round every cell, whether or not it is under the pointer.
        ///
        /// A STRIP OF SMALL ICONS DOES NOT NEED ONE: it is obviously a row of buttons
        /// because it is a row, the marks are packed two pixels apart, and eleven boxes
        /// would be eleven boxes. A PAIR OF BIG ONES DOES. Rendered at 150% the two-row
        /// PowerPick and PowerPaint came out as two drawings floating in the pane with
        /// nothing saying they could be pressed -- which is the opposite of what making
        /// them bigger was for. Found by looking at the render, not by reading the code.
        /// </summary>
        internal bool Framed;

        /// <summary>
        /// One color for every icon in this strip, when the color IS the information.
        ///
        /// The entrance and exit rows are the same five drawings -- a fade is a fade -- and
        /// the only thing distinguishing them is which direction the shape is going. Green
        /// and red say that at a glance in a way that two sets of nearly identical glyphs
        /// never would. Left unset everywhere else, so nothing becomes colourful by
        /// accident.
        ///
        /// IT OUTRANKS THE SELECTED COLOR deliberately. A chosen cell already shows itself
        /// with a filled box and a border, so it does not need the ink as well, and an exit
        /// effect that turned blue when picked would be saying the wrong thing at the exact
        /// moment the owner was looking at it.
        /// </summary>
        internal Color? Tint;

        /// <summary>
        /// The tint for the icons that are NOT chosen, where a strip wants two tones.
        ///
        /// Left null, <see cref="Tint"/> paints every icon alike and the chosen one is
        /// marked by its box alone -- which is right for the entrance and exit rows,
        /// where the color is a fact about the effect rather than a state. The Transition
        /// row sets this, so its five drawings recede to <see cref="PaneTheme.AccentDim"/>
        /// and the picked one is the only one left in the selection blue.
        /// </summary>
        internal Color? TintIdle;

        internal IconStrip(PaneTheme theme)
        {
            _theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint
                     | ControlStyles.SupportsTransparentBackColor
                     // Without StandardDoubleClick a custom-painted control never
                     // raises OnMouseDoubleClick -- it just gets two clicks.
                     | ControlStyles.StandardClick | ControlStyles.StandardDoubleClick, true);
            BackColor = Color.Transparent;
            TabStop = false;
        }

        internal void SetItems(ToolTip tip, params object[] iconsAndTips)
        {
            _tip = tip;
            _icons.Clear();
            _tips.Clear();
            _on.Clear();
            _off.Clear();
            for (int i = 0; i + 1 < iconsAndTips.Length; i += 2)
            {
                _icons.Add((Icon)iconsAndTips[i]);
                _tips.Add((string)iconsAndTips[i + 1]);
                _on.Add(false);
            }
            Remeasure();
        }

        internal int Count { get { return _icons.Count; } }

        /// <summary>
        /// Grays one icon and stops it answering the mouse. Cheap to call every poll:
        /// it repaints only when the answer actually changed.
        /// </summary>
        internal void SetItemEnabled(int index, bool enabled)
        {
            if (index < 0 || index >= _icons.Count) return;
            bool was = !_off.Contains(index);
            if (was == enabled) return;
            if (enabled) _off.Remove(index); else _off.Add(index);
            Invalidate();
        }

        internal bool IsItemEnabled(int index) { return !_off.Contains(index); }

        internal int SelectedIndex
        {
            get { return _selected; }
            set { if (_selected == value) return; _selected = value; Invalidate(); }
        }

        internal int ArmedIndex
        {
            get { return _armed; }
            set { if (_armed == value) return; _armed = value; Invalidate(); }
        }

        /// <summary>
        /// Lights a cell briefly, so a button that does its work instantly still looks
        /// like it was pressed.
        /// </summary>
        internal void Flash(int index)
        {
            _flash = index;
            Invalidate();
            if (_flashOff == null)
            {
                _flashOff = new Timer { Interval = 170 };
                _flashOff.Tick += delegate
                {
                    _flashOff.Stop();
                    _flash = -1;
                    Invalidate();
                };
            }
            _flashOff.Stop();
            _flashOff.Start();
        }

        /// <summary>Sets one button's state, for MultiToggle strips. A null answer -- the
        /// shapes disagreeing -- shows as off rather than pretending to know.</summary>
        internal void SetOn(int index, bool on)
        {
            if (index < 0 || index >= _on.Count || _on[index] == on) return;
            _on[index] = on;
            Invalidate();
        }

        internal bool IsOn(int index)
        {
            return index >= 0 && index < _on.Count && _on[index];
        }

        internal void ApplyTheme(PaneTheme theme) { _theme = theme; Remeasure(); }

        /// <summary>The cell size actually drawn: what was asked for, times the owner's scale.</summary>
        private int Pixels { get { return _theme.S(Cell); } }

        /// <summary>
        /// How tall one cell is drawn. The same as <see cref="Pixels"/>: cells are square.
        ///
        /// A NON-SQUARE CELL AND A GLYPH SMALLER THAN ITS BUTTON BOTH LIVED HERE and both
        /// went on 2026-12-04 with the layout that wanted them -- PowerPick and PowerPaint
        /// standing two rows tall beside their ticks. The lesson they left is worth more
        /// than the code was: a glyph built from hard-coded pixel sizes does not grow with
        /// its cell, it just gets thinner, so a drawing meant to be shown large has to be
        /// built from fractions of its box. The four tools in Copy and Paste are, which is
        /// why they can simply be given a bigger Cell.
        /// </summary>
        private int PixelsHigh { get { return Pixels; } }

        /// <summary>Sizes itself to its contents, which is what the row layout then uses.</summary>
        private void Remeasure()
        {
            int wide = Pixels, high = PixelsHigh;
            Size = Vertical
                 ? new Size(wide, _icons.Count * high + Math.Max(0, _icons.Count - 1) * Gap)
                 : new Size(_icons.Count * wide + Math.Max(0, _icons.Count - 1) * Gap, high);
            Invalidate();
        }

        /// <summary>
        /// HOW TALL A HORIZONTAL STRIP HAS TO BE -- the cell size, scaled.
        ///
        /// The row layout forces every control to the row's height, and three rows in this
        /// project were built with that height written as a LITERAL (26, 26, 24). At 150%
        /// the cell grew to 39px inside a row still 26px tall, so the drawing was cut off
        /// top and bottom. The owner reported it twice. The literals are fixed, and this
        /// exists so the next one cannot do the same damage: the row takes the larger of
        /// what it was told and what the strip actually needs.
        /// </summary>
        internal int PreferredThickness { get { return Vertical ? Pixels : PixelsHigh; } }

        internal int PreferredLength
        {
            get
            {
                int cell = Vertical ? PixelsHigh : Pixels;
                return _icons.Count * cell + Math.Max(0, _icons.Count - 1) * Gap;
            }
        }

        private Rectangle CellAt(int index)
        {
            int wide = Pixels, high = PixelsHigh;
            return Vertical ? new Rectangle(0, index * (high + Gap), wide, high)
                            : new Rectangle(index * (wide + Gap), 0, wide, high);
        }

        private int HitTest(Point where)
        {
            for (int i = 0; i < _icons.Count; i++)
                if (CellAt(i).Contains(where)) return i;
            return -1;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            int hot = Enabled ? HitTest(e.Location) : -1;
            if (hot != _hot)
            {
                _hot = hot;
                Cursor = hot >= 0 ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }

            // One control, many buttons, so the tooltip has to be retargeted as the pointer
            // moves rather than set once.
            string tip = hot >= 0 && hot < _tips.Count ? _tips[hot] : null;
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
            if (MultiToggle) { _on[hit] = !_on[hit]; Invalidate(); }
            else if (ShowsSelection) { _selected = hit; Invalidate(); }
            else { _hot = hit; Flash(hit); }
            var handler = Picked;
            if (handler != null) handler(this, hit);
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            if (!Enabled) return;
            int hit = HitTest(e.Location);
            if (hit < 0 || _off.Contains(hit)) return;
            var handler = PickedTwice;
            if (handler != null) handler(this, hit);
        }

        protected override void OnEnabledChanged(EventArgs e) { base.OnEnabledChanged(e); Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            for (int i = 0; i < _icons.Count; i++)
            {
                Rectangle cell = CellAt(i);
                bool chosen = MultiToggle
                            ? _on[i]
                            : (i == _flash || i == _armed || (ShowsSelection && i == _selected));
                bool available = Enabled && !_off.Contains(i);
                bool hot = i == _hot && available;

                if (chosen || hot)
                    using (var fill = new SolidBrush(chosen
                               ? GlyphButton.Blend(_theme.Accent, _theme.Background, 0.25f)
                               : GlyphButton.Blend(_theme.Text, _theme.Background, 0.10f)))
                        g.FillRectangle(fill, cell);
                if (chosen)
                    using (var pen = new Pen(_theme.Accent))
                        g.DrawRectangle(pen, cell.Left, cell.Top, cell.Width - 1, cell.Height - 1);
                else if (Framed)
                    using (var pen = new Pen(GlyphButton.Blend(_theme.Text, _theme.Background,
                                                               available ? 0.22f : 0.10f)))
                        g.DrawRectangle(pen, cell.Left, cell.Top, cell.Width - 1, cell.Height - 1);

                Color ink = !available ? _theme.FieldBorder
                          : Tint.HasValue ? (chosen || !TintIdle.HasValue ? Tint.Value : TintIdle.Value)
                          : chosen ? _theme.Accent : _theme.Text;
                Icons.Draw(g, _icons[i], cell, ink, _theme);
            }
        }
    }

    /// <summary>
    /// The drawings themselves. Deliberately not an icon set: PowerPoint's own images are
    /// out of reach -- CommandBars.GetImageMso fails outright from an add-in -- and anything
    /// shipped would have to be licensed. Drawn marks also follow the theme and stay sharp
    /// at any scaling.
    /// </summary>
    internal static class Icons
    {
        // Held for the life of the process rather than built per paint: these are drawn on
        // every repaint of every strip, and a Font allocated in a paint handler is the
        // classic way to leak GDI handles until Windows stops drawing anything at all.
        private static readonly Font LetterFont = new Font("Segoe UI", 11f, FontStyle.Bold);
        private static readonly Font ItalicFont = new Font("Georgia", 11f, FontStyle.Italic);
        private static readonly Font SmallLetterFont = new Font("Segoe UI", 8f, FontStyle.Bold);
        private static readonly Font TinyFont = new Font("Segoe UI", 6f);

        private static readonly StringFormat Typographic =
            new StringFormat(StringFormat.GenericTypographic);

        /// <summary>
        /// Draws text centered on the pixels it actually covers, and reports where they
        /// landed.
        ///
        /// Every text API centers the LINE BOX instead, and that box reserves room under
        /// the baseline for descenders. "A", "AA" and "Aa" have none, so the reserved space
        /// is all below the letter and the letter rides visibly high -- which is why
        /// Shadow, All caps and Small caps sat lifted beside B, I and U, and why no single
        /// fudge factor fixed both the 11pt and the 8pt ones. Measuring the glyph OUTLINE
        /// needs no fudge at all, and it hands back the ink rectangle, so the underline and
        /// the strike can be placed against the letter rather than guessed from its cell.
        /// </summary>
        private static RectangleF CenterText(Graphics g, string text, Font font, RectangleF box, Brush brush)
        {
            using (var path = new GraphicsPath())
            {
                path.AddString(text, font.FontFamily, (int)font.Style,
                               g.DpiY * font.SizeInPoints / 72f, PointF.Empty, Typographic);
                RectangleF ink = path.GetBounds();
                if (ink.Width <= 0 || ink.Height <= 0) return RectangleF.Empty;

                float dx = box.X + (box.Width - ink.Width) / 2f - ink.X;
                float dy = box.Y + (box.Height - ink.Height) / 2f - ink.Y;
                using (var move = new Matrix())
                {
                    move.Translate(dx, dy);
                    path.Transform(move);
                }
                g.FillPath(brush, path);
                return new RectangleF(ink.X + dx, ink.Y + dy, ink.Width, ink.Height);
            }
        }

        /// <summary>
        /// The five-pointed star PowerPoint puts on everything to do with animation. Drawn
        /// rather than taken from imageMso, which CommandBars.GetImageMso refuses to hand
        /// an add-in anyway.
        /// </summary>
        private static void DrawStar(Graphics g, Brush brush, float cx, float cy, float radius)
        {
            var points = new PointF[10];
            for (int i = 0; i < 10; i++)
            {
                double angle = -Math.PI / 2 + i * Math.PI / 5;
                float r = (i % 2 == 0) ? radius : radius * 0.42f;
                points[i] = new PointF(cx + (float)(Math.Cos(angle) * r),
                                       cy + (float)(Math.Sin(angle) * r));
            }
            g.FillPolygon(brush, points);
        }

        /// <summary>B, I, U and the rest: the letter itself, which needs no explaining.</summary>
        private static void DrawLetter(Graphics g, Icon icon, Rectangle cell, Color ink)
        {
            string letter = icon == Icon.Bold ? "B"
                          : icon == Icon.Italic ? "I"
                          : icon == Icon.Underline ? "U"
                          : icon == Icon.Strikethrough ? "S"
                          : icon == Icon.AllCaps ? "AA" : "Aa";
            Font font = icon == Icon.Italic ? ItalicFont
                      : icon == Icon.AllCaps || icon == Icon.SmallCaps ? SmallLetterFont
                      : LetterFont;

            // The underline hangs below the letter, so the letter moves up by half of what
            // the line costs and the pair ends up centered rather than the letter alone.
            var box = new RectangleF(cell.Left, cell.Top, cell.Width, cell.Height);
            if (icon == Icon.Underline) box.Y -= 2f;

            using (var brush = new SolidBrush(ink))
            {
                RectangleF drawn = CenterText(g, letter, font, box, brush);
                if (drawn.IsEmpty) return;
                using (var pen = new Pen(ink, 1.4f))
                {
                    if (icon == Icon.Underline)
                        g.DrawLine(pen, drawn.Left, drawn.Bottom + 3f, drawn.Right, drawn.Bottom + 3f);
                    if (icon == Icon.Strikethrough)
                        // Wider than the letter, or it hides inside the S's own middle
                        // stroke and the button reads as a plain S.
                        g.DrawLine(pen, drawn.Left - 1.5f, drawn.Top + drawn.Height / 2f,
                                        drawn.Right + 1.5f, drawn.Top + drawn.Height / 2f);
                }
            }
        }

        /// <summary>
        /// Draws one icon, at whatever size the owner has chosen.
        ///
        /// A BIGGER CELL IS NOT A BIGGER DRAWING, which is the trap this method exists to
        /// close. Every glyph below is built from absolute offsets inside its box -- a 3.5px
        /// arrowhead, a 1.4px pen -- so handing the same code a cell half again as large
        /// produces the same small drawing with a wide margin round it, which reads as a
        /// mistake rather than as a size. Scaling the whole coordinate system instead
        /// enlarges the strokes and the spacing along with the shape, and it does it for all
        /// ninety-odd icons without one of them being touched.
        ///
        /// AT 100% THE TRANSFORM IS SKIPPED ENTIRELY, so the default rendering is not merely
        /// similar to what it was before this was added -- it is identical. That is
        /// deliberate: the owner has said the current icons look right, and a change meant to
        /// offer a larger option must not quietly restyle the size they already approved.
        /// </summary>
        internal static void Draw(Graphics g, Icon icon, Rectangle cell, Color ink, PaneTheme theme)
        {
            int scale = theme == null ? 100 : theme.Scale;
            if (scale == 100) { DrawCore(g, icon, cell, ink, theme); return; }

            float k = scale / 100f;
            GraphicsState saved = g.Save();
            try
            {
                g.TranslateTransform(cell.Left, cell.Top);
                g.ScaleTransform(k, k);
                // The cell handed in has already been scaled, so dividing it back down
                // recovers the logical square every glyph below was drawn for.
                DrawCore(g, icon,
                         new Rectangle(0, 0,
                                       (int)Math.Round(cell.Width / k),
                                       (int)Math.Round(cell.Height / k)),
                         ink, theme);
            }
            finally { g.Restore(saved); }
        }

        private static void DrawCore(Graphics g, Icon icon, Rectangle cell, Color ink, PaneTheme theme)
        {
            // Work in a square inset from the cell so every mark has the same margin.
            Rectangle box = cell;
            box.Inflate(-4, -4);
            float cx = box.Left + box.Width / 2f;
            float cy = box.Top + box.Height / 2f;

            using (var pen = new Pen(ink, 1.4f))
            using (var thin = new Pen(ink, 1f))
            using (var brush = new SolidBrush(ink))
            using (var faint = new SolidBrush(Color.FromArgb(90, ink)))
            {
                switch (icon)
                {
                    case Icon.GradientLinear:
                        using (var ramp = new LinearGradientBrush(box, ink, Color.FromArgb(20, ink), 0f))
                            g.FillRectangle(ramp, box);
                        g.DrawRectangle(thin, box);
                        break;

                    case Icon.GradientRadial:
                        g.DrawRectangle(thin, box);
                        for (int r = box.Width / 2; r > 0; r -= 3)
                            using (var ring = new Pen(Color.FromArgb(40 + 200 * r / Math.Max(1, box.Width), ink)))
                                g.DrawEllipse(ring, cx - r, cy - r, r * 2, r * 2);
                        break;

                    case Icon.GradientRectangular:
                        g.DrawRectangle(thin, box);
                        for (int i = 1; i < 4; i++)
                        {
                            int inset = i * 2;
                            using (var ring = new Pen(Color.FromArgb(220 - i * 55, ink)))
                                g.DrawRectangle(ring, box.Left + inset, box.Top + inset,
                                                box.Width - 2 * inset, box.Height - 2 * inset);
                        }
                        break;

                    case Icon.GradientPath:
                        g.DrawRectangle(thin, box);
                        for (int i = 1; i < 4; i++)
                        {
                            int inset = i * 2;
                            using (var ring = new Pen(Color.FromArgb(220 - i * 55, ink)))
                                g.DrawPolygon(ring, new[]
                                {
                                    new PointF(cx, box.Top + inset),
                                    new PointF(box.Right - inset, cy),
                                    new PointF(cx, box.Bottom - inset),
                                    new PointF(box.Left + inset, cy)
                                });
                        }
                        break;

                    case Icon.DashSolid:
                    case Icon.DashSquareDot:
                    case Icon.DashRoundDot:
                    case Icon.DashDash:
                    case Icon.DashDashDot:
                    case Icon.DashLongDash:
                    case Icon.DashLongDashDot:
                    case Icon.DashLongDashDotDot:
                        DrawDash(g, icon, box, ink, cy);
                        break;

                    case Icon.ArrowNone:
                        g.DrawLine(pen, box.Left, cy, box.Right, cy);
                        break;
                    case Icon.ArrowTriangle:
                    case Icon.ArrowOpen:
                    case Icon.ArrowStealth:
                    case Icon.ArrowDiamond:
                    case Icon.ArrowOval:
                        DrawArrowhead(g, icon, box, ink, cy, pen, brush);
                        break;

                    case Icon.ArrowSmall:
                    case Icon.ArrowMedium:
                    case Icon.ArrowLarge:
                    {
                        float scale = icon == Icon.ArrowSmall ? 0.45f : icon == Icon.ArrowMedium ? 0.7f : 1f;
                        g.DrawLine(pen, box.Left, cy, box.Right - 2, cy);
                        float h = 5f * scale, w = 6f * scale;
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(box.Right, cy),
                            new PointF(box.Right - w, cy - h),
                            new PointF(box.Right - w, cy + h)
                        });
                        break;
                    }

                    case Icon.AlignLefts:
                    case Icon.AlignCenters:
                    case Icon.AlignRights:
                    case Icon.AlignTops:
                    case Icon.AlignMiddles:
                    case Icon.AlignBottoms:
                    case Icon.DistributeHorizontally:
                    case Icon.DistributeVertically:
                        DrawAlign(g, icon, box, ink, pen, brush, faint);
                        break;

                    case Icon.TextLeft:
                    case Icon.TextCenter:
                    case Icon.TextRight:
                    case Icon.TextJustify:
                    case Icon.TextDistributed:
                        DrawTextAlign(g, icon, box, brush);
                        break;

                    case Icon.TextTop:
                    case Icon.TextMiddle:
                    case Icon.TextBottom:
                    {
                        // These three take the WHOLE cell. Inset like every other icon
                        // they come out a twelve-pixel square, and a block of text inside
                        // that leaves two or three pixels of slack whichever end it is at
                        // -- so top, middle and bottom all look identical. Rendering them
                        // side by side is the only way this shows up.
                        Rectangle frame = cell;
                        frame.Inflate(-2, -2);
                        g.DrawRectangle(thin, frame);

                        // And TWO lines of text, not three: three fill the box and leave
                        // nothing to be at one end OF.
                        int top = icon == Icon.TextTop ? frame.Top + 2
                                : icon == Icon.TextMiddle ? frame.Top + (frame.Height - 6) / 2
                                : frame.Bottom - 8;
                        for (int i = 0; i < 2; i++)
                            g.FillRectangle(brush, frame.Left + 3, top + i * 4,
                                            i == 1 ? frame.Width / 2 : frame.Width - 6, 2f);
                        break;
                    }

                    case Icon.Bold:
                    case Icon.Italic:
                    case Icon.Underline:
                    case Icon.Strikethrough:
                    case Icon.AllCaps:
                    case Icon.SmallCaps:
                        DrawLetter(g, icon, cell, ink);
                        break;

                    case Icon.TextShadow:
                    {
                        // The letter twice: a soft copy behind and the real one in front,
                        // both centered the same way B and I are.
                        var where = new RectangleF(cell.Left - 1.5f, cell.Top - 1.5f,
                                                   cell.Width, cell.Height);
                        using (var ghost = new SolidBrush(Color.FromArgb(95, ink)))
                            CenterText(g, "A", LetterFont,
                                       new RectangleF(where.X + 3f, where.Y + 3f,
                                                      where.Width, where.Height), ghost);
                        CenterText(g, "A", LetterFont, where, brush);
                        break;
                    }

                    case Icon.FontLarger:
                    case Icon.FontSmaller:
                    {
                        // The A says "font" and the ARROW says which button this is, so the
                        // arrow gets the room: a big A beside a small triangle made the two
                        // buttons nearly identical at a glance.
                        CenterText(g, "A", SmallLetterFont,
                                   new RectangleF(cell.Left + 1f, cell.Top, 10f, cell.Height), brush);
                        float ax = cell.Right - 7f, ay = cell.Top + cell.Height / 2f;
                        if (icon == Icon.FontLarger)
                            g.FillPolygon(brush, new[] { new PointF(ax, ay - 5.5f),
                                new PointF(ax - 4.5f, ay + 3.5f), new PointF(ax + 4.5f, ay + 3.5f) });
                        else
                            g.FillPolygon(brush, new[] { new PointF(ax, ay + 5.5f),
                                new PointF(ax - 4.5f, ay - 3.5f), new PointF(ax + 4.5f, ay - 3.5f) });
                        break;
                    }

                    case Icon.Bullets:
                    case Icon.Numbering:
                    {
                        for (int i = 0; i < 3; i++)
                        {
                            float y = box.Top + 2 + i * 5;
                            if (icon == Icon.Bullets) g.FillEllipse(brush, box.Left, y, 3f, 3f);
                            else g.DrawString((i + 1).ToString(), TinyFont, brush, box.Left - 2f, y - 4f);
                            g.FillRectangle(brush, box.Left + 6, y, box.Width - 6, 2f);
                        }
                        break;
                    }

                    case Icon.Outdent:
                    case Icon.Indent:
                    {
                        for (int i = 0; i < 3; i++)
                        {
                            float y = box.Top + 2 + i * 5;
                            int left = i == 1 ? box.Left + 7 : box.Left + 1;
                            g.FillRectangle(brush, left, y, box.Right - left, 2f);
                        }
                        float tx = icon == Icon.Indent ? box.Left + 1f : box.Left + 5f;
                        float dir = icon == Icon.Indent ? 1f : -1f;
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(tx + dir * 4f, cy),
                            new PointF(tx, cy - 3f),
                            new PointF(tx, cy + 3f)
                        });
                        break;
                    }

                    case Icon.PickUpTool:
                    {
                        // THE OWNER'S OWN MOCKUP, 2026-12-04: a pipette standing upright --
                        // a big round bulb, a collar, and a tube tapering to a tip, with
                        // what has been picked up sitting in the bottom of the tube.
                        //
                        // It replaced an arrow lifting off a bar, which said "take this
                        // off that" and never said WHAT was taken. A pipette does: the
                        // thing it holds is visible in it.
                        //
                        // EVERY NUMBER IS A FRACTION OF THE BOX, unlike most of the glyphs
                        // in this file, because these four are drawn at 150% of an ordinary
                        // cell (see PainterSection) and the usual hard-coded pixel sizes
                        // are what makes a drawing come out as a pinstripe when it is
                        // scaled up -- see IconStrip.PixelsHigh for where that was learnt.
                        // MEASURED AGAINST THE RENDER, not reasoned about: the first cut
                        // gave the bulb 0.26 of the width and 0.09 to the collar, which
                        // left the tube 36% of the height with its taper eating most of
                        // that -- so what was picked up showed as a speck in the tip.
                        float pw = box.Width, ph = box.Height;
                        float bulb = pw * 0.22f;
                        float bulbCy = box.Top + bulb + ph * 0.02f;
                        g.DrawEllipse(pen, cx - bulb, bulbCy - bulb, bulb * 2f, bulb * 2f);

                        float collarW = pw * 0.30f, collarH = ph * 0.07f;
                        float collarTop = bulbCy + bulb - ph * 0.02f;
                        var collar = new RectangleF(cx - collarW / 2f, collarTop,
                                                    collarW, collarH);

                        float tubeW = pw * 0.24f;
                        float tubeTop = collar.Bottom;
                        float tip = box.Bottom - ph * 0.02f;
                        float taper = ph * 0.13f;

                        // The tube: straight sides, then a short taper to a blunt tip, so
                        // it reads as a dropper rather than as a nail.
                        using (var tube = new GraphicsPath())
                        {
                            tube.AddLines(new[]
                            {
                                new PointF(cx - tubeW / 2f, tubeTop),
                                new PointF(cx - tubeW / 2f, tip - taper),
                                new PointF(cx - tubeW * 0.18f, tip),
                                new PointF(cx + tubeW * 0.18f, tip),
                                new PointF(cx + tubeW / 2f, tip - taper),
                                new PointF(cx + tubeW / 2f, tubeTop)
                            });
                            tube.CloseFigure();

                            // WHAT WAS PICKED UP, SITTING IN THE TUBE. Clipped to the tube
                            // rather than drawn as its own shape: the paint then takes the
                            // taper for free and cannot drift away from the outline when
                            // the cell size changes.
                            if (theme != null && ink != theme.FieldBorder)
                            {
                                GraphicsState held = g.Save();
                                g.SetClip(tube, CombineMode.Intersect);
                                using (var paint = new SolidBrush(theme.Paint))
                                    g.FillRectangle(paint, box.Left, tubeTop + (tip - tubeTop) * 0.38f,
                                                    box.Width, box.Bottom - tubeTop);
                                g.Restore(held);
                            }

                            g.DrawPath(pen, tube);
                        }

                        g.FillRectangle(brush, collar);
                        break;
                    }

                    case Icon.SwapObjects:
                    {
                        // THE OWNER'S OWN MOCKUP, 2026-12-04: a circle and a triangle, with
                        // a curved arrow running each way between them.
                        //
                        // Two straight opposed arrows were here before, which is the
                        // universal "exchange" mark and says nothing about WHAT is
                        // exchanged. PowerSwap works on exactly two shapes, so drawing two
                        // different shapes is the whole statement: these two, each becoming
                        // where the other was.
                        float sw = box.Width, sh = box.Height;
                        float ring = sw * 0.17f;
                        float ringCx = box.Left + ring + sw * 0.03f;
                        float ringCy = box.Bottom - ring - sh * 0.03f;
                        g.DrawEllipse(pen, ringCx - ring, ringCy - ring, ring * 2f, ring * 2f);

                        float triHalf = sw * 0.17f;
                        float triCx = box.Right - triHalf - sw * 0.03f;
                        float triTop = box.Top + sh * 0.04f;
                        float triFoot = triTop + triHalf * 1.9f;
                        g.DrawPolygon(pen, new[]
                        {
                            new PointF(triCx, triTop),
                            new PointF(triCx + triHalf, triFoot),
                            new PointF(triCx - triHalf, triFoot)
                        });

                        // The two arrows share one circle centred in the box, so they are
                        // mirror images of each other however big the cell is.
                        float turn = Math.Min(sw, sh) * 0.40f;
                        Color motion = theme != null && ink != theme.FieldBorder
                                       ? theme.Paint : ink;
                        using (var curve = new Pen(motion, Math.Max(1.5f, sw * 0.075f)))
                        using (var head = new SolidBrush(motion))
                        {
                            // BOTH ENDS OF BOTH ARROWS STAND CLEAR OF BOTH SHAPES (owner,
                            // 2026-12-04: "make sure neither end of either yellow arrow
                            // touches or overlaps the shapes"). Two sweeps were tried
                            // before this one -- 106 degrees ran each head straight through
                            // its target, and 96 still buried the lower head INSIDE the
                            // circle, which is the overlap he could see and the arithmetic
                            // could not, because nothing was measuring it.
                            //
                            // 72 DEGREES, CENTRED ON THE EMPTY CORNERS. The two shapes sit
                            // on the anti-diagonal, so the free room is the top-left corner
                            // (around 225 degrees) and the bottom-right (around 45), and
                            // 186+72 and 6+72 are centred on exactly those. The pair stays
                            // point-symmetric about the middle of the box, which is what
                            // makes them read as one movement rather than two marks.
                            //
                            // THE CIRCLE IS THE BINDING CONSTRAINT, not the triangle: a
                            // disc is the same width all the way round where a triangle is
                            // a point at the end the arrow arrives at. Keeping the sweeps
                            // equal therefore costs clearance at the triangle, and that is
                            // the right way round -- symmetry is visible and a wide margin
                            // is not. check-swap.ps1 measures both.
                            var orbit = new RectangleF(cx - turn, cy - turn, turn * 2f, turn * 2f);
                            g.DrawArc(curve, orbit, 186f, 72f);
                            g.DrawArc(curve, orbit, 6f, 72f);

                            // BIGGER HEADS, as asked. 0.13 of the box was a dart at the
                            // ordinary 22px cell; these are the four most-used tools and
                            // this one is drawn at 33.
                            ArcHead(g, head, cx, cy, turn, 258f, sw * 0.19f);
                            ArcHead(g, head, cx, cy, turn, 78f, sw * 0.19f);
                        }
                        break;
                    }

                    case Icon.PaintTool:
                    {
                        // THE OWNER'S OWN MOCKUP, 2026-12-04: a tin of paint seen face on --
                        // a handle, a body, the rim line across it, and paint inside at an
                        // angle.
                        //
                        // A DECORATOR'S BRUSH WAS HERE AND IT WAS THE WRONG WORD. A brush
                        // carries what it last touched; a tin is a supply you keep dipping
                        // into, which is what this button is -- one PowerPick fills it and
                        // it paints as many shapes as you like until the next pick. The
                        // sloping paint line is what says there is something in it.
                        float bw = box.Width * 0.72f;
                        float bh = box.Height * 0.54f;
                        float left = cx - bw / 2f;
                        float top = box.Bottom - bh;

                        float handleW = box.Width * 0.24f;
                        g.DrawRectangle(pen, cx - handleW / 2f, box.Top + box.Height * 0.02f,
                                        handleW, top - box.Top - box.Height * 0.02f);

                        float rim = top + bh * 0.30f;

                        // PAINT IN THE TIN, at a slight angle so it reads as liquid rather
                        // than as a second box. Drawn before the outline, so the outline
                        // closes over it.
                        if (theme != null && ink != theme.FieldBorder)
                            using (var fill = new SolidBrush(theme.Paint))
                                g.FillPolygon(fill, new[]
                                {
                                    new PointF(left + 0.7f, rim + bh * 0.26f),
                                    new PointF(left + bw - 0.7f, rim + bh * 0.08f),
                                    new PointF(left + bw - 0.7f, box.Bottom - 0.7f),
                                    new PointF(left + 0.7f, box.Bottom - 0.7f)
                                });

                        g.DrawRectangle(pen, left, top, bw, bh);
                        g.DrawLine(pen, left, rim, left + bw, rim);
                        break;
                    }

                    case Icon.PasteInPlace:
                    {
                        // THE OWNER'S OWN MOCKUP, 2026-12-04: a clipboard with its clip, and
                        // a target ring with a cross through it sitting on the page.
                        //
                        // The clipboard is the clipboard and the ring is the "in place":
                        // this paste lands on a mark rather than nudged twelve points down
                        // and to the right. The ring is drawn in the paint colour, which is
                        // what the three other buttons in this row use for the part that
                        // moves -- so the four read as one set.
                        float bw = box.Width * 0.72f;
                        var board = new RectangleF(cx - bw / 2f, box.Top + box.Height * 0.10f,
                                                   bw, box.Height * 0.88f);
                        g.DrawRectangle(pen, board.X, board.Y, board.Width, board.Height);

                        float clipW = box.Width * 0.30f, clipH = box.Height * 0.13f;
                        g.FillRectangle(brush, cx - clipW / 2f, board.Y - clipH / 2f,
                                        clipW, clipH);

                        float ring = board.Width * 0.30f;
                        float ringCy = board.Y + board.Height * 0.58f;
                        Color mark = theme != null && ink != theme.FieldBorder
                                     ? theme.Paint : ink;
                        using (var aim = new Pen(mark, 1.4f))
                        {
                            g.DrawEllipse(aim, cx - ring, ringCy - ring, ring * 2f, ring * 2f);
                            g.DrawLine(aim, cx - ring, ringCy, cx + ring, ringCy);
                            g.DrawLine(aim, cx, ringCy - ring, cx, ringCy + ring);
                        }
                        break;
                    }

                    case Icon.Eyedropper:
                    {
                        // Drawn UPRIGHT and then turned 45 degrees, so the bulb, the barrel
                        // and the tip stay on one axis whatever size the cell is. Three
                        // separate diagonal strokes never lined up, which is what made the
                        // old one read as a scribble rather than a dropper.
                        GraphicsState state = g.Save();
                        g.TranslateTransform(cx, cy);
                        g.RotateTransform(45f);

                        // Measured against the drawn result, not guessed: the bulb has to
                        // be nearly THREE times the barrel's width or the whole thing reads
                        // as a torch, and the tip needs a long taper or it disappears. The
                        // full cell is used rather than the usual inset, because a pipette
                        // is all length and there is none to spare at this size.
                        float len = cell.Height * 0.42f;
                        g.FillEllipse(brush, -3.6f, -len, 7.2f, 6f);                     // bulb
                        g.FillRectangle(brush, -3.6f, -len + 3f, 7.2f, 3f);              // its collar
                        g.FillRectangle(brush, -1.3f, -len + 6f, 2.6f, 2f * len - 11f);  // barrel
                        g.FillPolygon(brush, new[]                                       // tip
                        {
                            new PointF(0f, len),
                            new PointF(-1.3f, len - 5f),
                            new PointF(1.3f, len - 5f)
                        });
                        g.Restore(state);
                        break;
                    }

                    case Icon.NoColor:
                    {
                        // The universal "none": a ring with a stroke through it. Used to
                        // clear a fill or a line, where a color swatch cannot say "nothing".
                        var ring = new RectangleF(box.Left + 0.8f, box.Top + 0.8f,
                                                  box.Width - 1.6f, box.Height - 1.6f);
                        using (var wide = new Pen(ink, 1.7f))
                        {
                            g.DrawEllipse(wide, ring);
                            float rx = ring.Width / 2f, ry = ring.Height / 2f;
                            float mx = ring.Left + rx, my = ring.Top + ry;
                            const float Cos45 = 0.7071f;
                            g.DrawLine(wide, mx - rx * Cos45, my + ry * Cos45,
                                             mx + rx * Cos45, my - ry * Cos45);
                        }
                        break;
                    }

                    case Icon.RotateRight:
                    case Icon.RotateLeft:
                    {
                        // Only the TOP half of the circle is drawn: a full ring with one
                        // arrowhead reads as a refresh icon, the half-arc reads as a turn.
                        bool right = icon == Icon.RotateRight;
                        var ring = new RectangleF(box.Left + 1f, box.Top + 2f,
                                                  box.Width - 2f, box.Height - 2f);
                        using (var wide = new Pen(ink, 1.6f))
                            g.DrawArc(wide, ring.X, ring.Y, ring.Width, ring.Height,
                                      right ? 180f : 0f, right ? 175f : -175f);
                        float hx = right ? ring.Right : ring.Left;
                        float hy = ring.Top + ring.Height / 2f;
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(hx, hy + 4.5f),
                            new PointF(hx - 3.4f, hy - 1.2f),
                            new PointF(hx + 3.4f, hy - 1.2f)
                        });
                        break;
                    }

                    case Icon.FlipHorizontal:
                    case Icon.FlipVertical:
                    {
                        // Two mirrored triangles either side of the axis they turn about,
                        // the far one faint so the picture says which way the flip goes.
                        bool horizontal = icon == Icon.FlipHorizontal;
                        using (var dash = new Pen(ink, 1f) { DashStyle = DashStyle.Dash })
                            if (horizontal) g.DrawLine(dash, cx, box.Top - 1, cx, box.Bottom + 1);
                            else g.DrawLine(dash, box.Left - 1, cy, box.Right + 1, cy);

                        if (horizontal)
                        {
                            g.FillPolygon(brush, new[] { new PointF(cx - 2.5f, box.Top + 1f),
                                new PointF(cx - 2.5f, box.Bottom - 1f), new PointF(box.Left, cy) });
                            g.FillPolygon(faint, new[] { new PointF(cx + 2.5f, box.Top + 1f),
                                new PointF(cx + 2.5f, box.Bottom - 1f), new PointF(box.Right, cy) });
                        }
                        else
                        {
                            g.FillPolygon(brush, new[] { new PointF(box.Left + 1f, cy - 2.5f),
                                new PointF(box.Right - 1f, cy - 2.5f), new PointF(cx, box.Top) });
                            g.FillPolygon(faint, new[] { new PointF(box.Left + 1f, cy + 2.5f),
                                new PointF(box.Right - 1f, cy + 2.5f), new PointF(cx, box.Bottom) });
                        }
                        break;
                    }

                    case Icon.Eye:
                    case Icon.EyeOff:
                    {
                        // An almond with a pupil. The hidden one is the same outline with a
                        // stroke through it, rather than a different drawing, so the column
                        // reads as one control in two states.
                        using (var path = new GraphicsPath())
                        {
                            float w = box.Width / 2f, h = box.Height * 0.32f;
                            path.AddBezier(cx - w, cy, cx - w / 2f, cy - h, cx + w / 2f, cy - h, cx + w, cy);
                            path.AddBezier(cx + w, cy, cx + w / 2f, cy + h, cx - w / 2f, cy + h, cx - w, cy);
                            g.DrawPath(icon == Icon.Eye ? pen : thin, path);
                        }
                        if (icon == Icon.Eye) g.FillEllipse(brush, cx - 2.4f, cy - 2.4f, 4.8f, 4.8f);
                        else
                        {
                            g.DrawEllipse(thin, cx - 2.4f, cy - 2.4f, 4.8f, 4.8f);
                            using (var wide = new Pen(ink, 1.6f))
                                g.DrawLine(wide, box.Left, box.Bottom, box.Right, box.Top);
                        }
                        break;
                    }

                    case Icon.Locked:
                    case Icon.Unlocked:
                    {
                        // A padlock. The open one lifts its shackle and tips it to the
                        // side, which is the difference people actually see at this size.
                        var body = new RectangleF(cx - 5f, cy - 1f, 10f, box.Bottom - cy);
                        float top = box.Top + 1.5f;
                        using (var shackle = new GraphicsPath())
                        {
                            if (icon == Icon.Locked)
                                shackle.AddArc(cx - 3.4f, top, 6.8f, 7.6f, 180f, 180f);
                            else
                                shackle.AddArc(cx - 7.4f, top - 1f, 6.8f, 7.6f, 180f, 180f);
                            g.DrawPath(pen, shackle);
                        }
                        if (icon == Icon.Locked)
                        {
                            g.DrawLine(pen, cx - 3.4f, top + 3.8f, cx - 3.4f, body.Top);
                            g.DrawLine(pen, cx + 3.4f, top + 3.8f, cx + 3.4f, body.Top);
                        }
                        else g.DrawLine(pen, cx - 7.4f, top + 2.8f, cx - 7.4f, body.Top);
                        g.FillRectangle(brush, body);
                        break;
                    }

                    case Icon.CollapseAll:
                    case Icon.ExpandAll:
                    {
                        // Chevrons pointing at each other, or away: the shape of the thing
                        // happening to the list rather than a plus and a minus.
                        // The GAP is the picture: expanding opens a space between the
                        // rows, collapsing closes it. It was the wrong way round.
                        bool open = icon == Icon.ExpandAll;
                        float gap = open ? 4f : 1.5f;
                        using (var wide = new Pen(ink, 1.6f))
                        {
                            g.DrawLines(wide, new[] { new PointF(cx - 4f, cy - gap - (open ? 0f : 3f)),
                                new PointF(cx, cy - gap - (open ? 3f : 0f)), new PointF(cx + 4f, cy - gap - (open ? 0f : 3f)) });
                            g.DrawLines(wide, new[] { new PointF(cx - 4f, cy + gap + (open ? 0f : 3f)),
                                new PointF(cx, cy + gap + (open ? 3f : 0f)), new PointF(cx + 4f, cy + gap + (open ? 0f : 3f)) });
                        }
                        break;
                    }

                    case Icon.ObjShape:
                        g.DrawRectangle(pen, box.Left + 1, box.Top + 3, box.Width - 2, box.Height - 6);
                        break;

                    case Icon.ObjGroup:
                    {
                        // Two overlapping rectangles, the back one dashed, which is how a
                        // group reads: more than one thing held together.
                        using (var dash = new Pen(ink, 1f) { DashStyle = DashStyle.Dot })
                            g.DrawRectangle(dash, box.Left, box.Top + 1, box.Width - 5, box.Height - 6);
                        g.DrawRectangle(pen, box.Left + 4, box.Top + 5, box.Width - 5, box.Height - 6);
                        break;
                    }

                    case Icon.ObjText:
                    case Icon.ObjPlaceholder:
                    {
                        if (icon == Icon.ObjPlaceholder)
                            using (var dash = new Pen(ink, 1f) { DashStyle = DashStyle.Dash })
                                g.DrawRectangle(dash, box.Left, box.Top + 2, box.Width - 1, box.Height - 5);
                        // A serif A reads as text at any size; three bars read as a list.
                        CenterText(g, "A", SmallLetterFont,
                                   new RectangleF(box.Left, box.Top, box.Width, box.Height), brush);
                        break;
                    }

                    case Icon.ObjPicture:
                    {
                        var frame2 = new Rectangle(box.Left, box.Top + 2, box.Width - 1, box.Height - 5);
                        g.DrawRectangle(pen, frame2);
                        g.FillEllipse(brush, frame2.Left + 2.5f, frame2.Top + 2.5f, 3f, 3f);
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(frame2.Left + 1f, frame2.Bottom - 1f),
                            new PointF(frame2.Left + frame2.Width * 0.45f, frame2.Top + frame2.Height * 0.35f),
                            new PointF(frame2.Right - 1f, frame2.Bottom - 1f)
                        });
                        break;
                    }

                    case Icon.ObjChart:
                    {
                        float baseY = box.Bottom - 2f;
                        g.DrawLine(pen, box.Left + 1, box.Top + 2, box.Left + 1, baseY);
                        g.DrawLine(pen, box.Left + 1, baseY, box.Right, baseY);
                        g.FillRectangle(brush, box.Left + 3.5f, baseY - 4f, 3f, 4f);
                        g.FillRectangle(brush, box.Left + 8f, baseY - 8f, 3f, 8f);
                        g.FillRectangle(brush, box.Left + 12.5f, baseY - 6f, 3f, 6f);
                        break;
                    }

                    case Icon.ObjTable:
                    {
                        var frame3 = new Rectangle(box.Left, box.Top + 2, box.Width - 1, box.Height - 5);
                        g.DrawRectangle(pen, frame3);
                        g.DrawLine(thin, frame3.Left, frame3.Top + frame3.Height / 2, frame3.Right, frame3.Top + frame3.Height / 2);
                        g.DrawLine(thin, frame3.Left + frame3.Width / 2, frame3.Top, frame3.Left + frame3.Width / 2, frame3.Bottom);
                        break;
                    }

                    case Icon.ObjMedia:
                    {
                        var frame4 = new Rectangle(box.Left, box.Top + 2, box.Width - 1, box.Height - 5);
                        g.DrawRectangle(pen, frame4);
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(frame4.Left + frame4.Width * 0.36f, frame4.Top + 3f),
                            new PointF(frame4.Right - 4f, cy),
                            new PointF(frame4.Left + frame4.Width * 0.36f, frame4.Bottom - 3f)
                        });
                        break;
                    }

                    case Icon.ObjLine:
                        using (var wide = new Pen(ink, 1.6f))
                            g.DrawLine(wide, box.Left, box.Bottom - 2, box.Right, box.Top + 2);
                        break;

                    case Icon.ObjSmartArt:
                    {
                        g.DrawRectangle(thin, cx - 3, box.Top + 1, 6, 4);
                        g.DrawRectangle(thin, box.Left, box.Bottom - 6, 6, 4);
                        g.DrawRectangle(thin, box.Right - 6, box.Bottom - 6, 6, 4);
                        g.DrawLine(thin, cx, box.Top + 5, cx, cy + 1);
                        g.DrawLine(thin, box.Left + 3, cy + 1, box.Right - 3, cy + 1);
                        g.DrawLine(thin, box.Left + 3, cy + 1, box.Left + 3, box.Bottom - 6);
                        g.DrawLine(thin, box.Right - 3, cy + 1, box.Right - 3, box.Bottom - 6);
                        break;
                    }

                    case Icon.FillSolid:
                        g.FillRectangle(brush, box.Left + 1, box.Top + 1,
                                        box.Width - 2, box.Height - 2);
                        break;

                    case Icon.ShapeLine:
                        using (var wide = new Pen(ink, 1.6f))
                            g.DrawLine(wide, box.Left + 1, box.Bottom - 1, box.Right - 1, box.Top + 1);
                        break;

                    case Icon.ShapeCurve:
                        using (var wide = new Pen(ink, 1.5f))
                            g.DrawBezier(wide, box.Left, box.Bottom - 1, box.Left, box.Top,
                                               box.Right, box.Bottom, box.Right, box.Top + 1);
                        break;

                    case Icon.ShapeOval:
                        using (var wide = new Pen(ink, 1.4f))
                            g.DrawEllipse(wide, box.Left + 0.5f, box.Top + 1.5f,
                                          box.Width - 1f, box.Height - 3f);
                        break;

                    case Icon.ShapeRounded:
                    {
                        // THE RADIUS SCALES, and it has to. A fixed 4f was fine in the
                        // 26px Shapes strip and turned into a stadium in the Selection
                        // pane, whose icon cell is 20px: the box there is 12x8, so
                        // corners of 4 ate the whole height and a rounded rectangle was
                        // indistinguishable from an oval one row below it. Same outline
                        // box as ShapeOval, so the two are drawn to be compared.
                        var r = new RectangleF(box.Left + 0.5f, box.Top + 1.5f,
                                               box.Width - 1f, box.Height - 3f);
                        float radius = Math.Max(1.4f, Math.Min(r.Width, r.Height) * 0.26f);
                        using (var wide = new Pen(ink, 1.4f))
                        using (var rounded = RoundedRect(r, radius))
                            g.DrawPath(wide, rounded);
                        break;
                    }

                    case Icon.ShapeRect:
                        // THE SAME OUTLINE BOX AS ShapeOval AND ShapeRounded, so the three
                        // read as one family and the only difference between the rounded
                        // one and this is the corner -- which is the only difference
                        // between the shapes.
                        using (var wide = new Pen(ink, 1.4f))
                            g.DrawRectangle(wide, box.Left, box.Top + 1,
                                            box.Width - 1, box.Height - 3);
                        break;

                    case Icon.ShapeTextBox:
                    {
                        // A box with text in it. LINES RATHER THAN A LETTER: at the 20px
                        // cell the Selection pane uses, the box is 12x8 and a glyph inside
                        // it is a smudge -- two rules read as writing at every size, which
                        // is how Office draws its own Text Box.
                        var frame = new Rectangle(box.Left, box.Top + 1,
                                                  box.Width - 1, box.Height - 3);
                        using (var wide = new Pen(ink, 1.3f))
                            g.DrawRectangle(wide, frame);
                        float inset = Math.Max(1.5f, frame.Width * 0.18f);
                        float first = frame.Top + frame.Height * 0.34f;
                        float second = frame.Top + frame.Height * 0.64f;
                        g.FillRectangle(brush, frame.Left + inset, first,
                                        frame.Width - inset * 2f, 1.2f);
                        g.FillRectangle(brush, frame.Left + inset, second,
                                        (frame.Width - inset * 2f) * 0.6f, 1.2f);
                        break;
                    }

                    case Icon.ShapeFreeform:
                    {
                        // Straight runs and one curved one, which is exactly what the
                        // freeform tool draws depending on whether you click or drag.
                        using (var wide = new Pen(ink, 1.4f))
                        using (var path = new GraphicsPath())
                        {
                            path.AddLine(box.Left, box.Bottom - 1, box.Left + 2, box.Top + 2);
                            path.AddLine(box.Left + 2, box.Top + 2, cx + 1, cy - 2);
                            path.AddBezier(cx + 1, cy - 2, box.Right, box.Top,
                                           box.Right, box.Bottom, box.Left, box.Bottom - 1);
                            g.DrawPath(wide, path);
                        }
                        break;
                    }

                    case Icon.TextToShape:
                    {
                        // A letter with edit handles on it: the text IS the outline now.
                        CenterText(g, "A", SmallLetterFont,
                                   new RectangleF(box.Left - 1f, box.Top, box.Width, box.Height),
                                   brush);
                        foreach (PointF at in new[]
                                 {
                                     new PointF(box.Left + 1f, box.Bottom - 1f),
                                     new PointF(cx - 1f, box.Top + 1f),
                                     new PointF(box.Right - 2f, box.Bottom - 1f)
                                 })
                            g.FillRectangle(brush, at.X - 1.5f, at.Y - 1.5f, 3f, 3f);
                        break;
                    }

                    case Icon.MorphPrefix:
                        // Literally the two characters the feature writes. Any drawing
                        // would be a metaphor for a string, and the string is short
                        // enough to just show.
                        CenterText(g, "!!", SmallLetterFont,
                                   new RectangleF(box.Left, box.Top, box.Width, box.Height),
                                   brush);
                        break;

                    case Icon.BoxSelect:
                    {
                        // A dashed marquee with a pointer inside it: the rectangle you
                        // drag, and the thing you drag it with.
                        using (var dash = new Pen(ink, 1f) { DashStyle = DashStyle.Dash })
                            g.DrawRectangle(dash, box.Left, box.Top + 1f,
                                            box.Width - 1f, box.Height - 3f);
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(cx - 2.5f, cy - 4f),
                            new PointF(cx - 2.5f, cy + 4.5f),
                            new PointF(cx - 0.2f, cy + 1.8f),
                            new PointF(cx + 1.6f, cy + 5f),
                            new PointF(cx + 3.2f, cy + 4.2f),
                            new PointF(cx + 1.5f, cy + 1.2f),
                            new PointF(cx + 4f, cy + 0.6f)
                        });
                        break;
                    }

                    case Icon.SymmetryVertical:
                    case Icon.SymmetryHorizontal:
                    {
                        // Two arrows pushing away from a dashed mirror line. The dashes
                        // are the whole idea: a solid line between two arrows reads as a
                        // measurement, a dashed one reads as an axis things reflect in.
                        bool downUp = icon == Icon.SymmetryVertical;
                        const float head = 3.2f;
                        using (var dash = new Pen(ink, 1f) { DashStyle = DashStyle.Dash })
                        {
                            if (downUp) g.DrawLine(dash, box.Left, cy, box.Right, cy);
                            else g.DrawLine(dash, cx, box.Top, cx, box.Bottom);
                        }

                        if (downUp)
                        {
                            g.FillPolygon(brush, new[] { new PointF(cx, box.Top),
                                new PointF(cx - head, box.Top + head),
                                new PointF(cx + head, box.Top + head) });
                            g.DrawLine(pen, cx, box.Top + head, cx, cy - 2f);
                            g.FillPolygon(brush, new[] { new PointF(cx, box.Bottom),
                                new PointF(cx - head, box.Bottom - head),
                                new PointF(cx + head, box.Bottom - head) });
                            g.DrawLine(pen, cx, box.Bottom - head, cx, cy + 2f);
                        }
                        else
                        {
                            g.FillPolygon(brush, new[] { new PointF(box.Left, cy),
                                new PointF(box.Left + head, cy - head),
                                new PointF(box.Left + head, cy + head) });
                            g.DrawLine(pen, box.Left + head, cy, cx - 2f, cy);
                            g.FillPolygon(brush, new[] { new PointF(box.Right, cy),
                                new PointF(box.Right - head, cy - head),
                                new PointF(box.Right - head, cy + head) });
                            g.DrawLine(pen, box.Right - head, cy, cx + 2f, cy);
                        }
                        break;
                    }

                    case Icon.SymmetryAll:
                    {
                        // Four corner brackets: all four sides at once, and nothing in
                        // the middle, so it does not collide with the arrow pair above.
                        const float arm = 4f;
                        g.DrawLine(pen, box.Left, box.Top, box.Left + arm, box.Top);
                        g.DrawLine(pen, box.Left, box.Top, box.Left, box.Top + arm);
                        g.DrawLine(pen, box.Right, box.Top, box.Right - arm, box.Top);
                        g.DrawLine(pen, box.Right, box.Top, box.Right, box.Top + arm);
                        g.DrawLine(pen, box.Left, box.Bottom, box.Left + arm, box.Bottom);
                        g.DrawLine(pen, box.Left, box.Bottom, box.Left, box.Bottom - arm);
                        g.DrawLine(pen, box.Right, box.Bottom, box.Right - arm, box.Bottom);
                        g.DrawLine(pen, box.Right, box.Bottom, box.Right, box.Bottom - arm);
                        break;
                    }

                    case Icon.MarginZero:
                        // The number it writes. Anything else would be a metaphor for
                        // "zero", and zero already has a character.
                        CenterText(g, "0", SmallLetterFont,
                                   new RectangleF(box.Left, box.Top, box.Width, box.Height),
                                   brush);
                        break;

                    case Icon.BookmarkAdd:
                    case Icon.BookmarkRemove:
                    {
                        // A pennant with a notched foot, which is what a bookmark looks
                        // like everywhere, and a plus or a minus beside it.
                        float left = box.Left + 1f, right = cx + 0.5f;
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(left, box.Top), new PointF(right, box.Top),
                            new PointF(right, box.Bottom), new PointF((left + right) / 2f, box.Bottom - 3.5f),
                            new PointF(left, box.Bottom)
                        });
                        float sx = box.Right - 3f, sy = box.Bottom - 3f;
                        g.DrawLine(pen, sx - 3f, sy, sx + 3f, sy);
                        if (icon == Icon.BookmarkAdd) g.DrawLine(pen, sx, sy - 3f, sx, sy + 3f);
                        break;
                    }

                    case Icon.SpotlightAim:
                    {
                        // A rounded rectangle with corner marks around it: the shape being
                        // AIMED, not the finished overlay. Deliberately the outline only --
                        // the filled version below is the other button, and two filled
                        // rectangles would be one picture used twice.
                        var hole = new RectangleF(box.Left + 3.5f, box.Top + 4.5f,
                                                  box.Width - 7f, box.Height - 9f);
                        using (GraphicsPath round = RoundedRect(hole, 2.6f))
                            g.DrawPath(pen, round);

                        const float arm = 3f;
                        float l = box.Left, r = box.Right, t = box.Top, b = box.Bottom;
                        g.DrawLine(thin, l, t, l + arm, t);     g.DrawLine(thin, l, t, l, t + arm);
                        g.DrawLine(thin, r, t, r - arm, t);     g.DrawLine(thin, r, t, r, t + arm);
                        g.DrawLine(thin, l, b, l + arm, b);     g.DrawLine(thin, l, b, l, b - arm);
                        g.DrawLine(thin, r, b, r - arm, b);     g.DrawLine(thin, r, b, r, b - arm);
                        break;
                    }

                    case Icon.SpotlightMake:
                    {
                        // The spotlight itself: a dark sheet with a hole cut in it. Drawn
                        // the way the shape is BUILT -- fill the sheet, then take the
                        // rounded rectangle out of it -- so the button shows the result.
                        var sheet = new RectangleF(box.Left, box.Top + 1f,
                                                   box.Width, box.Height - 2f);
                        var hole = new RectangleF(box.Left + 3.5f, box.Top + 4.5f,
                                                  box.Width - 7f, box.Height - 9f);
                        using (var sheetPath = new GraphicsPath())
                        using (GraphicsPath round = RoundedRect(hole, 2.6f))
                        {
                            sheetPath.AddRectangle(sheet);
                            sheetPath.AddPath(round, false);
                            // Alternate winding is what makes the inner subpath a HOLE
                            // rather than a second filled island. Same two-subpath trick
                            // the real shape uses in its custGeom.
                            sheetPath.FillMode = FillMode.Alternate;
                            g.FillPath(faint, sheetPath);
                            g.DrawPath(thin, sheetPath);
                        }
                        break;
                    }

                    case Icon.SplitScenes:
                    case Icon.MergeScenes:
                    {
                        // Two blocks and the gap between them: pulling apart, or pushing
                        // together. The dashed line is where the cut is or was.
                        bool apart = icon == Icon.SplitScenes;
                        float h = box.Height * 0.5f, top = cy - h / 2f;
                        float inset = apart ? 0f : 2.5f;
                        g.FillRectangle(brush, box.Left + inset, top, box.Width * 0.34f, h);
                        g.FillRectangle(brush, box.Right - inset - box.Width * 0.34f, top,
                                        box.Width * 0.34f, h);
                        using (var dash = new Pen(ink, 1f) { DashStyle = DashStyle.Dot })
                            g.DrawLine(dash, cx, box.Top, cx, box.Bottom);
                        break;
                    }

                    case Icon.PosterFrame:
                    {
                        // A picture inside a frame: the still that stands in for the video.
                        g.DrawRectangle(pen, box.Left, box.Top + 1f, box.Width - 1f, box.Height - 3f);
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(box.Left + 2f, box.Bottom - 3f),
                            new PointF(cx - 1f, cy - 0.5f),
                            new PointF(box.Right - 2f, box.Bottom - 3f)
                        });
                        g.FillEllipse(brush, box.Right - 6f, box.Top + 3f, 3f, 3f);
                        break;
                    }

                    case Icon.EffectNone:
                        // An empty slide CROSSED OUT. Not a red circle: this is a choice in
                        // a row of choices, not a warning.
                        //
                        // TWO DIAGONALS, NOT ONE (owner's request, 2026-11-30). A single
                        // slash through a rectangle reads as a slide with a line drawn on
                        // it, and in a row where every other icon IS a drawing of what
                        // happens to the slide, that is one plausible reading too many. An
                        // X cannot be mistaken for content.
                        g.DrawRectangle(thin, box.Left, box.Top + 1f, box.Width - 1f, box.Height - 3f);
                        g.DrawLine(pen, box.Left + 1f, box.Bottom - 2f, box.Right - 1f, box.Top + 2f);
                        g.DrawLine(pen, box.Left + 1f, box.Top + 2f, box.Right - 1f, box.Bottom - 2f);
                        break;

                    case Icon.AspectRatio:
                    {
                        // A wide frame with a tall one sharing its top-left corner: the
                        // two shapes one ratio can turn into, which is the choice this
                        // button offers. The diagonal is the ratio itself.
                        var wide = new RectangleF(box.Left, box.Top + box.Height * 0.22f,
                                                  box.Width, box.Height * 0.56f);
                        var tall = new RectangleF(box.Left, box.Top,
                                                  box.Width * 0.52f, box.Height);
                        using (var ghost = new Pen(Color.FromArgb(110, ink), 1.2f))
                            g.DrawRectangle(ghost, tall.Left, tall.Top, tall.Width, tall.Height);
                        g.DrawRectangle(pen, wide.Left, wide.Top, wide.Width, wide.Height);
                        break;
                    }

                    case Icon.CropMarks:
                    {
                        // Two crop marks, the way every crop button anywhere draws them:
                        // an upside-down L and an L, overlapping.
                        float a = box.Width * 0.26f, b = box.Width * 0.74f;
                        g.DrawLine(pen, box.Left + a, box.Top, box.Left + a, box.Bottom - 2f);
                        g.DrawLine(pen, box.Left + a, box.Bottom - 2f, box.Right, box.Bottom - 2f);
                        g.DrawLine(pen, box.Left, box.Top + a, box.Left + b, box.Top + a);
                        g.DrawLine(pen, box.Left + b, box.Top + a, box.Left + b, box.Bottom);
                        break;
                    }

                    case Icon.Pan:
                    {
                        // A plus with an arrowhead on every end (owner, 2026-12-24: "like a
                        // typical Move icon"). OPEN heads, where PowerMove's pane icon has
                        // solid ones: the two are different features and would otherwise be
                        // the same drawing.
                        float reach = Math.Min(box.Width, box.Height) / 2f;
                        float barb = reach * 0.40f;
                        using (var line = new Pen(ink, Math.Max(1.4f, reach * 0.20f))
                               { StartCap = LineCap.Round, EndCap = LineCap.Round,
                                 LineJoin = LineJoin.Round })
                        {
                            for (int i = 0; i < 4; i++)
                            {
                                float dx = i == 0 ? 1f : i == 1 ? -1f : 0f;
                                float dy = i == 2 ? 1f : i == 3 ? -1f : 0f;
                                var tip = new PointF(cx + dx * reach, cy + dy * reach);
                                g.DrawLine(line, new PointF(cx, cy), tip);
                                g.DrawLines(line, new[]
                                {
                                    new PointF(tip.X - dx * barb - dy * barb, tip.Y - dy * barb - dx * barb),
                                    tip,
                                    new PointF(tip.X - dx * barb + dy * barb, tip.Y - dy * barb + dx * barb)
                                });
                            }
                        }
                        break;
                    }

                    case Icon.StopAdd:
                    case Icon.StopRemove:
                    {
                        // The handle under the gradient bar, with a plus or a minus beside it.
                        float w = box.Width * 0.46f, t = box.Top + 1f, b = box.Bottom - 1f;
                        g.DrawPolygon(pen, new[]
                        {
                            new PointF(box.Left + w / 2f, t),
                            new PointF(box.Left + w, t + box.Height * 0.32f),
                            new PointF(box.Left + w, b),
                            new PointF(box.Left, b),
                            new PointF(box.Left, t + box.Height * 0.32f)
                        });
                        float px = box.Left + box.Width * 0.80f, arm = box.Width * 0.20f;
                        using (var sign = new Pen(ink, 1.8f))
                        {
                            g.DrawLine(sign, px - arm, cy, px + arm, cy);
                            if (icon == Icon.StopAdd) g.DrawLine(sign, px, cy - arm, px, cy + arm);
                        }
                        break;
                    }

                    case Icon.PaneProperties:
                    case Icon.PaneLayers:
                    case Icon.PaneMove:
                    case Icon.PanePlay:
                    case Icon.PaneSwitch:
                        DrawPane(g, icon, box, pen, brush, faint);
                        break;

                    case Icon.AnimationPane:
                    {
                        // The Animation Pane itself: a list of timeline bars, each starting
                        // further in than the one above it, which is what that pane looks
                        // like at a glance and nothing else in this pane looks like.
                        float row = box.Height / 4.2f;
                        for (int i = 0; i < 3; i++)
                        {
                            float top = box.Top + 2f + i * (row + 2f);
                            float left = box.Left + i * (box.Width * 0.18f);
                            g.FillRectangle(i == 0 ? brush : faint,
                                            left, top, Math.Max(4f, box.Right - left - 1f), row);
                        }
                        break;
                    }

                    case Icon.Trash:
                    {
                        // A bin: lid, body, two ribs. Drawn rather than an X or a minus
                        // because this one DELETES an animation outright, and the row it
                        // sits on already uses a minus for "remove a bookmark", which is
                        // undoable and far less serious.
                        float w = box.Width * 0.62f;
                        float left = cx - w / 2f;
                        float lid = box.Top + 2.5f;
                        float body = lid + 2f;

                        g.DrawLine(pen, left - 1f, lid, left + w + 1f, lid);
                        g.DrawLine(thin, cx - 1.6f, box.Top + 0.6f, cx + 1.6f, box.Top + 0.6f);
                        g.DrawLine(thin, left + 1f, body, left + 1.8f, box.Bottom - 0.5f);
                        g.DrawLine(thin, left + w - 1f, body, left + w - 1.8f, box.Bottom - 0.5f);
                        g.DrawLine(thin, left + 1.8f, box.Bottom - 0.5f,
                                   left + w - 1.8f, box.Bottom - 0.5f);
                        g.DrawLine(thin, cx, body + 1.2f, cx, box.Bottom - 2f);
                        break;
                    }

                    case Icon.EffectMorph:
                    {
                        // A RECTANGLE BECOMING A CIRCLE, WITH AN ARROW BETWEEN THEM -- the
                        // owner's description (2026-11-30), replacing a version that drew
                        // the two shapes side by side with nothing between them. The arrow
                        // is what makes it a transformation rather than two shapes, and
                        // Morph is the one transition where that distinction IS the effect.
                        //
                        // THREE MARKS DO NOT FIT WHERE TWO DID, and the first attempt at
                        // this proved it: sizing each shape at 0.62 of the HEIGHT asks for
                        // 17px of content in a 14px box, so the rectangle and the circle
                        // overlapped and the arrow between them was suppressed for having
                        // nowhere to go. It rendered as one muddled blob. Caught by looking
                        // at it rather than by reasoning about it.
                        //
                        // So the width is what sizes them, not the height, and this icon
                        // borrows a little of the margin every other glyph keeps -- three
                        // marks in a row need the room, and there is no text beside them to
                        // crowd.
                        float span = box.Width + 4f;
                        float left = cx - span / 2f;
                        float d = Math.Min(box.Height * 0.74f, (span - 7f) / 2f);
                        float top = cy - d / 2f;

                        g.DrawRectangle(thin, left, top, d, d);
                        g.DrawEllipse(thin, left + span - d, top, d, d);

                        float from = left + d + 1.2f, to = left + span - d - 1.2f;
                        g.DrawLine(pen, from, cy, to - 1.2f, cy);
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(to, cy), new PointF(to - 2.4f, cy - 2.2f),
                            new PointF(to - 2.4f, cy + 2.2f)
                        });
                        break;
                    }

                    case Icon.EffectFade:
                    {
                        // Solid at one edge, gone at the other.
                        var area = new RectangleF(box.Left, box.Top + 1f, box.Width, box.Height - 2f);
                        using (var ramp = new LinearGradientBrush(
                                   new RectangleF(area.X - 1f, area.Y, area.Width + 2f, area.Height),
                                   ink, Color.FromArgb(0, ink), 0f))
                            g.FillRectangle(ramp, area);
                        break;
                    }

                    case Icon.EffectWipe:
                    {
                        // Half drawn, half not, with the edge mid-sweep.
                        g.DrawRectangle(thin, box.Left, box.Top + 1f, box.Width - 1f, box.Height - 3f);
                        g.FillRectangle(brush, box.Left + 1f, box.Top + 2f,
                                        box.Width / 2f - 1f, box.Height - 5f);
                        break;
                    }

                    case Icon.EffectAppear:
                        // Nothing, then something: a dashed outline and a solid block
                        // standing in the same place.
                        using (var dash = new Pen(ink, 1f) { DashStyle = DashStyle.Dot })
                            g.DrawRectangle(dash, box.Left, box.Top + 1f, box.Width - 1f, box.Height - 3f);
                        g.FillRectangle(brush, cx - 3f, cy - 3f, 6f, 6f);
                        break;

                    case Icon.EffectFly:
                    case Icon.EffectPush:
                    {
                        // AN ARROW PUSHING A BLOCK TO THE RIGHT: the Float In drawing turned
                        // a quarter turn clockwise, which is the owner's own description of
                        // what both of these should be (2026-11-30).
                        //
                        // THE TWO SHARE ONE DRAWING ON PURPOSE. Fly In is an animation and
                        // Push is a transition, but they are the same idea at different
                        // scales -- something arriving from an edge and shoving what is
                        // there out of the way -- and this pane already treats the effect
                        // icons as one vocabulary across the two sections. Two drawings of
                        // one idea would drift apart; one cannot.
                        float bar = Math.Max(4f, box.Width * 0.22f);
                        g.FillRectangle(brush, box.Right - bar, box.Top + 1f, bar, box.Height - 2f);

                        float tip = box.Right - bar - 1.5f;
                        g.DrawLine(pen, box.Left + 1f, cy, tip - 2.5f, cy);
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(tip, cy), new PointF(tip - 3.5f, cy - 3.5f),
                            new PointF(tip - 3.5f, cy + 3.5f)
                        });
                        break;
                    }

                    case Icon.EffectFloat:
                    {
                        // A block rising, with the air it came through under it.
                        g.FillRectangle(brush, box.Left + 2f, box.Top + 1f, box.Width - 4f, 5f);
                        g.DrawLine(pen, cx, box.Bottom - 1f, cx, cy + 1f);
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(cx, cy - 1.5f), new PointF(cx - 3f, cy + 2f),
                            new PointF(cx + 3f, cy + 2f)
                        });
                        break;
                    }

                    case Icon.FromLeft:
                    case Icon.FromTop:
                    case Icon.FromRight:
                    case Icon.FromBottom:
                    {
                        // A bar at the edge the thing comes FROM, and an arrow leaving it.
                        // Naming them after the edge rather than the direction of travel is
                        // deliberate: it is what PowerPoint's own Effect Options menu says,
                        // and the two are opposites, which is exactly the confusion to
                        // avoid. Verified against that menu on 2026-11-27.
                        const float head = 3.2f;
                        if (icon == Icon.FromLeft || icon == Icon.FromRight)
                        {
                            bool fromLeft = icon == Icon.FromLeft;
                            float edge = fromLeft ? box.Left + 1f : box.Right - 1f;
                            float tip = fromLeft ? box.Right - 1f : box.Left + 1f;
                            g.DrawLine(pen, edge, box.Top + 1f, edge, box.Bottom - 1f);
                            g.DrawLine(pen, edge, cy, tip, cy);
                            g.FillPolygon(brush, new[]
                            {
                                new PointF(tip, cy),
                                new PointF(tip + (fromLeft ? -head : head), cy - head),
                                new PointF(tip + (fromLeft ? -head : head), cy + head)
                            });
                        }
                        else
                        {
                            bool fromTop = icon == Icon.FromTop;
                            float edge = fromTop ? box.Top + 1f : box.Bottom - 1f;
                            float tip = fromTop ? box.Bottom - 1f : box.Top + 1f;
                            g.DrawLine(pen, box.Left + 1f, edge, box.Right - 1f, edge);
                            g.DrawLine(pen, cx, edge, cx, tip);
                            g.FillPolygon(brush, new[]
                            {
                                new PointF(cx, tip),
                                new PointF(cx - head, tip + (fromTop ? -head : head)),
                                new PointF(cx + head, tip + (fromTop ? -head : head))
                            });
                        }
                        break;
                    }

                    // THE THREE DRAWINGS POWERPLAY NEEDS FOR EFFECTS IT HAS NO DRAWING
                    // FOR. Media Play and Pause are PowerPoint's own blue; the star is
                    // its own shape for everything else, and the CALLER chooses the
                    // color from the effect's measured class -- green, red, yellow or
                    // gray, exactly as the gallery colors them.
                    case Icon.EffectStop:
                    {
                        float side = Math.Min(box.Width, box.Height) * 0.58f;
                        using (var stop = new SolidBrush(ink))
                            g.FillRectangle(stop, box.Left + (box.Width - side) / 2f,
                                            box.Top + (box.Height - side) / 2f, side, side);
                        break;
                    }

                    case Icon.EffectPause:
                    {
                        float bw = box.Width * 0.22f;
                        float bh = box.Height * 0.60f;
                        float gap = box.Width * 0.16f;
                        float top2 = box.Top + (box.Height - bh) / 2f;
                        float left2 = box.Left + (box.Width - (bw * 2 + gap)) / 2f;
                        using (var bars = new SolidBrush(ink))
                        {
                            g.FillRectangle(bars, left2, top2, bw, bh);
                            g.FillRectangle(bars, left2 + bw + gap, top2, bw, bh);
                        }
                        break;
                    }

                    case Icon.EffectStar:
                    {
                        // A FIVE-POINTED STAR, OUTLINED RATHER THAN FILLED. PowerPoint's
                        // gallery fills its stars, but at this size a filled star is a
                        // blob and the color is the only thing left saying anything. The
                        // outline keeps the silhouette readable at 18px.
                        float r = Math.Min(box.Width, box.Height) * 0.46f;
                        float cx2 = box.Left + box.Width / 2f;
                        float cy2 = box.Top + box.Height / 2f + r * 0.06f;
                        var points = new PointF[10];
                        for (int i = 0; i < 10; i++)
                        {
                            double angle = -Math.PI / 2 + i * Math.PI / 5;
                            float radius = (i % 2 == 0) ? r : r * 0.40f;
                            points[i] = new PointF(cx2 + (float)(Math.Cos(angle) * radius),
                                                   cy2 + (float)(Math.Sin(angle) * radius));
                        }
                        using (var star = new Pen(ink, 1.4f))
                        {
                            star.LineJoin = LineJoin.Round;
                            g.DrawPolygon(star, points);
                        }
                        break;
                    }

                    case Icon.EffectPlay:
                    case Icon.PlayPreview:
                    {
                        // A filled triangle, which is the one symbol that needs no
                        // explanation anywhere. It is drawn a little left of center
                        // because a triangle's visual center sits forward of its
                        // bounding box's -- centering the box makes it look shoved right.
                        float h = box.Height * 0.56f;
                        float w = h * 0.88f;
                        float left = box.Left + (box.Width - w) / 2f - 0.5f;
                        float mid = box.Top + box.Height / 2f;
                        using (var play = new SolidBrush(ink))
                            g.FillPolygon(play, new[]
                            {
                                new PointF(left, mid - h / 2f),
                                new PointF(left + w, mid),
                                new PointF(left, mid + h / 2f)
                            });
                        break;
                    }

                    case Icon.AnimationAdd:
                    case Icon.AnimationEdit:
                    {
                        // The star PowerPoint uses for an animation, plus the thing being
                        // done to it. ADD AND EDIT MUST NOT LOOK ALIKE: the owner called
                        // telling them apart out as the important part, because one makes a
                        // second animation where the other changes the one already there.
                        //
                        // THE BALANCE WAS WRONG AND THE OWNER SAID SO (2026-11-30): "make
                        // the star a little smaller and the '+' for Add and then pencil
                        // graphic for Edit larger to emphasize the difference between the
                        // two." That is the right instinct -- the star is the half the two
                        // buttons SHARE, so every pixel it takes is spent saying nothing,
                        // while the mark beside it carries the entire distinction. The star
                        // has gone from a 6.5 radius to 4.6 and the marks from 3.5 to 4.5
                        // with a heavier pen.
                        //
                        // THE STAR IS GREEN, and the mark stays in the ink. The green is the
                        // same one the entrance effects use, which is what ties the Apply
                        // row to the row below it.
                        bool live = theme != null && ink != theme.FieldBorder;
                        using (var starBrush = new SolidBrush(live ? theme.Entrance : ink))
                            DrawStar(g, starBrush, box.Left + 4.6f, box.Top + 4.6f, 4.6f);

                        float mx = box.Right - 4.5f, my = box.Bottom - 4.5f;
                        using (var mark = new Pen(ink, 1.9f))
                        {
                            if (icon == Icon.AnimationAdd)
                            {
                                g.DrawLine(mark, mx - 4.5f, my, mx + 4.5f, my);
                                g.DrawLine(mark, mx, my - 4.5f, mx, my + 4.5f);
                            }
                            else
                            {
                                // A pencil, nib down -- the ordinary mark for "change this
                                // one".
                                g.DrawLine(mark, mx - 3.4f, my + 3.4f, mx + 3.6f, my - 3.6f);
                                g.FillPolygon(brush, new[]
                                {
                                    new PointF(mx - 5.4f, my + 5.4f),
                                    new PointF(mx - 2.1f, my + 4.6f),
                                    new PointF(mx - 4.6f, my + 2.1f)
                                });
                            }
                        }
                        break;
                    }

                    case Icon.StartOnClick:
                        // A pointer. The animation waits for the presenter.
                        g.FillPolygon(brush, new[]
                        {
                            new PointF(cx - 3f, cy - 5f), new PointF(cx - 3f, cy + 4.5f),
                            new PointF(cx - 0.7f, cy + 1.8f), new PointF(cx + 1.1f, cy + 5f),
                            new PointF(cx + 2.7f, cy + 4.2f), new PointF(cx + 1f, cy + 1.2f),
                            new PointF(cx + 3.5f, cy + 0.6f)
                        });
                        break;

                    case Icon.StartWith:
                    case Icon.StartAfter:
                    {
                        // Two runs of time. WITH starts them on the same line; AFTER starts
                        // the second where the first stops. That is the whole difference
                        // between the two settings, so it is the whole of the drawing.
                        bool together = icon == Icon.StartWith;
                        float barH = 3.5f;
                        float top = cy - barH - 1.5f, bottom = cy + 1.5f;
                        float half = box.Width / 2f;
                        g.FillRectangle(brush, box.Left, top, half, barH);
                        g.FillRectangle(brush, together ? box.Left : box.Left + half, bottom,
                                        half, barH);
                        using (var dash = new Pen(ink, 1f) { DashStyle = DashStyle.Dot })
                            g.DrawLine(dash, together ? box.Left : box.Left + half, box.Top,
                                       together ? box.Left : box.Left + half, box.Bottom);
                        break;
                    }

                    case Icon.Visited:
                    {
                        // A roadmap part-way through: a block of tiles with the first two
                        // dimmed. The faint brush is the same one the align glyphs use for
                        // "the thing being moved", so a faded tile already means "not the
                        // live one" elsewhere in this pane.
                        const int gcols = 3, grows = 2;
                        float gg = 2f;
                        float tw = (box.Width - (gcols - 1) * gg) / gcols;
                        float th = (box.Height - (grows - 1) * gg) / grows;
                        for (int gr = 0; gr < grows; gr++)
                            for (int gc = 0; gc < gcols; gc++)
                            {
                                bool done = gr == 0 && gc < 2;
                                g.FillRectangle(done ? faint : brush,
                                                box.Left + gc * (tw + gg),
                                                box.Top + gr * (th + gg), tw, th);
                            }
                        break;
                    }

                    case Icon.ZoomInsert:
                    {
                        // A slide with a magnifier over it: PowerPoint's own Zoom command,
                        // which is what this button presses. The glass sits low-right so
                        // the slide behind it still reads as a slide.
                        var card = new RectangleF(box.Left, box.Top + box.Height * 0.08f,
                                                  box.Width * 0.72f, box.Height * 0.56f);
                        g.DrawRectangle(thin, card.Left, card.Top, card.Width, card.Height);

                        float r = box.Width * 0.26f;
                        float gx = box.Right - r - 1.5f, gy = box.Bottom - r - 1.5f;
                        using (var glass = new Pen(ink, 1.5f))
                        {
                            g.DrawEllipse(glass, gx - r, gy - r, r * 2, r * 2);
                            double d45 = Math.Sqrt(0.5);
                            g.DrawLine(glass,
                                       (float)(gx + r * d45), (float)(gy + r * d45),
                                       (float)(gx + (r + 3.5f) * d45), (float)(gy + (r + 3.5f) * d45));
                        }
                        break;
                    }

                    case Icon.Roadmap:
                    {
                        // A slide with a route through it. PowerPath's own word for the
                        // slide is Roadmap because "with the Morph tool every path can be
                        // unique" -- so the glyph is three stops and a line joining them,
                        // not a grid. GridCenter next to it is the grid, and the two have
                        // to be told apart at eighteen pixels.
                        g.DrawRectangle(thin, box);
                        var stops = new[]
                        {
                            new PointF(box.Left + box.Width * 0.22f, box.Top + box.Height * 0.72f),
                            new PointF(box.Left + box.Width * 0.50f, box.Top + box.Height * 0.34f),
                            new PointF(box.Left + box.Width * 0.80f, box.Top + box.Height * 0.62f)
                        };
                        using (var route = new Pen(ink, 1.2f) { DashStyle = DashStyle.Dot })
                            g.DrawLines(route, stops);
                        float dot = Math.Max(1.6f, box.Width * 0.11f);
                        foreach (PointF stop in stops)
                            g.FillEllipse(brush, stop.X - dot, stop.Y - dot, dot * 2, dot * 2);
                        break;
                    }

                    case Icon.GridArrange:
                    case Icon.GridCenter:
                    {
                        // PowerGrid. Arrange is a block of tiles filling the glyph; Center
                        // is a smaller block inside a dotted slide, because the only thing
                        // that separates the two commands is WHERE the block ends up.
                        bool onSlide = icon == Icon.GridCenter;
                        Rectangle area = box;
                        if (onSlide)
                        {
                            using (var edge = new Pen(ink, 1f) { DashStyle = DashStyle.Dot })
                                g.DrawRectangle(edge, box);
                            area.Inflate(-4, -4);
                        }

                        // Two rows always; three columns unless the block is too small for
                        // three to read as anything but a smudge.
                        int gcols = area.Width >= 12 ? 3 : 2;
                        const int grows = 2;
                        float gg = onSlide ? 1.5f : 2.5f;
                        float tw = (area.Width - (gcols - 1) * gg) / gcols;
                        float th = (area.Height - (grows - 1) * gg) / grows;
                        for (int gr = 0; gr < grows; gr++)
                            for (int gc = 0; gc < gcols; gc++)
                                g.FillRectangle(brush,
                                                area.Left + gc * (tw + gg),
                                                area.Top + gr * (th + gg), tw, th);
                        break;
                    }

                    case Icon.GapHorizontal:
                    case Icon.GapVertical:
                    {
                        // Two solid blocks with a measured space between them. The blocks
                        // are filled and the arrow is thin because the SPACE is the
                        // subject -- an even row of boxes with a line through it reads as
                        // "distribute", which is the neighbouring command and a different
                        // idea entirely.
                        bool across = icon == Icon.GapHorizontal;
                        const float slab = 4.5f;
                        const float head = 2.6f;

                        if (across)
                        {
                            g.FillRectangle(brush, box.Left, box.Top + 2f, slab, box.Height - 4f);
                            g.FillRectangle(brush, box.Right - slab, box.Top + 2f, slab, box.Height - 4f);
                            float a = box.Left + slab + 1.5f, b = box.Right - slab - 1.5f;
                            g.DrawLine(thin, a + head, cy, b - head, cy);
                            g.FillPolygon(brush, new[] { new PointF(a, cy),
                                new PointF(a + head, cy - head), new PointF(a + head, cy + head) });
                            g.FillPolygon(brush, new[] { new PointF(b, cy),
                                new PointF(b - head, cy - head), new PointF(b - head, cy + head) });
                        }
                        else
                        {
                            g.FillRectangle(brush, box.Left + 2f, box.Top, box.Width - 4f, slab);
                            g.FillRectangle(brush, box.Left + 2f, box.Bottom - slab, box.Width - 4f, slab);
                            float a = box.Top + slab + 1.5f, b = box.Bottom - slab - 1.5f;
                            g.DrawLine(thin, cx, a + head, cx, b - head);
                            g.FillPolygon(brush, new[] { new PointF(cx, a),
                                new PointF(cx - head, a + head), new PointF(cx + head, a + head) });
                            g.FillPolygon(brush, new[] { new PointF(cx, b),
                                new PointF(cx - head, b - head), new PointF(cx + head, b - head) });
                        }
                        break;
                    }

                    case Icon.EditPoints:
                        // The curve with its points showing: the handles ARE the feature.
                        using (var wide = new Pen(ink, 1.3f))
                            g.DrawBezier(wide, box.Left, box.Bottom - 1, box.Left + 1, box.Top + 1,
                                               box.Right - 1, box.Bottom - 1, box.Right, box.Top + 1);
                        foreach (PointF at in new[] { new PointF(box.Left, box.Bottom - 1),
                                                      new PointF(cx, cy),
                                                      new PointF(box.Right, box.Top + 1) })
                            g.FillRectangle(brush, at.X - 1.6f, at.Y - 1.6f, 3.2f, 3.2f);
                        break;

                    case Icon.MergeUnion:
                    case Icon.MergeCombine:
                    case Icon.MergeFragment:
                    case Icon.MergeIntersect:
                    case Icon.MergeSubtract:
                        DrawMerge(g, icon, box, ink, theme, thin);
                        break;

                    case Icon.TextColumns:
                    {
                        int halfW = (box.Width - 3) / 2;
                        for (int col = 0; col < 2; col++)
                        {
                            int x = box.Left + col * (halfW + 3);
                            for (int i = 0; i < 4; i++)
                                g.FillRectangle(brush, x, box.Top + 1 + i * 4, halfW, 2);
                        }
                        break;
                    }
                }
            }
        }

        private static GraphicsPath RoundedRect(RectangleF r, float radius)
        {
            float d = radius * 2f;
            var path = new GraphicsPath();
            path.AddArc(r.Left, r.Top, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Top, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.Left, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        /// <summary>
        /// The five boolean merges, as two overlapping circles with the surviving region
        /// filled. Region arithmetic rather than hand-drawn arcs: the whole point of these
        /// five icons is which PART of the overlap is kept, and that is exactly what the
        /// button does to the shapes.
        /// </summary>
        private static void DrawMerge(Graphics g, Icon icon, Rectangle box, Color ink,
                                      PaneTheme theme, Pen thin)
        {
            float d = Math.Min(box.Width, box.Height) * 0.78f;
            float overlap = d * 0.38f;
            float totalW = d * 2f - overlap;
            float left = box.Left + (box.Width - totalW) / 2f;
            float top = box.Top + (box.Height - d) / 2f;

            var a = new RectangleF(left, top, d, d);
            var b = new RectangleF(left + d - overlap, top, d, d);

            using (var pa = new GraphicsPath())
            using (var pb = new GraphicsPath())
            {
                pa.AddEllipse(a);
                pb.AddEllipse(b);
                using (var region = new Region(pa))
                using (var fill = new SolidBrush(ink))
                {
                    switch (icon)
                    {
                        case Icon.MergeIntersect: region.Intersect(pb); break;
                        case Icon.MergeSubtract: region.Exclude(pb); break;
                        case Icon.MergeCombine: region.Xor(pb); break;
                        default:
                            // Union, and Fragment, which keeps every piece -- so the whole
                            // pair is filled and the cut lines below are what tell them
                            // apart.
                            region.Union(pb);
                            break;
                    }
                    g.FillRegion(fill, region);
                }

                // Both outlines always, so the circle that was REMOVED is still legible.
                g.DrawPath(thin, pa);
                g.DrawPath(thin, pb);

                if (icon == Icon.MergeFragment)
                    using (var cut = new Pen(theme.Background, 1.2f))
                    {
                        g.DrawPath(cut, pa);
                        g.DrawPath(cut, pb);
                    }
            }
        }

        /// <summary>
        /// The three pane switches at the top of PowerProperties.
        ///
        /// NO PANEL SILHOUETTE. The first cut drew each one as a docked panel with its
        /// contents inside, so that the row would say "these open panes" before it said
        /// which pane. Rendered at 24px it said neither: the panel took three quarters of
        /// the width and left the contents four pixels across, and all three came out as
        /// the same grey smudge in a box. The label underneath already says these are
        /// panes, so the drawing is free to say only which one -- each gets the whole box,
        /// and each is a different SHAPE rather than a different filling.
        /// </summary>
        /// <summary>
        /// The three pane switches across the top of PowerProperties.
        ///
        /// THESE DRAW EDGE TO EDGE AND CARRY NO FRAME OF THEIR OWN (owner, 2026-12-04:
        /// "they don't even need a square outline. That way you can have more room for the
        /// graphics"). The first cut put a docked-panel silhouette round each one, which
        /// spent three quarters of the width on the panel and left about four pixels for
        /// the thing the panel was supposed to be about. A switch is labelled in words
        /// underneath it; the symbol does not also have to say "this is a pane".
        /// </summary>
        /// <summary>
        /// An arrowhead sitting on a circle at <paramref name="degrees"/>, pointing the way
        /// a clockwise arc is travelling when it gets there.
        ///
        /// The tangent rather than the radius, which is the whole point: a head drawn along
        /// the radius points out of the circle and reads as a spoke.
        /// </summary>
        private static void ArcHead(Graphics g, Brush brush, float cx, float cy,
                                    float radius, float degrees, float size)
        {
            double a = degrees * Math.PI / 180.0;
            float px = cx + (float)(radius * Math.Cos(a));
            float py = cy + (float)(radius * Math.Sin(a));
            // Clockwise in GDI+ screen coordinates, where y grows downward.
            float tx = -(float)Math.Sin(a), ty = (float)Math.Cos(a);
            float nx = -ty, ny = tx;
            g.FillPolygon(brush, new[]
            {
                new PointF(px + tx * size, py + ty * size),
                new PointF(px - tx * size * 0.3f + nx * size * 0.55f,
                           py - ty * size * 0.3f + ny * size * 0.55f),
                new PointF(px - tx * size * 0.3f - nx * size * 0.55f,
                           py - ty * size * 0.3f - ny * size * 0.55f)
            });
        }

        private static void DrawPane(Graphics g, Icon icon, Rectangle box, Pen pen,
                                     Brush brush, Brush faint)
        {
            if (icon == Icon.PaneSwitch)
            {
                // THE ONE DRAWING HERE THAT IS ACTUALLY A PANE, and it is the button that
                // opens the list rather than an entry in it -- see PaneMenu. A page with a
                // panel docked down its right-hand side, which is where every one of these
                // panes lives.
                var page = new RectangleF(box.Left, box.Top + box.Height * 0.08f,
                                          box.Width, box.Height * 0.84f);
                g.DrawRectangle(pen, page.X, page.Y, page.Width, page.Height);
                float dock = page.Width * 0.38f;
                g.FillRectangle(brush, page.Right - dock, page.Y + 1f,
                                dock - 1f, page.Height - 2f);
                return;
            }

            if (icon == Icon.PaneProperties)
            {
                // Sliders: the mark for "the settings of the thing in front of you", which
                // is what PowerProperties is. Deliberately not a wrench -- a wrench says
                // the APPLICATION's options, and this pane never shows those.
                float inset = box.Width * 0.08f;
                float left = box.Left + inset, right = box.Right - inset;
                float knob = box.Height * 0.11f;
                for (int i = 0; i < 3; i++)
                {
                    float y = box.Top + box.Height * (0.22f + 0.28f * i);
                    g.DrawLine(pen, left, y, right, y);
                    // Each knob somewhere else along its own track, because three knobs in
                    // a column is a drawing of a list and not of a set of settings.
                    float at = left + (right - left) * (i == 0 ? 0.66f : i == 1 ? 0.30f : 0.78f);
                    g.FillEllipse(brush, at - knob, y - knob, knob * 2f, knob * 2f);
                }
                return;
            }

            if (icon == Icon.PaneLayers)
            {
                // Three sheets, stacked and offset: what every layers icon anywhere is.
                // The front one is solid so the stack reads front-to-back rather than as
                // three rectangles of equal weight.
                float side = box.Width * 0.66f;
                float step = (box.Width - side) / 2f;
                for (int i = 2; i >= 0; i--)
                {
                    var sheet = new RectangleF(box.Left + i * step, box.Top + i * step, side, side);
                    g.FillRectangle(i == 0 ? brush : faint, sheet);
                    g.DrawRectangle(pen, sheet.Left, sheet.Top, sheet.Width, sheet.Height);
                }
                return;
            }

            if (icon == Icon.PaneMove)
            {
                // FOUR-WAY ARROWS, which is what "move" looks like everywhere -- the move
                // cursor, the move handle, the move tool. It replaced two squares joined by
                // a line, which was really a picture of a transition and read as two
                // unrelated boxes at this size.
                float cx = box.Left + box.Width / 2f, cy = box.Top + box.Height / 2f;
                float arm = box.Width * 0.46f;      // centre to the arrow TIPS
                float head = box.Width * 0.17f;     // half-width of an arrowhead

                g.DrawLine(pen, cx - arm + head, cy, cx + arm - head, cy);
                g.DrawLine(pen, cx, cy - arm + head, cx, cy + arm - head);

                Arrow(g, brush, cx - arm, cy, cx - arm + head, cy, head);
                Arrow(g, brush, cx + arm, cy, cx + arm - head, cy, head);
                Arrow(g, brush, cx, cy - arm, cx, cy - arm + head, head);
                Arrow(g, brush, cx, cy + arm, cx, cy + arm - head, head);
                return;
            }

            // PowerPlay: a star, because that is what PowerPoint's own Animations tab is
            // labelled with (owner, 2026-12-04) -- so the switch that opens the animation
            // list is already familiar before anyone reads the word under it. It replaced
            // three staggered timeline bars, which were a picture of the LIST rather than
            // of what the list is for, and were three thin strips at this size.
            float sx = box.Left + box.Width / 2f;
            float sy = box.Top + box.Height / 2f + box.Height * 0.03f;
            float outer = box.Width * 0.5f;
            float inner = outer * 0.42f;
            var star = new PointF[10];
            for (int i = 0; i < 10; i++)
            {
                // Straight up first, then a point and a valley every 36 degrees, which is
                // what makes it five-pointed rather than ten.
                double angle = -Math.PI / 2 + i * Math.PI / 5;
                float r = (i % 2 == 0) ? outer : inner;
                star[i] = new PointF(sx + (float)(r * Math.Cos(angle)),
                                     sy + (float)(r * Math.Sin(angle)));
            }
            g.FillPolygon(brush, star);
        }

        /// <summary>One arrowhead: a triangle from its tip back to a base of given half-width.</summary>
        private static void Arrow(Graphics g, Brush brush,
                                  float tipX, float tipY, float baseX, float baseY, float half)
        {
            // The base runs across the shaft, so swap the axes of the tip-to-base vector.
            float dx = baseY - tipY, dy = tipX - baseX;
            float len = (float)Math.Sqrt(dx * dx + dy * dy);
            if (len < 0.001f) return;
            dx = dx / len * half;
            dy = dy / len * half;
            g.FillPolygon(brush, new[]
            {
                new PointF(tipX, tipY),
                new PointF(baseX + dx, baseY + dy),
                new PointF(baseX - dx, baseY - dy)
            });
        }

        private static void DrawDash(Graphics g, Icon icon, Rectangle box, Color ink, float cy)
        {
            float[] pattern;
            switch (icon)
            {
                case Icon.DashSquareDot: pattern = new[] { 1f, 1.6f }; break;
                case Icon.DashRoundDot: pattern = new[] { 0.9f, 2f }; break;
                case Icon.DashDash: pattern = new[] { 3f, 2f }; break;
                case Icon.DashDashDot: pattern = new[] { 3f, 2f, 1f, 2f }; break;
                case Icon.DashLongDash: pattern = new[] { 6f, 2f }; break;
                case Icon.DashLongDashDot: pattern = new[] { 6f, 2f, 1f, 2f }; break;
                case Icon.DashLongDashDotDot: pattern = new[] { 6f, 2f, 1f, 2f, 1f, 2f }; break;
                default: pattern = null; break;
            }

            using (var pen = new Pen(ink, 1.8f))
            {
                if (pattern != null)
                {
                    pen.DashPattern = pattern;
                    pen.DashCap = icon == Icon.DashRoundDot ? DashCap.Round : DashCap.Flat;
                }
                g.DrawLine(pen, box.Left, cy, box.Right, cy);
            }
        }

        private static void DrawArrowhead(Graphics g, Icon icon, Rectangle box, Color ink,
                                          float cy, Pen pen, Brush brush)
        {
            float right = box.Right;
            g.DrawLine(pen, box.Left, cy, right - 5, cy);
            switch (icon)
            {
                case Icon.ArrowTriangle:
                    g.FillPolygon(brush, new[] { new PointF(right, cy),
                        new PointF(right - 6, cy - 4), new PointF(right - 6, cy + 4) });
                    break;
                case Icon.ArrowOpen:
                    g.DrawLine(pen, right, cy, right - 6, cy - 4);
                    g.DrawLine(pen, right, cy, right - 6, cy + 4);
                    break;
                case Icon.ArrowStealth:
                    g.FillPolygon(brush, new[] { new PointF(right, cy),
                        new PointF(right - 6, cy - 4), new PointF(right - 4, cy),
                        new PointF(right - 6, cy + 4) });
                    break;
                case Icon.ArrowDiamond:
                    g.FillPolygon(brush, new[] { new PointF(right, cy),
                        new PointF(right - 4, cy - 4), new PointF(right - 8, cy),
                        new PointF(right - 4, cy + 4) });
                    break;
                case Icon.ArrowOval:
                    g.FillEllipse(brush, right - 8, cy - 4, 8, 8);
                    break;
            }
        }

        /// <summary>
        /// Two shapes and the edge they are being lined up on. The edge is drawn solid and
        /// the shapes faint, so the icon says WHICH edge rather than just "align".
        /// </summary>
        private static void DrawAlign(Graphics g, Icon icon, Rectangle box, Color ink,
                                      Pen pen, Brush brush, Brush faint)
        {
            int l = box.Left, r = box.Right, t = box.Top, b = box.Bottom;
            int cx = (l + r) / 2, cy = (t + b) / 2;

            switch (icon)
            {
                case Icon.AlignLefts:
                    g.FillRectangle(faint, l + 2, t + 1, 10, 4);
                    g.FillRectangle(faint, l + 2, t + 8, 6, 4);
                    g.DrawLine(pen, l, t, l, b);
                    break;
                case Icon.AlignCenters:
                    g.FillRectangle(faint, cx - 5, t + 1, 10, 4);
                    g.FillRectangle(faint, cx - 3, t + 8, 6, 4);
                    g.DrawLine(pen, cx, t, cx, b);
                    break;
                case Icon.AlignRights:
                    g.FillRectangle(faint, r - 12, t + 1, 10, 4);
                    g.FillRectangle(faint, r - 8, t + 8, 6, 4);
                    g.DrawLine(pen, r, t, r, b);
                    break;
                case Icon.AlignTops:
                    g.FillRectangle(faint, l + 1, t + 2, 4, 10);
                    g.FillRectangle(faint, l + 8, t + 2, 4, 6);
                    g.DrawLine(pen, l, t, r, t);
                    break;
                case Icon.AlignMiddles:
                    g.FillRectangle(faint, l + 1, cy - 5, 4, 10);
                    g.FillRectangle(faint, l + 8, cy - 3, 4, 6);
                    g.DrawLine(pen, l, cy, r, cy);
                    break;
                case Icon.AlignBottoms:
                    g.FillRectangle(faint, l + 1, b - 12, 4, 10);
                    g.FillRectangle(faint, l + 8, b - 8, 4, 6);
                    g.DrawLine(pen, l, b, r, b);
                    break;
                case Icon.DistributeHorizontally:
                    g.FillRectangle(brush, l, t + 2, 3, box.Height - 4);
                    g.FillRectangle(brush, cx - 1, t + 2, 3, box.Height - 4);
                    g.FillRectangle(brush, r - 3, t + 2, 3, box.Height - 4);
                    break;
                case Icon.DistributeVertically:
                    g.FillRectangle(brush, l + 2, t, box.Width - 4, 3);
                    g.FillRectangle(brush, l + 2, cy - 1, box.Width - 4, 3);
                    g.FillRectangle(brush, l + 2, b - 3, box.Width - 4, 3);
                    break;
            }
        }

        private static void DrawTextAlign(Graphics g, Icon icon, Rectangle box, Brush brush)
        {
            int full = box.Width;
            int shortLine = box.Width * 3 / 5;
            for (int i = 0; i < 4; i++)
            {
                bool even = i % 2 == 0;
                // Justify and Distributed differ ONLY in the last line: justify leaves it
                // short, distributed stretches it too. That one bar is the whole icon.
                int width = icon == Icon.TextDistributed ? full
                          : icon == Icon.TextJustify ? (i == 3 ? shortLine : full)
                          : even ? full : shortLine;
                int x = icon == Icon.TextRight ? box.Right - width
                      : icon == Icon.TextCenter ? box.Left + (full - width) / 2
                      : box.Left;
                g.FillRectangle(brush, x, box.Top + i * 4, width, 2);
            }
        }
    }
}
