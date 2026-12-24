using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// A section laid out as rows of label and control, for the settings that have no
    /// natural picture.
    ///
    /// Size and Text Box draw what they control, because a margin and a width ARE positions
    /// on a shape. A dash style is not, and dressing it up as one would be decoration rather
    /// than explanation -- so Fill and Line use the plain arrangement PowerPoint uses, and
    /// spend their compactness budget on hiding rows that do not currently apply.
    ///
    /// Hiding is the whole point: the rows for a gradient simply do not exist while the fill
    /// is solid, and the section shrinks to match. That is what the collapsible view in the
    /// owner's request asked for.
    /// </summary>
    internal abstract class LabeledSection : UserControl, IFormatSection
    {
        /// <summary>
        /// The row geometry, through the theme's button scale.
        ///
        /// THESE WERE CONSTANTS AND HAD TO STOP BEING ONES. A 33px icon inside a 22px row
        /// clips, so the owner's button-size choice is only coherent if the rows grow with
        /// the buttons -- which means the numbers have to be asked for at layout time
        /// rather than compiled in. The call sites are unchanged, because the names are.
        /// </summary>
        protected int Pad { get { return Theme.S(10); } }
        protected int RowGap { get { return Theme.S(7); } }
        protected int RowHeight { get { return Theme.S(22); } }

        /// <summary>Breathing room between the longest label and the controls.</summary>
        private int LabelGap { get { return Theme.S(8); } }

        /// <summary>
        /// Never narrower than this, so a section of short labels does not put its
        /// controls under a different column from the section above it, and never wider,
        /// so one long label cannot push a whole section's controls off the right.
        /// </summary>
        /// <summary>
        /// SCALED, and that was not optional -- it was a real defect caught by rendering the
        /// pane at 150% before shipping it. The label FONT grows with the buttons but this
        /// cap did not, so the column stayed 72px wide while the words needed half as much
        /// again, and the section quietly ellipsized itself: "Effect In" became "Effect...",
        /// "Duration" became "Durat...", "Advance" became "Adva...". Every label in the pane
        /// that was longer than about six characters was unreadable at the largest size,
        /// which would have made the setting look broken rather than big.
        /// </summary>
        private int MinLabelWidth { get { return Theme.S(38); } }
        private int MaxLabelWidth { get { return Theme.S(72); } }

        // Long words are what make the column wide, so the rows that had them were
        // renamed rather than clamped: Transparency is "Trans" and Stop color is "Stop".
        // Clamping alone would have ellipsized them, which says less than a short word.

        private class Row
        {
            internal string Label;
            internal Control Control;
            internal int Height;
            internal int Top;

            /// <summary>
            /// Whether this row BELONGS on screen, which is not the same question as
            /// Control.Visible. That property reports the EFFECTIVE visibility -- a child
            /// of a hidden parent answers false however its own flag is set -- so a section
            /// laying itself out before the pane is shown skipped every row and collapsed
            /// to nothing. Found by rendering the pane off-screen, where nothing is shown
            /// yet and so everything was hidden.
            /// </summary>
            internal bool Wanted = true;
        }

        private readonly List<Row> _rows = new List<Row>();
        protected readonly PaneTheme Theme;
        protected readonly ToolTip Tip;
        private int _labelWidth = -1;

        protected LabeledSection(PaneTheme theme)
        {
            Theme = theme;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = theme.Background;
            // The label font follows the scale too. A 150% pane of 9pt labels beside 33px
            // buttons would look like a mistake rather than a size.
            Font = new Font("Segoe UI", theme.Points(9f));
            Tip = Tips.New(theme);
        }

        /// <summary>
        /// A row with a label on the left. Pass null to let the control have the width.
        ///
        /// AN EMPTY LABEL IS A THIRD THING, and it is deliberate: the row still starts at
        /// the label column, so it lines up with the labeled rows above and below it, but
        /// it contributes NOTHING to how wide that column is. That is what a row needs when
        /// the word above it already named it -- Columns, which only appears when its own
        /// button is pressed. null would have pulled it hard left, out of line with its
        /// neighbours; the word itself was what made this section's gutter 11px wider than
        /// its remaining labels need.
        /// </summary>
        protected void AddRow(string label, Control control)
        {
            AddRow(label, control, RowHeight);
        }

        protected void AddRow(string label, Control control, int height)
        {
            _rows.Add(new Row { Label = label, Control = control, Height = height, Wanted = true });
            Controls.Add(control);
            _labelWidth = -1;
        }

        /// <summary>
        /// How much room the labels take, measured rather than reserved.
        ///
        /// A fixed column sized for the longest label anywhere meant "Size" sat with
        /// fifty pixels of nothing after it, which is the gap the owner asked to close.
        /// Measuring the labels this section actually has puts its controls as far left
        /// as its own words allow. Every row is measured, shown or not, so a row
        /// appearing cannot shift the whole column sideways.
        /// </summary>
        private int LabelColumn
        {
            get
            {
                if (_labelWidth >= 0) return _labelWidth;
                int widest = 0;
                foreach (Row row in _rows)
                {
                    if (row.Label == null) continue;
                    if (row.Label.Length == 0) continue;   // aligned, but not a claim on the column
                    int w = TextRenderer.MeasureText(row.Label, Font).Width;
                    if (w > widest) widest = w;
                }
                _labelWidth = widest == 0 ? 0
                            : Math.Max(MinLabelWidth, Math.Min(MaxLabelWidth, widest + LabelGap));
                return _labelWidth;
            }
        }

        /// <summary>
        /// THE WIDTH AT WHICH NOTHING IN THIS SECTION IS CUT OFF.
        ///
        /// Added 2026-11-30 because the button scale cropped rows: a strip of eleven icons
        /// that fitted a 300px pane at 100% wants 450px at 150%, and the row layout below
        /// does not wrap -- it hands the control whatever width is left, and a drawn strip
        /// simply loses the cells past its right edge. Silently. The owner found four of
        /// them in one screenshot.
        ///
        /// A STRIP IS ASKED HOW WIDE IT WANTS TO BE, rather than the pane being given a
        /// hand-written number per scale. A number per scale is a guess that has to be
        /// re-guessed every time a row gains an icon; asking cannot go stale. Controls that
        /// stretch happily -- combos, text fields, sliders -- contribute nothing, which is
        /// right: they are the ones with no natural width to protect.
        /// </summary>
        internal int PreferredWidth
        {
            get
            {
                int widest = 0;
                // EVERY row, not just the ones on screen. A section that hides a row until
                // something is selected would otherwise measure narrow at the moment the
                // pane is created -- which is exactly when the width is set -- and the row
                // would arrive later into a pane too narrow to hold it.
                foreach (Row row in _rows)
                {
                    int need = Need(row.Control);
                    if (need <= 0) continue;
                    int left = row.Label == null ? Pad : Pad + LabelColumn;
                    int total = left + need + Pad;
                    if (total > widest) widest = total;
                }
                return widest;
            }
        }

        /// <summary>How tall a control has to be before its own drawing is cut off.</summary>
        private static int Thickness(Control control)
        {
            var strip = control as IconStrip;
            if (strip != null && !strip.Vertical) return strip.PreferredThickness;

            int tallest = 0;
            foreach (Control child in control.Controls)
            {
                int need = Thickness(child);
                if (need > tallest) tallest = need;
            }
            return tallest;
        }

        private static int Need(Control control)
        {
            var strip = control as IconStrip;
            if (strip != null) return strip.PreferredLength;

            var stack = control as RowStack;
            if (stack != null) return stack.PreferredWidth;

            var lead = control as LeadColumn;
            if (lead != null) return lead.PreferredWidth;

            // A container nobody taught to measure itself still has children that can.
            int widest = 0;
            foreach (Control child in control.Controls)
            {
                int need = Need(child);
                if (need > 0 && child.Left + need > widest) widest = child.Left + need;
            }
            return widest;
        }

        /// <summary>Shows or hides a row, control and label together.</summary>
        protected void ShowRow(Control control, bool visible)
        {
            foreach (Row row in _rows)
                if (row.Control == control)
                {
                    row.Wanted = visible;
                    row.Control.Visible = visible;
                    return;
                }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            Arrange();
        }

        /// <summary>
        /// Stacks whatever is visible and sizes the section to fit. The pane watches the
        /// height and restacks, so a row appearing pushes everything below it down.
        /// </summary>
        protected void Arrange()
        {
            int y = RowGap;
            int width = Math.Max(120, ClientSize.Width);

            foreach (Row row in _rows)
            {
                if (!row.Wanted) continue;
                row.Top = y;
                int left = row.Label == null ? Pad : Pad + LabelColumn;

                // NEVER SHORTER THAN WHAT IS BEING DRAWN IN IT. A row height written as a
                // literal does not scale, and a 39px icon in a 26px row is clipped top and
                // bottom -- silently, because nothing errors and the layout still looks
                // deliberate. See IconStrip.PreferredThickness.
                int height = Math.Max(row.Height, Thickness(row.Control));
                row.Control.SetBounds(left, y, Math.Max(40, width - Pad - left), height);
                y += height + RowGap;
            }

            int wanted = y + 2;
            if (Height != wanted) Height = wanted;
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.Clear(Theme.Background);
            foreach (Row row in _rows)
            {
                if (!row.Wanted || row.Label == null) continue;
                TextRenderer.DrawText(e.Graphics, row.Label, Font,
                    new Rectangle(Pad, row.Top, Math.Max(10, LabelColumn - 4), row.Height),
                    row.Control.Enabled ? Theme.Text : Theme.Muted,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis
                    | TextFormatFlags.NoPrefix);
            }
        }

        public abstract void Read(ShapeContext context);
        public abstract bool AppliesTo(ShapeContext context);

        protected override void Dispose(bool disposing)
        {
            if (disposing) { try { Tip.Dispose(); } catch { } }
            base.Dispose(disposing);
        }
    }

    /// <summary>
    /// Several controls on one labeled row, laid out left to right.
    ///
    /// A row per control would be honest and enormous: the size field, the two buttons that
    /// step it, and the format brush are one thought, and a task pane that spends four rows
    /// on them has no room left for anything else. A width of zero means "take what is
    /// left", which is how the one stretchy control in a row is marked.
    /// </summary>
    internal class RowStack : Panel
    {
        private const int Gap = 6;

        private readonly List<int> _widths = new List<int>();

        internal RowStack(PaneTheme theme)
        {
            BackColor = theme.Background;
            Height = theme.S(22);
        }

        internal void Add(Control control, int width)
        {
            _widths.Add(width);
            Controls.Add(control);
        }

        /// <summary>
        /// The width at which no fixed-width child is cut off. A stretchy child counts as
        /// 60px, which is the narrowest a combo or a number field is still usable at --
        /// zero would let a row of three fields claim no width at all and report itself as
        /// fitting when it does not.
        /// </summary>
        internal int PreferredWidth
        {
            get
            {
                if (Controls.Count == 0 || _widths.Count != Controls.Count) return 0;
                int total = Gap * Math.Max(0, Controls.Count - 1);
                for (int i = 0; i < _widths.Count; i++)
                    total += _widths[i] > 0 ? _widths[i] : 60;
                return total;
            }
        }

        /// <summary>Adds a gap rather than a control, to push what follows to the right.</summary>
        internal void AddSpacer()
        {
            Add(new Label { Text = string.Empty, BackColor = Color.Transparent }, 0);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            Arrange();
        }

        private void Arrange()
        {
            if (Controls.Count == 0 || _widths.Count != Controls.Count) return;

            int fixedWidth = 0, stretchy = 0;
            foreach (int width in _widths)
            {
                if (width > 0) fixedWidth += width; else stretchy++;
            }

            int gaps = Gap * Math.Max(0, Controls.Count - 1);
            int spare = Math.Max(0, Width - fixedWidth - gaps);
            int each = stretchy > 0 ? spare / stretchy : 0;

            int x = 0;
            for (int i = 0; i < Controls.Count; i++)
            {
                int width = _widths[i] > 0 ? _widths[i] : each;
                Controls[i].SetBounds(x, 0, Math.Max(0, width), Height);
                x += width + Gap;
            }
        }
    }

    /// <summary>
    /// One TALL control on the left of two stacked rows, laid out as a single block.
    ///
    /// NOTHING USES THIS AT THE MOMENT. PainterSection did, and the owner reversed that
    /// layout on 2026-12-04 -- see the note there for what the arrangement bought and what
    /// it cost in width. It is kept because the constraint it works around is real and
    /// still true: LabeledSection gives every child a row's full height, so without this
    /// nothing in a section can span two rows.
    ///
    /// WHY THIS IS NOT TWO ORDINARY ROWS. LabeledSection stacks rows and gives each child
    /// the row's full height, so nothing in it can span two rows -- and spanning is the
    /// whole point. The owner, 2026-12-03, on PowerPick and PowerPaint: "those buttons
    /// should be two rows tall to match the height of the two stacked rows so it's clear
    /// they go together." A button as tall as the pair of rows beside it says the three
    /// things belong together without a label saying so, which is the cheapest sentence
    /// there is.
    ///
    /// IT ANSWERS FOR ITS OWN WIDTH. The generic fallback in LabeledSection.Need would
    /// have got the same number by walking the children -- but only AFTER a layout pass
    /// has moved them, and PreferredWidth is read while the pane is being built. Measuring
    /// from the numbers rather than from the positions cannot be off by a race.
    /// </summary>
    internal class LeadColumn : Panel
    {
        private const int Gap = 6;

        private readonly Control _lead;
        private readonly int _leadWidth;
        private readonly RowStack _upper;
        private readonly RowStack _lower;
        private readonly int _rowHeight;
        private readonly int _rowGap;

        internal LeadColumn(PaneTheme theme, Control lead, int leadWidth,
                            RowStack upper, RowStack lower, int rowHeight, int rowGap)
        {
            BackColor = theme.Background;
            _lead = lead;
            _leadWidth = leadWidth;
            _upper = upper;
            _lower = lower;
            _rowHeight = rowHeight;
            _rowGap = rowGap;

            Controls.Add(lead);
            Controls.Add(upper);
            Controls.Add(lower);
            Height = PreferredHeight;
            Arrange();
        }

        /// <summary>The width at which neither the tall control nor the wider row is cut off.</summary>
        internal int PreferredWidth
        {
            get
            {
                return _leadWidth + Gap
                     + Math.Max(_upper.PreferredWidth, _lower.PreferredWidth);
            }
        }

        internal int PreferredHeight { get { return _rowHeight * 2 + _rowGap; } }

        protected override void OnResize(EventArgs e) { base.OnResize(e); Arrange(); }

        private void Arrange()
        {
            _lead.SetBounds(0, 0, _leadWidth, Math.Max(1, Height));

            int x = _leadWidth + Gap;
            int wide = Math.Max(40, Width - x);
            _upper.SetBounds(x, 0, wide, _rowHeight);
            _lower.SetBounds(x, _rowHeight + _rowGap, wide, _rowHeight);
        }
    }
}
