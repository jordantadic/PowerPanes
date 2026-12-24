using System;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// The shape as a container for words: where the text sits inside it, how many
    /// columns it flows in, and what happens when it does not fit.
    ///
    /// SPLIT OUT OF TextSection at the owner's request, at the line he drew -- the top of
    /// the old section down to Autofit. The two sections talk to the same TextFrame2 and
    /// each reads only its own half of it, which is why the split costs nothing but the
    /// handful of lines that fetch the frame.
    ///
    /// NOTE WHAT CAME WITH IT. Paragraph alignment and character spacing sat in that
    /// range and so moved here, and neither is really a property of the BOX -- they
    /// describe the text. They are above the line he drew, so they traveled; say the
    /// word and they go back down to Text, where Font and Size are.
    /// </summary>
    internal class TextBoxSection : LabeledSection
    {
        // MsoParagraphAlignment. 5 is Distribute: like Justify, but it stretches the LAST
        // line too, which is the only difference between the two.
        private static readonly int[] ParagraphValues = { 1, 2, 3, 4, 5 };

        private static readonly string[] AutoFitNames =
        {
            "Do not Autofit", "Shrink text on overflow", "Resize shape to fit text"
        };

        // MsoAutoSize, in the order above: none, text-to-fit-shape, shape-to-fit-text.
        // Note the middle two are NOT in enum order -- 1 is "resize the shape".
        private static readonly int[] AutoFitValues = { 0, 2, 1 };

        private readonly TextMarginsBox _margins;
        private readonly IconStrip _paragraph;
        private readonly IconStrip _columns;
        private readonly DimField _charSpacing;
        private readonly RowStack _columnsRow;
        private readonly DimField _columnCount;
        private readonly DimField _columnGap;
        private readonly ThemedCombo _autoFit;

        private ShapeContext _context = ShapeContext.Empty();
        private bool _writing;
        private bool _columnsOpen;

        internal TextBoxSection(PaneTheme theme) : base(theme)
        {
            _margins = new TextMarginsBox(theme, Tip);
            AddRow(null, _margins, _margins.Height);

            _paragraph = new IconStrip(theme);
            _paragraph.SetItems(Tip,
                Icon.TextLeft, Tips.Write(Tips.Keyed("Align left", "Ctrl+L"),
                    "Lines start at the left margin."),
                Icon.TextCenter, Tips.Write(Tips.Keyed("Center", "Ctrl+E"),
                    "Lines are centered between the margins."),
                Icon.TextRight, Tips.Write(Tips.Keyed("Align right", "Ctrl+R"),
                    "Lines end at the right margin."),
                Icon.TextJustify, Tips.Write(Tips.Keyed("Justify", "Ctrl+J"),
                    "Lines are stretched to reach both margins -- except the last one."),
                Icon.TextDistributed, Tips.Write("Distributed",
                    "Like Justify, but the LAST line is stretched too."));
            _paragraph.Picked += delegate (IconStrip strip, int index)
                { Apply("the paragraph alignment", delegate (dynamic f)
                    { f.TextRange.ParagraphFormat.Alignment = ParagraphValues[index]; }); };

            // PowerPoint's More Columns dialog sets exactly two things, and there is no
            // ribbon id for it that this tenant's Office answers to -- every candidate from
            // TextColumns to AddOrRemoveColumns throws. So the two values are offered
            // directly, which saves the dialog anyway.
            _columns = new IconStrip(theme) { ShowsSelection = false };
            _columns.SetItems(Tip, Icon.TextColumns, Tips.Write("Columns",
                "How many columns the text flows in, and the gap between them.",
                "The same two values PowerPoint's More Columns dialog sets."));
            _columns.Picked += delegate { ToggleColumns(); };

            // Character spacing: a length, in points, and it may be NEGATIVE -- that is
            // what condensed text is.
            _charSpacing = new DimField(theme)
                { IsPoints = true, AllowNegative = true, Step = 0.1, StepFine = 0.05, StepCoarse = 1 };
            _charSpacing.Committed += delegate (DimField field)
            {
                double points;
                if (!Units.TryParsePoints(field.Value, out points)) { field.Revert(); return; }
                Apply("the character spacing",
                      delegate (dynamic f) { f.TextRange.Font.Spacing = (float)points; });
            };
            _charSpacing.SetTip(Tip, Tips.Write("Character spacing",
                "The extra space between letters, in points. Negative numbers pull them"
                + " together.",
                "Scroll the wheel or press the arrow keys to change it by 0.1."));

            var alignRow = new RowStack(theme);
            alignRow.Add(_paragraph, _paragraph.PreferredLength);
            alignRow.Add(_columns, _columns.PreferredLength);
            alignRow.Add(_charSpacing, 54);
            alignRow.AddSpacer();
            AddRow("Align", alignRow);

            _columnCount = new DimField(theme) { IsPlain = true, Step = 1, StepFine = 1, StepCoarse = 2 };
            _columnCount.Committed += delegate (DimField field)
            {
                double count;
                if (!Units.TryParsePlain(field.Value, out count) || count < 1 || count > 16)
                    { field.Revert(); return; }
                int wanted = (int)Math.Round(count);
                Apply("the column count", delegate (dynamic f) { f.Column.Number = wanted; });
            };
            _columnCount.SetTip(Tip, Tips.Write("Columns",
                "How many columns the text flows in, 1 to 16."));

            _columnGap = new DimField(theme) { IsPoints = true, Step = 1, StepFine = 0.5, StepCoarse = 6 };
            _columnGap.Committed += delegate (DimField field)
            {
                double points;
                if (!Units.TryParsePoints(field.Value, out points) || points < 0) { field.Revert(); return; }
                Apply("the column spacing", delegate (dynamic f) { f.Column.Spacing = (float)points; });
            };
            _columnGap.SetTip(Tip, Tips.Write("Spacing", "The gap between columns, in points."));

            _columnsRow = new RowStack(theme);
            _columnsRow.Add(_columnCount, 54);
            _columnsRow.Add(_columnGap, 62);
            _columnsRow.AddSpacer();
            // NO WORD HERE, ON PURPOSE. The Columns button directly above opens this row,
            // so the label repeated it -- and at 55px it was the widest in the section,
            // dragging every other row 11px to the right and cropping the Character
            // Spacing field off the end of the Align row. An empty label keeps the row
            // lined up with its neighbours without paying for the width (owner, 2026-11-27).
            AddRow(string.Empty, _columnsRow);

            _autoFit = new ThemedCombo(theme);
            _autoFit.SetItems(AutoFitNames, 0);
            _autoFit.Picked += delegate (ThemedCombo combo)
            {
                if (combo.SelectedIndex < 0) return;
                int value = AutoFitValues[combo.SelectedIndex];
                Apply("autofit", delegate (dynamic f) { f.AutoSize = value; });
            };
            Tip.SetToolTip(_autoFit, Tips.Write("Autofit",
                "What happens when the text does not fit: nothing, the text shrinks, or the"
                + " shape grows to hold it."));
            AddRow("Autofit", _autoFit);

            ShowRow(_columnsRow, false);
        }

        /// <summary>
        /// A group answers 0 to HasTextFrame and then returns NULL from TextFrame2 rather
        /// than raising, so a section that did not ask would show four zeroes as though
        /// they were real margins.
        /// </summary>
        public override bool AppliesTo(ShapeContext context)
        {
            return context.HasSelection && context.HasTextFrame;
        }

        public override void Read(ShapeContext context)
        {
            if (_writing) return;
            _context = context;
            if (!AppliesTo(context)) { SetEnabled(false); _margins.Read(context, null); return; }

            SetEnabled(true);
            dynamic frame = null;
            try { frame = context.Range.TextFrame2; }
            catch (Exception ex) { Log.Error("reading TextFrame2", ex); }
            if (frame == null) { SetEnabled(false); _margins.Read(context, null); return; }

            _margins.Read(context, frame);

            double alignment;
            _paragraph.SelectedIndex =
                Om.TryNumber(delegate { return frame.TextRange.ParagraphFormat.Alignment; }, out alignment)
                ? Array.IndexOf(ParagraphValues, (int)alignment) : -1;

            double autoFit;
            _autoFit.SelectedIndex =
                Om.TryNumber(delegate { return frame.AutoSize; }, out autoFit)
                ? Array.IndexOf(AutoFitValues, (int)autoFit) : -1;

            double spacing;
            _charSpacing.Value = Om.TryNumber(delegate { return frame.TextRange.Font.Spacing; },
                                              out spacing) ? Units.FormatPoints(spacing) : string.Empty;

            double columnCount;
            _columnCount.Value = Om.TryNumber(delegate { return frame.Column.Number; }, out columnCount)
                                 ? Units.FormatPlain(columnCount) : string.Empty;
            double columnGap;
            _columnGap.Value = Om.TryNumber(delegate { return frame.Column.Spacing; }, out columnGap)
                               ? Units.FormatPoints(columnGap) : string.Empty;
        }

        private void SetEnabled(bool on)
        {
            _paragraph.Enabled = _autoFit.Enabled = _columns.Enabled = on;
            _charSpacing.SetEnabled(on);
            _columnCount.SetEnabled(on);
            _columnGap.SetEnabled(on);
            Invalidate();
        }

        private void ToggleColumns()
        {
            _columnsOpen = !_columnsOpen;
            ShowRow(_columnsRow, _columnsOpen);
            Arrange();
        }

        private void Apply(string what, Action<dynamic> write)
        {
            if (_context.Range == null) return;
            try
            {
                _writing = true;
                write(_context.Range.TextFrame2);
            }
            catch (Exception ex) { Log.Error("writing " + what, ex); }
            finally { _writing = false; Read(_context); }
        }
    }
}
