using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.Windows.Forms;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Text: what the words look like -- font, size, weight, color and lists.
    ///
    /// WHERE THE TEXT SITS IN THE SHAPE LIVES IN TextBoxSection, above this one: margins,
    /// columns and autofit, split out at the owner's request. Both sections read the same
    /// TextFrame2 and each takes only its own half, so the split costs a few lines of
    /// frame-fetching and nothing else.
    ///
    /// THERE IS NO HIGHLIGHT HERE, and that is on purpose. A highlight can be SET through
    /// the object model but not removed -- Font.Highlight has no Visible, writing RGB -1
    /// gives WHITE rather than none, Type is read-only, and ExecuteMso refuses every id for
    /// it. A control that only goes one way does not belong in a pane whose whole job is to
    /// show the current state and let it be changed; the Home tab keeps it.
    /// </summary>
    internal class TextSection : LabeledSection
    {
        // Which button in the style strip is which.
        private const int StyleBold = 0, StyleItalic = 1, StyleUnderline = 2,
                          StyleStrike = 3, StyleShadow = 4, StyleAllCaps = 5, StyleSmallCaps = 6;

        private readonly ThemedCombo _fontName;
        private readonly DimField _fontSize;
        private readonly IconStrip _style;
        private readonly ColorRow _colorRow;
        private readonly ColorButton _color;
        private readonly ColorGrid _colorGrid;
        private readonly IconStrip _lists;
        private readonly IconStrip _levels;

        private ShapeContext _context = ShapeContext.Empty();
        private bool _writing;

        internal TextSection(PaneTheme theme) : base(theme)
        {
            _fontName = new ThemedCombo(theme);
            _fontName.SetItems(InstalledFonts(), -1);
            _fontName.Picked += delegate (ThemedCombo combo)
            {
                string name = combo.SelectedItem;
                Apply("the font", delegate (dynamic f) { f.TextRange.Font.Name = name; });
            };
            Tip.SetToolTip(_fontName, Tips.Write("Font",
                "Every font installed on this computer. PowerPoint's own list is not"
                + " reachable from an add-in -- it reports zero fonts -- so this is Windows'."));
            AddRow("Font", _fontName);

            _fontSize = new DimField(theme) { IsPoints = true, Step = 1, StepFine = 0.5, StepCoarse = 4 };
            _fontSize.Committed += delegate (DimField field)
            {
                double points;
                if (!Units.TryParsePoints(field.Value, out points) || points < 1) { field.Revert(); return; }
                Apply("the font size", delegate (dynamic f) { f.TextRange.Font.Size = (float)points; });
            };
            _fontSize.SetTip(Tip, Tips.Write("Font size",
                "In points.", "Scroll the wheel or press the arrow keys to change it.",
                "PowerPoint's own Ctrl+Shift+> and Ctrl+Shift+< step it up and down"
                + " without this box."));

            // NO GROW AND SHRINK BUTTONS. They walked PowerPoint's own size ladder,
            // which is a real convenience behind a ribbon -- but the wheel already does
            // it here, over the number itself, and two buttons that duplicate a gesture
            // the owner prefers are two buttons of width spent on nothing.
            var sizeRow = new RowStack(theme);
            sizeRow.Add(_fontSize, 58);
            sizeRow.AddSpacer();
            AddRow("Size", sizeRow);

            _style = new IconStrip(theme) { MultiToggle = true, Cell = 23 };
            _style.SetItems(Tip,
                Icon.Bold, Tips.Write(Tips.Keyed("Bold", "Ctrl+B"), "Heavier strokes."),
                Icon.Italic, Tips.Write(Tips.Keyed("Italic", "Ctrl+I"), "Sloped."),
                Icon.Underline, Tips.Write(Tips.Keyed("Underline", "Ctrl+U"),
                    "A line under the text."),
                Icon.Strikethrough, Tips.Write("Strikethrough", "A line through the text."),
                Icon.TextShadow, Tips.Write("Shadow", "A soft shadow behind the letters."),
                Icon.AllCaps, Tips.Write("All caps",
                    "Draws the text in capitals WITHOUT changing it, so it can be turned"
                    + " off again. PowerPoint's own Change Case rewrites the text instead,"
                    + " which cannot be undone once the formatting is lost."),
                Icon.SmallCaps, Tips.Write("Small caps",
                    "Capitals at a smaller size for the letters that were lowercase."));
            _style.Picked += delegate (IconStrip strip, int index) { SetStyle(index, strip.IsOn(index)); };
            AddRow("Style", _style);

            // PowerPoint's own Text Options offer No fill, and this is the same thing: the
            // letters stop being drawn. It is NOT "default color" -- there is no such
            // setting to return to -- so the tooltip says what it really does.
            _colorRow = new ColorRow(theme, Tip, Tips.Write("No fill",
                "Stops the letters being filled at all, which usually means invisible text.",
                "The same No fill PowerPoint's Text Options offer. It is not a reset: there"
                + " is no default color to go back to."));
            _colorRow.Cleared += delegate
            {
                CloseGrids();
                Apply("the text fill", delegate (dynamic f) { f.TextRange.Font.Fill.Visible = 0; });
            };
            _color = _colorRow.Button;
            Tip.SetToolTip(_color, Tips.Write("Text color",
                "A color from the theme follows the deck if the theme changes."));
            Tip.SetToolTip(_colorRow.Dropper, Tips.Write("Eyedropper",
                "Click, then click anywhere on the screen to take the color that is there."));
            _colorRow.Dropper.Previewing += delegate (Eyedropper d, Color c) { _color.Swatch = c; };
            _colorRow.Dropper.Picked += delegate (Eyedropper d, Color c) { SetTextColor(ColorChoice.Fixed(c)); };
            AddRow("Color", _colorRow);

            _colorGrid = new ColorGrid(theme);
            _colorGrid.Chosen += SetTextColor;
            _color.Clicked += delegate { ToggleGrid(_color, _colorGrid); };
            AddRow(null, _colorGrid, _colorGrid.Height);

            _lists = new IconStrip(theme) { MultiToggle = true };
            _lists.SetItems(Tip,
                Icon.Bullets, Tips.Write("Bullets", "A bullet in front of each paragraph."),
                Icon.Numbering, Tips.Write("Numbering", "A number in front of each paragraph."));
            _lists.Picked += delegate (IconStrip strip, int index) { SetList(index); };

            _levels = new IconStrip(theme) { ShowsSelection = false };
            _levels.SetItems(Tip,
                Icon.Outdent, Tips.Write(Tips.Keyed("Decrease level", "Alt+Shift+Left"),
                    "Moves the paragraph out one level."),
                Icon.Indent, Tips.Write(Tips.Keyed("Increase level", "Alt+Shift+Right"),
                    "Moves the paragraph in one level."));
            _levels.Picked += delegate (IconStrip strip, int index) { StepLevel(index == 1); };

            // Line spacing moved onto the margins drawing, beside the vertical alignment
            // buttons: both answer "where does the text sit down the shape".
            var listRow = new RowStack(theme);
            listRow.Add(_lists, _lists.PreferredLength);
            listRow.Add(_levels, _levels.PreferredLength);
            listRow.AddSpacer();
            AddRow("List", listRow);

            ShowRow(_colorGrid, false);
        }

        /// <summary>
        /// PowerPoint's own font list is unreachable: Application.FontNames reports a count
        /// of zero from an add-in. Windows knows, which is the same set anyway.
        /// </summary>
        private static IEnumerable<string> InstalledFonts()
        {
            var names = new List<string>();
            try
            {
                using (var fonts = new InstalledFontCollection())
                    foreach (FontFamily family in fonts.Families) names.Add(family.Name);
            }
            catch (Exception ex) { Log.Error("listing the installed fonts", ex); }
            names.Sort(StringComparer.CurrentCultureIgnoreCase);
            return names;
        }

        private void ToggleGrid(ColorButton button, ColorGrid grid)
        {
            bool open = !button.Open;
            button.Open = open;
            ShowRow(grid, open);
            Arrange();
        }

        private void CloseGrids()
        {
            _color.Open = false;
            ShowRow(_colorGrid, false);
            Arrange();
        }

        // ---------------- IFormatSection ----------------

        /// <summary>
        /// A group answers 0 to HasTextFrame and then returns NULL from TextFrame2 rather
        /// than raising, so a section that did not ask would show four zeroes as though they
        /// were real margins.
        /// </summary>
        public override bool AppliesTo(ShapeContext context)
        {
            return context.HasSelection && context.HasTextFrame;
        }

        public override void Read(ShapeContext context)
        {
            if (_writing) return;
            _context = context;
            if (!AppliesTo(context)) { SetEnabled(false); return; }

            SetEnabled(true);
            dynamic frame = null;
            try { frame = context.Range.TextFrame2; }
            catch (Exception ex) { Log.Error("reading TextFrame2", ex); }
            if (frame == null) { SetEnabled(false); return; }

            _colorGrid.ThemeColors = context.ThemeColors;

            string name;
            if (Om.TryRead(delegate { return (string)frame.TextRange.Font.Name; }, out name))
                _fontName.SelectedIndex = _fontName.Items.IndexOf(name);
            else _fontName.SelectedIndex = -1;

            double size;
            _fontSize.Value = Om.TryNumber(delegate { return frame.TextRange.Font.Size; }, out size)
                              ? Units.FormatPoints(size) : string.Empty;

            dynamic font = frame.TextRange.Font;
            _style.SetOn(StyleBold, IsOn(delegate { return font.Bold; }));
            _style.SetOn(StyleItalic, IsOn(delegate { return font.Italic; }));
            _style.SetOn(StyleUnderline, Value(delegate { return font.UnderlineStyle; }) > 0);
            _style.SetOn(StyleStrike, Value(delegate { return font.Strike; }) > 0);
            _style.SetOn(StyleShadow, IsOn(delegate { return font.Shadow.Visible; }));
            _style.SetOn(StyleAllCaps, Value(delegate { return font.Caps; }) == 2);
            _style.SetOn(StyleSmallCaps, Value(delegate { return font.Caps; }) == 1);

            Color color;
            if (Om.TryColor(delegate { return font.Fill.ForeColor.RGB; }, out color)) { _color.Swatch = color; _colorGrid.Current = color; }
            else _color.ShowMixed();

            dynamic para = frame.TextRange.ParagraphFormat;
            bool bulleted = IsOn(delegate { return para.Bullet.Visible; });
            double bulletType = Value(delegate { return para.Bullet.Type; });
            _lists.SetOn(0, bulleted && bulletType != 2);
            _lists.SetOn(1, bulleted && bulletType == 2);

        }

        /// <summary>msoTrue is -1. Anything else, including msoTriStateMixed, reads as off.</summary>
        private static bool IsOn(Func<object> read)
        {
            double value;
            return Om.TryNumber(read, out value) && value == -1;
        }

        private static double Value(Func<object> read)
        {
            double value;
            return Om.TryNumber(read, out value) ? value : 0;
        }

        private void SetEnabled(bool on)
        {
            _fontName.Enabled = on;
            _style.Enabled = on;
            _lists.Enabled = _levels.Enabled = on;
            _fontSize.SetEnabled(on);
            _colorRow.SetEnabled(on);
            Invalidate();
        }

        // ---------------- writing ----------------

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

        private void SetStyle(int index, bool on)
        {
            Apply("the text style", delegate (dynamic frame)
            {
                dynamic font = frame.TextRange.Font;
                switch (index)
                {
                    case StyleBold: font.Bold = on ? -1 : 0; break;
                    case StyleItalic: font.Italic = on ? -1 : 0; break;
                    case StyleUnderline: font.UnderlineStyle = on ? 2 : 0; break;
                    case StyleStrike: font.Strike = on ? 1 : 0; break;
                    case StyleShadow: font.Shadow.Visible = on ? -1 : 0; break;
                    // All caps and small caps are the same property, so turning one on has
                    // to turn the other off rather than leave two buttons both pressed.
                    case StyleAllCaps: font.Caps = on ? 2 : 0; break;
                    case StyleSmallCaps: font.Caps = on ? 1 : 0; break;
                }
            });
        }

        private void SetTextColor(ColorChoice choice)
        {
            _color.Swatch = choice.Rgb;
            CloseGrids();
            Apply("the text color", delegate (dynamic frame)
            {
                dynamic fore = frame.TextRange.Font.Fill.ForeColor;
                if (choice.IsTheme)
                {
                    fore.ObjectThemeColor = choice.ThemeColor;
                    fore.Brightness = (float)choice.Brightness;
                }
                else fore.RGB = Om.ToOle(choice.Rgb);
            });
        }

        private void SetList(int index)
        {
            bool on = _lists.IsOn(index);
            int type = index == 0 ? 1 : 2;      // msoBulletUnnumbered / msoBulletNumbered
            // The two are alternatives: turning numbering on has to take the bullet off.
            _lists.SetOn(index == 0 ? 1 : 0, false);

            Apply("the list", delegate (dynamic frame)
            {
                dynamic bullet = frame.TextRange.ParagraphFormat.Bullet;
                if (!on) { bullet.Visible = 0; return; }
                // Visible has to come first: switching it on restores whatever type was
                // last stored, which is not necessarily the one just asked for.
                bullet.Visible = -1;
                bullet.Type = type;
            });
        }

        private void StepLevel(bool deeper)
        {
            Apply("the list level", delegate (dynamic frame)
            {
                dynamic para = frame.TextRange.ParagraphFormat;
                double level;
                if (!Om.TryNumber(delegate { return para.IndentLevel; }, out level)) return;
                int wanted = (int)level + (deeper ? 1 : -1);
                para.IndentLevel = Math.Max(1, Math.Min(9, wanted));
            });
        }

    }
}
