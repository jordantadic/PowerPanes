using System;
using System.Drawing;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// Colors for the pane, following whichever Office theme the user has chosen.
    ///
    /// A task pane is drawn by us, not by Office, so nothing about it follows the theme
    /// automatically. A white pane docked inside a black PowerPoint does not read as a
    /// deliberate design; it reads as something that failed to load.
    ///
    /// THE COLORS ARE THE LOGO'S (2026-12-24): teal #00708C, orange #FF6B00, and navy
    /// #14212B. On a dark pane the logo's teal measures about 2.9:1, too faint for
    /// one-pixel lines, so Dark() uses a lighter tint of the same hue and keeps the real
    /// teal for icons that are not chosen. The backgrounds stay Office's, not the logo's:
    /// matching the window around the pane matters more.
    /// </summary>
    internal class PaneTheme
    {
        internal Color Background;
        internal Color Text;
        internal Color Muted;
        internal Color FieldBack;
        internal Color FieldBorder;
        internal Color FieldBorderHot;
        internal Color SlideFill;
        internal Color SlideLine;
        internal Color ShapeFill;
        internal Color ShapeLine;
        internal Color SizeDim;        // the dimensions of the shape itself

        /// <summary>
        /// The distance from the slide edge: the dashed anchor guides, the two anchor dots,
        /// and the focus ring on a position box.
        ///
        /// IT IS THE ACCENT NOW, in both themes, and so is <see cref="ShapeLine"/>
        /// (owner, 2026-12-04, of the Size &amp; Position and Text Layout drawings: "make
        /// sure the blues are updated to the new blue color"). There were three blues in
        /// the pane -- a selection blue, a shape-outline blue and a position-dimension blue
        /// -- which is two more than anything here needs to say. Nothing is lost by folding
        /// them: none of the three is ever shown beside another as a contrast.
        ///
        /// They are kept as separate NAMES rather than collapsed into Accent, because what
        /// they mean is still three different things and the owner may well want them apart
        /// again. A rename is free; a merge is not.
        /// </summary>
        internal Color PositionDim;
        internal Color Accent;

        /// <summary>
        /// THE ACCENT, TURNED DOWN: what an icon is drawn in when it is NOT the one
        /// chosen.
        ///
        /// The owner, 2026-12-04: "this lighter blue is what we're using for selections
        /// throughout the UI ... can we use a darker blue for the unselected Transition
        /// icons?" The Transition row sets <see cref="IconStrip.Tint"/>, and a tint
        /// outranks the chosen color by design -- so every one of the five was drawn in
        /// the selection blue and the picked one had only its box to say so. Two tones of
        /// one hue say it in the ink as well, without adding a second color to the pane.
        ///
        /// Only a strip that sets <see cref="IconStrip.TintIdle"/> uses it. The entrance
        /// and exit rows deliberately do not: their green and red are a FACT about the
        /// effect, and dimming an exit effect because it is not selected would make the
        /// color mean two things at once.
        /// </summary>
        internal Color AccentDim;

        /// <summary>
        /// THE COLOR OF "DO THIS NEXT", and deliberately not Accent.
        ///
        /// Accent is this pane's ordinary voice -- a picked row, a pressed button, a
        /// dimension line. A step the add-in is waiting for has to read as different from
        /// all of that at a glance, and the owner asked for it by name (2026-12-03: "can
        /// we highlight the color of the Insert Zooms orange instead of blue to make it
        /// stand out even more"). Orange is also the one hue nothing else in the pane
        /// uses for a control: Emphasis and Paint are yellows, and both describe an
        /// animation or a brush rather than an instruction.
        /// </summary>
        internal Color Nudge;

        /// <summary>
        /// COLOR THAT MEANS SOMETHING, not decoration (owner's request, 2026-11-30): "If
        /// it's possible to integrate color into our pane icons, I really think it would
        /// help with recognition."
        ///
        /// Each of these is a FACT about what the button does, which is the test for whether
        /// a color belongs in an icon at all: entrance effects are green and exit effects
        /// red because that is the one thing about an effect that cannot be read off its
        /// shape, and the Format Painter's paint is yellow because Office's own is. A color
        /// chosen because the row looked drab would fail that test, and would also be the
        /// thing that makes a pane of drawn glyphs look like a toy.
        ///
        /// They are theme-aware for the ordinary reason: a green that reads on white is too
        /// dark to see on 0x1F1F1F, and this pane already follows Office's theme everywhere
        /// else.
        /// </summary>
        internal Color Entrance;       // an effect bringing something ON
        internal Color Exit;           // an effect taking something OFF
        internal Color Emphasis;       // an effect that changes something already on screen
        internal Color Paint;          // the Format Painter's paint

        /// <summary>
        /// How big the drawn buttons are, as a percentage: 100, 125 or 150.
        ///
        /// NOTHING ABOUT THESE PANES IS SIZED BY OFFICE. Every control is drawn onto a plain
        /// Control, so every size is one of our own numbers, and the icons are drawing code
        /// rather than bitmaps -- which is what makes enlarging them free of blurring and
        /// free of re-exporting anything.
        ///
        /// IT HAS TO MOVE EVERYTHING AT ONCE OR IT BREAKS. A 33px glyph inside a 22px row
        /// clips, so the cells, the row heights, the padding and the font all come through
        /// here. That is the whole reason this is one factor on the theme rather than a
        /// number edited in sixteen places.
        /// </summary>
        internal int Scale = 100;

        /// <summary>A pixel size, scaled. Rounded, never truncated: 22 at 125% is 28, not 27.</summary>
        internal int S(int pixels)
        {
            return Scale == 100 ? pixels : (int)Math.Round(pixels * Scale / 100.0);
        }

        /// <summary>A font size, scaled, with the same rounding story as <see cref="S"/>.</summary>
        internal float Points(float points)
        {
            return Scale == 100 ? points : (float)Math.Round(points * Scale / 100.0, 2);
        }

        internal static PaneTheme Current()
        {
            PaneTheme theme = OfficeTheme.IsDark() ? Dark() : Light();
            theme.Scale = ReadScale();
            return theme;
        }

        /// <summary>
        /// The owner's choice, clamped to the three the ribbon offers.
        ///
        /// ANYTHING ELSE READS AS 100 rather than being honoured. A stored 400 would produce
        /// a pane whose single row is taller than the window, with no way to reach the
        /// control that would put it back -- so the unexpected value is the one case where
        /// ignoring what is written down is kinder than obeying it.
        /// </summary>
        private static int ReadScale()
        {
            int stored = Settings.ReadInt(Settings.ButtonScale, 100);
            return stored == 125 || stored == 150 ? stored : 100;
        }

        private static PaneTheme Light()
        {
            return new PaneTheme
            {
                Background     = Color.FromArgb(0xFF, 0xFF, 0xFF),
                Text           = Color.FromArgb(0x26, 0x26, 0x26),
                Muted          = Color.FromArgb(0x86, 0x86, 0x86),
                FieldBack      = Color.FromArgb(0xFF, 0xFF, 0xFF),
                FieldBorder    = Color.FromArgb(0xB4, 0xB4, 0xB4),
                FieldBorderHot = Color.FromArgb(0x00, 0x70, 0x8C),
                SlideFill      = Color.FromArgb(0xFA, 0xFA, 0xFA),
                SlideLine      = Color.FromArgb(0x9A, 0x9A, 0x9A),
                ShapeFill      = Color.FromArgb(0xEE, 0xF6, 0xF8),
                ShapeLine      = Color.FromArgb(0x00, 0x70, 0x8C),
                SizeDim        = Color.FromArgb(0x00, 0x70, 0x8C),
                PositionDim    = Color.FromArgb(0x00, 0x70, 0x8C),
                Accent         = Color.FromArgb(0x00, 0x70, 0x8C),
                AccentDim      = Color.FromArgb(0x14, 0x21, 0x2B),
                Nudge          = Color.FromArgb(0xFF, 0x6B, 0x00),
                Entrance       = Color.FromArgb(0x2E, 0x7D, 0x32),
                Exit           = Color.FromArgb(0xC0, 0x39, 0x2B),
                Emphasis       = Color.FromArgb(0xD1, 0x92, 0x0A),
                Paint          = Color.FromArgb(0xE8, 0xB0, 0x1E)
            };
        }

        private static PaneTheme Dark()
        {
            return new PaneTheme
            {
                Background     = Color.FromArgb(0x1F, 0x1F, 0x1F),
                Text           = Color.FromArgb(0xE6, 0xE6, 0xE6),
                Muted          = Color.FromArgb(0x95, 0x95, 0x95),
                FieldBack      = Color.FromArgb(0x2D, 0x2D, 0x2D),
                FieldBorder    = Color.FromArgb(0x55, 0x55, 0x55),
                FieldBorderHot = Color.FromArgb(0x35, 0xB0, 0xCB),
                SlideFill      = Color.FromArgb(0x26, 0x26, 0x26),
                SlideLine      = Color.FromArgb(0x70, 0x70, 0x70),
                ShapeFill      = Color.FromArgb(0x24, 0x34, 0x3A),
                ShapeLine      = Color.FromArgb(0x35, 0xB0, 0xCB),
                SizeDim        = Color.FromArgb(0x35, 0xB0, 0xCB),
                PositionDim    = Color.FromArgb(0x35, 0xB0, 0xCB),
                Accent         = Color.FromArgb(0x35, 0xB0, 0xCB),
                AccentDim      = Color.FromArgb(0x00, 0x70, 0x8C),
                Nudge          = Color.FromArgb(0xFF, 0x6B, 0x00),
                Entrance       = Color.FromArgb(0x6C, 0xC4, 0x72),
                Exit           = Color.FromArgb(0xE8, 0x6A, 0x62),
                Emphasis       = Color.FromArgb(0xE8, 0xB7, 0x3A),
                Paint          = Color.FromArgb(0xF2, 0xC4, 0x3D)
            };
        }
    }
}
