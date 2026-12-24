using System;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>Where a measurement is taken from. PowerPoint offers these same two.</summary>
    internal enum MeasureFrom
    {
        TopLeft = 0,
        Center = 1
    }

    /// <summary>
    /// One shape's geometry in points, with the slide it sits on, and the arithmetic that
    /// turns it into the numbers shown in the pane.
    ///
    /// Worth knowing: PowerPoint's object model has no "measure from the center". Shape.Left
    /// and Shape.Top are ALWAYS the top-left corner. The From box in the Format pane is a
    /// display convention, nothing more, so the conversion has to happen here -- and it has
    /// to be exactly reversible, or a value would drift every time it is shown and typed back.
    ///
    /// No PowerPoint types, on purpose: this is the part that can be checked without
    /// opening PowerPoint at all.
    /// </summary>
    internal struct ShapeBox
    {
        internal double Left;
        internal double Top;
        internal double Width;
        internal double Height;
        internal double Rotation;
        internal double SlideWidth;
        internal double SlideHeight;

        /// <summary>The horizontal number to show, for the chosen anchor.</summary>
        internal double DisplayLeft(MeasureFrom anchor)
        {
            return anchor == MeasureFrom.Center
                ? Left + Width / 2.0 - SlideWidth / 2.0
                : Left;
        }

        internal double DisplayTop(MeasureFrom anchor)
        {
            return anchor == MeasureFrom.Center
                ? Top + Height / 2.0 - SlideHeight / 2.0
                : Top;
        }

        /// <summary>Turns a number typed into the horizontal box back into Shape.Left.</summary>
        internal double LeftFromDisplay(double shown, MeasureFrom anchor)
        {
            return anchor == MeasureFrom.Center
                ? shown + SlideWidth / 2.0 - Width / 2.0
                : shown;
        }

        internal double TopFromDisplay(double shown, MeasureFrom anchor)
        {
            return anchor == MeasureFrom.Center
                ? shown + SlideHeight / 2.0 - Height / 2.0
                : shown;
        }

        /// <summary>
        /// Has anything moved? Compared with a tolerance because these cross COM as singles,
        /// so a value written as a double comes back very slightly different and an exact
        /// comparison would report a change on every poll, forever.
        /// </summary>
        internal bool Matches(ShapeBox other)
        {
            return Near(Left, other.Left) && Near(Top, other.Top)
                && Near(Width, other.Width) && Near(Height, other.Height)
                && Near(Rotation, other.Rotation)
                && Near(SlideWidth, other.SlideWidth) && Near(SlideHeight, other.SlideHeight);
        }

        private static bool Near(double a, double b)
        {
            return Math.Abs(a - b) < 0.005;   // a twentieth of a point: far below one screen pixel
        }
    }
}
