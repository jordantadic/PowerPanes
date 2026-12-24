using System;
using System.Drawing;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// The handful of object-model facts every section needs, in one place.
    ///
    /// Two of them are traps rather than conveniences, and both were measured against live
    /// PowerPoint rather than read anywhere: the "mixed" sentinel, and the fact that an
    /// Office color is BGR rather than RGB.
    /// </summary>
    internal static class Om
    {
        /// <summary>
        /// What Office returns from a ShapeRange whose shapes DISAGREE -- and from several
        /// properties of a line that is not visible at all. It is a perfectly ordinary int,
        /// so anything that reads a property without testing for it will happily apply
        /// -2147483648 as a real value: a width, a transparency, an arrowhead.
        /// Measured 2026-11-26: Line.Weight, Line.DashStyle and Line.Transparency all come
        /// back as this on a shape whose Line.Visible is 0.
        /// </summary>
        internal const int Mixed = int.MinValue;

        internal static bool IsMixed(double value)
        {
            return double.IsNaN(value) || value < -2.0e9;
        }

        /// <summary>
        /// Office colors are BGR, not RGB. `Fill.ForeColor.RGB = 255` is RED. Getting this
        /// backwards does not fail, it just swaps every color the pane shows and writes.
        /// </summary>
        internal static Color FromOle(int ole)
        {
            return Color.FromArgb(ole & 0xFF, (ole >> 8) & 0xFF, (ole >> 16) & 0xFF);
        }

        internal static int ToOle(Color color)
        {
            return color.R | (color.G << 8) | (color.B << 16);
        }

        /// <summary>
        /// Reads a late-bound property, answering false rather than throwing. PowerPoint
        /// raises for a property that does not apply to the selection -- and returns null,
        /// silently, for one that does not exist at all -- so every read in a pane that
        /// polls has to survive both.
        /// </summary>
        internal static bool TryRead<T>(Func<T> read, out T value)
        {
            value = default(T);
            try
            {
                object result = read();
                if (result == null) return false;
                value = (T)Convert.ChangeType(result, typeof(T));
                return true;
            }
            catch { return false; }
        }

        /// <summary>A number from PowerPoint, with the mixed sentinel reported as "no answer".</summary>
        internal static bool TryNumber(Func<object> read, out double value)
        {
            value = 0;
            try
            {
                object result = read();
                if (result == null) return false;
                value = Convert.ToDouble(result);
                return !IsMixed(value);
            }
            catch { return false; }
        }

        /// <summary>
        /// The same as TryNumber, for the many properties that are whole numbers in
        /// disguise -- an enum member crossing COM as a double. Rounds rather than
        /// truncates, because a value that arrives as 3.9999999 is a 4.
        /// </summary>
        internal static bool TryInt(Func<object> read, out int value)
        {
            double number;
            if (!TryNumber(read, out number)) { value = 0; return false; }
            value = (int)Math.Round(number);
            return true;
        }

        internal static bool TryColor(Func<object> read, out Color color)
        {
            color = Color.Empty;
            double value;
            if (!TryNumber(read, out value)) return false;
            int ole = (int)value;
            if (ole < 0) return false;
            color = FromOle(ole);
            return true;
        }

        /// <summary>Runs a write, logging rather than letting it escape into PowerPoint.</summary>
        internal static void Write(string what, Action write)
        {
            try { write(); }
            catch (Exception ex) { Log.Error("writing " + what, ex); }
        }
    }
}
