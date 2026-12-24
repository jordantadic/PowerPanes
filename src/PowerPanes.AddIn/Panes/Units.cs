using System;
using System.Globalization;
using Microsoft.Win32;

namespace PowerPanes.AddIn.Panes
{
    /// <summary>
    /// PowerPoint measures everything in points. People do not. This converts between the
    /// two and parses what somebody actually types into a box -- which is rarely a bare
    /// number, and is quite often a number with the unit stuck on the end.
    ///
    /// Deliberately free of PowerPoint, so it can be reasoned about and tested on its own.
    /// </summary>
    internal static class Units
    {
        internal const double PointsPerInch = 72.0;
        internal const double PointsPerCm = 72.0 / 2.54;
        internal const double PointsPerMm = 72.0 / 25.4;

        private static bool? _metric;

        /// <summary>
        /// Office follows the Windows measurement system rather than carrying its own
        /// setting: iMeasure is 1 for inches and 0 for metric.
        /// </summary>
        internal static bool Metric
        {
            get
            {
                if (_metric.HasValue) return _metric.Value;
                bool metric = false;
                try
                {
                    using (RegistryKey key = Registry.CurrentUser.OpenSubKey(@"Control Panel\International"))
                    {
                        if (key != null)
                        {
                            object value = key.GetValue("iMeasure");
                            if (value != null) metric = Convert.ToInt32(value.ToString()) == 0;
                        }
                    }
                }
                catch (Exception ex) { Log.Error("Units.Metric", ex); }
                _metric = metric;
                return metric;
            }
        }

        internal static string Suffix { get { return Metric ? "cm" : "\""; } }

        internal static double FromPoints(double points)
        {
            return Metric ? points / PointsPerCm : points / PointsPerInch;
        }

        internal static double ToPoints(double display)
        {
            return Metric ? display * PointsPerCm : display * PointsPerInch;
        }

        /// <summary>One step of an arrow key: a round number in whichever unit is in use.</summary>
        internal static double Step { get { return Metric ? 0.1 : 0.05; } }

        internal static string Format(double points)
        {
            double value = FromPoints(points);
            // Two decimals is what PowerPoint shows, and it is the resolution people
            // actually work at. Trailing zeros are kept so the numbers stay column-aligned.
            return value.ToString("0.00", CultureInfo.CurrentCulture) + Suffix;
        }

        /// <summary>
        /// A line weight, which PowerPoint measures in POINTS whatever the ruler is set to
        /// -- the Format Shape pane says "pt" to somebody whose slides are in centimeters.
        /// Formatting this like a length would quietly report a 2.25 pt line as 0.03".
        /// </summary>
        internal static string FormatPoints(double points)
        {
            return points.ToString("0.##", CultureInfo.CurrentCulture) + " pt";
        }

        internal static bool TryParsePoints(string text, out double points)
        {
            points = 0;
            if (string.IsNullOrEmpty(text)) return false;
            string trimmed = text.Trim().ToLowerInvariant();
            EndsWith(ref trimmed, "pt");
            trimmed = trimmed.Trim();
            if (trimmed.Length == 0) return false;
            return double.TryParse(trimmed, NumberStyles.Float, CultureInfo.CurrentCulture, out points)
                || double.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out points);
        }

        /// <summary>A bare number, for the values that are neither a length nor an angle --
        /// line spacing is a MULTIPLE of the line height and has no unit at all.</summary>
        internal static string FormatPlain(double value)
        {
            return value.ToString("0.##", CultureInfo.CurrentCulture);
        }

        internal static bool TryParsePlain(string text, out double value)
        {
            value = 0;
            if (string.IsNullOrEmpty(text)) return false;
            string trimmed = text.Trim();
            if (trimmed.Length == 0) return false;
            return double.TryParse(trimmed, NumberStyles.Float, CultureInfo.CurrentCulture, out value)
                || double.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out value);
        }

        internal static string FormatDegrees(double degrees)
        {
            return Math.Round(Normalize(degrees)).ToString("0", CultureInfo.CurrentCulture) + "°";
        }

        internal static double Normalize(double degrees)
        {
            double value = degrees % 360.0;
            if (value < 0) value += 360.0;
            return value;
        }

        /// <summary>
        /// Reads a typed measurement and returns it in POINTS. Accepts a bare number in the
        /// current unit, or an explicit unit: 3", 3 in, 7.5cm, 75 mm, 54pt. Returns false
        /// rather than guessing when the text is not a measurement at all.
        /// </summary>
        internal static bool TryParse(string text, out double points)
        {
            points = 0;
            if (string.IsNullOrEmpty(text)) return false;

            string trimmed = text.Trim().ToLowerInvariant();
            double factor = Metric ? PointsPerCm : PointsPerInch;

            // Longest suffixes first: "in" would otherwise never be reached past "i".
            if (EndsWith(ref trimmed, "cm")) factor = PointsPerCm;
            else if (EndsWith(ref trimmed, "mm")) factor = PointsPerMm;
            else if (EndsWith(ref trimmed, "pt")) factor = 1.0;
            else if (EndsWith(ref trimmed, "px")) factor = 1.0;
            else if (EndsWith(ref trimmed, "in")) factor = PointsPerInch;
            else if (EndsWith(ref trimmed, "\"")) factor = PointsPerInch;
            else if (EndsWith(ref trimmed, "''")) factor = PointsPerInch;

            trimmed = trimmed.Trim();
            if (trimmed.Length == 0) return false;

            double number;
            if (!double.TryParse(trimmed, NumberStyles.Float, CultureInfo.CurrentCulture, out number) &&
                !double.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out number))
                return false;

            points = number * factor;
            return true;
        }

        /// <summary>A plain number of degrees, with or without the degree sign.</summary>
        internal static bool TryParseDegrees(string text, out double degrees)
        {
            degrees = 0;
            if (string.IsNullOrEmpty(text)) return false;
            string trimmed = text.Trim();
            EndsWith(ref trimmed, "°");
            EndsWith(ref trimmed, "deg");
            trimmed = trimmed.Trim();
            if (trimmed.Length == 0) return false;
            return double.TryParse(trimmed, NumberStyles.Float, CultureInfo.CurrentCulture, out degrees)
                || double.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out degrees);
        }

        private static bool EndsWith(ref string text, string suffix)
        {
            if (!text.EndsWith(suffix, StringComparison.Ordinal)) return false;
            text = text.Substring(0, text.Length - suffix.Length);
            return true;
        }
    }
}
