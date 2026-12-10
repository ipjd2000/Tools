using System;
using System.Globalization;

namespace LLDOCX.Formatting
{
    /// <summary>Converts editor text to optional values in points. Empty text means "Don't change".</summary>
    public static class FieldText
    {
        public const double PointsPerInch = 72;

        public static bool TryParseOptional(string text, double pointsPerUnit, CultureInfo culture, out double? points)
        {
            points = null;
            string t = (text ?? "").Trim();
            if (t.Length == 0) return true;
            double value;
            if (!double.TryParse(t, NumberStyles.Float, culture, out value) || double.IsNaN(value) || double.IsInfinity(value))
                return false;
            points = value * pointsPerUnit;
            return true;
        }

        public static string FormatOptional(double? points, double pointsPerUnit, CultureInfo culture)
        {
            if (points == null) return "";
            return Math.Round(points.Value / pointsPerUnit, 3).ToString("0.###", culture);
        }

        public static bool TryParseOptionalInt(string text, CultureInfo culture, out int? value)
        {
            value = null;
            string t = (text ?? "").Trim();
            if (t.Length == 0) return true;
            int n;
            if (!int.TryParse(t, NumberStyles.Integer, culture, out n)) return false;
            value = n;
            return true;
        }
    }
}
