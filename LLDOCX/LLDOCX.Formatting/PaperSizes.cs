using System;

namespace LLDOCX.Formatting
{
    public static class PaperSizes
    {
        public const double Tolerance = 2.0;

        public static void Portrait(PaperSize paper, out double width, out double height)
        {
            switch (paper)
            {
                case PaperSize.Legal: width = 612; height = 1008; return;
                case PaperSize.A4: width = 595.3; height = 841.9; return;
                default: width = 612; height = 792; return;
            }
        }

        /// <summary>The paper whose size matches, in either orientation, or null.</summary>
        public static PaperSize? Identify(double widthPt, double heightPt)
        {
            double shortSide = Math.Min(widthPt, heightPt), longSide = Math.Max(widthPt, heightPt);
            foreach (PaperSize p in Enum.GetValues(typeof(PaperSize)))
            {
                double w, h;
                Portrait(p, out w, out h);
                if (Math.Abs(w - shortSide) <= Tolerance && Math.Abs(h - longSide) <= Tolerance) return p;
            }
            return null;
        }
    }
}
