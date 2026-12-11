using System;
using System.Globalization;
using LLDOCX.Formatting;
using Word = Microsoft.Office.Interop.Word;

namespace LLDOCX.Formatter
{
    /// <summary>Writes RoleSettings to a Word style or paragraph. Null settings are left untouched.</summary>
    static class StyleWriter
    {
        const int WordTrue = -1, WordFalse = 0;

        /// <summary>#RRGGBB to Word's BGR color number.</summary>
        public static int ToWordColor(string hex)
        {
            int r = int.Parse(hex.Substring(1, 2), NumberStyles.HexNumber);
            int g = int.Parse(hex.Substring(3, 2), NumberStyles.HexNumber);
            int b = int.Parse(hex.Substring(5, 2), NumberStyles.HexNumber);
            return r + (g << 8) + (b << 16);
        }

        public static void WriteFont(Word.Font font, RoleSettings r, bool includeBoldItalic)
        {
            if (!string.IsNullOrEmpty(r.FontName)) font.Name = r.FontName;
            if (r.FontSize != null) font.Size = (float)r.FontSize.Value;
            if (!string.IsNullOrEmpty(r.Color)) font.Color = (Word.WdColor)ToWordColor(r.Color);
            if (r.AllCaps != null) font.AllCaps = r.AllCaps.Value ? WordTrue : WordFalse;
            if (!includeBoldItalic) return;
            if (r.Bold != null) font.Bold = r.Bold.Value ? WordTrue : WordFalse;
            if (r.Italic != null) font.Italic = r.Italic.Value ? WordTrue : WordFalse;
        }

        public static void WriteParagraph(Word.ParagraphFormat pf, RoleSettings r, bool skipIndents = false)
        {
            if (r.Alignment != null) pf.Alignment = ToWord(r.Alignment.Value);
            if (r.LineSpacing != null)
            {
                switch (r.LineSpacing.Value)
                {
                    case LineSpacingRule.Single: pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle; break;
                    case LineSpacingRule.OnePointFive: pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpace1pt5; break;
                    case LineSpacingRule.Double: pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceDouble; break;
                    case LineSpacingRule.Multiple:
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                        pf.LineSpacing = (float)(r.LineSpacingValue.Value * 12); // Word measures multiples in points of 12
                        break;
                    case LineSpacingRule.Exactly:
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
                        pf.LineSpacing = (float)r.LineSpacingValue.Value;
                        break;
                    case LineSpacingRule.AtLeast:
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceAtLeast;
                        pf.LineSpacing = (float)r.LineSpacingValue.Value;
                        break;
                }
            }
            if (r.SpaceBefore != null) pf.SpaceBefore = (float)r.SpaceBefore.Value;
            if (r.SpaceAfter != null) pf.SpaceAfter = (float)r.SpaceAfter.Value;
            if (!skipIndents && r.LeftIndent != null) pf.LeftIndent = (float)r.LeftIndent.Value;
            if (r.RightIndent != null) pf.RightIndent = (float)r.RightIndent.Value;
            if (!skipIndents && r.FirstLineIndent != null) pf.FirstLineIndent = (float)r.FirstLineIndent.Value;
            if (r.KeepWithNext != null) pf.KeepWithNext = r.KeepWithNext.Value ? WordTrue : WordFalse;
            if (r.Border != null) WriteBorders(pf.Borders, r.Border);
        }

        public static void WriteBorders(Word.Borders borders, BorderSettings b)
        {
            WriteSide(borders, Word.WdBorderType.wdBorderTop, (b.Sides & BorderSides.Top) != 0, b);
            WriteSide(borders, Word.WdBorderType.wdBorderBottom, (b.Sides & BorderSides.Bottom) != 0, b);
            WriteSide(borders, Word.WdBorderType.wdBorderLeft, (b.Sides & BorderSides.Left) != 0, b);
            WriteSide(borders, Word.WdBorderType.wdBorderRight, (b.Sides & BorderSides.Right) != 0, b);
        }

        static void WriteSide(Word.Borders borders, Word.WdBorderType side, bool on, BorderSettings b)
        {
            var border = borders[side];
            if (!on) { border.LineStyle = Word.WdLineStyle.wdLineStyleNone; return; }
            border.LineStyle = ToWord(b.Line);
            border.LineWidth = ToWordWidth(b.Width);
            border.Color = (Word.WdColor)ToWordColor(b.Color);
        }

        static Word.WdParagraphAlignment ToWord(TextAlignment a)
        {
            switch (a)
            {
                case TextAlignment.Center: return Word.WdParagraphAlignment.wdAlignParagraphCenter;
                case TextAlignment.Right: return Word.WdParagraphAlignment.wdAlignParagraphRight;
                case TextAlignment.Justified: return Word.WdParagraphAlignment.wdAlignParagraphJustify;
                default: return Word.WdParagraphAlignment.wdAlignParagraphLeft;
            }
        }

        static Word.WdLineStyle ToWord(BorderLine line)
        {
            switch (line)
            {
                case BorderLine.Double: return Word.WdLineStyle.wdLineStyleDouble;
                case BorderLine.Dotted: return Word.WdLineStyle.wdLineStyleDot;
                case BorderLine.Dashed: return Word.WdLineStyle.wdLineStyleDashSmallGap;
                default: return Word.WdLineStyle.wdLineStyleSingle;
            }
        }

        static Word.WdLineWidth ToWordWidth(double width)
        {
            if (width <= 0.25) return Word.WdLineWidth.wdLineWidth025pt;
            if (width <= 0.5) return Word.WdLineWidth.wdLineWidth050pt;
            if (width <= 0.75) return Word.WdLineWidth.wdLineWidth075pt;
            if (width <= 1) return Word.WdLineWidth.wdLineWidth100pt;
            if (width <= 1.5) return Word.WdLineWidth.wdLineWidth150pt;
            if (width <= 2.25) return Word.WdLineWidth.wdLineWidth225pt;
            if (width <= 3) return Word.WdLineWidth.wdLineWidth300pt;
            if (width <= 4.5) return Word.WdLineWidth.wdLineWidth450pt;
            return Word.WdLineWidth.wdLineWidth600pt;
        }
    }
}
