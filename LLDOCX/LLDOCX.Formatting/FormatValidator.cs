using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace LLDOCX.Formatting
{
    public enum ProblemSeverity { Error, Warning }

    public sealed class FormatProblem
    {
        public FormatProblem(string field, string message, ProblemSeverity severity)
        {
            Field = field; Message = message; Severity = severity;
        }
        public string Field { get; private set; }
        public string Message { get; private set; }
        public ProblemSeverity Severity { get; private set; }
    }

    public static class FormatValidator
    {
        public static readonly double[] AllowedBorderWidths = { 0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6 };
        public const double MinTextArea = 72;
        const double MaxLength = 1584;
        static readonly Regex HexColor = new Regex("^#[0-9A-Fa-f]{6}$");

        public static bool HasErrors(IEnumerable<FormatProblem> problems)
        {
            return problems.Any(p => p.Severity == ProblemSeverity.Error);
        }

        public static List<FormatProblem> Validate(DocumentFormat format, IEnumerable<DocumentFormat> otherFormats, Func<string, bool> isFontInstalled)
        {
            var problems = new List<FormatProblem>();
            CheckName(format, otherFormats ?? Enumerable.Empty<DocumentFormat>(), problems);
            CheckPage(format.Page ?? new PageSettings(), problems);
            if (format.Roles != null)
                foreach (var pair in format.Roles.OrderBy(p => p.Key))
                    if (pair.Value != null) CheckRole(pair.Key, pair.Value, isFontInstalled, problems);
            return problems;
        }

        public static string CheckFitsPaper(PageSettings page, double pageWidth, double pageHeight,
            double currentTop, double currentBottom, double currentLeft, double currentRight)
        {
            double top = page.MarginTop ?? currentTop, bottom = page.MarginBottom ?? currentBottom;
            double left = page.MarginLeft ?? currentLeft, right = page.MarginRight ?? currentRight;
            if (pageWidth - left - right < MinTextArea || pageHeight - top - bottom < MinTextArea)
                return "The margins leave less than 1 inch for text on this paper.";
            return null;
        }

        static void CheckName(DocumentFormat f, IEnumerable<DocumentFormat> others, List<FormatProblem> problems)
        {
            string name = (f.Name ?? "").Trim();
            if (name.Length == 0) { problems.Add(Error("name", "Enter a name.")); return; }
            foreach (var o in others)
            {
                if (o == null || string.Equals(o.Id, f.Id, StringComparison.OrdinalIgnoreCase)) continue;
                if (string.Equals((o.Name ?? "").Trim(), name, StringComparison.OrdinalIgnoreCase))
                {
                    problems.Add(Error("name", "Another format is already called \"" + name + "\"."));
                    return;
                }
            }
        }

        static void CheckPage(PageSettings page, List<FormatProblem> problems)
        {
            NonNegative(page.MarginTop, "page.marginTop", "Top margin", problems);
            NonNegative(page.MarginBottom, "page.marginBottom", "Bottom margin", problems);
            NonNegative(page.MarginLeft, "page.marginLeft", "Left margin", problems);
            NonNegative(page.MarginRight, "page.marginRight", "Right margin", problems);

            Defined(page.Paper, "page.paper", problems);
            Defined(page.Orientation, "page.orientation", problems);
            Defined(page.PageNumberStyle, "page.pageNumberStyle", problems);

            if (page.Paper != null && page.Orientation != null && Enum.IsDefined(typeof(PaperSize), page.Paper.Value)
                && Enum.IsDefined(typeof(PageOrientation), page.Orientation.Value))
            {
                double w, h;
                PaperSizes.Portrait(page.Paper.Value, out w, out h);
                if (page.Orientation == PageOrientation.Landscape) { double t = w; w = h; h = t; }
                string fit = CheckFitsPaper(page, w, h, 0, 0, 0, 0);
                if (fit != null) problems.Add(Error("page.margins", fit));
            }

            if (page.PageBorder != null) CheckBorder(page.PageBorder, "page.pageBorder", problems);
            if (page.StartingPageNumber != null && page.StartingPageNumber < 0)
                problems.Add(Error("page.startingPageNumber", "The starting page number must be 0 or more."));

            foreach (AreaKind kind in Enum.GetValues(typeof(AreaKind)))
            {
                var area = page.GetArea(kind);
                if (area == null) continue;
                Defined(area.Mode, "page." + AreaField(kind) + ".mode", problems);
                foreach (Slot slot in Enum.GetValues(typeof(Slot)))
                {
                    List<TextPart> parts;
                    string error;
                    if (!HeaderText.TryParse(area.GetSlot(slot), out parts, out error))
                        problems.Add(Error("page." + AreaField(kind) + "." + slot.ToString().ToLowerInvariant(), error));
                }
            }

            var pos = page.PageNumberPosition;
            if (pos != null)
            {
                if (!Enum.IsDefined(typeof(AreaKind), pos.Area) || !Enum.IsDefined(typeof(Slot), pos.Slot))
                    problems.Add(Error("page.pageNumberPosition", UnknownValue));
                else if (pos.Area != AreaKind.Header && pos.Area != AreaKind.Footer)
                    problems.Add(Error("page.pageNumberPosition", "Page numbers can go in the header or footer only."));
                else
                {
                    var area = page.GetArea(pos.Area);
                    string areaName = pos.Area == AreaKind.Header ? "header" : "footer";
                    if (area == null || area.Mode != AreaMode.Replace)
                        problems.Add(Error("page.pageNumberPosition", "Page numbers need the " + areaName + " set to Replace."));
                    else if (!string.IsNullOrEmpty(area.GetSlot(pos.Slot)))
                        problems.Add(Error("page.pageNumberPosition",
                            "That part of the " + areaName + " already has text. Use {page} in the text instead."));
                }
            }
        }

        static void CheckRole(FormatRole role, RoleSettings r, Func<string, bool> isFontInstalled, List<FormatProblem> problems)
        {
            string p = "roles." + role + ".";
            Defined(r.Alignment, p + "alignment", problems);
            Defined(r.LineSpacing, p + "lineSpacing", problems);
            if (!string.IsNullOrEmpty(r.FontName) && isFontInstalled != null && !isFontInstalled(r.FontName))
                problems.Add(new FormatProblem(p + "fontName", "The font \"" + r.FontName + "\" isn't installed on this PC.", ProblemSeverity.Warning));
            if (r.FontSize != null && (r.FontSize < 1 || r.FontSize > 1638))
                problems.Add(Error(p + "fontSize", "Font size must be 1 to 1638 points."));
            if (!string.IsNullOrEmpty(r.Color) && !HexColor.IsMatch(r.Color))
                problems.Add(Error(p + "color", "Color must be written as #RRGGBB."));

            if (r.LineSpacing == LineSpacingRule.Multiple && (r.LineSpacingValue == null || r.LineSpacingValue < 0.06 || r.LineSpacingValue > 132))
                problems.Add(Error(p + "lineSpacingValue", "Enter 0.06 to 132 lines."));
            if ((r.LineSpacing == LineSpacingRule.Exactly || r.LineSpacing == LineSpacingRule.AtLeast)
                && (r.LineSpacingValue == null || r.LineSpacingValue < 0.7 || r.LineSpacingValue > MaxLength))
                problems.Add(Error(p + "lineSpacingValue", "Enter 0.7 to 1584 points."));

            InRange(r.SpaceBefore, 0, MaxLength, p + "spaceBefore", "Space before must be between 0 and 1584 points.", problems);
            InRange(r.SpaceAfter, 0, MaxLength, p + "spaceAfter", "Space after must be between 0 and 1584 points.", problems);
            InRange(r.LeftIndent, -MaxLength, MaxLength, p + "leftIndent", "Left indent must be between -22 and 22 inches.", problems);
            InRange(r.RightIndent, -MaxLength, MaxLength, p + "rightIndent", "Right indent must be between -22 and 22 inches.", problems);
            InRange(r.FirstLineIndent, -MaxLength, MaxLength, p + "firstLineIndent", "First-line indent must be between -22 and 22 inches.", problems);
            if (r.Border != null) CheckBorder(r.Border, p + "border", problems);
        }

        static void CheckBorder(BorderSettings b, string field, List<FormatProblem> problems)
        {
            if ((b.Sides & ~BorderSides.All) != 0 || !Enum.IsDefined(typeof(BorderLine), b.Line))
                problems.Add(Error(field, UnknownValue));
            if (b.Sides == BorderSides.None) return;
            if (!AllowedBorderWidths.Contains(b.Width))
                problems.Add(Error(field, "Border width must be one of " + string.Join("; ", AllowedBorderWidths) + " points."));
            if (string.IsNullOrEmpty(b.Color) || !HexColor.IsMatch(b.Color))
                problems.Add(Error(field, "Border color must be written as #RRGGBB."));
        }

        const string UnknownValue = "This value isn't one LL-Docx recognizes.";

        static void Defined<T>(T? value, string field, List<FormatProblem> problems) where T : struct
        {
            if (value != null && !Enum.IsDefined(typeof(T), value.Value)) problems.Add(Error(field, UnknownValue));
        }

        static void Defined<T>(T value, string field, List<FormatProblem> problems) where T : struct
        {
            if (!Enum.IsDefined(typeof(T), value)) problems.Add(Error(field, UnknownValue));
        }

        static void NonNegative(double? value, string field, string label, List<FormatProblem> problems)
        {
            if (value != null && (value < 0 || value > MaxLength))
                problems.Add(Error(field, label + " must be between 0 and 22 inches."));
        }

        static void InRange(double? value, double min, double max, string field, string message, List<FormatProblem> problems)
        {
            if (value != null && (value < min || value > max)) problems.Add(Error(field, message));
        }

        static string AreaField(AreaKind kind)
        {
            switch (kind)
            {
                case AreaKind.Header: return "header";
                case AreaKind.Footer: return "footer";
                case AreaKind.FirstPageHeader: return "firstPageHeader";
                default: return "firstPageFooter";
            }
        }

        static FormatProblem Error(string field, string message)
        {
            return new FormatProblem(field, message, ProblemSeverity.Error);
        }
    }
}
