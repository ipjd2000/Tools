using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

static class TestFormats
{
    /// <summary>A format with every setting filled in.</summary>
    public static DocumentFormat Full(string name = "Full")
    {
        var f = new DocumentFormat
        {
            Id = Guid.NewGuid().ToString("D"),
            Name = name,
            Description = "Every setting",
            DocumentType = "Test",
            DetectUnstyledHeadings = false,
        };
        f.Page.Paper = PaperSize.Letter;
        f.Page.Orientation = PageOrientation.Portrait;
        f.Page.MarginTop = 72; f.Page.MarginBottom = 72; f.Page.MarginLeft = 90; f.Page.MarginRight = 72;
        f.Page.PageBorder = new BorderSettings { Sides = BorderSides.All, Line = BorderLine.Double, Width = 0.75, Color = "#112233" };
        f.Page.DifferentFirstPage = true;
        f.Page.Header = new HeaderFooterArea { Mode = AreaMode.Replace, Left = "Docket {field:Docket No.}", Right = "{date}" };
        f.Page.Footer = new HeaderFooterArea { Mode = AreaMode.Replace };
        f.Page.PageNumberPosition = new PageNumberPosition { Area = AreaKind.Footer, Slot = Slot.Center };
        f.Page.PageNumberStyle = PageNumberStyle.LowerRoman;
        f.Page.StartingPageNumber = 3;
        f.Roles[FormatRole.Body] = new RoleSettings
        {
            FontName = "Times New Roman", FontSize = 12, Color = "#000000", Bold = false, Italic = false, AllCaps = false,
            Alignment = TextAlignment.Justified, LineSpacing = LineSpacingRule.Exactly, LineSpacingValue = 24,
            SpaceBefore = 0, SpaceAfter = 6, LeftIndent = 0, RightIndent = 0, FirstLineIndent = -18, KeepWithNext = false,
            Border = new BorderSettings { Sides = BorderSides.Top | BorderSides.Bottom, Line = BorderLine.Single, Width = 0.5, Color = "#000000" },
        };
        f.Roles[FormatRole.Heading1] = new RoleSettings { Bold = true, KeepWithNext = true };
        return f;
    }

    /// <summary>A valid format that changes nothing.</summary>
    public static DocumentFormat Empty(string name = "Empty") =>
        new DocumentFormat { Id = Guid.NewGuid().ToString("D"), Name = name };
}
