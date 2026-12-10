using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class FormatValidatorTests
{
    static List<FormatProblem> Check(DocumentFormat f, params DocumentFormat[] others) =>
        FormatValidator.Validate(f, others, name => name != "Missing Font");

    static void AssertError(DocumentFormat f, string field, string messagePart)
    {
        var problems = Check(f);
        Assert.IsTrue(problems.Any(p => p.Field == field && p.Severity == ProblemSeverity.Error && p.Message.Contains(messagePart)),
            "Expected error on " + field + "; got: " + string.Join(" | ", problems.Select(p => p.Field + ": " + p.Message)));
    }

    static DocumentFormat WithBody(RoleSettings body)
    {
        var f = TestFormats.Empty();
        f.Roles[FormatRole.Body] = body;
        return f;
    }

    [TestMethod]
    public void Full_and_empty_formats_are_valid()
    {
        Assert.AreEqual(0, Check(TestFormats.Full()).Count);
        Assert.AreEqual(0, Check(TestFormats.Empty()).Count);
    }

    [TestMethod]
    public void Name_is_required()
    {
        var f = TestFormats.Empty(" ");
        AssertError(f, "name", "Enter a name");
    }

    [TestMethod]
    public void Name_must_be_unique_ignoring_case_but_a_format_may_keep_its_own_name()
    {
        var f = TestFormats.Empty("Letter");
        var dup = new DocumentFormat { Id = Guid.NewGuid().ToString("D"), Name = " letter " };
        Assert.IsTrue(FormatValidator.Validate(dup, new[] { f }, null).Any(p => p.Field == "name" && p.Message.Contains("already called")));
        var sameFormat = FormatValidator.Validate(f, new[] { FormatSerializer.Clone(f) }, null);
        Assert.AreEqual(0, sameFormat.Count);
    }

    [DataTestMethod]
    [DataRow(0.5)]
    [DataRow(1639.0)]
    public void Font_size_out_of_range(double size)
    {
        AssertError(WithBody(new RoleSettings { FontSize = size }), "roles.Body.fontSize", "1 to 1638");
    }

    [TestMethod]
    public void Negative_spacing_is_an_error()
    {
        AssertError(WithBody(new RoleSettings { SpaceBefore = -1 }), "roles.Body.spaceBefore", "0");
        AssertError(WithBody(new RoleSettings { SpaceAfter = -1 }), "roles.Body.spaceAfter", "0");
    }

    [TestMethod]
    public void Indent_out_of_range_is_an_error()
    {
        AssertError(WithBody(new RoleSettings { FirstLineIndent = -2000 }), "roles.Body.firstLineIndent", "between");
    }

    [TestMethod]
    public void Color_must_be_hex()
    {
        AssertError(WithBody(new RoleSettings { Color = "black" }), "roles.Body.color", "#RRGGBB");
    }

    [TestMethod]
    public void Line_spacing_value_is_required_and_ranged_for_multiple_exactly_and_at_least()
    {
        AssertError(WithBody(new RoleSettings { LineSpacing = LineSpacingRule.Multiple }), "roles.Body.lineSpacingValue", "lines");
        AssertError(WithBody(new RoleSettings { LineSpacing = LineSpacingRule.Multiple, LineSpacingValue = 200 }), "roles.Body.lineSpacingValue", "lines");
        AssertError(WithBody(new RoleSettings { LineSpacing = LineSpacingRule.Exactly }), "roles.Body.lineSpacingValue", "points");
        AssertError(WithBody(new RoleSettings { LineSpacing = LineSpacingRule.AtLeast, LineSpacingValue = 0.1 }), "roles.Body.lineSpacingValue", "points");
        Assert.AreEqual(0, Check(WithBody(new RoleSettings { LineSpacing = LineSpacingRule.Double })).Count);
    }

    [TestMethod]
    public void Border_width_and_color_are_checked()
    {
        AssertError(WithBody(new RoleSettings { Border = new BorderSettings { Sides = BorderSides.All, Width = 0.6 } }), "roles.Body.border", "width");
        AssertError(WithBody(new RoleSettings { Border = new BorderSettings { Sides = BorderSides.All, Color = "red" } }), "roles.Body.border", "#RRGGBB");
        var f = TestFormats.Empty();
        f.Page.PageBorder = new BorderSettings { Sides = BorderSides.All, Width = 7 };
        AssertError(f, "page.pageBorder", "width");
    }

    [TestMethod]
    public void Missing_font_is_only_a_warning()
    {
        var problems = Check(WithBody(new RoleSettings { FontName = "Missing Font" }));
        Assert.AreEqual(1, problems.Count);
        Assert.AreEqual(ProblemSeverity.Warning, problems[0].Severity);
        Assert.AreEqual("roles.Body.fontName", problems[0].Field);
        Assert.IsFalse(FormatValidator.HasErrors(problems));
    }

    [TestMethod]
    public void Font_check_is_skipped_without_a_lookup()
    {
        Assert.AreEqual(0, FormatValidator.Validate(WithBody(new RoleSettings { FontName = "Missing Font" }), new DocumentFormat[0], null).Count);
    }

    [TestMethod]
    public void Negative_margin_is_an_error()
    {
        var f = TestFormats.Empty();
        f.Page.MarginLeft = -1;
        AssertError(f, "page.marginLeft", "0");
    }

    [TestMethod]
    public void Margins_that_leave_no_room_are_an_error_when_paper_and_orientation_are_set()
    {
        var f = TestFormats.Empty();
        f.Page.Paper = PaperSize.Letter;
        f.Page.Orientation = PageOrientation.Portrait;
        f.Page.MarginLeft = 300; f.Page.MarginRight = 250; // 612 - 550 = 62 < 72
        AssertError(f, "page.margins", "1 inch");
        f.Page.Orientation = null; // checked at Apply instead
        Assert.AreEqual(0, Check(f).Count);
    }

    [TestMethod]
    public void CheckFitsPaper_uses_current_margins_for_dont_change()
    {
        var page = new PageSettings { MarginLeft = 300 };
        Assert.IsNull(FormatValidator.CheckFitsPaper(page, 612, 792, 72, 72, 72, 72));     // 612-300-72 = 240
        Assert.IsNotNull(FormatValidator.CheckFitsPaper(page, 612, 792, 72, 72, 72, 250));  // 612-300-250 = 62
        Assert.IsNotNull(FormatValidator.CheckFitsPaper(new PageSettings { MarginTop = 400, MarginBottom = 330 }, 612, 792, 0, 0, 0, 0));
    }

    [TestMethod]
    public void Starting_page_number_cannot_be_negative()
    {
        var f = TestFormats.Empty();
        f.Page.StartingPageNumber = -1;
        AssertError(f, "page.startingPageNumber", "0");
    }

    [TestMethod]
    public void Malformed_header_text_is_an_error_on_its_slot()
    {
        var f = TestFormats.Empty();
        f.Page.FirstPageFooter = new HeaderFooterArea { Mode = AreaMode.Replace, Right = "{pagenum}" };
        AssertError(f, "page.firstPageFooter.right", "Unknown code");
    }

    [TestMethod]
    public void Page_number_position_needs_a_replace_area_and_an_empty_slot()
    {
        var f = TestFormats.Empty();
        f.Page.PageNumberPosition = new PageNumberPosition { Area = AreaKind.Footer, Slot = Slot.Center };
        AssertError(f, "page.pageNumberPosition", "Replace");

        f.Page.Footer = new HeaderFooterArea { Mode = AreaMode.Replace, Center = "Page" };
        AssertError(f, "page.pageNumberPosition", "already has text");

        f.Page.PageNumberPosition = new PageNumberPosition { Area = AreaKind.FirstPageFooter, Slot = Slot.Left };
        AssertError(f, "page.pageNumberPosition", "header or footer");
    }

    [TestMethod]
    public void Undefined_enum_values_are_errors()
    {
        var f = TestFormats.Empty();
        f.Page.Paper = (PaperSize)7;
        AssertError(f, "page.paper", "recognizes");

        f = TestFormats.Empty();
        f.Page.Orientation = (PageOrientation)7;
        AssertError(f, "page.orientation", "recognizes");

        f = TestFormats.Empty();
        f.Page.PageNumberStyle = (PageNumberStyle)9;
        AssertError(f, "page.pageNumberStyle", "recognizes");

        f = TestFormats.Empty();
        f.Page.PageNumberPosition = new PageNumberPosition { Area = AreaKind.Footer, Slot = (Slot)5 };
        AssertError(f, "page.pageNumberPosition", "recognizes");

        f = TestFormats.Empty();
        f.Page.Header.Mode = (AreaMode)3;
        AssertError(f, "page.header.mode", "recognizes");

        f = TestFormats.Empty();
        f.Page.PageBorder = new BorderSettings { Sides = BorderSides.All, Line = (BorderLine)9 };
        AssertError(f, "page.pageBorder", "recognizes");

        AssertError(WithBody(new RoleSettings { Alignment = (TextAlignment)9 }), "roles.Body.alignment", "recognizes");
        AssertError(WithBody(new RoleSettings { LineSpacing = (LineSpacingRule)9 }), "roles.Body.lineSpacing", "recognizes");
    }

    [TestMethod]
    public void Undefined_border_side_bits_are_errors()
    {
        var f = TestFormats.Empty();
        f.Page.PageBorder = new BorderSettings { Sides = (BorderSides)16 };
        AssertError(f, "page.pageBorder", "recognizes");
        AssertError(WithBody(new RoleSettings { Border = new BorderSettings { Sides = (BorderSides)32 | BorderSides.Top } }), "roles.Body.border", "recognizes");
    }

    [TestMethod]
    public void Border_width_message_uses_semicolons()
    {
        var f = TestFormats.Empty();
        f.Page.PageBorder = new BorderSettings { Sides = BorderSides.All, Width = 5 };
        AssertError(f, "page.pageBorder", "0.25; 0.5; 0.75");
    }
}
