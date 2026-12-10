using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class OrganizationFormatsTests
{
    static FormatLoadResult Load() =>
        new FormatStore(Path.Combine(AppContext.BaseDirectory, "OrgFormats"),
                        Path.Combine(Path.GetTempPath(), "lldocx-none-" + Guid.NewGuid().ToString("N"))).LoadAll();

    static DocumentFormat Named(string name) => Load().Formats.Single(f => f.Name == name);

    [TestMethod]
    public void All_four_load_without_problems()
    {
        var result = Load();
        Assert.AreEqual(0, result.Problems.Count, string.Join(" | ", result.Problems.Select(p => p.FilePath + ": " + p.Reason)));
        CollectionAssert.AreEqual(new[] { "Letter", "Memo", "US Patent Application", "USPTO Response" },
            result.Formats.Select(f => f.Name).ToArray());
        Assert.IsTrue(result.Formats.All(f => f.Source == FormatSource.Organization));
    }

    [TestMethod]
    public void All_four_are_valid()
    {
        var all = Load().Formats;
        foreach (var f in all)
        {
            var problems = FormatValidator.Validate(f, all, null);
            Assert.AreEqual(0, problems.Count, f.Name + ": " + string.Join(" | ", problems.Select(p => p.Field + ": " + p.Message)));
        }
    }

    [TestMethod]
    public void Common_values()
    {
        foreach (var f in Load().Formats)
        {
            Assert.AreEqual(PaperSize.Letter, f.Page.Paper, f.Name);
            Assert.AreEqual(PageOrientation.Portrait, f.Page.Orientation, f.Name);
            Assert.AreEqual(72.0, f.Page.MarginTop, f.Name);
            Assert.AreEqual(72.0, f.Page.MarginLeft, f.Name);
            var body = f.GetRole(FormatRole.Body);
            Assert.AreEqual("Times New Roman", body.FontName, f.Name);
            Assert.AreEqual(12.0, body.FontSize, f.Name);
            Assert.AreEqual("#000000", body.Color, f.Name);
            Assert.AreEqual(TextAlignment.Left, body.Alignment, f.Name);
            Assert.AreEqual(LineSpacingRule.Single, f.GetRole(FormatRole.Footnote).LineSpacing, f.Name);
        }
    }

    [TestMethod]
    public void Patent_application()
    {
        var f = Named("US Patent Application");
        Assert.AreEqual(LineSpacingRule.Double, f.GetRole(FormatRole.Body).LineSpacing);
        Assert.AreEqual(LineSpacingRule.Double, f.GetRole(FormatRole.List).LineSpacing);
        Assert.AreEqual(AreaMode.LeaveAsIs, f.Page.Header.Mode);
        Assert.AreEqual(AreaMode.Replace, f.Page.Footer.Mode);
        Assert.AreEqual(AreaKind.Footer, f.Page.PageNumberPosition.Area);
        Assert.AreEqual(Slot.Center, f.Page.PageNumberPosition.Slot);
        Assert.AreEqual(1, f.Page.StartingPageNumber);
        Assert.IsTrue(f.DetectUnstyledHeadings);
    }

    [TestMethod]
    public void Uspto_response()
    {
        var f = Named("USPTO Response");
        Assert.AreEqual(LineSpacingRule.OnePointFive, f.GetRole(FormatRole.Body).LineSpacing);
        CollectionAssert.AreEqual(new[] { "Application No.", "Docket No." }, HeaderText.FieldLabels(f.Page));
        Assert.AreEqual("Page {page} of {pages}", f.Page.Footer.Center);
    }

    [TestMethod]
    public void Letter()
    {
        var f = Named("Letter");
        Assert.IsFalse(f.DetectUnstyledHeadings);
        Assert.IsTrue(f.Page.DifferentFirstPage.Value);
        Assert.AreEqual(AreaMode.LeaveAsIs, f.Page.FirstPageHeader.Mode);
        Assert.AreEqual("{date}", f.Page.Header.Center);
        Assert.AreEqual(12.0, f.GetRole(FormatRole.Body).SpaceAfter);
        Assert.IsNull(f.GetRole(FormatRole.Title));
        Assert.IsNull(f.GetRole(FormatRole.Heading1));
    }

    [TestMethod]
    public void Memo()
    {
        var f = Named("Memo");
        Assert.AreEqual(AreaMode.LeaveAsIs, f.Page.Header.Mode);
        Assert.AreEqual(AreaKind.Footer, f.Page.PageNumberPosition.Area);
        Assert.IsTrue(f.GetRole(FormatRole.Title).Bold.Value);
    }
}
