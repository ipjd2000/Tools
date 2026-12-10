using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class HeaderTextTests
{
    static List<TextPart> Parse(string s)
    {
        Assert.IsTrue(HeaderText.TryParse(s, out var parts, out var error), error);
        return parts;
    }

    static string Error(string s)
    {
        Assert.IsFalse(HeaderText.TryParse(s, out _, out var error));
        return error;
    }

    [TestMethod]
    public void Empty_and_null_give_no_parts()
    {
        Assert.AreEqual(0, Parse(null).Count);
        Assert.AreEqual(0, Parse("").Count);
    }

    [TestMethod]
    public void Plain_text_is_one_part()
    {
        var p = Parse("Attorney Docket");
        Assert.AreEqual(1, p.Count);
        Assert.AreEqual(TokenKind.Text, p[0].Kind);
        Assert.AreEqual("Attorney Docket", p[0].Value);
    }

    [TestMethod]
    public void Codes_are_recognized_ignoring_case()
    {
        var p = Parse("Page {PAGE} of {pages} {Date} {filename}");
        CollectionAssert.AreEqual(
            new[] { TokenKind.Text, TokenKind.Page, TokenKind.Text, TokenKind.Pages, TokenKind.Text, TokenKind.Date, TokenKind.Text, TokenKind.FileName },
            p.Select(x => x.Kind).ToArray());
        Assert.AreEqual("Page ", p[0].Value);
        Assert.AreEqual(" of ", p[2].Value);
    }

    [TestMethod]
    public void Field_label_is_trimmed()
    {
        var p = Parse("No. {field:  Application No. }");
        Assert.AreEqual(TokenKind.Field, p[1].Kind);
        Assert.AreEqual("Application No.", p[1].Value);
    }

    [TestMethod]
    public void Doubled_braces_are_literal_and_merge_with_text()
    {
        var p = Parse("a {{b}} c");
        Assert.AreEqual(1, p.Count);
        Assert.AreEqual("a {b} c", p[0].Value);
    }

    [DataTestMethod]
    [DataRow("Page {page", "no matching")]
    [DataRow("Page }", "no matching")]
    [DataRow("{pagenumber}", "Unknown code")]
    [DataRow("{}", "Unknown code")]
    [DataRow("{field:}", "label")]
    [DataRow("{field:   }", "label")]
    [DataRow("{field:12345678901234567890123456789012345678901}", "label")]
    [DataRow("{field:a{b}", "can't contain")]
    public void Malformed_text_reports_a_reason(string text, string reasonPart)
    {
        StringAssert.Contains(Error(text), reasonPart);
    }

    [TestMethod]
    public void Field_labels_come_from_replace_areas_only_in_order_without_duplicates()
    {
        var page = new PageSettings();
        page.Header = new HeaderFooterArea { Mode = AreaMode.Replace, Left = "{field:Docket No.}", Right = "{field:Client}" };
        page.Footer = new HeaderFooterArea { Mode = AreaMode.Replace, Center = "{field:docket no.} {field:Matter}" };
        page.FirstPageHeader = new HeaderFooterArea { Mode = AreaMode.LeaveAsIs, Left = "{field:Ignored}" };
        CollectionAssert.AreEqual(new[] { "Docket No.", "Client", "Matter" }, HeaderText.FieldLabels(page));
    }

    [TestMethod]
    public void Field_labels_skip_malformed_text()
    {
        var page = new PageSettings();
        page.Header = new HeaderFooterArea { Mode = AreaMode.Replace, Left = "{field:A", Right = "{field:B}" };
        CollectionAssert.AreEqual(new[] { "B" }, HeaderText.FieldLabels(page));
    }

    [TestMethod]
    public void Slot_text_adds_the_page_number_where_positioned()
    {
        var page = new PageSettings
        {
            Footer = new HeaderFooterArea { Mode = AreaMode.Replace, Left = "Confidential" },
            PageNumberPosition = new PageNumberPosition { Area = AreaKind.Footer, Slot = Slot.Center },
        };
        Assert.AreEqual("{page}", HeaderText.SlotText(page, AreaKind.Footer, Slot.Center));
        Assert.AreEqual("Confidential", HeaderText.SlotText(page, AreaKind.Footer, Slot.Left));
        Assert.IsNull(HeaderText.SlotText(page, AreaKind.Footer, Slot.Right));
        Assert.IsNull(HeaderText.SlotText(page, AreaKind.Header, Slot.Center));
    }
}
