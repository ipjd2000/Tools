using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class FormatSerializerTests
{
    [TestMethod]
    public void Full_format_round_trips()
    {
        var original = TestFormats.Full();
        var back = FormatSerializer.FromJson(FormatSerializer.ToJson(original));

        Assert.AreEqual(original.Id, back.Id);
        Assert.AreEqual("Full", back.Name);
        Assert.IsFalse(back.DetectUnstyledHeadings);
        Assert.AreEqual(PaperSize.Letter, back.Page.Paper);
        Assert.AreEqual(90.0, back.Page.MarginLeft);
        Assert.AreEqual(BorderSides.All, back.Page.PageBorder.Sides);
        Assert.AreEqual(BorderLine.Double, back.Page.PageBorder.Line);
        Assert.AreEqual(AreaMode.Replace, back.Page.Header.Mode);
        Assert.AreEqual("Docket {field:Docket No.}", back.Page.Header.Left);
        Assert.AreEqual(AreaKind.Footer, back.Page.PageNumberPosition.Area);
        Assert.AreEqual(Slot.Center, back.Page.PageNumberPosition.Slot);
        Assert.AreEqual(PageNumberStyle.LowerRoman, back.Page.PageNumberStyle);
        Assert.AreEqual(3, back.Page.StartingPageNumber);
        var body = back.GetRole(FormatRole.Body);
        Assert.AreEqual(LineSpacingRule.Exactly, body.LineSpacing);
        Assert.AreEqual(24.0, body.LineSpacingValue);
        Assert.AreEqual(-18.0, body.FirstLineIndent);
        Assert.AreEqual(BorderSides.Top | BorderSides.Bottom, body.Border.Sides);
        Assert.IsTrue(back.GetRole(FormatRole.Heading1).Bold.Value);
    }

    [TestMethod]
    public void Dont_change_settings_are_not_written_and_read_back_as_null()
    {
        var json = FormatSerializer.ToJson(TestFormats.Empty());
        StringAssert.DoesNotMatch(json, new System.Text.RegularExpressions.Regex("marginTop|paper|fontName"));
        var back = FormatSerializer.FromJson(json);
        Assert.IsNull(back.Page.Paper);
        Assert.IsNull(back.Page.MarginTop);
        Assert.IsNull(back.Page.PageNumberPosition);
        Assert.AreEqual(AreaMode.LeaveAsIs, back.Page.Header.Mode);
        Assert.IsNull(back.GetRole(FormatRole.Body));
        Assert.IsTrue(back.DetectUnstyledHeadings);
    }

    [TestMethod]
    public void Roles_are_written_by_name()
    {
        StringAssert.Contains(FormatSerializer.ToJson(TestFormats.Full()), "\"Body\"");
    }

    [TestMethod]
    public void Missing_page_and_roles_are_filled_in()
    {
        var f = FormatSerializer.FromJson("{\"schemaVersion\":1,\"id\":\"" + Guid.NewGuid() + "\",\"name\":\"X\"}");
        Assert.IsNotNull(f.Page);
        Assert.IsNotNull(f.Page.Footer);
        Assert.IsNotNull(f.Roles);
    }

    [TestMethod]
    public void Unknown_properties_are_ignored()
    {
        var f = FormatSerializer.FromJson("{\"schemaVersion\":1,\"id\":\"" + Guid.NewGuid() + "\",\"name\":\"X\",\"later\":5}");
        Assert.AreEqual("X", f.Name);
    }

    [DataTestMethod]
    [DataRow("not json", "not a valid format")]
    [DataRow("null", "empty")]
    [DataRow("{\"schemaVersion\":2,\"id\":\"6f9619ff-8b86-d011-b42d-00c04fc964ff\",\"name\":\"X\"}", "newer version")]
    [DataRow("{\"schemaVersion\":0,\"id\":\"6f9619ff-8b86-d011-b42d-00c04fc964ff\",\"name\":\"X\"}", "schema version")]
    [DataRow("{\"schemaVersion\":1,\"id\":\"nope\",\"name\":\"X\"}", "valid ID")]
    [DataRow("{\"schemaVersion\":1,\"id\":\"6f9619ff-8b86-d011-b42d-00c04fc964ff\",\"name\":\" \"}", "no name")]
    [DataRow("{\"schemaVersion\":1,\"id\":\"6f9619ff-8b86-d011-b42d-00c04fc964ff\",\"name\":\"X\",\"page\":{\"paper\":\"Tabloid\"}}", "not a valid format")]
    public void Bad_files_are_rejected_with_a_reason(string json, string reasonPart)
    {
        var ex = Assert.ThrowsException<FormatFileException>(() => FormatSerializer.FromJson(json));
        StringAssert.Contains(ex.Message, reasonPart);
    }


    static string Wrap(int? schema, string extra)
    {
        string head = schema == null ? "{" : "{\"schemaVersion\":" + schema + ",";
        return head + "\"id\":\"6f9619ff-8b86-d011-b42d-00c04fc964ff\",\"name\":\"X\"" + extra + "}";
    }

    [TestMethod]
    public void Numeric_enum_values_are_rejected()
    {
        Assert.ThrowsException<FormatFileException>(() => FormatSerializer.FromJson(Wrap(1, ",\"page\":{\"paper\":7}")));
    }

    [TestMethod]
    public void Newer_schema_wins_over_unreadable_content()
    {
        var ex = Assert.ThrowsException<FormatFileException>(() => FormatSerializer.FromJson(Wrap(2, ",\"page\":{\"paper\":\"Tabloid\"}")));
        StringAssert.Contains(ex.Message, "newer version");
        ex = Assert.ThrowsException<FormatFileException>(() => FormatSerializer.FromJson(Wrap(2, ",\"roles\":{\"Caption\":{}}")));
        StringAssert.Contains(ex.Message, "newer version");
    }

    [TestMethod]
    public void Invalid_content_message_is_plain_words()
    {
        var ex = Assert.ThrowsException<FormatFileException>(() => FormatSerializer.FromJson(Wrap(1, ",\"page\":{\"paper\":\"Tabloid\"}")));
        StringAssert.Contains(ex.Message, "not a valid format");
        Assert.IsFalse(ex.Message.Contains("System."), ex.Message);
    }

    [TestMethod]
    public void Missing_schema_version_loads_as_version_1()
    {
        Assert.AreEqual(1, FormatSerializer.FromJson(Wrap(null, "")).SchemaVersion);
    }

    [TestMethod]
    public void Explicit_schema_version_1_loads_as_version_1()
    {
        Assert.AreEqual(1, FormatSerializer.FromJson(Wrap(1, "")).SchemaVersion);
    }

    [TestMethod]
    public void Null_text_is_reported_as_empty()
    {
        var ex = Assert.ThrowsException<FormatFileException>(() => FormatSerializer.FromJson(null));
        StringAssert.Contains(ex.Message, "empty");
    }

    [DataTestMethod]
    [DataRow("")]
    [DataRow("   ")]
    public void Blank_text_is_reported_as_empty(string json)
    {
        var ex = Assert.ThrowsException<FormatFileException>(() => FormatSerializer.FromJson(json));
        StringAssert.Contains(ex.Message, "empty");
    }

    [TestMethod]
    public void Property_names_are_case_insensitive()
    {
        var f = FormatSerializer.FromJson("{\"SchemaVersion\":1,\"Id\":\"6f9619ff-8b86-d011-b42d-00c04fc964ff\",\"Name\":\"X\"}");
        Assert.AreEqual("X", f.Name);
    }
    [TestMethod]
    public void Clone_is_independent_and_keeps_source_and_path()
    {
        var f = TestFormats.Full();
        f.Source = FormatSource.Organization;
        f.FilePath = @"C:\x.json";
        var c = FormatSerializer.Clone(f);
        c.GetRole(FormatRole.Body).FontSize = 99;
        c.Page.Header.Left = "changed";
        Assert.AreEqual(12.0, f.GetRole(FormatRole.Body).FontSize);
        Assert.AreEqual("Docket {field:Docket No.}", f.Page.Header.Left);
        Assert.AreEqual(FormatSource.Organization, c.Source);
        Assert.AreEqual(@"C:\x.json", c.FilePath);
    }

    [TestMethod]
    public void Clone_works_on_an_unnamed_new_format()
    {
        var c = FormatSerializer.Clone(new DocumentFormat { Id = Guid.NewGuid().ToString("D"), Name = "" });
        Assert.AreEqual("", c.Name);
    }

    [TestMethod]
    public void IsEmpty_is_true_only_with_no_settings()
    {
        Assert.IsTrue(new RoleSettings().IsEmpty());
        Assert.IsFalse(new RoleSettings { KeepWithNext = false }.IsEmpty());
        Assert.IsFalse(new RoleSettings { Border = new BorderSettings() }.IsEmpty());
    }
}
