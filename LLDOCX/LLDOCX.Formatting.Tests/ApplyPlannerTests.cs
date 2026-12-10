using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class ApplyPlannerTests
{
    static DocumentFormat HeaderReplacing(string left = "Docket {field:Docket No.}")
    {
        var f = TestFormats.Empty();
        f.Page.Header = new HeaderFooterArea { Mode = AreaMode.Replace, Left = left };
        return f;
    }

    [TestMethod]
    public void Nothing_to_ask_for_an_empty_format()
    {
        var q = ApplyPlanner.GetQuestions(TestFormats.Empty(), new ExistingArea[0], false);
        Assert.IsFalse(q.HasAny);
        Assert.AreEqual(0, q.FieldLabels.Count);
        Assert.AreEqual(0, q.Conflicts.Count);
    }

    [TestMethod]
    public void Asks_for_field_values_and_track_changes()
    {
        var q = ApplyPlanner.GetQuestions(HeaderReplacing(), new ExistingArea[0], true);
        CollectionAssert.AreEqual(new[] { "Docket No." }, q.FieldLabels);
        Assert.IsTrue(q.AskTrackChanges);
        Assert.IsTrue(q.HasAny);
    }

    [TestMethod]
    public void Conflict_only_for_replace_areas_with_content()
    {
        var existing = new[]
        {
            new ExistingArea { Kind = AreaKind.Header, Text = "  OLD HEADER  " },
            new ExistingArea { Kind = AreaKind.Footer, Text = "Page 1" },          // footer is Leave as is
            new ExistingArea { Kind = AreaKind.FirstPageHeader, Text = " " },
        };
        var f = HeaderReplacing("plain");
        f.Page.FirstPageHeader = new HeaderFooterArea { Mode = AreaMode.Replace, Left = "x" };
        var q = ApplyPlanner.GetQuestions(f, existing, false);
        Assert.AreEqual(1, q.Conflicts.Count);
        Assert.AreEqual(AreaKind.Header, q.Conflicts[0].Kind);
        Assert.AreEqual("OLD HEADER", q.Conflicts[0].CurrentText);
        Assert.IsFalse(q.AskTrackChanges);
    }

    [TestMethod]
    public void Pictures_count_as_content_and_long_text_is_shortened()
    {
        var f = HeaderReplacing("plain");
        var q = ApplyPlanner.GetQuestions(f, new[] { new ExistingArea { Kind = AreaKind.Header, Text = "", HasPicture = true } }, false);
        Assert.AreEqual("[picture]", q.Conflicts.Single().CurrentText);

        q = ApplyPlanner.GetQuestions(f, new[] { new ExistingArea { Kind = AreaKind.Header, Text = new string('a', 250), HasPicture = true } }, false);
        Assert.AreEqual(new string('a', 200) + "\u2026 [picture]", q.Conflicts.Single().CurrentText);
    }

    [TestMethod]
    public void ShouldReplace_follows_mode_content_and_answers()
    {
        var f = HeaderReplacing("plain");
        var withHeader = new[] { new ExistingArea { Kind = AreaKind.Header, Text = "OLD" } };
        var keep = new ApplyAnswers();
        var replace = new ApplyAnswers();
        replace.ReplaceConfirmed.Add(AreaKind.Header);

        Assert.IsTrue(ApplyPlanner.ShouldReplace(f, AreaKind.Header, new ExistingArea[0], keep));
        Assert.IsFalse(ApplyPlanner.ShouldReplace(f, AreaKind.Header, withHeader, keep));
        Assert.IsTrue(ApplyPlanner.ShouldReplace(f, AreaKind.Header, withHeader, replace));
        Assert.IsFalse(ApplyPlanner.ShouldReplace(f, AreaKind.Footer, new ExistingArea[0], replace));
    }

    [TestMethod]
    public void Field_values_are_case_insensitive()
    {
        var a = new ApplyAnswers();
        a.FieldValues["Docket No."] = "LL-123";
        Assert.AreEqual("LL-123", a.FieldValues["docket no."]);
    }

    [TestMethod]
    public void Summary_lists_counts_notes_fonts_and_skips()
    {
        var s = new ApplySummary();
        s.Count(FormatRole.Body); s.Count(FormatRole.Body); s.Count(FormatRole.Heading1); s.Count(null);
        s.AreaNotes.Add("Header kept.");
        s.MissingFonts.Add("Garamond Pro");
        s.Skipped.Add("Text boxes were not changed.");
        Assert.AreEqual(
            "Paragraphs formatted: 1 heading 1, 2 body." + Environment.NewLine +
            "Left alone: 1 paragraph." + Environment.NewLine +
            "Header kept." + Environment.NewLine +
            "Not installed on this PC: Garamond Pro." + Environment.NewLine +
            "Text boxes were not changed.",
            s.ToText());
    }

    [TestMethod]
    public void Summary_with_nothing_formatted()
    {
        Assert.AreEqual("No paragraphs were changed.", new ApplySummary().ToText());
    }
}
