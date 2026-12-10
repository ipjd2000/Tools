using LLDOCX.Formatting;

namespace LLDOCX.Formatting.Tests;

[TestClass]
public class RoleClassifierTests
{
    static ParagraphFacts P(string text, StyleKind style = StyleKind.Normal) =>
        new ParagraphFacts { Text = text, Style = style };

    static FormatRole? One(ParagraphFacts p, bool detect = true) =>
        RoleClassifier.Classify(new[] { P("Earlier body text."), p }, detect)[1];

    [DataTestMethod]
    [DataRow(StyleKind.TableOfContents)]
    [DataRow(StyleKind.Caption)]
    [DataRow(StyleKind.Subtitle)]
    [DataRow(StyleKind.Heading4)]
    [DataRow(StyleKind.Heading9)]
    public void Rule1_some_styles_are_left_alone(StyleKind style)
    {
        Assert.IsNull(One(P("Anything", style)));
    }

    [TestMethod]
    public void Rule2_footnotes_and_endnotes()
    {
        Assert.AreEqual(FormatRole.Footnote, One(new ParagraphFacts { Text = "See x.", Location = ParagraphLocation.Footnote }));
        Assert.AreEqual(FormatRole.Footnote, One(new ParagraphFacts { Text = "See x.", Location = ParagraphLocation.Endnote, Style = StyleKind.Heading1 }));
    }

    [TestMethod]
    public void Rule3_patent_paragraph_numbers_are_body_even_with_a_list_style()
    {
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "The device...", Style = StyleKind.List, ListString = "[0001]" }));
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "The device...", ListString = "[00012]" }));
    }

    [DataTestMethod]
    [DataRow(StyleKind.Title, FormatRole.Title)]
    [DataRow(StyleKind.Heading1, FormatRole.Heading1)]
    [DataRow(StyleKind.Heading2, FormatRole.Heading2)]
    [DataRow(StyleKind.Heading3, FormatRole.Heading3)]
    [DataRow(StyleKind.Quote, FormatRole.BlockQuote)]
    [DataRow(StyleKind.List, FormatRole.List)]
    public void Rule4_styles(StyleKind style, FormatRole expected)
    {
        Assert.AreEqual(expected, One(P("Some words here.", style)));
    }

    [TestMethod]
    public void Rule4_style_beats_table_location()
    {
        Assert.AreEqual(FormatRole.Heading2, One(new ParagraphFacts { Text = "Results", Style = StyleKind.Heading2, Location = ParagraphLocation.Table }));
    }

    [TestMethod]
    public void Rule5_outline_level()
    {
        Assert.AreEqual(FormatRole.Heading2, One(new ParagraphFacts { Text = "Lowercase words.", Style = StyleKind.Other, OutlineLevel = 2 }));
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "Lowercase words.", Style = StyleKind.Other, OutlineLevel = 4 }));
    }

    [TestMethod]
    public void Rule6_table_text_including_numbered_cells()
    {
        Assert.AreEqual(FormatRole.TableText, One(new ParagraphFacts { Text = "TOTAL", Location = ParagraphLocation.Table }));
        Assert.AreEqual(FormatRole.TableText, One(new ParagraphFacts { Text = "Item", Location = ParagraphLocation.Table, ListString = "1." }));
    }

    [TestMethod]
    public void Rule7_other_numbers_and_bullets_are_lists()
    {
        Assert.AreEqual(FormatRole.List, One(new ParagraphFacts { Text = "A method comprising...", ListString = "1." }));
        Assert.AreEqual(FormatRole.List, One(new ParagraphFacts { Text = "Point", ListString = "•" }));
    }

    [TestMethod]
    public void Rule8_indented_both_sides_is_a_block_quote()
    {
        Assert.AreEqual(FormatRole.BlockQuote, One(new ParagraphFacts { Text = "Quoted text.", LeftIndent = 36, RightIndent = 28.8 }));
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "Quoted text.", LeftIndent = 36, RightIndent = 20 }));
    }

    [TestMethod]
    public void Rule9_title_cue_only_on_first_non_empty_paragraph()
    {
        var title = new ParagraphFacts { Text = "Response to Office Action", Centered = true, AllBold = true };
        var list = RoleClassifier.Classify(new[] { P("   "), title, new ParagraphFacts { Text = "Other Heading", Centered = true, AllBold = true } }, true);
        Assert.AreEqual(FormatRole.Body, list[0]);
        Assert.AreEqual(FormatRole.Title, list[1]);
        Assert.AreEqual(FormatRole.Heading2, list[2]);
    }

    [TestMethod]
    public void Rule9_title_needs_centered_no_period_and_bold_or_caps()
    {
        Assert.AreEqual(FormatRole.Title, RoleClassifier.Classify(new[] { new ParagraphFacts { Text = "IN THE UNITED STATES PATENT AND TRADEMARK OFFICE", Centered = true } }, true)[0]);
        Assert.AreEqual(FormatRole.Body, RoleClassifier.Classify(new[] { new ParagraphFacts { Text = "A centered sentence.", Centered = true, AllBold = true } }, true)[0]);
        Assert.AreEqual(FormatRole.Body, RoleClassifier.Classify(new[] { new ParagraphFacts { Text = "Plain centered words", Centered = true } }, true)[0]);
    }

    [TestMethod]
    public void Title_cue_ignores_text_in_tables_and_footnotes_when_finding_the_first_paragraph()
    {
        var list = RoleClassifier.Classify(new[]
        {
            new ParagraphFacts { Text = "Cell", Location = ParagraphLocation.Table },
            new ParagraphFacts { Text = "MY TITLE", Centered = true },
        }, true);
        Assert.AreEqual(FormatRole.Title, list[1]);
    }

    [DataTestMethod]
    [DataRow("BACKGROUND", FormatRole.Heading1)]
    [DataRow("WHAT IS CLAIMED IS:", FormatRole.Heading1)]
    [DataRow("ONE TWO THREE FOUR FIVE SIX SEVEN EIGHT NINE TEN ELEVEN TWELVE", FormatRole.Heading1)]
    [DataRow("ONE TWO THREE FOUR FIVE SIX SEVEN EIGHT NINE TEN ELEVEN TWELVE THIRTEEN", FormatRole.Body)]
    [DataRow("THE END.", FormatRole.Body)]
    [DataRow("FIRST, SECOND,", FormatRole.Body)]
    [DataRow("A B C", FormatRole.Body)]
    [DataRow("1. 2.", FormatRole.Body)]
    public void Rule10_all_caps_heading_cue(string text, FormatRole expected)
    {
        Assert.AreEqual(expected, One(P(text)));
    }

    [TestMethod]
    public void Rule10_caps_formatting_counts_as_all_caps()
    {
        Assert.AreEqual(FormatRole.Heading1, One(new ParagraphFacts { Text = "Summary", AllCapsFormatting = true }));
    }

    [TestMethod]
    public void Rule11_bold_heading_cue()
    {
        Assert.AreEqual(FormatRole.Heading2, One(new ParagraphFacts { Text = "Detailed description", AllBold = true }));
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "A whole bold sentence.", AllBold = true }));
    }

    [TestMethod]
    public void Cues_are_skipped_when_detection_is_off()
    {
        Assert.AreEqual(FormatRole.Body, One(P("VIA EMAIL"), detect: false));
        Assert.AreEqual(FormatRole.Body, One(new ParagraphFacts { Text = "Re: Patent", AllBold = true }, detect: false));
        Assert.AreEqual(FormatRole.Body, RoleClassifier.Classify(new[] { new ParagraphFacts { Text = "LETTER", Centered = true } }, false)[0]);
    }

    [TestMethod]
    public void Underlined_text_is_not_a_cue()
    {
        // ParagraphFacts has no underline input at all, so an underlined new claim is plain body text.
        Assert.AreEqual(FormatRole.Body, One(P("21. (New) A widget comprising a lever.")));
    }

    [TestMethod]
    public void Empty_paragraphs_are_body()
    {
        Assert.AreEqual(FormatRole.Body, One(P("")));
        Assert.AreEqual(FormatRole.Body, One(P(null)));
    }

    [TestMethod]
    public void Non_breaking_spaces_separate_words_for_the_three_letter_rule()
    {
        Assert.AreEqual(FormatRole.Body, One(P("A\u00A0B\u00A0C")));
    }

    [TestMethod]
    public void Non_breaking_spaces_count_toward_the_word_limit()
    {
        Assert.AreEqual(FormatRole.Body, One(P("ONE\u00A0TWO\u00A0THREE\u00A0FOUR\u00A0FIVE\u00A0SIX\u00A0SEVEN\u00A0EIGHT\u00A0NINE\u00A0TEN\u00A0ELEVEN\u00A0TWELVE\u00A0THIRTEEN")));
    }

    [TestMethod]
    public void Narrow_no_break_spaces_separate_words_for_the_three_letter_rule()
    {
        Assert.AreEqual(FormatRole.Body, One(P("A\u202FB\u202FC")));
    }
}
