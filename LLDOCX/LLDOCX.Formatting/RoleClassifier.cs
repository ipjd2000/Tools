using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace LLDOCX.Formatting
{
    public enum StyleKind
    {
        Other, Normal, Title, Subtitle,
        Heading1, Heading2, Heading3, Heading4, Heading5, Heading6, Heading7, Heading8, Heading9,
        TableOfContents, Caption, Quote, List
    }

    public enum ParagraphLocation { Body, Table, Footnote, Endnote }

    /// <summary>What the Word layer reads about one paragraph. Indents are in points.</summary>
    public sealed class ParagraphFacts
    {
        public string Text { get; set; }
        public ParagraphLocation Location { get; set; } = ParagraphLocation.Body;
        public StyleKind Style { get; set; } = StyleKind.Normal;
        /// <summary>1-9, or 10 for body text.</summary>
        public int OutlineLevel { get; set; } = 10;
        /// <summary>The automatic number or bullet, or null.</summary>
        public string ListString { get; set; }
        public bool Centered { get; set; }
        public bool AllBold { get; set; }
        public bool AllCapsFormatting { get; set; }
        public double LeftIndent { get; set; }
        public double RightIndent { get; set; }
    }

    public static class RoleClassifier
    {
        public const double BlockQuoteIndent = 28.8;
        const int MaxTitleWords = 20;
        const int MaxHeadingWords = 12;
        static readonly Regex PatentNumber = new Regex(@"^\[\d{3,5}\]$");
        static readonly char[] Whitespace = { ' ', '\t', '\u00A0', '\r', '\n', '\v', '\f' };

        public static List<FormatRole?> Classify(IList<ParagraphFacts> paragraphs, bool detectUnstyledHeadings)
        {
            var roles = new List<FormatRole?>(paragraphs.Count);
            bool seenNonEmpty = false;
            foreach (var p in paragraphs)
            {
                bool isFirst = false;
                if (p.Location == ParagraphLocation.Body && !string.IsNullOrWhiteSpace(p.Text) && !seenNonEmpty)
                {
                    isFirst = true;
                    seenNonEmpty = true;
                }
                roles.Add(ClassifyOne(p, isFirst, detectUnstyledHeadings));
            }
            return roles;
        }

        static FormatRole? ClassifyOne(ParagraphFacts p, bool isFirstNonEmpty, bool detect)
        {
            // 1. Styles that are left alone
            switch (p.Style)
            {
                case StyleKind.TableOfContents: case StyleKind.Caption: case StyleKind.Subtitle:
                case StyleKind.Heading4: case StyleKind.Heading5: case StyleKind.Heading6:
                case StyleKind.Heading7: case StyleKind.Heading8: case StyleKind.Heading9:
                    return null;
            }
            // 2. Footnotes and endnotes
            if (p.Location == ParagraphLocation.Footnote || p.Location == ParagraphLocation.Endnote) return FormatRole.Footnote;
            // 3. Patent paragraph numbers
            if (p.ListString != null && PatentNumber.IsMatch(p.ListString.Trim())) return FormatRole.Body;
            // 4. Styles
            switch (p.Style)
            {
                case StyleKind.Title: return FormatRole.Title;
                case StyleKind.Heading1: return FormatRole.Heading1;
                case StyleKind.Heading2: return FormatRole.Heading2;
                case StyleKind.Heading3: return FormatRole.Heading3;
                case StyleKind.Quote: return FormatRole.BlockQuote;
                case StyleKind.List: return FormatRole.List;
            }
            // 5. Outline level
            if (p.OutlineLevel == 1) return FormatRole.Heading1;
            if (p.OutlineLevel == 2) return FormatRole.Heading2;
            if (p.OutlineLevel == 3) return FormatRole.Heading3;
            // 6. Tables
            if (p.Location == ParagraphLocation.Table) return FormatRole.TableText;
            // 7. Other numbers and bullets
            if (!string.IsNullOrEmpty(p.ListString)) return FormatRole.List;
            // 8. Indented on both sides
            if (p.LeftIndent >= BlockQuoteIndent && p.RightIndent >= BlockQuoteIndent) return FormatRole.BlockQuote;

            string text = (p.Text ?? "").Trim();
            if (detect && text.Length > 0)
            {
                int words = text.Split(Whitespace, StringSplitOptions.RemoveEmptyEntries).Length;
                bool caps = p.AllCapsFormatting || IsAllCaps(text);
                // 9. Title cue
                if (isFirstNonEmpty && p.Centered && words <= MaxTitleWords && !text.EndsWith(".", StringComparison.Ordinal) && (p.AllBold || caps))
                    return FormatRole.Title;
                bool headingShape = words <= MaxHeadingWords && !EndsWithAny(text, ".,;") && HasWordOfThreeLetters(text);
                // 10. All-caps heading cue
                if (headingShape && caps) return FormatRole.Heading1;
                // 11. Bold heading cue
                if (headingShape && p.AllBold) return FormatRole.Heading2;
            }
            // 12. Everything else
            return FormatRole.Body;
        }

        static bool IsAllCaps(string text)
        {
            return text.Any(char.IsLetter) && !text.Any(char.IsLower);
        }

        static bool EndsWithAny(string text, string chars)
        {
            return text.Length > 0 && chars.IndexOf(text[text.Length - 1]) >= 0;
        }

        static bool HasWordOfThreeLetters(string text)
        {
            return text.Split(Whitespace, StringSplitOptions.RemoveEmptyEntries)
                .Any(w => w.Count(char.IsLetter) >= 3);
        }
    }
}
