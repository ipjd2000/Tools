using System.Collections.Generic;
using Word = Microsoft.Office.Interop.Word;

using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    sealed class ReadParagraph
    {
        public Word.Paragraph Paragraph { get; set; }
        public ParagraphFacts Facts { get; set; }
        public Word.Style Style { get; set; }
        /// <summary>True when the paragraph's numbering comes from its style, so the style must not change.</summary>
        public bool NumberingFromStyle { get; set; }
    }

    static class DocumentReader
    {
        const int WordTrue = -1;

        public static List<ReadParagraph> ReadParagraphs(Word.Document doc, WordStyles styles)
        {
            var result = new List<ReadParagraph>();
            foreach (Word.Paragraph p in doc.Paragraphs)
            {
                bool inTable = (bool)p.Range.get_Information(Word.WdInformation.wdWithInTable);
                result.Add(Read(p, inTable ? ParagraphLocation.Table : ParagraphLocation.Body, styles));
            }
            foreach (Word.Footnote fn in doc.Footnotes)
                foreach (Word.Paragraph p in fn.Range.Paragraphs)
                    result.Add(Read(p, ParagraphLocation.Footnote, styles));
            foreach (Word.Endnote en in doc.Endnotes)
                foreach (Word.Paragraph p in en.Range.Paragraphs)
                    result.Add(Read(p, ParagraphLocation.Endnote, styles));
            return result;
        }

        static ReadParagraph Read(Word.Paragraph p, ParagraphLocation location, WordStyles styles)
        {
            var range = p.Range;
            var style = p.get_Style() as Word.Style;
            var list = range.ListFormat;
            bool numbered = list.ListType != Word.WdListType.wdListNoNumbering;
            return new ReadParagraph
            {
                Paragraph = p,
                Style = style,
                NumberingFromStyle = numbered && style != null && style.ListTemplate != null,
                Facts = new ParagraphFacts
                {
                    Text = Clean(range.Text),
                    Location = location,
                    Style = styles.Resolve(style),
                    OutlineLevel = (int)p.OutlineLevel,
                    ListString = numbered ? list.ListString : null,
                    Centered = p.Alignment == Word.WdParagraphAlignment.wdAlignParagraphCenter,
                    AllBold = range.Font.Bold == WordTrue,
                    AllCapsFormatting = range.Font.AllCaps == WordTrue,
                    LeftIndent = p.LeftIndent,
                    RightIndent = p.RightIndent,
                },
            };
        }

        /// <summary>Paragraph text without the paragraph mark or table cell mark.</summary>
        static string Clean(string text)
        {
            return (text ?? "").TrimEnd('\r', '\a', '\n');
        }

        public static Word.HeaderFooter Area(Word.Section section, AreaKind kind)
        {
            switch (kind)
            {
                case AreaKind.Header: return section.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                case AreaKind.Footer: return section.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                case AreaKind.FirstPageHeader: return section.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];
                default: return section.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];
            }
        }

        /// <summary>For each area, the first section's content that isn't linked to the previous section and isn't empty.</summary>
        public static List<ExistingArea> ReadAreas(Word.Document doc)
        {
            var areas = new List<ExistingArea>();
            foreach (AreaKind kind in System.Enum.GetValues(typeof(AreaKind)))
            {
                var area = new ExistingArea { Kind = kind, Text = "" };
                foreach (Word.Section section in doc.Sections)
                {
                    ExistingArea candidate;
                    try
                    {
                        var hf = Area(section, kind);
                        if (!hf.Exists || (section.Index > 1 && hf.LinkToPrevious)) continue;
                        var r = hf.Range;
                        candidate = new ExistingArea
                        {
                            Kind = kind,
                            Text = Clean(r.Text).Trim(),
                            HasPicture = r.InlineShapes.Count > 0 || r.ShapeRange.Count > 0,
                        };
                    }
                    catch (System.Runtime.InteropServices.COMException) { continue; }
                    if (!candidate.IsEmpty) { area = candidate; break; }
                }
                areas.Add(area);
            }
            return areas;
        }
    }
}
