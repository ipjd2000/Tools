using System;
using System.Collections.Generic;
using System.Drawing.Text;
using System.Linq;
using LLDOCX.Formatting;
using Word = Microsoft.Office.Interop.Word;

namespace LLDOCX.Formatter
{
    static class FormatApplier
    {
        const int Undefined = 9999999; // wdUndefined

        sealed class StyleLook
        {
            public string FontName; public float Size; public Word.WdColor Color; public int Bold, Italic, AllCaps, KeepWithNext;
            public Word.WdParagraphAlignment Alignment; public Word.WdLineSpacing LineRule; public float LineSpacing;
            public float SpaceBefore, SpaceAfter, LeftIndent, RightIndent, FirstLineIndent;
        }

        public static void ApplyText(Word.Document doc, DocumentFormat format, WordStyles styles,
            IList<ReadParagraph> paragraphs, IList<FormatRole?> roles, ApplySummary summary, Action<int, int> progress)
        {
            ReportMissingFonts(format, summary);

            // 1. Body -> Normal, keeping the look of styles based on Normal.
            var body = format.GetRole(FormatRole.Body);
            var normal = styles.Builtin(Word.WdBuiltinStyle.wdStyleNormal);
            if (body != null && normal != null)
            {
                var looks = RecordDerivedStyles(doc, styles);
                StyleWriter.WriteFont(normal.Font, body, includeBoldItalic: true);
                StyleWriter.WriteParagraph(normal.ParagraphFormat, body);
                foreach (var pair in looks) PutBack(pair.Key, pair.Value);
            }

            // 2. Other roles -> their styles.
            foreach (FormatRole role in Enum.GetValues(typeof(FormatRole)))
            {
                if (role == FormatRole.Body) continue;
                var settings = format.GetRole(role);
                if (settings == null) continue;
                foreach (var style in TargetStyles(role, styles))
                {
                    StyleWriter.WriteFont(style.Font, settings, includeBoldItalic: true);
                    StyleWriter.WriteParagraph(style.ParagraphFormat, settings);
                }
            }

            // 3. Paragraphs.
            var preserver = new CharacterPreserver(DocumentHasProtectedFonts(doc));
            var numberingStylesDone = new HashSet<string>();
            for (int i = 0; i < paragraphs.Count; i++)
            {
                if (progress != null && i % 25 == 0) progress(i, paragraphs.Count);
                var role = roles[i];
                var settings = role == null ? null : format.GetRole(role.Value);
                if (settings == null) { summary.Count(null); continue; }

                var read = paragraphs[i];
                var p = read.Paragraph;
                bool headingLike = role == FormatRole.Title || role == FormatRole.Heading1
                    || role == FormatRole.Heading2 || role == FormatRole.Heading3;

                preserver.Capture(p.Range, wholeParagraphBoldItalicFollowsRole: headingLike);

                if (read.NumberingFromStyle)
                {
                    if (read.Style != null && numberingStylesDone.Add(read.Style.NameLocal))
                    {
                        StyleWriter.WriteFont(read.Style.Font, settings, includeBoldItalic: true);
                        StyleWriter.WriteParagraph(read.Style.ParagraphFormat, settings);
                    }
                }
                else
                {
                    var target = TargetStyle(role.Value, read.Facts.Location, styles);
                    if (target != null && (read.Style == null || read.Style.NameLocal != target.NameLocal))
                    {
                        object s = target;
                        p.set_Style(ref s);
                    }
                }

                StyleWriter.WriteParagraph(p.Format, settings);
                StyleWriter.WriteFont(p.Range.Font, settings, includeBoldItalic: headingLike);
                preserver.Restore();
                summary.Count(role);
            }
            if (progress != null) progress(paragraphs.Count, paragraphs.Count);
        }

        static bool DocumentHasProtectedFonts(Word.Document doc)
        {
            try { if (CharacterPreserver.HasProtectedFont(doc.Content)) return true; }
            catch (System.Runtime.InteropServices.COMException) { }
            foreach (var story in new[] { Word.WdStoryType.wdFootnotesStory, Word.WdStoryType.wdEndnotesStory })
            {
                try
                {
                    var r = doc.StoryRanges[story];
                    if (r != null && CharacterPreserver.HasProtectedFont(r)) return true;
                }
                catch (System.Runtime.InteropServices.COMException) { } // story does not exist
            }
            return false;
        }

        static IEnumerable<Word.Style> TargetStyles(FormatRole role, WordStyles styles)
        {
            if (role == FormatRole.Footnote)
                return new[] { styles.Builtin(Word.WdBuiltinStyle.wdStyleFootnoteText), styles.Builtin(Word.WdBuiltinStyle.wdStyleEndnoteText) }
                    .Where(s => s != null);
            var one = TargetStyle(role, ParagraphLocation.Body, styles);
            return one == null ? new Word.Style[0] : new[] { one };
        }

        static Word.Style TargetStyle(FormatRole role, ParagraphLocation location, WordStyles styles)
        {
            switch (role)
            {
                case FormatRole.Title: return styles.Builtin(Word.WdBuiltinStyle.wdStyleTitle);
                case FormatRole.Heading1: return styles.Builtin(Word.WdBuiltinStyle.wdStyleHeading1);
                case FormatRole.Heading2: return styles.Builtin(Word.WdBuiltinStyle.wdStyleHeading2);
                case FormatRole.Heading3: return styles.Builtin(Word.WdBuiltinStyle.wdStyleHeading3);
                case FormatRole.Body: return styles.Builtin(Word.WdBuiltinStyle.wdStyleNormal);
                case FormatRole.BlockQuote: return styles.Builtin(Word.WdBuiltinStyle.wdStyleBlockQuotation);
                case FormatRole.List: return styles.Builtin(Word.WdBuiltinStyle.wdStyleListParagraph);
                case FormatRole.Footnote:
                    return styles.Builtin(location == ParagraphLocation.Endnote
                        ? Word.WdBuiltinStyle.wdStyleEndnoteText : Word.WdBuiltinStyle.wdStyleFootnoteText);
                default: return styles.TableTextStyle();
            }
        }

        static List<KeyValuePair<Word.Style, StyleLook>> RecordDerivedStyles(Word.Document doc, WordStyles styles)
        {
            var looks = new List<KeyValuePair<Word.Style, StyleLook>>();
            foreach (Word.Style s in doc.Styles)
            {
                if (s.Type != Word.WdStyleType.wdStyleTypeParagraph || !s.InUse || !styles.DerivesFromNormal(s)) continue;
                var f = s.Font;
                var pf = s.ParagraphFormat;
                looks.Add(new KeyValuePair<Word.Style, StyleLook>(s, new StyleLook
                {
                    FontName = f.Name, Size = f.Size, Color = f.Color, Bold = f.Bold, Italic = f.Italic, AllCaps = f.AllCaps,
                    Alignment = pf.Alignment, LineRule = pf.LineSpacingRule, LineSpacing = pf.LineSpacing,
                    SpaceBefore = pf.SpaceBefore, SpaceAfter = pf.SpaceAfter,
                    LeftIndent = pf.LeftIndent, RightIndent = pf.RightIndent, FirstLineIndent = pf.FirstLineIndent,
                    KeepWithNext = pf.KeepWithNext,
                }));
            }
            return looks;
        }

        static void PutBack(Word.Style s, StyleLook look)
        {
            var f = s.Font;
            var pf = s.ParagraphFormat;
            if (f.Name != look.FontName) f.Name = look.FontName;
            if (f.Size != look.Size) f.Size = look.Size;
            if (f.Color != look.Color) f.Color = look.Color;
            if (f.Bold != look.Bold) f.Bold = look.Bold;
            if (f.Italic != look.Italic) f.Italic = look.Italic;
            if (f.AllCaps != look.AllCaps) f.AllCaps = look.AllCaps;
            if (pf.Alignment != look.Alignment) pf.Alignment = look.Alignment;
            if (pf.LineSpacingRule != look.LineRule) pf.LineSpacingRule = look.LineRule;
            if (pf.LineSpacing != look.LineSpacing) pf.LineSpacing = look.LineSpacing;
            if (pf.SpaceBefore != look.SpaceBefore) pf.SpaceBefore = look.SpaceBefore;
            if (pf.SpaceAfter != look.SpaceAfter) pf.SpaceAfter = look.SpaceAfter;
            if (pf.LeftIndent != look.LeftIndent) pf.LeftIndent = look.LeftIndent;
            if (pf.RightIndent != look.RightIndent) pf.RightIndent = look.RightIndent;
            if (pf.FirstLineIndent != look.FirstLineIndent) pf.FirstLineIndent = look.FirstLineIndent;
            if (look.KeepWithNext != Undefined && pf.KeepWithNext != look.KeepWithNext) pf.KeepWithNext = look.KeepWithNext;
        }

        static void ReportMissingFonts(DocumentFormat format, ApplySummary summary)
        {
            HashSet<string> installed;
            using (var fonts = new InstalledFontCollection())
                installed = new HashSet<string>(fonts.Families.Select(f => f.Name), StringComparer.OrdinalIgnoreCase);
            foreach (var r in format.Roles.Values)
                if (r != null && !string.IsNullOrEmpty(r.FontName) && !installed.Contains(r.FontName))
                    summary.MissingFonts.Add(r.FontName);
        }
    }
}
