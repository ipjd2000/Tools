using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using LLDOCX.Formatting;
using Word = Microsoft.Office.Interop.Word;

namespace LLDOCX.Formatter
{
    static class PageApplier
    {
        const int WordTrue = -1, WordFalse = 0;
        static readonly Slot[] Slots = { Slot.Left, Slot.Center, Slot.Right };

        public static void ApplyPage(Word.Document doc, PageSettings page, ApplySummary summary)
        {
            bool single = doc.Sections.Count == 1;
            if (page.Orientation != null && !single)
                summary.Skipped.Add("Page orientation was not changed because the document has several sections.");

            foreach (Word.Section section in doc.Sections)
            {
                var ps = section.PageSetup;
                if (page.Orientation != null && single)
                    ps.Orientation = page.Orientation == PageOrientation.Landscape
                        ? Word.WdOrientation.wdOrientLandscape : Word.WdOrientation.wdOrientPortrait;
                if (page.Paper != null)
                {
                    double w, h;
                    PaperSizes.Portrait(page.Paper.Value, out w, out h);
                    bool landscape = ps.Orientation == Word.WdOrientation.wdOrientLandscape;
                    ps.PageWidth = (float)(landscape ? h : w);
                    ps.PageHeight = (float)(landscape ? w : h);
                }
                if (page.MarginTop != null) ps.TopMargin = (float)page.MarginTop.Value;
                if (page.MarginBottom != null) ps.BottomMargin = (float)page.MarginBottom.Value;
                if (page.MarginLeft != null) ps.LeftMargin = (float)page.MarginLeft.Value;
                if (page.MarginRight != null) ps.RightMargin = (float)page.MarginRight.Value;
                if (page.PageBorder != null) StyleWriter.WriteBorders(section.Borders, page.PageBorder);

                var numbers = section.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].PageNumbers;
                if (page.PageNumberStyle != null) numbers.NumberStyle = ToWord(page.PageNumberStyle.Value);
                if (page.StartingPageNumber != null)
                {
                    if (section.Index == 1)
                    {
                        numbers.RestartNumberingAtSection = true;
                        numbers.StartingNumber = page.StartingPageNumber.Value;
                    }
                    else numbers.RestartNumberingAtSection = false;
                }
            }
        }

        public static void ApplyAreas(Word.Document doc, DocumentFormat format, IList<ExistingArea> existing,
            ApplyAnswers answers, ApplySummary summary)
        {
            var page = format.Page;
            var first = doc.Sections[1];

            // Turning on "different first page": copy the existing header/footer to first-page areas left as is,
            // so letterhead stays on page one.
            if (page.DifferentFirstPage == true && first.PageSetup.DifferentFirstPageHeaderFooter == WordFalse)
            {
                if (page.FirstPageHeader.Mode == AreaMode.LeaveAsIs)
                    DocumentReader.Area(first, AreaKind.FirstPageHeader).Range.FormattedText =
                        DocumentReader.Area(first, AreaKind.Header).Range.FormattedText;
                if (page.FirstPageFooter.Mode == AreaMode.LeaveAsIs)
                    DocumentReader.Area(first, AreaKind.FirstPageFooter).Range.FormattedText =
                        DocumentReader.Area(first, AreaKind.Footer).Range.FormattedText;
                first.PageSetup.DifferentFirstPageHeaderFooter = WordTrue;
            }
            else if (page.DifferentFirstPage == false)
                first.PageSetup.DifferentFirstPageHeaderFooter = WordFalse;

            var body = format.GetRole(FormatRole.Body);
            foreach (AreaKind kind in Enum.GetValues(typeof(AreaKind)))
            {
                if (page.GetArea(kind).Mode != AreaMode.Replace) continue;
                if (!ApplyPlanner.ShouldReplace(format, kind, existing, answers))
                {
                    bool hadPage = false;
                    foreach (var s in Slots)
                    {
                        string text = HeaderText.SlotText(page, kind, s);
                        if (text != null && text.IndexOf("{page}", StringComparison.OrdinalIgnoreCase) >= 0) hadPage = true;
                    }
                    summary.AreaNotes.Add(ApplyPlanner.AreaName(kind) +
                        (hadPage ? " kept; the format's page number was not added." : " kept."));
                    continue;
                }
                var slots = new string[3];
                for (int i = 0; i < 3; i++) slots[i] = HeaderText.SlotText(page, kind, Slots[i]);

                bool firstPageArea = kind == AreaKind.FirstPageHeader || kind == AreaKind.FirstPageFooter;
                foreach (Word.Section section in doc.Sections)
                {
                    if (firstPageArea && section.Index > 1) break;
                    var hf = DocumentReader.Area(section, kind);
                    if (section.Index > 1 && hf.LinkToPrevious) continue;
                    Write(doc, section, hf, slots, body, answers);
                    if (!firstPageArea && section.PageSetup.OddAndEvenPagesHeaderFooter != WordFalse)
                    {
                        var even = kind == AreaKind.Header
                            ? section.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages]
                            : section.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages];
                        Write(doc, section, even, slots, body, answers);
                    }
                }
                summary.AreaNotes.Add(ApplyPlanner.AreaName(kind) + " replaced.");
            }
        }

        static void Write(Word.Document doc, Word.Section section, Word.HeaderFooter hf, string[] slots,
            RoleSettings body, ApplyAnswers answers)
        {
            var all = hf.Range;
            for (int i = all.ShapeRange.Count; i >= 1; i--)
            {
                try { all.ShapeRange[i].Delete(); }
                catch (COMException) { }
            }
            all.Text = "";

            var r = hf.Range;
            var pf = r.ParagraphFormat;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
            pf.LeftIndent = 0;
            pf.FirstLineIndent = 0;
            pf.TabStops.ClearAll();
            var ps = section.PageSetup;
            float textWidth = ps.PageWidth - ps.LeftMargin - ps.RightMargin;
            object center = Word.WdTabAlignment.wdAlignTabCenter, right = Word.WdTabAlignment.wdAlignTabRight, missing = Type.Missing;
            pf.TabStops.Add(textWidth / 2, ref center, ref missing);
            pf.TabStops.Add(textWidth, ref right, ref missing);
            if (body != null)
            {
                if (!string.IsNullOrEmpty(body.FontName)) r.Font.Name = body.FontName;
                if (body.FontSize != null) r.Font.Size = (float)body.FontSize.Value;
            }

            for (int i = 0; i < 3; i++)
            {
                if (i > 0) InsertText(hf, "\t");
                List<TextPart> parts;
                string error;
                if (!HeaderText.TryParse(slots[i], out parts, out error)) continue; // FormatController.Apply rejects formats with malformed codes
                foreach (var part in parts) InsertPart(doc, hf, part, answers);
            }
        }

        static void InsertPart(Word.Document doc, Word.HeaderFooter hf, TextPart part, ApplyAnswers answers)
        {
            switch (part.Kind)
            {
                case TokenKind.Text: InsertText(hf, part.Value); break;
                case TokenKind.Date: InsertText(hf, DateTime.Now.ToString("MMMM d, yyyy", CultureInfo.GetCultureInfo("en-US"))); break;
                case TokenKind.Field:
                    string value;
                    InsertText(hf, answers.FieldValues.TryGetValue(part.Value, out value) ? value ?? "" : "");
                    break;
                case TokenKind.Page: InsertField(doc, hf, Word.WdFieldType.wdFieldPage); break;
                case TokenKind.Pages: InsertField(doc, hf, Word.WdFieldType.wdFieldNumPages); break;
                case TokenKind.FileName: InsertField(doc, hf, Word.WdFieldType.wdFieldFileName); break;
            }
        }

        /// <summary>A collapsed range just before the area's final paragraph mark.</summary>
        static Word.Range EndOf(Word.HeaderFooter hf)
        {
            var r = hf.Range;
            int end = Math.Max(r.Start, r.End - 1);
            r.SetRange(end, end);
            return r;
        }

        static void InsertText(Word.HeaderFooter hf, string text)
        {
            if (string.IsNullOrEmpty(text)) return;
            EndOf(hf).InsertAfter(text);
        }

        static void InsertField(Word.Document doc, Word.HeaderFooter hf, Word.WdFieldType type)
        {
            object fieldType = type, text = Type.Missing, preserve = false;
            doc.Fields.Add(EndOf(hf), ref fieldType, ref text, ref preserve);
        }

        static Word.WdPageNumberStyle ToWord(PageNumberStyle style)
        {
            switch (style)
            {
                case PageNumberStyle.LowerRoman: return Word.WdPageNumberStyle.wdPageNumberStyleLowercaseRoman;
                case PageNumberStyle.UpperRoman: return Word.WdPageNumberStyle.wdPageNumberStyleUppercaseRoman;
                case PageNumberStyle.LowerLetter: return Word.WdPageNumberStyle.wdPageNumberStyleLowercaseLetter;
                case PageNumberStyle.UpperLetter: return Word.WdPageNumberStyle.wdPageNumberStyleUppercaseLetter;
                default: return Word.WdPageNumberStyle.wdPageNumberStyleArabic;
            }
        }
    }
}
