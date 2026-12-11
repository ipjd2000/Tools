using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    sealed class FormatController
    {
        public const string MarkerName = "LLDocxFormatted";

        readonly Word.Application _app;

        public FormatController(Word.Application app) { _app = app; }

        public void Apply(string formatId)
        {
            try { ApplyCore(formatId); }
            catch (Exception ex) { ShowFailure(ex); }
        }

        void ApplyCore(string formatId)
        {
            var format = FormatPaths.CreateStore().LoadAll().Formats
                .FirstOrDefault(f => string.Equals(f.Id, formatId, StringComparison.OrdinalIgnoreCase));
            if (format == null)
            {
                Show("That format is no longer available. Open the menu again to see the current list.", MessageBoxIcon.Warning);
                return;
            }
            // Files can be edited by hand, so check the format before using it.
            var errors = FormatValidator.Validate(format, null, null).Where(p => p.Severity == ProblemSeverity.Error).ToList();
            if (errors.Count > 0)
            {
                Show("The format \"" + format.Name + "\" has a problem: " + errors[0].Message + " Open Manage formats to fix it.", MessageBoxIcon.Warning);
                return;
            }
            Word.Document doc;
            string reason = CheckDocument(_app, out doc);
            if (reason != null) { Show(reason, MessageBoxIcon.Warning); return; }
            try
            {
                RunApply(doc, format);
            }
            catch (Exception ex)
            {
                Show("Formatting failed: " + ex.Message, MessageBoxIcon.Error);
            }
        }

        void RunApply(Word.Document doc, DocumentFormat format)
        {
            var styles = new WordStyles(doc);
            var paragraphs = DocumentReader.ReadParagraphs(doc, styles);
            var roles = RoleClassifier.Classify(paragraphs.Select(p => p.Facts).ToList(), format.DetectUnstyledHeadings);
            var existing = DocumentReader.ReadAreas(doc);

            string fit = CheckPaper(doc, format.Page);
            if (fit != null) { Show(fit + " Nothing was changed.", MessageBoxIcon.Warning); return; }

            var questions = ApplyPlanner.GetQuestions(format, existing, doc.TrackRevisions);
            var answers = new ApplyAnswers();
            if (questions.HasAny)
            {
                using (var dialog = new ApplyOptionsDialog(format.Name, questions))
                {
                    if (dialog.ShowDialog() != DialogResult.OK) return;
                    answers = dialog.Answers;
                }
            }

            var summary = new ApplySummary();
            NoteSkippedContent(doc, summary);
            bool trackWas = doc.TrackRevisions;
            bool screenWas = _app.ScreenUpdating;
            bool recording = false, started = false;
            try
            {
                _app.ScreenUpdating = false;
                if (trackWas && !answers.TrackFormatting) doc.TrackRevisions = false;
                _app.UndoRecord.StartCustomRecord("LL-Docx: Apply format");
                recording = true;
                // An empty record is not kept on the undo stack, which would make Undo(1) revert the user's own edit.
                object zero = 0;
                object markRange = doc.Range(ref zero, ref zero);
                doc.Bookmarks.Add("LLDocxApplyStart", ref markRange).Delete();
                started = true;

                PageApplier.ApplyPage(doc, format.Page, summary);
                FormatApplier.ApplyText(doc, format, styles, paragraphs, roles, summary,
                    (done, total) => SetStatus("LL-Docx: formatting paragraph " + done + " of " + total));
                PageApplier.ApplyAreas(doc, format, existing, answers, summary);
                SetMarker(doc);

                _app.UndoRecord.EndCustomRecord();
                recording = false;
            }
            catch (Exception ex)
            {
                if (!started)
                {
                    if (recording) { try { _app.UndoRecord.EndCustomRecord(); } catch (Exception) { } }
                    Show("Formatting failed: " + ex.Message + Environment.NewLine + Environment.NewLine + "Nothing was changed.",
                         MessageBoxIcon.Error);
                    return;
                }
                if (recording)
                {
                    try { _app.UndoRecord.EndCustomRecord(); } catch (Exception) { }
                }
                string undoError = UndoApply(doc);
                Show("Formatting failed: " + ex.Message + Environment.NewLine + Environment.NewLine +
                     (undoError == null
                        ? "The document was put back as it was."
                        : "LL-Docx could not undo the partial changes (" + undoError + "). Close the document without saving."),
                     MessageBoxIcon.Error);
                return;
            }
            finally
            {
                try { doc.TrackRevisions = trackWas; } catch (Exception) { }
                try { _app.ScreenUpdating = screenWas; } catch (Exception) { }
                SetStatus("");
            }
            Show(summary.ToText(), MessageBoxIcon.Information);
        }

        /// <summary>
        /// Undoes the "LL-Docx: Apply format" record. Call it only after StartCustomRecord has returned
        /// (otherwise the top undo entry could be the user's own edit); the record is then the top entry.
        /// </summary>
        static string UndoApply(Word.Document doc)
        {
            try { object times = 1; doc.Undo(ref times); return null; }
            catch (Exception ex) { return ex.Message; }
        }

        static string CheckPaper(Word.Document doc, PageSettings page)
        {
            var ps = doc.Sections[1].PageSetup;
            double width = ps.PageWidth, height = ps.PageHeight;
            if (page.Paper == null && page.Orientation != null)
            {
                bool nowLandscape = ps.Orientation == Word.WdOrientation.wdOrientLandscape;
                if (nowLandscape != (page.Orientation == PageOrientation.Landscape)) { double t = width; width = height; height = t; }
            }
            if (page.Paper != null)
            {
                PaperSizes.Portrait(page.Paper.Value, out width, out height);
                bool landscape = page.Orientation == null
                    ? ps.Orientation == Word.WdOrientation.wdOrientLandscape
                    : page.Orientation == PageOrientation.Landscape;
                if (landscape) { double t = width; width = height; height = t; }
            }
            return FormatValidator.CheckFitsPaper(page, width, height, ps.TopMargin, ps.BottomMargin, ps.LeftMargin, ps.RightMargin);
        }

        static void SetMarker(Word.Document doc)
        {
            foreach (Word.Variable v in doc.Variables)
                if (v.Name == MarkerName) { v.Value = "1"; return; }
            object value = "1";
            doc.Variables.Add(MarkerName, ref value);
        }

        static void NoteSkippedContent(Word.Document doc, ApplySummary summary)
        {
            foreach (Word.Shape shape in doc.Shapes)
                if (shape.Type == Office.MsoShapeType.msoTextBox)
                {
                    summary.Skipped.Add("Text in text boxes was not changed.");
                    return;
                }
        }

        void SetStatus(string text)
        {
            try { _app.StatusBar = text; } catch (COMException) { }
        }

        public void ManageFormats()
        {
            try { using (var form = new ManageFormatsForm(FormatPaths.CreateStore())) form.ShowDialog(); }
            catch (Exception ex) { ShowFailure(ex); }
        }

        static void ShowFailure(Exception ex)
        {
            Show("LL-Docx couldn't complete this: " + ex.Message, MessageBoxIcon.Error);
        }

        /// <summary>Null when the active document can be formatted; otherwise the reason it can't.</summary>
        public static string CheckDocument(Word.Application app, out Word.Document doc)
        {
            doc = null;
            const string protectedMessage = "This document is in Protected View. Click Enable Editing, then try again.";
            try { if (app.ActiveProtectedViewWindow != null) return protectedMessage; }
            catch (COMException) { }
            try { doc = app.ActiveDocument; }
            catch (COMException)
            {
                bool protectedView = false;
                try { protectedView = app.ProtectedViewWindows.Count > 0; } catch (COMException) { }
                return protectedView ? protectedMessage : "Open a document first.";
            }
            if (doc.ReadOnly) return "This document is read-only. Save a copy, then try again.";
            if (doc.ProtectionType != Word.WdProtectionType.wdNoProtection)
                return "This document is protected. Remove the protection, then try again.";
            if (doc.Final) return "This document is marked as final. Click Edit Anyway, then try again.";
            return null;
        }

        static void Show(string message, MessageBoxIcon icon)
        {
            MessageBox.Show(message, LLDocxConstant.AppName, MessageBoxButtons.OK, icon);
        }
    }
}
