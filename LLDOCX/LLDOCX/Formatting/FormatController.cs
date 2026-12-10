using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    sealed class FormatController
    {
        readonly Word.Application _app;

        public FormatController(Word.Application app) { _app = app; }

        public void Apply(string formatId)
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

        /// <summary>Text formatting only (Task 10). Task 11 replaces this method with the full Apply.</summary>
        void RunApply(Word.Document doc, DocumentFormat format)
        {
            var styles = new WordStyles(doc);
            var paragraphs = DocumentReader.ReadParagraphs(doc, styles);
            var roles = RoleClassifier.Classify(paragraphs.Select(p => p.Facts).ToList(), format.DetectUnstyledHeadings);
            var summary = new ApplySummary();
            _app.ScreenUpdating = false;
            _app.UndoRecord.StartCustomRecord("LL-Docx: Apply format");
            try
            {
                FormatApplier.ApplyText(doc, format, styles, paragraphs, roles, summary,
                    (done, total) => SetStatus("LL-Docx: formatting paragraph " + done + " of " + total));
            }
            finally
            {
                _app.UndoRecord.EndCustomRecord();
                _app.ScreenUpdating = true;
                SetStatus("");
            }
            Show(summary.ToText(), MessageBoxIcon.Information);
        }

        void SetStatus(string text)
        {
            try { _app.StatusBar = text; } catch (COMException) { }
        }

        public void ManageFormats()
        {
            Show("Manage formats is not available yet.", MessageBoxIcon.Information);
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
