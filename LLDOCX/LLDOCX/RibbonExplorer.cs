using LLDOCX.Formatting;
using LLDOCX.Options;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using Office = Microsoft.Office.Core;


namespace LLDOCX
{
    [ComVisible(true)]
    public class RibbonExplorer : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI ribbon;
        private bool isPressed;
        public RibbonExplorer()
        {
        }

        #region IRibbonExtensibility Members

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("LLDOCX.RibbonExplorer.xml");
        }

        #endregion

        #region Ribbon Callbacks
        //Create callback methods here. For more information about adding callback methods, visit https://go.microsoft.com/fwlink/?LinkID=271226

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            this.ribbon = ribbonUI;
        }
        public Bitmap GetImages(Office.IRibbonControl control)
        {
            if (control.Id == "btnScan")
                return Properties.Resources.LL_logo;
            if (isPressed)
                return Properties.Resources.toggle_on;
            return Properties.Resources.toggle_off;
        }
        public void OnScanning(Office.IRibbonControl control)
        {
            var option = ProcessData.GetData();
            var missingheadings = Helpers.WordDocumentHelper.ValidateDocument(option);
            if (missingheadings.Count > 0 || Globals.ThisAddIn.DocumentHeadingData.Count > 0)
            {
                if (!this.isPressed)
                {
                    this.isPressed = true;
                    InvalidateControl(control.Id);
                }
                Globals.ThisAddIn.ProcessSideBarPanel(this.isPressed);
                Globals.ThisAddIn.MissingHeadingHandler.OnEmailItemChanged(missingheadings);
            }
        }
        public bool GetPressed(Office.IRibbonControl control)
        {
            return isPressed;
        }
        public void InvalidateControl(string controlId)
        {
            ribbon.InvalidateControl(controlId);
        }
        public void ShowSetting(Office.IRibbonControl control, bool isPressed)
        {
            this.isPressed = isPressed;
            InvalidateControl(control.Id);
            Globals.ThisAddIn.ProcessSideBarPanel(this.isPressed);
        }
        public void Invalidate()
        {
            ribbon?.Invalidate();
        }

        public bool GetFormatEnabled(Office.IRibbonControl control)
        {
            var app = Globals.ThisAddIn.Application;
            try { if (app.Documents.Count > 0) return true; }
            catch (COMException) { }
            try { return app.ActiveProtectedViewWindow != null; }
            catch (COMException) { return false; }
        }

        public string GetFormatMenuContent(Office.IRibbonControl control)
        {
            const string open = "<menu xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">";
            const string manage = "<menuSeparator id=\"sepManage\"/>"
                + "<button id=\"btnManageFormats\" label=\"Manage formats…\" onAction=\"OnManageFormats\"/>";
            try
            {
                var formats = LLDOCX.Formatter.FormatPaths.CreateStore().LoadAll().Formats;
                var xml = new StringBuilder(open);
                int n = 0;
                AppendGroup(xml, "sepOrg", "Organization formats", formats.Where(f => f.Source == FormatSource.Organization), ref n);
                AppendGroup(xml, "sepMine", "My formats", formats.Where(f => f.Source == FormatSource.Personal), ref n);
                xml.Append(manage);
                xml.Append("</menu>");
                return xml.ToString();
            }
            catch (Exception)
            {
                return open + "<button id=\"btnFormatsError\" label=\"Formats couldn't be loaded\" enabled=\"false\"/>"
                    + manage + "</menu>";
            }
        }

        static void AppendGroup(StringBuilder xml, string id, string title, IEnumerable<DocumentFormat> formats, ref int n)
        {
            var list = formats.ToList();
            if (list.Count == 0) return;
            xml.Append("<menuSeparator id=\"").Append(id).Append("\" title=\"").Append(SecurityElement.Escape(title)).Append("\"/>");
            foreach (var f in list)
            {
                xml.Append("<button id=\"fmt").Append(n++).Append("\" tag=\"").Append(SecurityElement.Escape(f.Id))
                   .Append("\" label=\"").Append(SecurityElement.Escape(f.Name))
                   .Append("\" screentip=\"").Append(SecurityElement.Escape(f.Name))
                   .Append("\"");
                if (!string.IsNullOrEmpty(f.Description))
                    xml.Append(" supertip=\"").Append(SecurityElement.Escape(f.Description)).Append("\"");
                xml.Append(" onAction=\"OnApplyFormat\"/>");
            }
        }

        public void OnApplyFormat(Office.IRibbonControl control)
        {
            try { new LLDOCX.Formatter.FormatController(Globals.ThisAddIn.Application).Apply(control.Tag); }
            catch (Exception ex) { ShowFormatterError(ex); }
        }

        public void OnManageFormats(Office.IRibbonControl control)
        {
            try { new LLDOCX.Formatter.FormatController(Globals.ThisAddIn.Application).ManageFormats(); }
            catch (Exception ex) { ShowFormatterError(ex); }
        }

        private static void ShowFormatterError(Exception ex)
        {
            System.Windows.Forms.MessageBox.Show("LL-Docx couldn't complete this: " + ex.Message, LLDocxConstant.AppName,
                System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
        }
        #endregion

        #region Helpers

        private static string GetResourceText(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] resourceNames = asm.GetManifestResourceNames();
            for (int i = 0; i < resourceNames.Length; ++i)
            {
                if (string.Compare(resourceName, resourceNames[i], StringComparison.OrdinalIgnoreCase) == 0)
                {
                    using (StreamReader resourceReader = new StreamReader(asm.GetManifestResourceStream(resourceNames[i])))
                    {
                        if (resourceReader != null)
                        {
                            return resourceReader.ReadToEnd();
                        }
                    }
                }
            }
            return null;
        }

        #endregion
    }
}
