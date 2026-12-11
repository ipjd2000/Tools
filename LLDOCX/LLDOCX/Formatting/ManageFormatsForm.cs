using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    sealed class ManageFormatsForm : Form
    {
        readonly FormatStore _store;
        readonly ListView _list = new ListView { View = View.Details, FullRowSelect = true, MultiSelect = false, HideSelection = false, Dock = DockStyle.Fill };
        readonly Button _new = new Button { Text = "New", Width = 110 }, _copy = new Button { Text = "Copy", Width = 110 },
            _open = new Button { Text = "View", Width = 110 }, _rename = new Button { Text = "Rename", Width = 110 },
            _delete = new Button { Text = "Delete", Width = 110 }, _close = new Button { Text = "Close", Width = 110, DialogResult = DialogResult.Cancel };
        readonly LinkLabel _problems = new LinkLabel { Dock = DockStyle.Bottom, Height = 24, Visible = false };
        List<DocumentFormat> _formats = new List<DocumentFormat>();
        List<FormatLoadProblem> _loadProblems = new List<FormatLoadProblem>();

        public ManageFormatsForm(FormatStore store)
        {
            _store = store;
            Text = LLDocxConstant.AppName + ": Manage formats";
            Size = new Size(640, 420);
            StartPosition = FormStartPosition.CenterScreen;
            MinimizeBox = MaximizeBox = false;
            CancelButton = _close;

            _list.Columns.Add("Name", 260);
            _list.Columns.Add("Kind", 110);
            _list.Columns.Add("Document type", 150);
            _list.SelectedIndexChanged += (s, e) => UpdateButtons();
            _list.DoubleClick += (s, e) => Guard(OpenSelected);

            var side = new FlowLayoutPanel { Dock = DockStyle.Right, Width = 130, FlowDirection = FlowDirection.TopDown, Padding = new Padding(8) };
            side.Controls.AddRange(new Control[] { _new, _copy, _open, _rename, _delete, _close });
            _new.Click += (s, e) => Guard(() => Edit(_store.CreateNew(), false));
            _copy.Click += (s, e) => Guard(() => { var f = Selected; if (f != null) Edit(_store.Copy(f, _formats), false); });
            _open.Click += (s, e) => Guard(OpenSelected);
            _rename.Click += (s, e) => Guard(RenameSelected);
            _delete.Click += (s, e) => Guard(DeleteSelected);
            _problems.LinkClicked += (s, e) => MessageBox.Show(this,
                string.Join(Environment.NewLine, _loadProblems.Select(p => Path.GetFileName(p.FilePath) + ": " + p.Reason)),
                LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);

            Controls.Add(_list);
            Controls.Add(side);
            Controls.Add(_problems);
            Reload(null);
        }

        DocumentFormat Selected
        {
            get { return _list.SelectedItems.Count == 0 ? null : (DocumentFormat)_list.SelectedItems[0].Tag; }
        }

        void Guard(Action action)
        {
            try { action(); }
            catch (Exception ex)
            {
                MessageBox.Show(this, "LL-Docx couldn't complete this: " + ex.Message, LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        void Reload(string selectId)
        {
            Guard(() => ReloadCore(selectId));
        }

        void ReloadCore(string selectId)
        {
            var result = _store.LoadAll();
            _formats = result.Formats;
            _loadProblems = result.Problems;
            _list.Items.Clear();
            foreach (var f in _formats)
            {
                var item = new ListViewItem(new[] { f.Name, f.Source == FormatSource.Organization ? "Organization" : "Mine", f.DocumentType ?? "" }) { Tag = f };
                _list.Items.Add(item);
                if (selectId != null && f.Id == selectId) item.Selected = true;
            }
            _problems.Visible = _loadProblems.Count > 0;
            _problems.Text = (_loadProblems.Count == 1 ? "1 format file couldn't be loaded." : _loadProblems.Count + " format files couldn't be loaded.") + " Details";
            UpdateButtons();
        }

        void UpdateButtons()
        {
            var f = Selected;
            bool mine = f != null && f.Source == FormatSource.Personal;
            _copy.Enabled = _open.Enabled = f != null;
            _open.Text = mine ? "Edit" : "View";
            _rename.Enabled = _delete.Enabled = mine;
        }

        void OpenSelected()
        {
            var f = Selected;
            if (f != null) Edit(FormatSerializer.Clone(f), f.Source == FormatSource.Organization);
        }

        void Edit(DocumentFormat format, bool readOnly)
        {
            using (var editor = new FormatEditorForm(format, _store, _formats, readOnly))
                if (editor.ShowDialog(this) == DialogResult.OK) Reload(format.Id);
        }

        void RenameSelected()
        {
            var f = Selected;
            if (f == null || f.Source != FormatSource.Personal) return;
            string name = AskName(f.Name);
            if (name == null) return;
            var renamed = FormatSerializer.Clone(f);
            renamed.Name = name;
            var nameProblem = FormatValidator.Validate(renamed, _formats, null).FirstOrDefault(p => p.Field == "name");
            if (nameProblem != null)
            {
                MessageBox.Show(this, nameProblem.Message, LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            try { _store.Save(renamed); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                MessageBox.Show(this, "The format could not be saved: " + ex.Message, LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            Reload(f.Id);
        }

        void DeleteSelected()
        {
            var f = Selected;
            if (f == null || f.Source != FormatSource.Personal) return;
            if (MessageBox.Show(this, "Delete the format \"" + f.Name + "\"? This can't be undone.", LLDocxConstant.AppName,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                return;
            try { _store.Delete(f); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                MessageBox.Show(this, "The format could not be deleted: " + ex.Message, LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            Reload(null);
        }

        string AskName(string current)
        {
            using (var form = new Form
            {
                Text = "Rename format", Size = new Size(380, 140), FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false,
            })
            {
                var box = new TextBox { Text = current, Left = 12, Top = 14, Width = 340 };
                var ok = new Button { Text = "OK", DialogResult = DialogResult.OK, Left = 196, Top = 50 };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, Left = 277, Top = 50 };
                form.Controls.AddRange(new Control[] { box, ok, cancel });
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                return form.ShowDialog(this) == DialogResult.OK ? box.Text.Trim() : null;
            }
        }
    }
}
