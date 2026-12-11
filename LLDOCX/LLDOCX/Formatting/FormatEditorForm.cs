using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    /// <summary>Edits a copy of a format; nothing is saved until Save succeeds.</summary>
    sealed class FormatEditorForm : Form
    {
        static readonly AreaKind[] Areas = { AreaKind.Header, AreaKind.Footer, AreaKind.FirstPageHeader, AreaKind.FirstPageFooter };
        static readonly Slot[] Slots = { Slot.Left, Slot.Center, Slot.Right };

        readonly DocumentFormat _original;
        readonly FormatStore _store;
        readonly IList<DocumentFormat> _all;
        readonly bool _readOnly;
        readonly HashSet<string> _installedFonts;
        readonly ErrorProvider _errors = new ErrorProvider { BlinkStyle = ErrorBlinkStyle.NeverBlink };
        readonly Dictionary<string, Control> _fields = new Dictionary<string, Control>();
        string _savedJson;

        readonly TabControl _tabs = new TabControl { Dock = DockStyle.Fill };
        readonly TabPage _generalTab = new TabPage("General"), _pageTab = new TabPage("Page"), _textTab = new TabPage("Text");

        readonly TextBox _name = new TextBox { Width = 320 }, _description = new TextBox { Width = 320, Height = 60, Multiline = true },
            _type = new TextBox { Width = 200 };
        readonly CheckBox _detect = new CheckBox { Text = "Detect headings in text without heading styles", AutoSize = true };

        ComboBox _paper, _orientation, _pageNumber, _numberStyle;
        readonly TextBox _top = new TextBox { Width = 60 }, _bottom = new TextBox { Width = 60 }, _left = new TextBox { Width = 60 },
            _right = new TextBox { Width = 60 }, _start = new TextBox { Width = 60 };
        readonly BorderEditor _pageBorder = new BorderEditor();
        readonly CheckBox _firstPage = EditorControls.TriState("Different first page");
        readonly Dictionary<AreaKind, ComboBox> _areaModes = new Dictionary<AreaKind, ComboBox>();
        readonly Dictionary<AreaKind, TextBox[]> _areaSlots = new Dictionary<AreaKind, TextBox[]>();
        TextBox _lastSlot;

        readonly ListBox _roles = new ListBox();
        readonly RoleSettingsPanel _rolePanel = new RoleSettingsPanel();
        readonly Dictionary<FormatRole, RoleSettings> _roleEdits = new Dictionary<FormatRole, RoleSettings>();
        FormatRole _currentRole = FormatRole.Title;
        bool _switchingRole;

        public FormatEditorForm(DocumentFormat format, FormatStore store, IList<DocumentFormat> allFormats, bool readOnly)
        {
            _original = format;
            _store = store;
            _all = allFormats;
            _readOnly = readOnly;
            using (var fonts = new InstalledFontCollection())
                _installedFonts = new HashSet<string>(fonts.Families.Select(f => f.Name), StringComparer.OrdinalIgnoreCase);

            Text = LLDocxConstant.AppName + ": " + (readOnly ? "View format" : "Edit format");
            Size = new Size(820, 660);
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = false;

            BuildGeneral();
            BuildPage();
            BuildText();
            _tabs.TabPages.AddRange(new[] { _generalTab, _pageTab, _textTab });

            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Bottom, Height = 44, Padding = new Padding(8) };
            var close = new Button { Text = readOnly ? "Close" : "Cancel", DialogResult = DialogResult.Cancel };
            buttons.Controls.Add(close);
            CancelButton = close;
            if (!readOnly)
            {
                var save = new Button { Text = "Save" };
                save.Click += (s, e) => { if (TrySave()) { DialogResult = DialogResult.OK; Close(); } };
                buttons.Controls.Add(save);
            }
            Controls.Add(_tabs);
            Controls.Add(buttons);

            ShowFormat(format);
            _savedJson = FormatSerializer.ToJson(Collect(new List<FormatProblem>()));
            if (readOnly)
            {
                EditorControls.MakeReadOnly(_generalTab);
                EditorControls.MakeReadOnly(_pageTab);
                _rolePanel.ReadOnly = true;
            }
            FormClosing += OnClosing;
        }

        void BuildGeneral()
        {
            var grid = EditorControls.Grid();
            EditorControls.AddRow(grid, "Name", _name);
            EditorControls.AddRow(grid, "Description", _description);
            EditorControls.AddRow(grid, "Document type (a label only)", _type);
            EditorControls.AddRow(grid, "", _detect);
            _generalTab.Controls.Add(grid);
            _fields["name"] = _name;
        }

        void BuildPage()
        {
            _paper = EditorControls.Combo(110, EditorControls.EnumChoices<PaperSize>(p => p.ToString()));
            _orientation = EditorControls.Combo(110, EditorControls.EnumChoices<PageOrientation>(o => o.ToString()));
            _numberStyle = EditorControls.Combo(110, EditorControls.EnumChoices<PageNumberStyle>(StyleName));
            var positions = new List<Choice> { new Choice("None", null) };
            foreach (var area in new[] { AreaKind.Header, AreaKind.Footer })
                foreach (var slot in Slots)
                    positions.Add(new Choice(area + ", " + slot.ToString().ToLowerInvariant(), area + "|" + slot));
            _pageNumber = EditorControls.Combo(150, positions);

            var grid = EditorControls.Grid();
            EditorControls.AddRow(grid, "Paper", _paper);
            EditorControls.AddRow(grid, "Orientation", _orientation);
            EditorControls.AddRow(grid, "Margins (in): top, bottom, left, right", Row(_top, _bottom, _left, _right));
            EditorControls.AddRow(grid, "Page border", _pageBorder);
            EditorControls.AddRow(grid, "", _firstPage);
            EditorControls.AddRow(grid, "Page number position", _pageNumber);
            EditorControls.AddRow(grid, "Number style, start at", Row(_numberStyle, _start));

            var insert = new Button { Text = "Insert code ▾", AutoSize = true };
            var menu = new ContextMenuStrip();
            foreach (var pair in new[] { Tuple.Create("Page number", "{page}"), Tuple.Create("Number of pages", "{pages}"),
                Tuple.Create("Date", "{date}"), Tuple.Create("File name", "{filename}"), Tuple.Create("Fill-in field", "{field:Label}") })
            {
                string code = pair.Item2;
                menu.Items.Add(pair.Item1, null, (s, e) => InsertCode(code));
            }
            insert.Click += (s, e) => menu.Show(insert, new Point(0, insert.Height));
            EditorControls.AddRow(grid, "Header and footer text", insert);

            foreach (var kind in Areas)
            {
                var mode = EditorControls.Combo(100, new[] { new Choice("Leave as is", AreaMode.LeaveAsIs), new Choice("Replace", AreaMode.Replace) });
                var boxes = Slots.Select(slot => new TextBox { Width = 160 }).ToArray();
                for (int i = 0; i < 3; i++)
                {
                    var box = boxes[i];
                    box.Enter += (s, e) => _lastSlot = box;
                    _fields["page." + AreaField(kind) + "." + Slots[i].ToString().ToLowerInvariant()] = box;
                }
                _areaModes[kind] = mode;
                _areaSlots[kind] = boxes;
                EditorControls.AddRow(grid, ApplyPlanner.AreaName(kind) + " (left, center, right)", Row(new Control[] { mode }.Concat(boxes).ToArray()));
            }
            var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
            scroll.Controls.Add(grid);
            _pageTab.Controls.Add(scroll);

            _fields["page.marginTop"] = _top; _fields["page.marginBottom"] = _bottom;
            _fields["page.marginLeft"] = _left; _fields["page.marginRight"] = _right; _fields["page.margins"] = _left;
            _fields["page.pageBorder"] = _pageBorder; _fields["page.startingPageNumber"] = _start;
            _fields["page.pageNumberPosition"] = _pageNumber;
            _fields["page.paper"] = _paper; _fields["page.orientation"] = _orientation; _fields["page.pageNumberStyle"] = _numberStyle;
            foreach (var kind in Areas) _fields["page." + AreaField(kind) + ".mode"] = _areaModes[kind];
        }

        void BuildText()
        {
            foreach (FormatRole role in Enum.GetValues(typeof(FormatRole))) _roles.Items.Add(new Choice(RoleName(role), role));
            _roles.SelectedIndexChanged += (s, e) => OnRoleChanged();
            _roles.Dock = DockStyle.Fill;

            var copyFrom = new Button { Text = "Copy settings from…", Dock = DockStyle.Bottom, Height = 30, Enabled = !_readOnly };
            var copyMenu = new ContextMenuStrip();
            foreach (FormatRole role in Enum.GetValues(typeof(FormatRole)))
            {
                var source = role;
                copyMenu.Items.Add(RoleName(role), null, (s, e) => CopyRole(source));
            }
            copyFrom.Click += (s, e) => copyMenu.Show(copyFrom, new Point(0, copyFrom.Height));

            var left = new Panel { Dock = DockStyle.Left, Width = 160 };
            left.Controls.Add(_roles);
            left.Controls.Add(copyFrom);
            var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true };
            scroll.Controls.Add(_rolePanel);
            _textTab.Controls.Add(scroll);
            _textTab.Controls.Add(left);
        }

        static FlowLayoutPanel Row(params Control[] controls)
        {
            var row = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty };
            row.Controls.AddRange(controls);
            return row;
        }

        void InsertCode(string code)
        {
            var box = _lastSlot;
            if (box == null || box.ReadOnly)
            {
                MessageBox.Show(this, "Click in a header or footer box first.", LLDocxConstant.AppName);
                return;
            }
            int at = box.SelectionStart;
            box.Text = box.Text.Insert(at, code);
            box.Focus();
            if (code == "{field:Label}") box.Select(at + 7, 5); // select "Label" so the user types over it
            else box.Select(at + code.Length, 0);
        }

        // ---- format <-> controls ----

        void ShowFormat(DocumentFormat f)
        {
            _name.Text = f.Name ?? "";
            _description.Text = f.Description ?? "";
            _type.Text = f.DocumentType ?? "";
            _detect.Checked = f.DetectUnstyledHeadings;

            var p = f.Page;
            EditorControls.Select(_paper, p.Paper);
            EditorControls.Select(_orientation, p.Orientation);
            EditorControls.SetNumber(_top, p.MarginTop, FieldText.PointsPerInch);
            EditorControls.SetNumber(_bottom, p.MarginBottom, FieldText.PointsPerInch);
            EditorControls.SetNumber(_left, p.MarginLeft, FieldText.PointsPerInch);
            EditorControls.SetNumber(_right, p.MarginRight, FieldText.PointsPerInch);
            _pageBorder.ShowBorder(p.PageBorder);
            EditorControls.SetTri(_firstPage, p.DifferentFirstPage);
            EditorControls.Select(_pageNumber, p.PageNumberPosition == null ? null : p.PageNumberPosition.Area + "|" + p.PageNumberPosition.Slot);
            EditorControls.Select(_numberStyle, p.PageNumberStyle);
            _start.Text = p.StartingPageNumber == null ? "" : p.StartingPageNumber.Value.ToString(EditorControls.Culture);
            foreach (var kind in Areas)
            {
                var area = p.GetArea(kind);
                EditorControls.Select(_areaModes[kind], area.Mode);
                for (int i = 0; i < 3; i++) _areaSlots[kind][i].Text = area.GetSlot(Slots[i]) ?? "";
            }

            // Work on a private copy of the roles so Cancel leaves the format untouched.
            var copy = FormatSerializer.Clone(f);
            _roleEdits.Clear();
            foreach (FormatRole role in Enum.GetValues(typeof(FormatRole)))
            {
                var r = copy.GetRole(role);
                if (r != null) _roleEdits[role] = r;
            }
            _currentRole = FormatRole.Title;
            SelectRoleSilently(_currentRole);
            _rolePanel.ShowRole(Role(_currentRole));
        }

        RoleSettings Role(FormatRole role)
        {
            RoleSettings r;
            return _roleEdits.TryGetValue(role, out r) ? r : null;
        }

        void Store(FormatRole role, RoleSettings settings)
        {
            if (settings == null) _roleEdits.Remove(role); else _roleEdits[role] = settings;
        }

        void OnRoleChanged()
        {
            if (_switchingRole || _roles.SelectedItem == null) return;
            if (!_readOnly)
            {
                var problems = new List<FormatProblem>();
                var edited = _rolePanel.Collect(problems, "roles." + _currentRole + ".");
                if (problems.Count > 0)
                {
                    SelectRoleSilently(_currentRole);
                    ShowProblems(problems);
                    return;
                }
                Store(_currentRole, edited);
            }
            _errors.Clear();
            _currentRole = (FormatRole)((Choice)_roles.SelectedItem).Value;
            _rolePanel.ShowRole(Role(_currentRole));
        }

        void SelectRoleSilently(FormatRole role)
        {
            _switchingRole = true;
            _roles.SelectedIndex = (int)role; // the list is filled in enum order
            _switchingRole = false;
        }

        void CopyRole(FormatRole source)
        {
            if (_readOnly || source == _currentRole) return;
            var from = Role(source);
            RoleSettings copy = null;
            if (from != null)
            {
                var holder = new DocumentFormat { Id = Guid.NewGuid().ToString("D"), Name = "x" };
                holder.Roles[source] = from;
                copy = FormatSerializer.Clone(holder).Roles[source];
            }
            Store(_currentRole, copy);
            _rolePanel.ShowRole(copy);
        }

        DocumentFormat Collect(List<FormatProblem> problems)
        {
            var f = FormatSerializer.Clone(_original);
            f.Name = _name.Text.Trim();
            f.Description = string.IsNullOrWhiteSpace(_description.Text) ? null : _description.Text.Trim();
            f.DocumentType = string.IsNullOrWhiteSpace(_type.Text) ? null : _type.Text.Trim();
            f.DetectUnstyledHeadings = _detect.Checked;

            var p = new PageSettings
            {
                Paper = (PaperSize?)EditorControls.Selected(_paper),
                Orientation = (PageOrientation?)EditorControls.Selected(_orientation),
                MarginTop = EditorControls.GetNumber(_top, FieldText.PointsPerInch, "page.marginTop", problems),
                MarginBottom = EditorControls.GetNumber(_bottom, FieldText.PointsPerInch, "page.marginBottom", problems),
                MarginLeft = EditorControls.GetNumber(_left, FieldText.PointsPerInch, "page.marginLeft", problems),
                MarginRight = EditorControls.GetNumber(_right, FieldText.PointsPerInch, "page.marginRight", problems),
                PageBorder = _pageBorder.Collect(problems, "page.pageBorder"),
                DifferentFirstPage = EditorControls.GetTri(_firstPage),
                PageNumberStyle = (PageNumberStyle?)EditorControls.Selected(_numberStyle),
            };
            int? start;
            if (FieldText.TryParseOptionalInt(_start.Text, EditorControls.Culture, out start)) p.StartingPageNumber = start;
            else problems.Add(new FormatProblem("page.startingPageNumber", "Enter a whole number, or leave it empty.", ProblemSeverity.Error));

            var position = EditorControls.Selected(_pageNumber) as string;
            if (position != null)
            {
                var parts = position.Split('|');
                p.PageNumberPosition = new PageNumberPosition
                {
                    Area = (AreaKind)Enum.Parse(typeof(AreaKind), parts[0]),
                    Slot = (Slot)Enum.Parse(typeof(Slot), parts[1]),
                };
            }
            foreach (var kind in Areas)
            {
                var boxes = _areaSlots[kind];
                var area = new HeaderFooterArea
                {
                    Mode = (AreaMode)EditorControls.Selected(_areaModes[kind]),
                    Left = EmptyToNull(boxes[0].Text), Center = EmptyToNull(boxes[1].Text), Right = EmptyToNull(boxes[2].Text),
                };
                switch (kind)
                {
                    case AreaKind.Header: p.Header = area; break;
                    case AreaKind.Footer: p.Footer = area; break;
                    case AreaKind.FirstPageHeader: p.FirstPageHeader = area; break;
                    default: p.FirstPageFooter = area; break;
                }
            }
            f.Page = p;

            if (!_readOnly) Store(_currentRole, _rolePanel.Collect(problems, "roles." + _currentRole + "."));
            f.Roles = new Dictionary<FormatRole, RoleSettings>();
            foreach (FormatRole role in Enum.GetValues(typeof(FormatRole)))
            {
                var r = Role(role);
                if (r != null) f.Roles[role] = r;
            }
            return f;
        }

        static string EmptyToNull(string text)
        {
            return string.IsNullOrEmpty(text) ? null : text;
        }

        // ---- saving ----

        bool TrySave()
        {
            _errors.Clear();
            var problems = new List<FormatProblem>();
            var f = Collect(problems);
            problems.AddRange(FormatValidator.Validate(f, _all, name => _installedFonts.Contains(name)));
            if (FormatValidator.HasErrors(problems)) { ShowProblems(problems); return false; }

            var warnings = problems.Where(x => x.Severity == ProblemSeverity.Warning).Select(x => x.Message).ToList();
            if (warnings.Count > 0 && MessageBox.Show(this,
                    string.Join(Environment.NewLine, warnings) + Environment.NewLine + Environment.NewLine + "Save anyway?",
                    LLDocxConstant.AppName, MessageBoxButtons.OKCancel, MessageBoxIcon.Warning) != DialogResult.OK)
                return false;
            try
            {
                _store.Save(f);
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                MessageBox.Show(this, "The format could not be saved: " + ex.Message, LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            _savedJson = FormatSerializer.ToJson(f);
            return true;
        }

        void ShowProblems(List<FormatProblem> problems)
        {
            var errors = problems.Where(p => p.Severity == ProblemSeverity.Error).ToList();
            if (errors.Count == 0) return;
            var first = ControlFor(errors[0].Field, select: true);
            foreach (var e in errors)
            {
                var control = ControlFor(e.Field, select: false);
                if (control != null && string.IsNullOrEmpty(_errors.GetError(control))) _errors.SetError(control, e.Message);
            }
            if (first != null) first.Focus();
            MessageBox.Show(this, string.Join(Environment.NewLine, errors.Take(10).Select(e => "• " + e.Message)),
                LLDocxConstant.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        /// <summary>The control for a FormatProblem field. With select, also shows its tab and, for roles, the role.</summary>
        Control ControlFor(string field, bool select)
        {
            Control c;
            if (_fields.TryGetValue(field, out c))
            {
                if (select) _tabs.SelectedTab = field == "name" ? _generalTab : _pageTab;
                return c;
            }
            var parts = field.Split('.');
            FormatRole role;
            if (parts.Length == 3 && parts[0] == "roles" && Enum.TryParse(parts[1], out role))
            {
                if (select)
                {
                    _tabs.SelectedTab = _textTab;
                    if (role != _currentRole)
                    {
                        SelectRoleSilently(role);
                        _currentRole = role;
                        _rolePanel.ShowRole(Role(role));
                    }
                }
                return role == _currentRole ? _rolePanel.ControlFor(parts[2]) : null;
            }
            return null;
        }

        void OnClosing(object sender, FormClosingEventArgs e)
        {
            if (_readOnly || DialogResult == DialogResult.OK) return;
            var problems = new List<FormatProblem>();
            string json = FormatSerializer.ToJson(Collect(problems));
            if (json == _savedJson && problems.Count == 0) return;
            var answer = MessageBox.Show(this, "Save changes to this format?", LLDocxConstant.AppName,
                MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (answer == DialogResult.Cancel) { e.Cancel = true; return; }
            if (answer == DialogResult.Yes)
            {
                if (TrySave()) DialogResult = DialogResult.OK;
                else e.Cancel = true;
            }
        }

        static string AreaField(AreaKind kind)
        {
            switch (kind)
            {
                case AreaKind.Header: return "header";
                case AreaKind.Footer: return "footer";
                case AreaKind.FirstPageHeader: return "firstPageHeader";
                default: return "firstPageFooter";
            }
        }

        static string StyleName(PageNumberStyle s)
        {
            switch (s)
            {
                case PageNumberStyle.LowerRoman: return "i, ii, iii";
                case PageNumberStyle.UpperRoman: return "I, II, III";
                case PageNumberStyle.LowerLetter: return "a, b, c";
                case PageNumberStyle.UpperLetter: return "A, B, C";
                default: return "1, 2, 3";
            }
        }

        static string RoleName(FormatRole role)
        {
            switch (role)
            {
                case FormatRole.Heading1: return "Heading 1";
                case FormatRole.Heading2: return "Heading 2";
                case FormatRole.Heading3: return "Heading 3";
                case FormatRole.BlockQuote: return "Block quote";
                case FormatRole.TableText: return "Table text";
                default: return role.ToString();
            }
        }
    }
}
