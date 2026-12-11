using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.Linq;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    /// <summary>Edits one role. Empty boxes, "(Don't change)" and grey checkboxes all mean "Don't change".</summary>
    sealed class RoleSettingsPanel : UserControl
    {
        readonly ComboBox _font = new ComboBox { Width = 200, DropDownStyle = ComboBoxStyle.DropDown, AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.ListItems };
        readonly TextBox _size = new TextBox { Width = 60 }, _color = new TextBox { Width = 70 };
        readonly CheckBox _bold = EditorControls.TriState("Bold"), _italic = EditorControls.TriState("Italic"),
            _caps = EditorControls.TriState("All caps"), _keep = EditorControls.TriState("Keep with next");
        readonly ComboBox _align, _spacing;
        readonly TextBox _spacingValue = new TextBox { Width = 60 }, _before = new TextBox { Width = 60 }, _after = new TextBox { Width = 60 },
            _left = new TextBox { Width = 60 }, _right = new TextBox { Width = 60 }, _firstLine = new TextBox { Width = 60 };
        readonly BorderEditor _border = new BorderEditor();
        readonly Dictionary<string, Control> _byProperty;

        public RoleSettingsPanel()
        {
            AutoSize = true;
            _font.Items.Add("");
            using (var fonts = new InstalledFontCollection())
                _font.Items.AddRange(fonts.Families.Select(f => (object)f.Name).ToArray());
            _align = EditorControls.Combo(110, EditorControls.EnumChoices<TextAlignment>(a => a.ToString()));
            _spacing = EditorControls.Combo(110, EditorControls.EnumChoices<LineSpacingRule>(SpacingName));
            _spacing.SelectedIndexChanged += (s, e) => UpdateSpacingValue();

            var colorButton = new Button { Text = "…", Width = 28 };
            colorButton.Click += (s, e) => PickColor();
            var colorRow = Row(_color, colorButton);
            var styleRow = Row(_bold, _italic, _caps);

            var grid = EditorControls.Grid();
            EditorControls.AddRow(grid, "Font (empty = don't change)", _font);
            EditorControls.AddRow(grid, "Size (pt)", _size);
            EditorControls.AddRow(grid, "Color (#RRGGBB)", colorRow);
            EditorControls.AddRow(grid, "Style", styleRow);
            EditorControls.AddRow(grid, "Alignment", _align);
            EditorControls.AddRow(grid, "Line spacing", Row(_spacing, _spacingValue));
            EditorControls.AddRow(grid, "Space before / after (pt)", Row(_before, _after));
            EditorControls.AddRow(grid, "Left / right indent (in)", Row(_left, _right));
            EditorControls.AddRow(grid, "First line (in; negative = hanging)", _firstLine);
            EditorControls.AddRow(grid, "", _keep);
            EditorControls.AddRow(grid, "Border", _border);
            Controls.Add(grid);

            _byProperty = new Dictionary<string, Control>
            {
                { "alignment", _align }, { "lineSpacing", _spacing },
                { "fontName", _font }, { "fontSize", _size }, { "color", _color }, { "lineSpacingValue", _spacingValue },
                { "spaceBefore", _before }, { "spaceAfter", _after }, { "leftIndent", _left }, { "rightIndent", _right },
                { "firstLineIndent", _firstLine }, { "border", _border },
            };
            UpdateSpacingValue();
        }

        static FlowLayoutPanel Row(params Control[] controls)
        {
            var row = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty };
            row.Controls.AddRange(controls);
            return row;
        }

        static string SpacingName(LineSpacingRule r)
        {
            switch (r)
            {
                case LineSpacingRule.OnePointFive: return "1.5 lines";
                case LineSpacingRule.Multiple: return "Multiple (lines)";
                case LineSpacingRule.Exactly: return "Exactly (pt)";
                case LineSpacingRule.AtLeast: return "At least (pt)";
                default: return r.ToString();
            }
        }

        void UpdateSpacingValue()
        {
            var rule = EditorControls.Selected(_spacing);
            _spacingValue.Enabled = rule != null && ((LineSpacingRule)rule == LineSpacingRule.Multiple
                || (LineSpacingRule)rule == LineSpacingRule.Exactly || (LineSpacingRule)rule == LineSpacingRule.AtLeast);
            if (!_spacingValue.Enabled) _spacingValue.Text = "";
        }

        void PickColor()
        {
            using (var dialog = new ColorDialog())
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                var c = dialog.Color;
                _color.Text = "#" + c.R.ToString("X2") + c.G.ToString("X2") + c.B.ToString("X2");
            }
        }

        public Control ControlFor(string property)
        {
            Control c;
            return _byProperty.TryGetValue(property, out c) ? c : this;
        }

        public void ShowRole(RoleSettings r)
        {
            r = r ?? new RoleSettings();
            _font.Text = r.FontName ?? "";
            EditorControls.SetNumber(_size, r.FontSize, 1);
            _color.Text = r.Color ?? "";
            EditorControls.SetTri(_bold, r.Bold);
            EditorControls.SetTri(_italic, r.Italic);
            EditorControls.SetTri(_caps, r.AllCaps);
            EditorControls.SetTri(_keep, r.KeepWithNext);
            EditorControls.Select(_align, r.Alignment);
            EditorControls.Select(_spacing, r.LineSpacing);
            UpdateSpacingValue();
            EditorControls.SetNumber(_spacingValue, r.LineSpacingValue, 1);
            EditorControls.SetNumber(_before, r.SpaceBefore, 1);
            EditorControls.SetNumber(_after, r.SpaceAfter, 1);
            EditorControls.SetNumber(_left, r.LeftIndent, FieldText.PointsPerInch);
            EditorControls.SetNumber(_right, r.RightIndent, FieldText.PointsPerInch);
            EditorControls.SetNumber(_firstLine, r.FirstLineIndent, FieldText.PointsPerInch);
            _border.ShowBorder(r.Border);
        }

        /// <summary>The role's settings, or null when everything is "Don't change".</summary>
        public RoleSettings Collect(List<FormatProblem> problems, string prefix)
        {
            var r = new RoleSettings
            {
                FontName = string.IsNullOrWhiteSpace(_font.Text) ? null : _font.Text.Trim(),
                FontSize = EditorControls.GetNumber(_size, 1, prefix + "fontSize", problems),
                Color = string.IsNullOrWhiteSpace(_color.Text) ? null : _color.Text.Trim(),
                Bold = EditorControls.GetTri(_bold),
                Italic = EditorControls.GetTri(_italic),
                AllCaps = EditorControls.GetTri(_caps),
                KeepWithNext = EditorControls.GetTri(_keep),
                Alignment = (TextAlignment?)EditorControls.Selected(_align),
                LineSpacing = (LineSpacingRule?)EditorControls.Selected(_spacing),
                LineSpacingValue = EditorControls.GetNumber(_spacingValue, 1, prefix + "lineSpacingValue", problems),
                SpaceBefore = EditorControls.GetNumber(_before, 1, prefix + "spaceBefore", problems),
                SpaceAfter = EditorControls.GetNumber(_after, 1, prefix + "spaceAfter", problems),
                LeftIndent = EditorControls.GetNumber(_left, FieldText.PointsPerInch, prefix + "leftIndent", problems),
                RightIndent = EditorControls.GetNumber(_right, FieldText.PointsPerInch, prefix + "rightIndent", problems),
                FirstLineIndent = EditorControls.GetNumber(_firstLine, FieldText.PointsPerInch, prefix + "firstLineIndent", problems),
                Border = _border.Collect(problems, prefix + "border"),
            };
            return r.IsEmpty() ? null : r;
        }

        public bool ReadOnly
        {
            set { if (value) EditorControls.MakeReadOnly(this); }
        }
    }
}
