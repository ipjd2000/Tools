using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    /// <summary>Sides, line, width and color. "Don't change" in Sides means the whole border is null.</summary>
    sealed class BorderEditor : UserControl
    {
        readonly ComboBox _sides, _line, _width;
        readonly TextBox _color = new TextBox { Width = 70 };

        public BorderEditor()
        {
            AutoSize = true;
            _sides = EditorControls.Combo(120, new[]
            {
                new Choice(EditorControls.DontChange, null),
                new Choice("None", BorderSides.None),
                new Choice("Box", BorderSides.All),
                new Choice("Top", BorderSides.Top),
                new Choice("Bottom", BorderSides.Bottom),
                new Choice("Top and bottom", BorderSides.Top | BorderSides.Bottom),
                new Choice("Left and right", BorderSides.Left | BorderSides.Right),
            });
            _line = EditorControls.Combo(80, Enum<BorderLine>());
            _width = EditorControls.Combo(70, FormatValidator.AllowedBorderWidths.Select(w => new Choice(w.ToString(CultureInfo.CurrentCulture) + " pt", w)));
            var row = new FlowLayoutPanel { AutoSize = true, WrapContents = false };
            row.Controls.AddRange(new Control[] { _sides, _line, _width, new Label { Text = "Color", AutoSize = true, Margin = new Padding(6, 7, 2, 0) }, _color });
            Controls.Add(row);
            _sides.SelectedIndexChanged += (s, e) => UpdateEnabled();
            UpdateEnabled();
        }

        static IEnumerable<Choice> Enum<T>() where T : struct
        {
            return System.Enum.GetValues(typeof(T)).Cast<T>().Select(v => new Choice(v.ToString(), v));
        }

        void UpdateEnabled()
        {
            var sides = EditorControls.Selected(_sides);
            bool on = sides != null && (BorderSides)sides != BorderSides.None;
            _line.Enabled = _width.Enabled = _color.Enabled = on;
        }

        public void ShowBorder(BorderSettings b)
        {
            if (b == null) { _sides.SelectedIndex = 0; _color.Text = ""; UpdateEnabled(); return; }
            if (!_sides.Items.Cast<Choice>().Any(c => Equals(c.Value, b.Sides)))
                _sides.Items.Add(new Choice("Custom (" + b.Sides + ")", b.Sides));
            EditorControls.Select(_sides, b.Sides);
            EditorControls.Select(_line, b.Line);
            EditorControls.Select(_width, b.Width);
            _color.Text = b.Color;
            UpdateEnabled();
        }

        public BorderSettings Collect(List<FormatProblem> problems, string field)
        {
            var sides = EditorControls.Selected(_sides);
            if (sides == null) return null;
            return new BorderSettings
            {
                Sides = (BorderSides)sides,
                Line = (BorderLine)(EditorControls.Selected(_line) ?? BorderLine.Single),
                Width = (double)(EditorControls.Selected(_width) ?? 0.5),
                Color = string.IsNullOrWhiteSpace(_color.Text) ? "#000000" : _color.Text.Trim(),
            };
        }
    }
}
