using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    sealed class Choice
    {
        public Choice(string text, object value) { Text = text; Value = value; }
        public string Text { get; private set; }
        public object Value { get; private set; }
        public override string ToString() { return Text; }
    }

    /// <summary>Shared helpers for the editor. "Don't change" is always the first choice and means null.</summary>
    static class EditorControls
    {
        public const string DontChange = "(Don't change)";
        public static readonly CultureInfo Culture = CultureInfo.CurrentCulture;

        public static ComboBox Combo(int width, IEnumerable<Choice> choices)
        {
            var c = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = width };
            c.Items.AddRange(choices.Cast<object>().ToArray());
            c.SelectedIndex = 0;
            return c;
        }

        public static IEnumerable<Choice> EnumChoices<T>(Func<T, string> text) where T : struct
        {
            yield return new Choice(DontChange, null);
            foreach (T value in Enum.GetValues(typeof(T))) yield return new Choice(text(value), value);
        }

        public static void Select(ComboBox c, object value)
        {
            for (int i = 0; i < c.Items.Count; i++)
                if (Equals(((Choice)c.Items[i]).Value, value)) { c.SelectedIndex = i; return; }
            c.SelectedIndex = 0;
        }

        public static object Selected(ComboBox c)
        {
            var choice = c.SelectedItem as Choice;
            return choice == null ? null : choice.Value;
        }

        public static CheckBox TriState(string text)
        {
            return new CheckBox { Text = text, ThreeState = true, CheckState = CheckState.Indeterminate, AutoSize = true };
        }

        public static void SetTri(CheckBox c, bool? value)
        {
            c.CheckState = value == null ? CheckState.Indeterminate : value.Value ? CheckState.Checked : CheckState.Unchecked;
        }

        public static bool? GetTri(CheckBox c)
        {
            if (c.CheckState == CheckState.Indeterminate) return null;
            return c.CheckState == CheckState.Checked;
        }

        public static TableLayoutPanel Grid()
        {
            var t = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, Dock = DockStyle.Top, Padding = new Padding(6) };
            t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            return t;
        }

        public static void AddRow(TableLayoutPanel grid, string label, Control control)
        {
            grid.RowCount++;
            grid.Controls.Add(new Label { Text = label, AutoSize = true, Margin = new Padding(0, 7, 8, 0) });
            grid.Controls.Add(control);
        }

        public static void SetNumber(TextBox box, double? points, double pointsPerUnit)
        {
            box.Text = FieldText.FormatOptional(points, pointsPerUnit, Culture);
        }

        public static double? GetNumber(TextBox box, double pointsPerUnit, string field, List<FormatProblem> problems)
        {
            double? value;
            if (FieldText.TryParseOptional(box.Text, pointsPerUnit, Culture, out value)) return value;
            problems.Add(new FormatProblem(field, "Enter a number, or leave it empty for \"Don't change\".", ProblemSeverity.Error));
            return null;
        }

        /// <summary>Disables every input in the control tree but keeps tabs and lists browsable.</summary>
        public static void MakeReadOnly(Control root)
        {
            foreach (Control c in root.Controls)
            {
                if (c is TextBox) ((TextBox)c).ReadOnly = true;
                else if (c is ComboBox || c is CheckBox || c is Button || c is RadioButton) c.Enabled = false;
                MakeReadOnly(c);
            }
        }
    }
}
