using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    /// <summary>Asks everything Apply needs before anything changes. Cancel changes nothing.</summary>
    sealed class ApplyOptionsDialog : Form
    {
        readonly Dictionary<string, TextBox> _fields = new Dictionary<string, TextBox>();
        readonly Dictionary<AreaKind, RadioButton> _replace = new Dictionary<AreaKind, RadioButton>();
        RadioButton _trackFormatting;

        public ApplyAnswers Answers { get; } = new ApplyAnswers();

        public ApplyOptionsDialog(string formatName, ApplyQuestions questions)
        {
            Text = LLDocxConstant.AppName + ": Apply \"" + formatName + "\"";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MinimizeBox = MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Width = 520;

            var flow = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true,
                Dock = DockStyle.Fill, Padding = new Padding(12),
            };

            foreach (var label in questions.FieldLabels)
            {
                flow.Controls.Add(new Label { Text = label, AutoSize = true, Margin = new Padding(0, 6, 0, 2) });
                var box = new TextBox { Width = 460 };
                _fields[label] = box;
                flow.Controls.Add(box);
            }

            if (questions.AskTrackChanges)
            {
                var group = new GroupBox { Text = "Track Changes is on", Width = 470, Height = 75 };
                var pause = new RadioButton { Text = "Pause it while formatting (recommended)", Checked = true, Left = 10, Top = 20, Width = 440 };
                _trackFormatting = new RadioButton { Text = "Track the formatting changes", Left = 10, Top = 44, Width = 440 };
                group.Controls.Add(pause);
                group.Controls.Add(_trackFormatting);
                flow.Controls.Add(group);
            }

            foreach (var conflict in questions.Conflicts)
            {
                var group = new GroupBox { Text = ApplyPlanner.AreaName(conflict.Kind) + " already has content", Width = 470, Height = 140 };
                group.Controls.Add(new TextBox
                {
                    Text = conflict.CurrentText, ReadOnly = true, Multiline = true, ScrollBars = ScrollBars.Vertical,
                    Left = 10, Top = 20, Width = 445, Height = 60,
                });
                var keep = new RadioButton { Text = "Keep it", Checked = true, Left = 10, Top = 88, Width = 200 };
                var replace = new RadioButton { Text = "Replace it with the format's text", Left = 10, Top = 110, Width = 300 };
                group.Controls.Add(keep);
                group.Controls.Add(replace);
                _replace[conflict.Kind] = replace;
                flow.Controls.Add(group);
            }

            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Bottom, Height = 44, Padding = new Padding(8) };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
            var ok = new Button { Text = "Apply", DialogResult = DialogResult.OK };
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(ok);
            AcceptButton = ok;
            CancelButton = cancel;

            Controls.Add(flow);
            Controls.Add(buttons);
            Height = System.Math.Min(640, 140 + flow.Controls.Count * 40 + questions.Conflicts.Count * 100);
            FormClosing += (s, e) => { if (DialogResult == DialogResult.OK) Collect(); };
        }

        void Collect()
        {
            foreach (var pair in _fields) Answers.FieldValues[pair.Key] = pair.Value.Text.Trim();
            Answers.TrackFormatting = _trackFormatting != null && _trackFormatting.Checked;
            foreach (var pair in _replace) if (pair.Value.Checked) Answers.ReplaceConfirmed.Add(pair.Key);
        }
    }
}
