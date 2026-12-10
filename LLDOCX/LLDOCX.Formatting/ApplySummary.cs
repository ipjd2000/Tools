using System;
using System.Collections.Generic;
using System.Linq;

namespace LLDOCX.Formatting
{
    public sealed class ApplySummary
    {
        readonly Dictionary<FormatRole, int> _counts = new Dictionary<FormatRole, int>();
        int _leftAlone;

        public List<string> AreaNotes { get; } = new List<string>();
        public List<string> Skipped { get; } = new List<string>();
        public List<string> MissingFonts { get; } = new List<string>();

        public void Count(FormatRole? role)
        {
            if (role == null) { _leftAlone++; return; }
            int n;
            _counts.TryGetValue(role.Value, out n);
            _counts[role.Value] = n + 1;
        }

        public string ToText()
        {
            var lines = new List<string>();
            var parts = Enum.GetValues(typeof(FormatRole)).Cast<FormatRole>()
                .Where(r => _counts.ContainsKey(r))
                .Select(r => _counts[r] + " " + RoleName(r))
                .ToList();
            if (parts.Count > 0) lines.Add("Paragraphs formatted: " + string.Join(", ", parts) + ".");
            if (_leftAlone > 0) lines.Add("Left alone: " + _leftAlone + (_leftAlone == 1 ? " paragraph." : " paragraphs."));
            lines.AddRange(AreaNotes);
            if (MissingFonts.Count > 0) lines.Add("Not installed on this PC: " + string.Join(", ", MissingFonts.Distinct()) + ".");
            lines.AddRange(Skipped);
            return lines.Count == 0 ? "No paragraphs were changed." : string.Join(Environment.NewLine, lines);
        }

        static string RoleName(FormatRole role)
        {
            switch (role)
            {
                case FormatRole.Title: return "title";
                case FormatRole.Heading1: return "heading 1";
                case FormatRole.Heading2: return "heading 2";
                case FormatRole.Heading3: return "heading 3";
                case FormatRole.Body: return "body";
                case FormatRole.BlockQuote: return "block quote";
                case FormatRole.List: return "list";
                case FormatRole.Footnote: return "footnote";
                default: return "table text";
            }
        }
    }
}
