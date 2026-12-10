using System;
using System.Collections.Generic;
using System.Linq;

namespace LLDOCX.Formatting
{
    public sealed class ExistingArea
    {
        public AreaKind Kind { get; set; }
        public string Text { get; set; }
        public bool HasPicture { get; set; }
        public bool IsEmpty { get { return string.IsNullOrWhiteSpace(Text) && !HasPicture; } }
    }

    public sealed class AreaConflict
    {
        public AreaConflict(AreaKind kind, string currentText) { Kind = kind; CurrentText = currentText; }
        public AreaKind Kind { get; private set; }
        public string CurrentText { get; private set; }
    }

    public sealed class ApplyQuestions
    {
        public List<string> FieldLabels { get; } = new List<string>();
        public bool AskTrackChanges { get; set; }
        public List<AreaConflict> Conflicts { get; } = new List<AreaConflict>();
        public bool HasAny { get { return FieldLabels.Count > 0 || AskTrackChanges || Conflicts.Count > 0; } }
    }

    public sealed class ApplyAnswers
    {
        public Dictionary<string, string> FieldValues { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        /// <summary>True: Track Changes stays on while formatting. False: it is paused.</summary>
        public bool TrackFormatting { get; set; }
        public HashSet<AreaKind> ReplaceConfirmed { get; } = new HashSet<AreaKind>();
    }

    public static class ApplyPlanner
    {
        const int MaxPreview = 200;

        public static ApplyQuestions GetQuestions(DocumentFormat format, IEnumerable<ExistingArea> existing, bool trackChangesOn)
        {
            var q = new ApplyQuestions();
            q.FieldLabels.AddRange(HeaderText.FieldLabels(format.Page));
            q.AskTrackChanges = trackChangesOn;
            foreach (AreaKind kind in Enum.GetValues(typeof(AreaKind)))
            {
                var area = format.Page.GetArea(kind);
                if (area == null || area.Mode != AreaMode.Replace) continue;
                var current = Find(existing, kind);
                if (current == null || current.IsEmpty) continue;
                q.Conflicts.Add(new AreaConflict(kind, Preview(current)));
            }
            return q;
        }

        public static bool ShouldReplace(DocumentFormat format, AreaKind kind, IEnumerable<ExistingArea> existing, ApplyAnswers answers)
        {
            var area = format.Page.GetArea(kind);
            if (area == null || area.Mode != AreaMode.Replace) return false;
            var current = Find(existing, kind);
            return current == null || current.IsEmpty || answers.ReplaceConfirmed.Contains(kind);
        }

        public static string AreaName(AreaKind kind)
        {
            switch (kind)
            {
                case AreaKind.Header: return "Header";
                case AreaKind.Footer: return "Footer";
                case AreaKind.FirstPageHeader: return "First-page header";
                default: return "First-page footer";
            }
        }

        static ExistingArea Find(IEnumerable<ExistingArea> existing, AreaKind kind)
        {
            return (existing ?? Enumerable.Empty<ExistingArea>()).FirstOrDefault(a => a.Kind == kind);
        }

        static string Preview(ExistingArea area)
        {
            string text = (area.Text ?? "").Trim();
            if (text.Length > MaxPreview) text = text.Substring(0, MaxPreview) + "\u2026";
            if (area.HasPicture) text = text.Length == 0 ? "[picture]" : text + " [picture]";
            return text;
        }
    }
}
