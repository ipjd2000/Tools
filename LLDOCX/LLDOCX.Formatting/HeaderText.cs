using System;
using System.Collections.Generic;
using System.Text;

namespace LLDOCX.Formatting
{
    public enum TokenKind { Text, Page, Pages, FileName, Date, Field }

    public sealed class TextPart
    {
        public TextPart(TokenKind kind, string value) { Kind = kind; Value = value; }
        public TokenKind Kind { get; private set; }
        /// <summary>Literal text for Text, the label for Field, otherwise null.</summary>
        public string Value { get; private set; }
    }

    /// <summary>Parses header and footer text with codes such as {page} and {field:Docket No.}.</summary>
    public static class HeaderText
    {
        public const int MaxLabelLength = 40;
        static readonly AreaKind[] AreaOrder = { AreaKind.Header, AreaKind.Footer, AreaKind.FirstPageHeader, AreaKind.FirstPageFooter };
        static readonly Slot[] SlotOrder = { Slot.Left, Slot.Center, Slot.Right };

        public static bool TryParse(string text, out List<TextPart> parts, out string error)
        {
            parts = new List<TextPart>();
            error = null;
            if (string.IsNullOrEmpty(text)) return true;
            var literal = new StringBuilder();
            int i = 0;
            while (i < text.Length)
            {
                char c = text[i];
                if (c == '{' && i + 1 < text.Length && text[i + 1] == '{') { literal.Append('{'); i += 2; continue; }
                if (c == '}' && i + 1 < text.Length && text[i + 1] == '}') { literal.Append('}'); i += 2; continue; }
                if (c == '}') { error = "A '}' has no matching '{'. Type }} for a literal brace."; return false; }
                if (c != '{') { literal.Append(c); i++; continue; }

                int close = text.IndexOf('}', i + 1);
                if (close < 0) { error = "A '{' has no matching '}'. Type {{ for a literal brace."; return false; }
                string body = text.Substring(i + 1, close - i - 1);
                if (body.IndexOf('{') >= 0) { error = "Codes can't contain '{'."; return false; }
                TextPart token;
                if (!TryMakeToken(body, out token, out error)) return false;
                if (literal.Length > 0) { parts.Add(new TextPart(TokenKind.Text, literal.ToString())); literal.Clear(); }
                parts.Add(token);
                i = close + 1;
            }
            if (literal.Length > 0) parts.Add(new TextPart(TokenKind.Text, literal.ToString()));
            return true;
        }

        static bool TryMakeToken(string body, out TextPart token, out string error)
        {
            token = null;
            error = null;
            string name = body.Trim();
            if (name.StartsWith("field:", StringComparison.OrdinalIgnoreCase))
            {
                string label = name.Substring(6).Trim();
                if (label.Length == 0 || label.Length > MaxLabelLength)
                {
                    error = "A {field:...} label must be 1 to " + MaxLabelLength + " characters.";
                    return false;
                }
                token = new TextPart(TokenKind.Field, label);
                return true;
            }
            switch (name.ToLowerInvariant())
            {
                case "page": token = new TextPart(TokenKind.Page, null); return true;
                case "pages": token = new TextPart(TokenKind.Pages, null); return true;
                case "date": token = new TextPart(TokenKind.Date, null); return true;
                case "filename": token = new TextPart(TokenKind.FileName, null); return true;
            }
            error = "Unknown code {" + body + "}. Use {page}, {pages}, {date}, {filename} or {field:Label}.";
            return false;
        }

        public static List<string> FieldLabels(PageSettings page)
        {
            var labels = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var kind in AreaOrder)
            {
                var area = page.GetArea(kind);
                if (area == null || area.Mode != AreaMode.Replace) continue;
                foreach (var slot in SlotOrder)
                {
                    List<TextPart> parts;
                    string error;
                    if (!TryParse(area.GetSlot(slot), out parts, out error)) continue;
                    foreach (var p in parts)
                        if (p.Kind == TokenKind.Field && seen.Add(p.Value)) labels.Add(p.Value);
                }
            }
            return labels;
        }

        public static string SlotText(PageSettings page, AreaKind kind, Slot slot)
        {
            var area = page.GetArea(kind);
            string text = area == null ? null : area.GetSlot(slot);
            var pos = page.PageNumberPosition;
            if (pos != null && pos.Area == kind && pos.Slot == slot)
                text = string.IsNullOrEmpty(text) ? "{page}" : text + "{page}";
            return string.IsNullOrEmpty(text) ? null : text;
        }
    }
}
