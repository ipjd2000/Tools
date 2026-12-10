using System;
using System.Collections.Generic;
using Word = Microsoft.Office.Interop.Word;

namespace LLDOCX.Formatter
{
    sealed class CharacterPreserver
    {
        public static readonly string[] ProtectedFonts =
            { "Symbol", "Wingdings", "Wingdings 2", "Wingdings 3", "Webdings", "MT Extra", "Marlett", "Cambria Math" };

        const int WordTrue = -1;
        const int Undefined = 9999999; // wdUndefined: the range has mixed values

        sealed class Look
        {
            public int Underline, Strike, DoubleStrike, Superscript, Subscript, Highlight, Bold, Italic;
            public string ProtectedFont;

            public bool IsPlain
            {
                get
                {
                    return Underline == 0 && Strike != WordTrue && DoubleStrike != WordTrue && Superscript != WordTrue
                        && Subscript != WordTrue && Highlight == 0 && Bold != WordTrue && Italic != WordTrue && ProtectedFont == null;
                }
            }

            public bool IsMixed
            {
                get
                {
                    return Underline == Undefined || Strike == Undefined || DoubleStrike == Undefined || Superscript == Undefined
                        || Subscript == Undefined || Highlight == Undefined || Bold == Undefined || Italic == Undefined || ProtectedFont == "";
                }
            }

            public bool SameAs(Look o)
            {
                return Underline == o.Underline && Strike == o.Strike && DoubleStrike == o.DoubleStrike && Superscript == o.Superscript
                    && Subscript == o.Subscript && Highlight == o.Highlight && Bold == o.Bold && Italic == o.Italic
                    && ProtectedFont == o.ProtectedFont;
            }
        }

        readonly List<KeyValuePair<Word.Range, Look>> _spans = new List<KeyValuePair<Word.Range, Look>>();

        /// <summary>
        /// Records the kept character formatting in a paragraph. When wholeParagraphBoldItalicFollowsRole is true
        /// (Title and Heading paragraphs), bold or italics covering the whole paragraph are not recorded.
        /// </summary>
        public void Capture(Word.Range paragraphRange, bool wholeParagraphBoldItalicFollowsRole)
        {
            _spans.Clear();
            var whole = Read(paragraphRange);
            // Bold or italics covering a whole Title/Heading paragraph follow the role, so they are never recorded.
            _dropBold = wholeParagraphBoldItalicFollowsRole && whole.Bold == WordTrue;
            _dropItalic = wholeParagraphBoldItalicFollowsRole && whole.Italic == WordTrue;
            Drop(whole);
            if (whole.IsPlain) return;
            if (!whole.IsMixed) { Add(paragraphRange, whole); return; }

            foreach (Word.Range word in paragraphRange.Words)
            {
                var look = Read(word);
                if (!look.IsMixed) { Add(word, look); continue; }
                foreach (Word.Range ch in word.Characters) Add(ch, Read(ch));
            }
        }

        bool _dropBold, _dropItalic;

        void Drop(Look look)
        {
            if (_dropBold) look.Bold = 0;
            if (_dropItalic) look.Italic = 0;
        }

        void Add(Word.Range range, Look look)
        {
            Drop(look);
            if (look.IsPlain) return;
            if (_spans.Count > 0)
            {
                var last = _spans[_spans.Count - 1];
                if (last.Key.End == range.Start && last.Value.SameAs(look)) { last.Key.End = range.End; return; }
            }
            _spans.Add(new KeyValuePair<Word.Range, Look>(range.Duplicate, look));
        }

        public void Restore()
        {
            foreach (var span in _spans)
            {
                var r = span.Key;
                var look = span.Value;
                var font = r.Font;
                if (look.Underline != 0 && look.Underline != Undefined) font.Underline = (Word.WdUnderline)look.Underline;
                if (look.Strike == WordTrue) font.StrikeThrough = WordTrue;
                if (look.DoubleStrike == WordTrue) font.DoubleStrikeThrough = WordTrue;
                if (look.Superscript == WordTrue) font.Superscript = WordTrue;
                if (look.Subscript == WordTrue) font.Subscript = WordTrue;
                if (look.Bold == WordTrue) font.Bold = WordTrue;
                if (look.Italic == WordTrue) font.Italic = WordTrue;
                if (look.Highlight != 0 && look.Highlight != Undefined) r.HighlightColorIndex = (Word.WdColorIndex)look.Highlight;
                if (!string.IsNullOrEmpty(look.ProtectedFont)) font.Name = look.ProtectedFont;
            }
            _spans.Clear();
        }

        static Look Read(Word.Range r)
        {
            var f = r.Font;
            string name = f.Name ?? "";
            string protectedFont = null;
            if (name.Length == 0) protectedFont = ""; // mixed fonts: look closer
            else if (Array.IndexOf(ProtectedFonts, name) >= 0) protectedFont = name;
            return new Look
            {
                Underline = (int)f.Underline,
                Strike = f.StrikeThrough,
                DoubleStrike = f.DoubleStrikeThrough,
                Superscript = f.Superscript,
                Subscript = f.Subscript,
                Highlight = (int)r.HighlightColorIndex,
                Bold = f.Bold,
                Italic = f.Italic,
                ProtectedFont = protectedFont,
            };
        }
    }
}
