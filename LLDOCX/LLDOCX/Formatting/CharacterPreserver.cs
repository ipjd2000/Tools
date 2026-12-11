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
        /// Records the kept character formatting in a paragraph. When dropWholeBold or dropWholeItalic is true
        /// (Title and Heading paragraphs whose role sets bold or italics), that attribute covering the whole paragraph are not recorded.
        /// </summary>
        public void Capture(Word.Range paragraphRange, bool dropWholeBold, bool dropWholeItalic)
        {
            _spans.Clear();
            var whole = Read(paragraphRange);
            // Several fonts: only a protected font among them matters, so check cheaply before any word scan.
            if (whole.ProtectedFont == "" && !HasProtectedFont(paragraphRange)) whole.ProtectedFont = null;
            // Bold or italics covering a whole Title/Heading paragraph follow the role, so they are never recorded.
            // Only a uniform (-1) value is dropped; a mixed value is not.
            bool dropB = false, dropI = false;
            if (dropWholeBold || dropWholeItalic)
            {
                // The paragraph mark may differ from the text, which would make the full range look mixed.
                var textRange = paragraphRange.Duplicate;
                while (textRange.End - textRange.Start > 1 && IsMark(textRange)) textRange.End = textRange.End - 1;
                var textLook = Read(textRange);
                dropB = dropWholeBold && textLook.Bold == WordTrue;
                dropI = dropWholeItalic && textLook.Italic == WordTrue;
            }
            _dropBold = dropB;
            _dropItalic = dropI;
            Drop(whole);
            // A mixed paragraph (some attribute only partly applied) is always scanned; a mixed value is not -1,
            // so IsPlain alone would wrongly treat it as plain.
            if (!whole.IsMixed)
            {
                if (!whole.IsPlain) Add(paragraphRange, whole);
                return;
            }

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

        static bool IsMark(Word.Range r)
        {
            var last = r.Document.Range(r.End - 1, r.End).Text;
            return last == "\r" || last == "\a";
        }

        /// <summary>True when the range contains text in any protected font (Find with formatting only).</summary>
        public static bool HasProtectedFont(Word.Range range)
        {
            Word.Find find = null;
            try
            {
                foreach (var name in ProtectedFonts)
                {
                    var r = range.Duplicate;
                    find = r.Find;
                    find.ClearFormatting();
                    find.Text = "";
                    find.Format = true;
                    find.Font.Name = name;
                    find.Forward = true;
                    find.Wrap = Word.WdFindWrap.wdFindStop;
                    if (find.Execute()) return true;
                }
                return false;
            }
            finally
            {
                // Leave no font criteria behind in the user's Find dialog.
                if (find != null) { find.ClearFormatting(); find.Format = false; }
            }
        }

        readonly bool _documentHasProtectedFonts;

        public CharacterPreserver(bool documentHasProtectedFonts)
        {
            _documentHasProtectedFonts = documentHasProtectedFonts;
        }

        Look Read(Word.Range r)
        {
            var f = r.Font;
            string name = f.Name ?? "";
            string protectedFont = null;
            if (name.Length == 0) protectedFont = _documentHasProtectedFonts ? "" : null; // mixed fonts: look closer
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
