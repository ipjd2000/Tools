using System.Collections.Generic;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

using LLDOCX.Formatting;

namespace LLDOCX.Formatter
{
    /// <summary>Finds built-in styles by identifier (so non-English Word works) and resolves a style to a StyleKind.</summary>
    sealed class WordStyles
    {
        public const string TableTextStyleName = "LL Table Text";
        const int MaxBaseDepth = 12;

        readonly Word.Document _doc;
        readonly Dictionary<string, StyleKind> _builtinKinds = new Dictionary<string, StyleKind>();
        readonly Dictionary<string, StyleKind> _resolved = new Dictionary<string, StyleKind>();

        public WordStyles(Word.Document doc)
        {
            _doc = doc;
            Map(Word.WdBuiltinStyle.wdStyleNormal, StyleKind.Normal);
            Map(Word.WdBuiltinStyle.wdStyleTitle, StyleKind.Title);
            Map(Word.WdBuiltinStyle.wdStyleSubtitle, StyleKind.Subtitle);
            Map(Word.WdBuiltinStyle.wdStyleHeading1, StyleKind.Heading1);
            Map(Word.WdBuiltinStyle.wdStyleHeading2, StyleKind.Heading2);
            Map(Word.WdBuiltinStyle.wdStyleHeading3, StyleKind.Heading3);
            Map(Word.WdBuiltinStyle.wdStyleHeading4, StyleKind.Heading4);
            Map(Word.WdBuiltinStyle.wdStyleHeading5, StyleKind.Heading5);
            Map(Word.WdBuiltinStyle.wdStyleHeading6, StyleKind.Heading6);
            Map(Word.WdBuiltinStyle.wdStyleHeading7, StyleKind.Heading7);
            Map(Word.WdBuiltinStyle.wdStyleHeading8, StyleKind.Heading8);
            Map(Word.WdBuiltinStyle.wdStyleHeading9, StyleKind.Heading9);
            foreach (var toc in new[] {
                Word.WdBuiltinStyle.wdStyleTOC1, Word.WdBuiltinStyle.wdStyleTOC2, Word.WdBuiltinStyle.wdStyleTOC3,
                Word.WdBuiltinStyle.wdStyleTOC4, Word.WdBuiltinStyle.wdStyleTOC5, Word.WdBuiltinStyle.wdStyleTOC6,
                Word.WdBuiltinStyle.wdStyleTOC7, Word.WdBuiltinStyle.wdStyleTOC8, Word.WdBuiltinStyle.wdStyleTOC9,
                Word.WdBuiltinStyle.wdStyleTableOfFigures })
                Map(toc, StyleKind.TableOfContents);
            Map(Word.WdBuiltinStyle.wdStyleCaption, StyleKind.Caption);
            Map(Word.WdBuiltinStyle.wdStyleQuote, StyleKind.Quote);
            Map(Word.WdBuiltinStyle.wdStyleIntenseQuote, StyleKind.Quote);
            Map(Word.WdBuiltinStyle.wdStyleBlockQuotation, StyleKind.Quote);
            foreach (var list in new[] {
                Word.WdBuiltinStyle.wdStyleListParagraph,
                Word.WdBuiltinStyle.wdStyleList, Word.WdBuiltinStyle.wdStyleList2, Word.WdBuiltinStyle.wdStyleList3,
                Word.WdBuiltinStyle.wdStyleList4, Word.WdBuiltinStyle.wdStyleList5,
                Word.WdBuiltinStyle.wdStyleListBullet, Word.WdBuiltinStyle.wdStyleListBullet2, Word.WdBuiltinStyle.wdStyleListBullet3,
                Word.WdBuiltinStyle.wdStyleListBullet4, Word.WdBuiltinStyle.wdStyleListBullet5,
                Word.WdBuiltinStyle.wdStyleListNumber, Word.WdBuiltinStyle.wdStyleListNumber2, Word.WdBuiltinStyle.wdStyleListNumber3,
                Word.WdBuiltinStyle.wdStyleListNumber4, Word.WdBuiltinStyle.wdStyleListNumber5 })
                Map(list, StyleKind.List);
        }

        void Map(Word.WdBuiltinStyle id, StyleKind kind)
        {
            var s = Builtin(id);
            if (s != null) _builtinKinds[s.NameLocal] = kind;
        }

        public Word.Style Builtin(Word.WdBuiltinStyle id)
        {
            try { object key = id; return _doc.Styles[ref key]; }
            catch (COMException) { return null; }
        }

        /// <summary>The first built-in style found walking from this style through its base styles; Other if none.</summary>
        public StyleKind Resolve(Word.Style style)
        {
            if (style == null) return StyleKind.Other;
            string start = style.NameLocal;
            StyleKind cached;
            if (_resolved.TryGetValue(start, out cached)) return cached;

            StyleKind kind = StyleKind.Other;
            Word.Style current = style;
            for (int depth = 0; current != null && depth < MaxBaseDepth; depth++)
            {
                StyleKind found;
                if (_builtinKinds.TryGetValue(current.NameLocal, out found)) { kind = found; break; }
                current = BaseOf(current);
            }
            _resolved[start] = kind;
            return kind;
        }

        /// <summary>True when Normal is one of this style's base styles (not the style itself).</summary>
        public bool DerivesFromNormal(Word.Style style)
        {
            var normal = Builtin(Word.WdBuiltinStyle.wdStyleNormal);
            if (normal == null || style == null || style.NameLocal == normal.NameLocal) return false;
            Word.Style current = BaseOf(style);
            for (int depth = 0; current != null && depth < MaxBaseDepth; depth++)
            {
                if (current.NameLocal == normal.NameLocal) return true;
                current = BaseOf(current);
            }
            return false;
        }

        Word.Style BaseOf(Word.Style style)
        {
            try
            {
                object baseName = style.get_BaseStyle();
                if (baseName is Word.Style) return (Word.Style)baseName;
                string name = baseName as string;
                if (string.IsNullOrEmpty(name)) return null;
                object key = name;
                return _doc.Styles[ref key];
            }
            catch (COMException) { return null; }
        }

        public Word.Style TableTextStyle()
        {
            try { object key = TableTextStyleName; return _doc.Styles[ref key]; }
            catch (COMException)
            {
                object type = Word.WdStyleType.wdStyleTypeParagraph;
                var s = _doc.Styles.Add(TableTextStyleName, ref type);
                object normal = Builtin(Word.WdBuiltinStyle.wdStyleNormal);
                s.set_BaseStyle(ref normal);
                return s;
            }
        }
    }
}
