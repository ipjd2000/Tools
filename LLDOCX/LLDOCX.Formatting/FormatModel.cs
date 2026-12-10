using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;

namespace LLDOCX.Formatting
{
    public enum FormatRole { Title, Heading1, Heading2, Heading3, Body, BlockQuote, List, Footnote, TableText }
    public enum FormatSource { Organization, Personal }
    public enum PaperSize { Letter, Legal, A4 }
    public enum PageOrientation { Portrait, Landscape }
    public enum AreaMode { LeaveAsIs, Replace }
    public enum AreaKind { Header, Footer, FirstPageHeader, FirstPageFooter }
    public enum Slot { Left, Center, Right }
    public enum PageNumberStyle { Arabic, LowerRoman, UpperRoman, LowerLetter, UpperLetter }
    public enum TextAlignment { Left, Center, Right, Justified }
    public enum LineSpacingRule { Single, OnePointFive, Double, Multiple, Exactly, AtLeast }
    [Flags] public enum BorderSides { None = 0, Top = 1, Bottom = 2, Left = 4, Right = 8, All = 15 }
    public enum BorderLine { Single, Double, Dotted, Dashed }

    /// <summary>A named format. Every Page and Role setting that is null means "Don't change".</summary>
    public sealed class DocumentFormat
    {
        public const int CurrentSchemaVersion = 1;

        public int SchemaVersion { get; set; } = CurrentSchemaVersion;
        public string Id { get; set; }
        public string Name { get; set; }
        public string Description { get; set; }
        public string DocumentType { get; set; }
        public bool DetectUnstyledHeadings { get; set; } = true;
        public PageSettings Page { get; set; } = new PageSettings();
        public Dictionary<FormatRole, RoleSettings> Roles { get; set; } = new Dictionary<FormatRole, RoleSettings>();

        [JsonIgnore] public FormatSource Source { get; set; } = FormatSource.Personal;
        [JsonIgnore] public string FilePath { get; set; }

        /// <summary>The role's settings, or null when the role is entirely "Don't change".</summary>
        public RoleSettings GetRole(FormatRole role)
        {
            RoleSettings s;
            return Roles != null && Roles.TryGetValue(role, out s) && s != null && !s.IsEmpty() ? s : null;
        }
    }

    public sealed class PageSettings
    {
        public PaperSize? Paper { get; set; }
        public PageOrientation? Orientation { get; set; }
        public double? MarginTop { get; set; }
        public double? MarginBottom { get; set; }
        public double? MarginLeft { get; set; }
        public double? MarginRight { get; set; }
        public BorderSettings PageBorder { get; set; }
        public bool? DifferentFirstPage { get; set; }
        public HeaderFooterArea Header { get; set; } = new HeaderFooterArea();
        public HeaderFooterArea Footer { get; set; } = new HeaderFooterArea();
        public HeaderFooterArea FirstPageHeader { get; set; } = new HeaderFooterArea();
        public HeaderFooterArea FirstPageFooter { get; set; } = new HeaderFooterArea();
        /// <summary>Null means no page number is inserted.</summary>
        public PageNumberPosition PageNumberPosition { get; set; }
        public PageNumberStyle? PageNumberStyle { get; set; }
        public int? StartingPageNumber { get; set; }

        public HeaderFooterArea GetArea(AreaKind kind)
        {
            switch (kind)
            {
                case AreaKind.Header: return Header;
                case AreaKind.Footer: return Footer;
                case AreaKind.FirstPageHeader: return FirstPageHeader;
                default: return FirstPageFooter;
            }
        }
    }

    public sealed class HeaderFooterArea
    {
        public AreaMode Mode { get; set; } = AreaMode.LeaveAsIs;
        public string Left { get; set; }
        public string Center { get; set; }
        public string Right { get; set; }

        public string GetSlot(Slot slot)
        {
            switch (slot)
            {
                case Slot.Left: return Left;
                case Slot.Center: return Center;
                default: return Right;
            }
        }
    }

    public sealed class PageNumberPosition
    {
        /// <summary>Header or Footer (the primary areas) only.</summary>
        public AreaKind Area { get; set; } = AreaKind.Footer;
        public Slot Slot { get; set; } = Slot.Center;
    }

    public sealed class BorderSettings
    {
        /// <summary>None removes the border.</summary>
        public BorderSides Sides { get; set; } = BorderSides.None;
        public BorderLine Line { get; set; } = BorderLine.Single;
        /// <summary>Points. One of FormatValidator.AllowedBorderWidths.</summary>
        public double Width { get; set; } = 0.5;
        /// <summary>#RRGGBB.</summary>
        public string Color { get; set; } = "#000000";
    }

    public sealed class RoleSettings
    {
        public string FontName { get; set; }
        public double? FontSize { get; set; }
        /// <summary>#RRGGBB.</summary>
        public string Color { get; set; }
        public bool? Bold { get; set; }
        public bool? Italic { get; set; }
        public bool? AllCaps { get; set; }
        public TextAlignment? Alignment { get; set; }
        public LineSpacingRule? LineSpacing { get; set; }
        /// <summary>Lines for Multiple; points for Exactly and AtLeast; unused otherwise.</summary>
        public double? LineSpacingValue { get; set; }
        public double? SpaceBefore { get; set; }
        public double? SpaceAfter { get; set; }
        public double? LeftIndent { get; set; }
        public double? RightIndent { get; set; }
        /// <summary>Negative values are a hanging indent.</summary>
        public double? FirstLineIndent { get; set; }
        public bool? KeepWithNext { get; set; }
        public BorderSettings Border { get; set; }

        public bool IsEmpty()
        {
            return string.IsNullOrEmpty(FontName) && FontSize == null && string.IsNullOrEmpty(Color)
                && Bold == null && Italic == null && AllCaps == null && Alignment == null && LineSpacing == null
                && SpaceBefore == null && SpaceAfter == null && LeftIndent == null && RightIndent == null
                && FirstLineIndent == null && KeepWithNext == null && Border == null;
        }
    }
}
