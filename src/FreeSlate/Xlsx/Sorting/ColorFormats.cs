using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// The differential formats a sort or a filter by a color names, as Excel writes them (measured,
/// tests/corpus/xlsx/questions/sort/16-colors and filter/07-colors): a sort by a fill names the fill, solid, before the
/// system's background; a sort by a font color the workbook's Normal font in that color, every property written; a
/// filter by a fill the fill before white, and a filter by a font color the font's color as a fill (the filter says
/// it is no cell color).
/// </summary>
static class ColorFormats
{
    /// <summary>A sort by the fill of a color (no fill where null).</summary>
    public static int SortFill(Workbook book, uint? color) => book.Styles.AddDifferentialFormat(SortFillMarkup(color));

    public static string SortFillMarkup(uint? color) => color is { } rgb ? Fill(rgb, "<bgColor indexed=\"65\"/>") : NoFill;

    /// <summary>A sort by a font's color (the automatic color where null).</summary>
    public static int SortFont(Workbook book, uint? color) => book.Styles.AddDifferentialFormat(SortFontMarkup(book, color));

    public static string SortFontMarkup(Workbook book, uint? color)
    {
        var styles = book.Styles;
        var font = styles.NamedFormats.Count > 0 ? styles.NamedFormats[0].Font : styles.CellFormats.Count > 0 ? styles.CellFormats[0].Font : new CellFont();
        var text = new StringBuilder("<font>");
        Flag(text, "b", font.Bold);
        Flag(text, "i", font.Italic);
        Flag(text, "strike", font.Strike);
        Flag(text, "condense", font.Condense);
        Flag(text, "extend", font.Extend);
        Flag(text, "outline", font.Outline);
        Flag(text, "shadow", font.Shadow);
        text.Append("<u val=\"").Append(font.Underline switch
        {
            UnderlineStyle.Single => "single",
            UnderlineStyle.Double => "double",
            UnderlineStyle.SingleAccounting => "singleAccounting",
            UnderlineStyle.DoubleAccounting => "doubleAccounting",
            _ => "none",
        }).Append("\"/>");
        text.Append("<vertAlign val=\"").Append(font.VerticalAlign switch
        {
            FontVerticalAlign.Superscript => "superscript",
            FontVerticalAlign.Subscript => "subscript",
            _ => "baseline",
        }).Append("\"/>");
        text.Append("<sz val=\"").Append(font.Size.ToString("R", CultureInfo.InvariantCulture)).Append("\"/>");
        text.Append(color is { } rgb ? $"<color rgb=\"{Stylesheet.Argb(rgb)}\"/>" : "<color auto=\"1\"/>");
        // A font of the theme has the theme's name; a workbook without a theme has Excel's own (Aptos Narrow for body text).
        var name = font.Scheme switch
        {
            FontScheme.Minor => styles.MinorFont ?? "Aptos Narrow",
            FontScheme.Major => styles.MajorFont ?? "Aptos Display",
            _ => font.Name,
        };
        text.Append("<name val=\"").Append(XmlOut.Escape(name, attribute: true)).Append("\"/>");
        if (font.Family > 0)
            text.Append("<family val=\"").Append(font.Family.ToString(CultureInfo.InvariantCulture)).Append("\"/>");
        if (font.Scheme != FontScheme.None)
            text.Append("<scheme val=\"").Append(font.Scheme == FontScheme.Minor ? "minor" : "major").Append("\"/>");
        text.Append("</font>");
        return text.ToString();

        static void Flag(StringBuilder text, string name, bool on) => text.Append('<').Append(name).Append(" val=\"").Append(on ? '1' : '0').Append("\"/>");
    }

    /// <summary>A filter by the fill of a color, or by no fill where null.</summary>
    public static int FilterFill(Workbook book, uint? color) => book.Styles.AddDifferentialFormat(FilterFillMarkup(color));

    static string FilterFillMarkup(uint? color) => color is { } rgb ? Fill(rgb, "<bgColor rgb=\"FFFFFFFF\"/>") : NoFill;

    /// <summary>A filter by a font's color, or by the automatic color where null: the color as a fill.</summary>
    public static int FilterFont(Workbook book, uint? color) => book.Styles.AddDifferentialFormat(FilterFontMarkup(color));

    static string FilterFontMarkup(uint? color) => color is { } rgb
        ? Fill(rgb, "<bgColor rgb=\"FFFFFFFF\"/>")
        : "<fill><patternFill patternType=\"solid\"><fgColor auto=\"1\"/><bgColor indexed=\"65\"/></patternFill></fill>";

    /// <summary>The markup of a format of the workbook a filter by a color names, for a view, which holds it itself.</summary>
    public static string FilterMarkup(Workbook book, int id, bool font)
    {
        var fill = id < book.Styles.DifferentialFormats.Count ? book.Styles.DifferentialFormats[id].Fill : null;
        uint? color = (fill?.Foreground ?? fill?.Background) is { Kind: not ColorKind.Automatic } given && fill!.Pattern != FillPattern.None ? book.Styles.Resolve(given) : null;
        return font ? FilterFontMarkup(color) : FilterFillMarkup(color);
    }

    const string NoFill = "<fill><patternFill patternType=\"none\"><fgColor indexed=\"64\"/><bgColor indexed=\"65\"/></patternFill></fill>";

    static string Fill(uint rgb, string background) =>
        $"<fill><patternFill patternType=\"solid\"><fgColor rgb=\"{Stylesheet.Argb(rgb)}\"/>{background}</patternFill></fill>";
}
