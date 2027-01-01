using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>
/// What a log keeps of formats (18.11.1.4, 18.11.1.6): as a differential format, what a cell or a line has that the workbook's
/// first format, the one of cells nobody formatted, has not.
/// </summary>
static class LoggedFormat
{
    /// <summary>
    /// The formats Excel's list shows numbers under, by the number a log has for them ([MS-XLS] 2.4.224, ifmtDisp), with those of the
    /// built-in formats: a log keeps no more of a cell's format than its kind (measured: 0, 0.00 and #,##0 "EUR" are all 4, and
    /// shown with two decimals).
    /// </summary>
    static readonly (int Shown, int BuiltIn)[] Kinds =
        [(4, 4), (11, 8), (13, 9), (14, 10), (15, 11), (16, 48), (17, 12), (18, 13), (19, 14), (21, 16), (22, 17), (23, 18), (25, 20), (26, 21), (27, 22), (34, 8)];

    /// <summary>The number a log has for the way a cell shows its numbers; 0 for General.</summary>
    public static int Shown(NumberFormat format)
    {
        if (format.IsGeneral)
            return 0;
        if (format.IsText)
            return 30;
        if (format.NumberSections is not [var section, ..])
            return 0;
        bool Has(params ReadOnlySpan<TokenKind> kinds)
        {
            foreach (var token in section.Tokens)
            {
                if (kinds.Contains(token.Kind))
                    return true;
            }
            return false;
        }
        switch (section.Kind)
        {
            case SectionKind.Date:
            {
                var time = Has(TokenKind.Hour, TokenKind.Minute, TokenKind.Second, TokenKind.SubSecond, TokenKind.ElapsedHours, TokenKind.ElapsedMinutes, TokenKind.ElapsedSeconds);
                var (day, month) = (Has(TokenKind.Day), Has(TokenKind.Month));
                if (time)
                    return day || month || Has(TokenKind.Year) ? 27 : Has(TokenKind.AmPm, TokenKind.ElapsedHours, TokenKind.ElapsedMinutes, TokenKind.ElapsedSeconds) ? 23 : Has(TokenKind.Second, TokenKind.SubSecond) ? 26 : 25;
                return month && !day ? 22 : 19;
            }
            case SectionKind.Number when section.Fraction:
                return section.DenominatorDigits > 1 ? 18 : 17;
            case SectionKind.Number when section.Scientific:
                return section.IntegerDigits > 1 ? 16 : 15;
            case SectionKind.Number when section.Percents > 0:
                return section.DecimalDigits > 0 ? 14 : 13;
            case SectionKind.Number:
                return Has(TokenKind.Fill) ? 34 : Has(TokenKind.Currency) || section.Tokens.Any(t => t.Kind == TokenKind.Literal && t.Text is "€" or "$" or "£" or "¥") ? 11 : 4;
            default:
                return 0;
        }
    }

    /// <summary>The format the list shows a number under that a log has this number for.</summary>
    public static NumberFormat Showing(int shown, Culture culture)
    {
        foreach (var kind in Kinds)
        {
            if (kind.Shown == shown)
                return NumberFormat.BuiltIn(kind.BuiltIn, culture);
        }
        return NumberFormat.General;
    }

    /// <summary>A number format alone, as an element of a log.</summary>
    public static XElement Number(Stylesheet styles, string code, XName name) => Element(Stylesheet.Differential(new FormatChange { NumberFormat = code }, styles), name);

    /// <summary>
    /// Whether a number format is one that comes with what is typed: that of a date, a time, a share, a fraction, an amount. Excel tells it with
    /// the value, and a format given for itself apart from it, as what rejecting the change leaves alone.
    /// </summary>
    public static bool Typed(NumberFormat format) => Shown(format) switch { 0 or 30 or 34 => false, 4 => format.Code is "#,##0" or "#,##0.00", _ => true };

    /// <summary>The content of the element for a cell format by its place: what it has that another one, the first format, has not; empty for nothing.</summary>
    public static string Of(Stylesheet styles, int index, int from = 0)
    {
        if (index == from || index < 0 || index >= styles.CellFormats.Count || from < 0 || from >= styles.CellFormats.Count)
            return "";
        var change = Between(styles.CellFormats[from], styles.CellFormats[index]);
        return change.Parts == 0 ? "" : Stylesheet.Differential(change, styles);
    }

    /// <summary>
    /// The content of the element that makes a cell format of one workbook that of another, all of it named, also what is taken away; empty for nothing.
    /// The lines are each cell's: Excel gives every cell of a range the sides a border with outline="0" names when it merges copies, and lines
    /// between the cells where it names those (measured).
    /// </summary>
    public static string Made(Stylesheet before, int from, Stylesheet after, int to)
    {
        var (old, now) = (before.CellFormat(from), after.CellFormat(to));
        var change = Between(old, now);
        if (old.Font.Scheme != now.Font.Scheme)
            change = change with { FontName = now.Font.Name, FontScheme = now.Font.Scheme };
        if (change.Parts == 0)
            return "";
        var lines = Stylesheet.Lines(change.Border);
        if (lines != null && old.Border.Diagonal.Style != BorderStyle.None && now.Border.Diagonal.Style == BorderStyle.None)
            lines.Add(new XElement("diagonal"));
        return Stylesheet.Differential(change, after, named: true, lines);
    }

    /// <summary>An element that holds a differential format, by its content.</summary>
    public static XElement Element(string look, XName name)
    {
        var element = XElement.Parse($"<{name.LocalName} xmlns=\"{name.NamespaceName}\">{look}</{name.LocalName}>");
        // A log counts Excel's own formats otherwise than the styles do (measured: 0.00E+00 is 15, 0% 13, # ?/? 17, the short date 19, h:mm 25, both 27).
        if (element.Element(name.Namespace + "numFmt") is { } format && ChangeLog.Number(format, "numFmtId") is var id)
            format.SetAttributeValue("numFmtId", id switch { >= 5 and <= 11 => id + 4, 48 => 16, >= 12 and <= 22 => id + 5, 49 => 30, _ => id });
        return element;
    }

    /// <summary>
    /// Gives the cells of a range what an element (dxf, ndxf) names, as Excel does when it merges copies: of a border that names the lines between
    /// cells only those (measured: it names the sides as well, which are not drawn).
    /// </summary>
    public static void Lay(Worksheet sheet, RangeRef range, XElement? element)
    {
        if (element is not { HasElements: true })
            return;
        var styles = sheet.Workbook.Styles;
        XElement? Lines(XElement of, string side) => of.Element(of.Name.Namespace + "border")?.Element(of.Name.Namespace + side);
        if (!range.IsSingleCell && (Lines(element, "vertical") ?? Lines(element, "horizontal")) != null)
        {
            element = new XElement(element);
            foreach (var (between, sides) in new[] { ("vertical", new[] { "left", "right" }), ("horizontal", ["top", "bottom"]) })
            {
                if (Lines(element, between) != null)
                    sides.ToList().ForEach(side => Lines(element, side)?.Remove());
            }
        }
        DifferentialFormat read;
        try { read = styles.ReadDifferential(element); }
        catch (Exception e) when (e is FormatException or ArgumentException or XmlException or InvalidOperationException) { return; }
        if (read.EachCell || range.IsSingleCell || read.Lines == BorderSides.None)
        {
            sheet.Restyle(range, style => Over(styles, style, read, BorderSides.Outline));
            return;
        }
        // The edges of whole columns and rows are those of the sheet.
        foreach (var (row, lastRow, across) in Parts(range.Row, range.LastRow, range.IsWholeColumns, BorderSides.Top, BorderSides.Bottom))
        {
            foreach (var (column, lastColumn, down) in Parts(range.Column, range.LastColumn, range.IsWholeRows, BorderSides.Left, BorderSides.Right))
                sheet.Restyle(new RangeRef(row, column, lastRow, lastColumn), style => Over(styles, style, read, across | down));
        }

        static IEnumerable<(int First, int Last, BorderSides Edges)> Parts(int first, int last, bool whole, BorderSides begin, BorderSides end)
        {
            if (whole)
                yield return (first, last, BorderSides.None);
            else if (first == last)
                yield return (first, last, begin | end);
            else
            {
                yield return (first, first, begin);
                if (last - first > 1)
                    yield return (first + 1, last - 1, BorderSides.None);
                yield return (last, last, end);
            }
        }
    }

    static int Over(Stylesheet styles, int index, DifferentialFormat format, BorderSides edges)
    {
        try { return styles.EnsureOver(index, format, edges); }
        catch (Exception e) when (e is FormatException or ArgumentException or InvalidOperationException) { return index; }
    }

    /// <summary>What makes one cell format of another.</summary>
    static FormatChange Between(CellFormat from, CellFormat to)
    {
        var (font, look, place, other) = (from.Font, to.Font, from.Alignment, to.Alignment);
        return new FormatChange
        {
            NumberFormat = from.NumberFormatCode != to.NumberFormatCode ? to.NumberFormatCode : null,
            FontName = font.Name != look.Name ? look.Name : null,
            FontSize = font.Size != look.Size ? look.Size : null,
            Bold = font.Bold != look.Bold ? look.Bold : null,
            Italic = font.Italic != look.Italic ? look.Italic : null,
            Strike = font.Strike != look.Strike ? look.Strike : null,
            Underline = font.Underline != look.Underline ? look.Underline : null,
            VerticalAlign = font.VerticalAlign != look.VerticalAlign ? look.VerticalAlign : null,
            FontColor = font.Color != look.Color ? look.Color ?? StyleColor.Automatic : null,
            Fill = from.Fill != to.Fill ? to.Fill : null,
            Border = from.Border != to.Border ? to.Border : null,
            Horizontal = place.Horizontal != other.Horizontal ? other.Horizontal : null,
            Vertical = place.Vertical != other.Vertical ? other.Vertical : null,
            WrapText = place.WrapText != other.WrapText ? other.WrapText : null,
            ShrinkToFit = place.ShrinkToFit != other.ShrinkToFit ? other.ShrinkToFit : null,
            Indent = place.Indent != other.Indent ? other.Indent : null,
            TextRotation = place.TextRotation != other.TextRotation ? other.TextRotation : null,
            ReadingOrder = place.ReadingOrder != other.ReadingOrder ? other.ReadingOrder : null,
            JustifyLastLine = place.JustifyLastLine != other.JustifyLastLine ? other.JustifyLastLine : null,
            Locked = from.Protection.Locked != to.Protection.Locked ? to.Protection.Locked : null,
            FormulaHidden = from.Protection.Hidden != to.Protection.Hidden ? to.Protection.Hidden : null,
        };
    }

    /// <summary>The place of the cell format an element (dxf, ndxf) makes of another one; the other one itself where it says nothing the engine can read.</summary>
    public static int Place(Stylesheet styles, int index, XElement? element)
    {
        if (element is not { HasElements: true })
            return index;
        try
        {
            var read = styles.ReadDifferential(element);
            var change = Stylesheet.Changes(read, styles);
            if (read.Alignment is { } alignment)
            {
                change = change with
                {
                    Horizontal = alignment.Horizontal, Vertical = alignment.Vertical, WrapText = alignment.WrapText, ShrinkToFit = alignment.ShrinkToFit, Indent = alignment.Indent,
                    TextRotation = alignment.TextRotation, ReadingOrder = alignment.ReadingOrder, JustifyLastLine = alignment.JustifyLastLine,
                };
            }
            if (change.Parts == 0)
                return index;
            change.Check();
            return styles.EnsureChanged(index, change);
        }
        catch (Exception e) when (e is FormatException or ArgumentException or XmlException or InvalidOperationException)
        {
            return index;
        }
    }
}
