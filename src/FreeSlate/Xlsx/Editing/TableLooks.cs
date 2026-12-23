using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Editing;

using CellBorder = Styles.CellBorder;

/// <summary>
/// The formats a table keeps for the data of its columns, for its headers and its totals (dataDxfId, dataCellStyle, headerRowDxfId, totalsRowDxfId …): what rows, headers and totals
/// that come later look like. Excel notes what all cells of a column have in common whenever the whole column is given a format, and keeps that when single cells are given another one
/// (measured: a column made bold, its last cell made plain again, and a row added below is bold).
/// </summary>
static class TableLooks
{
    static readonly string[] Attributes = ["headerRowDxfId", "dataDxfId", "totalsRowDxfId", "headerRowCellStyle", "dataCellStyle", "totalsRowCellStyle"];

    /// <summary>Notes what the cells of tables have in common after a range was given formats.</summary>
    public static void Formatted(Worksheet sheet, RangeRef range)
    {
        var book = sheet.Workbook;
        if (book.Tables.Count == 0)
            return;
        foreach (var table in book.Tables.Where(t => ReferenceEquals(t.Sheet, sheet) && t.Range.Intersects(range)).ToList())
            Note(table, range, always: false);
    }

    /// <summary>A new table notes what its cells had in common before it was made.</summary>
    public static void Made(Table table) => Note(table, table.Range, always: true);

    static void Note(Table table, RangeRef range, bool always)
    {
        var (sheet, all) = (table.Sheet, table.Range);
        var (first, last) = table.DataRows;
        var notes = new List<(int Column, string Part, RangeRef Cells, bool Whole)>();
        var (from, to) = (Math.Max(all.Column, range.Column), Math.Min(all.LastColumn, range.LastColumn));
        // The table itself keeps what all of its columns have in common; a format given to some of them can only take from that.
        var whole = from == all.Column && to == all.LastColumn;
        if (range.Row <= first && range.LastRow >= last)
        {
            notes.Add((-1, "data", new RangeRef(first, all.Column, last, all.LastColumn), whole));
            // Columns that are filled from outside keep what a refresh gives new rows (TableEditor.Formatted).
            for (var c = from; c <= to && table.QueryTable == null; c++)
                notes.Add((c - all.Column, "data", new RangeRef(first, c, last, c), true));
        }
        if (table.HeaderRows > 0 && range.Row <= all.Row)
            notes.Add((-1, "headerRow", all with { LastRow = all.Row }, whole));
        if (table.TotalsRows > 0 && range.LastRow >= all.LastRow && range.Row <= all.LastRow)
        {
            notes.Add((-1, "totalsRow", all with { Row = all.LastRow }, whole));
            for (var c = from; c <= to; c++)
                notes.Add((c - all.Column, "totalsRow", new RangeRef(all.LastRow, c, all.LastRow, c), true));
        }
        if (notes.Count == 0 || always && notes.TrueForAll(n => Common(sheet, n.Cells, null, null) is (null, null)))
            return;
        var styles = sheet.Workbook.Styles;
        TableEditor.Change(table, root =>
        {
            var columns = TableEditor.Columns(root);
            foreach (var (column, part, cells, given) in notes)
            {
                if (column >= columns.Count)
                    continue;
                var element = column < 0 ? root : columns[column];
                var kept = (Style: Style(styles, element, part), Format: Format(styles, element, part));
                if (!given && kept is (null, null))
                    continue;
                var (style, format) = Common(sheet, cells, given ? kept.Style : null, given ? kept.Format : null);
                element.SetAttributeValue(part + "CellStyle", style);
                element.SetAttributeValue(part + "DxfId", format == null ? null : styles.AddDifferentialFormat(format));
            }
        });
    }

    static NamedStyle? Style(Stylesheet styles, XElement element, string part) =>
        (string?)element.Attribute(part + "CellStyle") is { } name ? styles.NamedStyles.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) : null;

    static DifferentialFormat? Format(Stylesheet styles, XElement element, string part) =>
        int.TryParse((string?)element.Attribute(part + "DxfId"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) && id < styles.DifferentialFormats.Count ? styles.DifferentialFormats[id] : null;

    /// <summary>
    /// What the formats of cells have in common that is not the usual: a named style, and a differential format of what lies over it. Where the cells differ in something, what
    /// was kept of that before stays (measured: a column made italic, its last cell plain again and the column filled green has new rows in italics on green).
    /// </summary>
    static (string? Style, string? Format) Common(Worksheet sheet, RangeRef cells, NamedStyle? styled, DifferentialFormat? kept)
    {
        var styles = sheet.Workbook.Styles;
        var seen = new HashSet<int>();
        // The lines between the cells: those below all but the last, and above all but the first.
        var between = new HashSet<BorderEdge>();
        var (upper, lower) = (new HashSet<int>(), new HashSet<int>());
        for (var r = cells.Row; r <= cells.LastRow; r++)
        {
            for (var c = cells.Column; c <= cells.LastColumn; c++)
            {
                var index = sheet.FormatIndex(r, c);
                seen.Add(index);
                if (r < cells.LastRow && upper.Add(index))
                    between.Add(styles.CellFormat(index).Border.Bottom);
                if (r > cells.Row && lower.Add(index))
                    between.Add(styles.CellFormat(index).Border.Top);
            }
        }
        var formats = seen.Select(styles.CellFormat).ToList();
        var one = formats[0];
        var named = formats.TrueForAll(f => f.NamedFormatIndex == one.NamedFormatIndex) ? styles.NamedStyles.FirstOrDefault(s => s.FormatIndex == one.NamedFormatIndex) : styled;
        var plain = named?.Format ?? styles.CellFormat(0);
        bool Alike<T>(Func<CellFormat, T> of) => formats.TrueForAll(f => EqualityComparer<T>.Default.Equals(of(f), of(one)));
        T? Shared<T>(Func<CellFormat, T> of, T? before) where T : struct => !Alike(of) ? before : EqualityComparer<T>.Default.Equals(of(one), of(plain)) ? null : of(one);
        var had = kept == null ? new FormatChange() : Stylesheet.Changes(kept, styles);
        // Lines around the column alone are none of its rows' (measured): what lies between its cells is above and below a new one.
        var inside = cells.Rows > 1 ? between.Count == 1 ? between.First() : kept?.Border?.Horizontal ?? default : default;
        var border = new CellBorder
        {
            Left = Alike(f => f.Border.Left) ? one.Border.Left : kept?.Border?.Left ?? default, Right = Alike(f => f.Border.Right) ? one.Border.Right : kept?.Border?.Right ?? default,
            Top = cells.Rows > 1 ? inside : one.Border.Top, Bottom = cells.Rows > 1 ? inside : one.Border.Bottom, Horizontal = inside,
        };
        var change = new FormatChange
        {
            NumberFormat = !Alike(f => f.NumberFormatCode) ? had.NumberFormat : one.NumberFormatCode == plain.NumberFormatCode ? null : one.NumberFormatCode,
            FontName = !Alike(f => f.Font.Name) ? had.FontName : one.Font.Name == plain.Font.Name ? null : one.Font.Name, FontSize = Shared(f => f.Font.Size, had.FontSize),
            Bold = Shared(f => f.Font.Bold, had.Bold), Italic = Shared(f => f.Font.Italic, had.Italic), Strike = Shared(f => f.Font.Strike, had.Strike), Underline = Shared(f => f.Font.Underline, had.Underline),
            VerticalAlign = Shared(f => f.Font.VerticalAlign, kept?.Font?.VerticalAlign is { } raised and not FontVerticalAlign.Baseline ? raised : null),
            FontColor = !Alike(f => f.Font.Color) ? had.FontColor : one.Font.Color == plain.Font.Color ? null : one.Font.Color ?? StyleColor.Automatic,
            Fill = !Alike(f => f.Fill) ? had.Fill : one.Fill == plain.Fill ? null : one.Fill, Border = border == plain.Border || border == new CellBorder() ? null : border,
        };
        // Where one thing of the alignment or the protection is another than usual, Excel says all of it (measured).
        var parts = XElement.Parse("<dxf>" + Stylesheet.Differential(change, styles) + "</dxf>");
        var (alignment, protection) = (new XElement("alignment"), new XElement("protection"));
        var unusual = new HashSet<XElement>();
        void Say<T>(XElement element, string name, Func<CellFormat, T> of, T? before) where T : struct
        {
            if ((Alike(of) ? of(one) : before) is not { } value)
                return;
            if (!EqualityComparer<T>.Default.Equals(value, of(plain)))
                unusual.Add(element);
            var text = value switch { bool on => on ? "1" : "0", int number => number.ToString(CultureInfo.InvariantCulture), _ => value.ToString()! };
            element.SetAttributeValue(name, char.ToLowerInvariant(text[0]) + text[1..]);
        }

        var (aligned, locked) = (kept?.Alignment, kept?.Protection);
        Say(alignment, "horizontal", f => f.Alignment.Horizontal, aligned?.Horizontal);
        Say(alignment, "vertical", f => f.Alignment.Vertical, aligned?.Vertical);
        Say(alignment, "textRotation", f => f.Alignment.TextRotation, aligned?.TextRotation);
        Say(alignment, "wrapText", f => f.Alignment.WrapText, aligned?.WrapText);
        Say(alignment, "indent", f => f.Alignment.Indent, aligned?.Indent);
        Say(alignment, "justifyLastLine", f => f.Alignment.JustifyLastLine, aligned?.JustifyLastLine);
        Say(alignment, "shrinkToFit", f => f.Alignment.ShrinkToFit, aligned?.ShrinkToFit);
        Say(alignment, "readingOrder", f => f.Alignment.ReadingOrder, aligned?.ReadingOrder);
        Say(protection, "locked", f => f.Protection.Locked, locked?.Locked);
        Say(protection, "hidden", f => f.Protection.Hidden, locked?.Hidden);
        Written(parts);
        if (unusual.Contains(alignment))
        {
            if (parts.Element("border") is { } sides)
                sides.AddBeforeSelf(alignment);
            else
                parts.Add(alignment);
        }
        if (unusual.Contains(protection))
            parts.Add(protection);
        return (named == null || named.FormatIndex == 0 ? null : named.Name, !parts.HasElements ? null : string.Concat(parts.Elements().Select(e => e.ToString(SaveOptions.DisableFormatting))));
    }

    /// <summary>Fills and lines as Excel writes them here (measured): a plain fill named solid, with the system's color in front, and of lines all sides, those without one too.</summary>
    static void Written(XElement parts)
    {
        foreach (var fill in parts.Descendants("patternFill").Where(f => f.Attribute("patternType") == null).ToList())
        {
            fill.SetAttributeValue("patternType", "solid");
            fill.AddFirst(new XElement("fgColor", new XAttribute("indexed", "64")));
        }
        if (parts.Element("border") is { } border)
        {
            border.ReplaceAll(new XAttribute("diagonalUp", "0"), new XAttribute("diagonalDown", "0"),
                new[] { "left", "right", "top", "bottom", "vertical", "horizontal" }.Select(side => border.Element(side) is { } line ? new XElement(line) : new XElement(side)).ToArray());
        }
    }

    /// <summary>
    /// Gives new rows of data the formats of their columns, laid over those they have (measured: below a red last cell of a bold column stands a red bold one; a filled cell a range is drawn
    /// over takes the column's alignment and keeps its fill). A column that keeps none leaves them as they are.
    /// </summary>
    public static void Rows(Table table, int first, int last) => Give(table, "data", first, last);

    public static void Headers(Table table) => Give(table, "headerRow", table.Range.Row, table.Range.Row);

    /// <summary>Gives the row of totals its formats; a total that is no count has the number format of its column where it has none (measured of sums and averages).</summary>
    public static void Totals(Table table)
    {
        Give(table, "totalsRow", table.Range.LastRow, table.Range.LastRow);
        foreach (var column in table.Columns)
            Total(table, column.Index);
    }

    public static void Total(Table table, int index)
    {
        var (sheet, styles, row, at) = (table.Sheet, table.Sheet.Workbook.Styles, table.Range.LastRow, table.Range.Column + index);
        if (table.TotalsRows == 0 || table.Columns[index].TotalsFunction is TotalsFunction.None or TotalsFunction.Custom or TotalsFunction.Count or TotalsFunction.CountNumbers
            || sheet.FormatIndex(row, at) is var own && !Formats.NumberFormat.Parse(styles.CellFormat(own).NumberFormatCode).IsGeneral || sheet.Workbook.Package.ReadXml(table.Part).Root is not { } root)
            return;
        var column = TableEditor.Columns(root)[index];
        if ((Format(styles, column, "data") ?? Format(styles, root, "data"))?.NumberFormatCode is { } code)
            sheet.Formatted(row, at).Style = styles.EnsureChanged(own, new FormatChange { NumberFormat = styles.Meant(code) });
    }

    static void Give(Table table, string part, int first, int last)
    {
        if (last < first || table.Sheet.Workbook.Package.ReadXml(table.Part).Root is not { } root)
            return;
        var (sheet, styles, columns) = (table.Sheet, table.Sheet.Workbook.Styles, TableEditor.Columns(root));
        for (var i = 0; i < Math.Min(columns.Count, table.Range.Columns); i++)
        {
            var (style, format) = (Style(styles, columns[i], part), Format(styles, columns[i], part));
            if (style == null && format == null)
                (style, format) = (Style(styles, root, part), Format(styles, root, part));
            if (style == null && format == null)
                continue;
            var change = format == null ? null : Change(format, styles);
            var made = new Dictionary<int, int>();
            for (var r = first; r <= last; r++)
            {
                var own = sheet.FormatIndex(r, table.Range.Column + i);
                if (!made.TryGetValue(own, out var index))
                {
                    index = style == null ? own : styles.EnsureNamed(own, style);
                    made[own] = index = change == null || change.Parts == FormatParts.None ? index : styles.EnsureChanged(index, change);
                }
                if (index != own)
                    sheet.Formatted(r, table.Range.Column + i).Style = index;
            }
        }
    }

    /// <summary>A format a table keeps as the change it makes of a cell's.</summary>
    static FormatChange Change(DifferentialFormat format, Stylesheet styles)
    {
        var change = Stylesheet.Changes(format, styles);
        if (format.Font?.VerticalAlign is { } raised and not FontVerticalAlign.Baseline)
            change = change with { VerticalAlign = raised };
        if (format.Border is { } border)
        {
            change = change with
            {
                Border = new CellBorder
                {
                    Left = border.Left, Right = border.Right, Top = border.Horizontal.Style != BorderStyle.None ? border.Horizontal : border.Top, Bottom = border.Horizontal.Style != BorderStyle.None ? border.Horizontal : border.Bottom,
                },
            };
        }
        if (format.Alignment is { } a)
        {
            change = change with
            {
                Horizontal = a.Horizontal, Vertical = a.Vertical, WrapText = a.WrapText, ShrinkToFit = a.ShrinkToFit, Indent = a.Indent, TextRotation = a.TextRotation, ReadingOrder = a.ReadingOrder, JustifyLastLine = a.JustifyLastLine,
            };
        }
        return change;
    }

    /// <summary>A column put in keeps the formats its left neighbour keeps, whose cells it takes the formats of (measured).</summary>
    public static void Column(Table table, int index)
    {
        if (index == 0 || table.Sheet.Workbook.Package.ReadXml(table.Part).Root is not { } known || !Attributes.Any(a => TableEditor.Columns(known)[index - 1].Attribute(a) != null))
            return;
        TableEditor.Change(table, root =>
        {
            var columns = TableEditor.Columns(root);
            foreach (var name in Attributes)
                columns[index].SetAttributeValue(name, (string?)columns[index - 1].Attribute(name));
        });
    }
}
