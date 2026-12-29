using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate.Odf;

// A report as a spreadsheet of one sheet: the rows of its sections one below the other, the header of its pages first and their footer last.
sealed partial class OdfReportWriter
{
    /// <summary>The spreadsheet of a report (.ods).</summary>
    public static byte[] ToSheet(OdfReport report, OdfReportRun run, Xlsx.Culture culture, string title, OdfReportAsk ask) => new OdfReportWriter(report, run, culture, ask).ToSheet(title);

    /// <summary>A cell of a section among the columns of the sheet.</summary>
    /// <param name="Column">Its column in the section.</param>
    /// <param name="Across">How many columns of the sheet it has.</param>
    /// <param name="Down">How many rows.</param>
    /// <param name="IsCovered">Whether another cell spans the place.</param>
    readonly record struct Placed(OdfReportCell? Cell, int Column, int Across, int Down, bool IsCovered);

    byte[] ToSheet(string title)
    {
        var sheet = new Sheet(this);
        sheet.TakeShapes();
        List<OdfReportPrint> prints = [.. run.Prints.Prepend(run.Top!).Append(run.Bottom!).Where(p => p != null)];
        var edges = Edges(prints.Select(p => p.Section).Distinct());
        var table = new XElement(Table("table"), new XAttribute(Table("name"), "Report"), new XAttribute(Table("style-name"), sheet.Add("table", "Report_sheet", () =>
            Made("table", "Report_sheet", new XAttribute(Style("master-page-name"), "Default"), new XElement(Style("table-properties"), new XAttribute(Table("display"), "true"), new XAttribute(Style("writing-mode"), "lr-tb"))))));
        for (var c = 0; c + 1 < edges.Length; c++)
        {
            var width = OdfUnits.Centimeters(Pixels(edges[c + 1]) - Pixels(edges[c]));
            var name = "Column_" + width.Replace('.', '_');
            table.Add(new XElement(Table("table-column"), Named(sheet.Add("table-column", name, () => Made("table-column", name, new XElement(Style("table-column-properties"), new XAttribute(Style("column-width"), width)))))));
        }
        var grids = new Dictionary<OdfReportSection, Placed[][]>();
        foreach (var print in prints)
        {
            if (!grids.TryGetValue(print.Section, out var grid))
                grids[print.Section] = grid = Grid(print.Section, edges);
            for (var r = 0; r < grid.Length; r++)
                table.Add(SheetRow(sheet, print, r, grid[r], edges));
        }
        if (prints.Sum(p => p.Section.Rows.Count) == 0)
            table.Add(new XElement(Table("table-row"), new XElement(Table("table-cell"))));
        var pages = new XElement(Office("automatic-styles"), SheetLayout());
        var styles = new XElement(Office("styles"), report.Styles?.Elements(Office("styles")).Elements().Where(e => (string?)e.Attribute(Style("family")) is not ("paragraph" or "table" or "table-row")).Select(e => new XElement(e)),
            new XElement(Style("default-style"), new XAttribute(Style("family"), "table-cell"), new XElement(Style("text-properties"), new XAttribute(Style("font-name"), "Liberation Sans"), new XAttribute(Fo("font-size"), "10pt"))),
            Made("table-cell", "Default"));
        return Package("spreadsheet", Root("document-content", Fonts("Liberation Sans", "swiss"), sheet.Element, new XElement(Office("body"), new XElement(Office("spreadsheet"), table))),
            Root("document-styles", Fonts("Liberation Sans", "swiss"), styles, pages, new XElement(Office("master-styles"), new XElement(Style("master-page"), new XAttribute(Style("name"), "Default"), new XAttribute(Style("page-layout-name"), "Page1")))), title);
    }

    XElement SheetLayout()
    {
        var layout = Layout("Page1");
        layout.Elements(Style("header-style")).Remove();
        layout.Elements(Style("footer-style")).Remove();
        return layout;
    }

    /// <summary>The columns of the sheet: every column of a section begins one, wherever it stands in others.</summary>
    double[] Edges(IEnumerable<OdfReportSection> sections)
    {
        var all = new List<double> { 0 };
        foreach (var section in sections)
        {
            var x = 0.0;
            foreach (var width in Widths(section))
                all.Add(x += Math.Max(0, width));
        }
        all.Sort();
        // Sections add the same widths up in their own ways: what is hardly apart is one.
        var edges = new List<double> { 0 };
        foreach (var x in all)
        {
            if (x - edges[^1] > Pixel)
                edges.Add(x);
        }
        if (edges.Count == 1)
            edges.Add(Centimeter * 2);
        return [.. edges];
    }

    /// <summary>What columns of sheets are whole numbers of, in points.</summary>
    const double Pixel = 0.75;

    /// <summary>
    /// Where an edge stands among whole pixels, never beyond the place it was designed for: columns that each took the pixel next to their width would together
    /// be wider than the page many a report fills from side to side, and the last one of them would be printed on a page of its own.
    /// </summary>
    static double Pixels(double edge) => Math.Floor(edge / Pixel + 0.01) * Pixel;

    /// <summary>The cells of a section among the columns of the sheet.</summary>
    Placed[][] Grid(OdfReportSection section, double[] edges)
    {
        var (widths, count) = (Widths(section), edges.Length - 1);
        var at = new int[widths.Length + 1];
        var x = 0.0;
        for (var c = 1; c < at.Length; c++)
        {
            x += Math.Max(0, widths[c - 1]);
            at[c] = Array.BinarySearch(edges, x) is >= 0 and var exact ? exact : ~Array.BinarySearch(edges, x) is var after && after > 0 && (after == edges.Length || x - edges[after - 1] < edges[after] - x) ? after - 1 : after;
        }
        var grid = new Placed[section.Rows.Count][];
        for (var r = 0; r < grid.Length; r++)
            grid[r] = new Placed[count];
        for (var r = 0; r < grid.Length; r++)
        {
            var cells = section.Rows[r].Cells;
            for (var c = 0; c < Math.Min(cells.Count, widths.Length); c++)
            {
                var (from, to, down) = (at[c], at[Math.Min(c + cells[c].Across, widths.Length)], Math.Min(cells[c].Down, grid.Length - r));
                if (cells[c].IsCovered || to <= from || grid[r][from] != default)
                    continue;
                while (Enumerable.Range(from, to - from).Any(u => grid[r][u] != default))
                    to--;
                for (var below = r; below < r + down; below++)
                {
                    for (var u = from; u < to; u++)
                        grid[below][u] = new(null, 0, 1, 1, true);
                }
                grid[r][from] = new(cells[c], c, to - from, down, false);
            }
        }
        return grid;
    }

    XElement SheetRow(Sheet sheet, OdfReportPrint print, int number, Placed[] places, double[] edges)
    {
        var height = OdfUnits.Centimeters(Height(print.Section.Rows[number]).Height);
        var style = "Row_" + height.Replace('.', '_');
        var made = new XElement(Table("table-row"), Named(sheet.Add("table-row", style, () =>
            Made("table-row", style, new XElement(Style("table-row-properties"), new XAttribute(Style("row-height"), height), new XAttribute(Style("use-optimal-row-height"), "false"))))));
        // Cells without a color of their own have that of their section.
        var back = (string?)Look("table", print.Section.Style)?.Element(Style("table-properties"))?.Attribute(Fo("background-color")) is { } color && color.StartsWith('#') ? color : null;
        for (var u = 0; u < places.Length; u++)
        {
            var place = places[u];
            made.Add(place.IsCovered ? new XElement(Table("covered-table-cell")) : place.Cell == null ? new XElement(Table("table-cell"), Named(SheetStyle(sheet, null, null, back, null)))
                : SheetCell(sheet, print, place, number, back, edges[u + place.Across] - edges[u]));
        }
        return made;
    }

    XElement SheetCell(Sheet sheet, OdfReportPrint print, Placed place, int row, string? back, double width)
    {
        var cell = place.Cell!;
        var item = cell.Items.Count > 0 ? cell.Items[0] : null;
        var (value, look) = item != null ? (print.Values[item.Index], print.Looks?[item.Index]) : (null, null);
        var (format, kind) = Format(cell.Style);
        // The usual number format says nothing of what a value is (measured).
        if (format?.IsGeneral == true && kind != "boolean")
            format = null;
        var usual = format != null || item?.IsPicture == true ? null : value switch { DateTime { TimeOfDay.Ticks: 0 } => "Report_day", DateTime => "Report_moment", TimeSpan => "Report_time", _ => null };
        var made = new XElement(Table("table-cell"), Named(SheetStyle(sheet, cell.Style, look, back, usual)), place.Across > 1 || place.Down > 1
            ? new[] { new XAttribute(Table("number-columns-spanned"), place.Across), new XAttribute(Table("number-rows-spanned"), place.Down) } : null);
        foreach (var (shape, chart) in cell.Shapes)
        {
            var copy = Shape(sheet, print, shape, chart);
            copy?.SetAttributeValue(Text("anchor-type"), null);
            made.Add(copy);
        }
        if (item?.IsPicture == true)
        {
            var height = print.Section.Rows.Skip(row).Take(place.Down).Sum(r => Height(r).Height);
            if (value is byte[] bytes && Frame(sheet, bytes, item.Scale, width, height) is { } frame)
            {
                frame.SetAttributeValue(Text("anchor-type"), null);
                frame.SetAttributeValue(OdfNs.Svg + "x", OdfUnits.Centimeters(Math.Max(0, (width - (OdfUnits.Points((string?)frame.Attribute(OdfNs.Svg + "width")) ?? 0)) / 2)));
                frame.SetAttributeValue(OdfNs.Svg + "y", "0cm");
                made.Add(frame);
            }
            return made;
        }
        if (value is null or byte[])
            return made;
        if (value is string text)
        {
            // The numbers of pages have no place in a sheet (LibreOffice leaves them out, too).
            made.Add(new XAttribute(Office("value-type"), "string"), Lines(text.Replace(OdfReportFormula.PageNumber.ToString(), "", StringComparison.Ordinal).Replace(OdfReportFormula.PageCount.ToString(), "", StringComparison.Ordinal)));
            return made;
        }
        var type = format != null ? kind : value switch { DateTime => "date", TimeSpan => "time", bool => "boolean", _ => "number" };
        var shown = type == "boolean" ? OdfReportValues.Number(value) != 0 ? culture.TrueText : culture.FalseText
            : (kind == "text" ? null : format ?? (usual != null ? UsualFormat(usual) : null)) is { } by ? OdfReportValues.Shown(value, by, culture).Text : OdfReportValues.Number(value).ToString("G15", CultureInfo.InvariantCulture).Replace('.', culture.DecimalSeparator);
        // The cells of workbooks count the days before March 1900 otherwise: such a day stands as its text.
        made.Add(type == "date" && value is DateTime day && day < new DateTime(1900, 3, 1) ? new XAttribute(Office("value-type"), "string") : Said(value, type), new XElement(Text("p"), shown));
        return made;
    }

    /// <summary>A text in a cell: a paragraph for each of its lines.</summary>
    static IEnumerable<XElement> Lines(string text)
    {
        foreach (var line in text.ReplaceLineEndings("\n").Split('\n'))
        {
            var paragraph = new XElement(Text("p"));
            Put(paragraph, line);
            yield return paragraph;
        }
    }

    /// <summary>The style of a cell of the sheet: as the report has it, or as a condition wants it, over the color of its section.</summary>
    /// <param name="usual">The format of a day or a time the report says none for.</param>
    string? SheetStyle(Sheet sheet, string? own, string? look, string? back, string? usual)
    {
        var style = Look("table-cell", look ?? own);
        if (style == null && back == null && usual == null)
            return null;
        var name = string.Join('_', new[] { "Cell", style != null ? own : null, look != own ? look : null, back?[1..], usual }.Where(n => n != null));
        return sheet.Add("table-cell", name, () =>
        {
            var format = (string?)Look("table-cell", own)?.Attribute(Style("data-style-name")) ?? usual;
            if (usual != null)
                sheet.Add("data", usual, () => Usual(usual));
            else
                sheet.Data(format);
            var cell = style?.Element(Style("table-cell-properties")) is { } said ? new XElement(said) : new XElement(Style("table-cell-properties"));
            if (back != null && (string?)cell.Attribute(Fo("background-color")) is null or "transparent")
                cell.SetAttributeValue(Fo("background-color"), back);
            if (style?.Elements(Style("paragraph-properties")).Attributes(Fo("text-align")).Any() == true)
                cell.SetAttributeValue(Style("text-align-source"), "fix");
            return Made("table-cell", name, new XAttribute(Style("parent-style-name"), "Default"), format != null ? new XAttribute(Style("data-style-name"), format) : null, cell,
                style?.Elements(Style("paragraph-properties")).Select(p => new XElement(p)), style?.Elements(Style("text-properties")).Select(p => new XElement(p)));
        });
    }

    /// <summary>The format of days, of moments or of times as the language writes them.</summary>
    NumberFormat UsualFormat(string name) => NumberFormat.BuiltIn(name switch { "Report_day" => 14, "Report_moment" => 22, _ => 21 }, culture);

    /// <summary>The data style of such a format.</summary>
    XElement Usual(string name)
    {
        var style = OdfReportValues.DataStyles(UsualFormat(name), "", culture).Styles[0];
        style.SetAttributeValue(Style("name"), name);
        if (name != "Report_time")
            style.SetAttributeValue(OdfNs.Number + "automatic-order", "true");
        return style;
    }
}
