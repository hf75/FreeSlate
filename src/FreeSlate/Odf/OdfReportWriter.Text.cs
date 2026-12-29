using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Odf;

// A report as a text: a table for each of its sections.
sealed partial class OdfReportWriter
{
    /// <summary>The text document of a report (.odt).</summary>
    public static byte[] ToText(OdfReport report, OdfReportRun run, Xlsx.Culture culture, string title, OdfReportAsk ask) => new OdfReportWriter(report, run, culture, ask).ToText(title);

    readonly Dictionary<string, string> masters = new(StringComparer.Ordinal);
    readonly Dictionary<string, string> layouts = new(StringComparer.Ordinal);
    readonly Dictionary<string, int> tables = new(StringComparer.Ordinal);
    readonly XElement masterPages = new(Office("master-styles"));

    byte[] ToText(string title)
    {
        var (sheet, pages) = (new Sheet(this), new Sheet(this));
        sheet.TakeShapes();
        pages.TakeShapes();
        var body = new XElement(Office("text"));
        var prints = run.Prints;
        for (var i = 0; i < prints.Count;)
        {
            var to = i + 1;
            while (to < prints.Count && prints[to].Page == null && prints[to].Stretch == prints[i].Stretch && prints[to].Section == prints[i].Section && prints[i].Section == report.Detail && !report.Detail.HasChart)
                to++;
            body.Add(Table(sheet, prints.GetRange(i, to - i), prints[i].Page is { } page ? Master(pages, page) : null));
            i = to;
        }
        if (masters.Count == 0)
            Master(pages, new(null, [], null));
        body.Add(new XElement(Text("p"), new XAttribute(Text("style-name"), "Standard")));
        var language = culture.RegionName.Split('-');
        var styles = new XElement(Office("styles"), report.Styles?.Elements(Office("styles")).Elements().Where(e => (string?)e.Attribute(Style("family")) is not ("paragraph" or "table" or "table-row")).Select(e => new XElement(e)),
            new XElement(Style("default-style"), new XAttribute(Style("family"), "paragraph"),
                new XElement(Style("text-properties"), new XAttribute(Fo("color"), "#000000"), new XAttribute(Style("font-name"), "Liberation Serif"), new XAttribute(Fo("font-size"), "12pt"), new XAttribute(Fo("language"), language[0]),
                    language.Length > 1 ? new XAttribute(Fo("country"), language[^1]) : null)),
            new XElement(Style("default-style"), new XAttribute(Style("family"), "table"), new XElement(Style("table-properties"), new XAttribute(Table("border-model"), "separating"))),
            new XElement(Style("default-style"), new XAttribute(Style("family"), "table-row"), new XElement(Style("table-row-properties"), new XAttribute(Fo("keep-together"), "auto"))),
            Made("paragraph", "Standard", new XAttribute(Style("class"), "text")));
        return Package("text", Root("document-content", Fonts("Liberation Serif", "roman"), sheet.Element, new XElement(Office("body"), body)), Root("document-styles", Fonts("Liberation Serif", "roman"), styles, pages.Element, masterPages), title);
    }

    /// <summary>A table of one or more prints of a section.</summary>
    /// <param name="master">The master page of the page that begins with it; null where none does.</param>
    XElement Table(Sheet sheet, List<OdfReportPrint> prints, string? master)
    {
        var section = prints[0].Section;
        var widths = Widths(section);
        // The names tables have in the document tell them apart.
        var number = tables.GetValueOrDefault(section.Name);
        tables[section.Name] = number + 1;
        var said = Look("table", section.Style)?.Element(Style("table-properties"));
        // A chart stands on the rows below the one it is in. It gets onto the next page with all of them, where LibreOffice puts it over what stands above.
        var (whole, follows) = (prints[^1].KeepsWhole || section.HasChart, prints[^1].KeepsNext);
        var look = $"{section.Style ?? "ta"}{(master != null ? "_" + master : "")}{(whole ? "_whole" : "")}{(follows ? "_next" : "")}_{section.Name}";
        sheet.Add("table", look, () =>
        {
            var properties = said != null ? new XElement(said) : new XElement(Style("table-properties"));
            properties.SetAttributeValue(Style("width"), OdfUnits.Centimeters(widths.Sum()));
            properties.SetAttributeValue(Table("align"), "margins");
            if (whole)
                properties.SetAttributeValue(Style("may-break-between-rows"), "false");
            if (follows)
                properties.SetAttributeValue(Fo("keep-with-next"), "always");
            return Made("table", look, master != null ? new XAttribute(Style("master-page-name"), master) : null, properties);
        });
        var table = new XElement(Table("table"), new XAttribute(Table("name"), number == 0 ? section.Name : section.Name + " " + (number + 1).ToString(CultureInfo.InvariantCulture)), new XAttribute(Table("style-name"), look));
        foreach (var column in section.Columns)
            table.Add(new XElement(Table("table-column"), Named(sheet.Take("table-column", column))));
        foreach (var print in prints)
        {
            for (var r = 0; r < section.Rows.Count; r++)
                table.Add(Row(sheet, print, r, widths));
        }
        return table;
    }

    static XAttribute? Named(string? style) => style != null ? new(Table("style-name"), style) : null;

    XElement Row(Sheet sheet, OdfReportPrint print, int number, double[] widths)
    {
        var (section, row) = (print.Section, print.Section.Rows[number]);
        var made = new XElement(Table("table-row"), Named(sheet.Take("table-row", row.Style)));
        for (var c = 0; c < Math.Max(row.Cells.Count, section.Columns.Count); c++)
            made.Add(c < row.Cells.Count ? Cell(sheet, print, row.Cells[c], number, c, widths) : new XElement(Table("table-cell"), Empty()));
        return made;
    }

    static XElement Empty() => new(Text("p"), new XAttribute(Text("style-name"), "Standard"));

    XElement Cell(Sheet sheet, OdfReportPrint print, OdfReportCell cell, int row, int column, double[] widths)
    {
        if (cell.IsCovered)
            return new XElement(Table("covered-table-cell"));
        var look = print.Looks != null ? cell.Items.Select(i => print.Looks[i.Index]).FirstOrDefault(l => l != null) : null;
        var made = new XElement(Table("table-cell"), Named(CellStyle(sheet, cell.Style, look)), cell.Across > 1 ? new XAttribute(Table("number-columns-spanned"), cell.Across) : null,
            cell.Down > 1 ? new XAttribute(Table("number-rows-spanned"), cell.Down) : null);
        if (cell.Items.Count == 0)
            made.Add(Empty());
        // Of several things in one cell LibreOffice shows the first (measured).
        foreach (var item in cell.Items.Take(1))
        {
            if (item.IsPicture)
            {
                var (width, height) = (widths.Skip(column).Take(cell.Across).Sum(), print.Section.Rows.Skip(row).Take(cell.Down).Sum(r => Height(r).Height));
                made.Add(new XElement(Text("p"), new XAttribute(Text("style-name"), "Standard"), print.Values[item.Index] is byte[] bytes ? Frame(sheet, bytes, item.Scale, width, height) : null));
                continue;
            }
            var paragraph = new XElement(Text("p"), new XAttribute(Text("style-name"), ParagraphStyle(sheet, cell.Style, look)));
            var (text, color, said) = item.Text != null ? (print.Values[item.Index] as string ?? "", null, []) : Shown(print.Values[item.Index], cell.Style);
            if (made.Attribute(Office("value-type")) == null)
                made.Add(said);
            Put(color == null ? paragraph : Colored(sheet, paragraph, color), text);
            made.Add(paragraph);
        }
        foreach (var (shape, chart) in Enumerable.Reverse(cell.Shapes))
            made.Element(Text("p"))!.AddFirst(Shape(sheet, print, shape, chart));
        return made;
    }

    /// <summary>What a cell of a text shows of a value: by the number format of its style, or in the usual one, which shows nothing of zero and of what is not true (measured).</summary>
    (string Text, string? Color, IEnumerable<XAttribute> Said) Shown(object? value, string? style)
    {
        if (value is null or byte[])
            return ("", null, []);
        var (format, kind) = Format(style);
        XAttribute[] words = [new(Office("value-type"), "string")];
        if (value is string text)
            return (text, null, words);
        if (kind == "text")
            return (OdfReportValues.Raw(value), null, words);
        if (kind == "boolean")
            return (OdfReportValues.Number(value) != 0 ? culture.TrueText : culture.FalseText, null, Said(value, kind));
        if (format is null or { IsGeneral: true })
            return OdfReportValues.Number(value) == 0 ? ("", null, words) : (OdfReportValues.Plain(value, culture), null, Said(value, kind));
        var shown = OdfReportValues.Shown(value, format, culture);
        return (shown.Text, shown.Color is { } color ? "#" + (color.Rgb & 0xFFFFFF).ToString("x6", CultureInfo.InvariantCulture) : null, Said(value, kind));
    }

    /// <summary>A piece of a paragraph in the color its number format gives it.</summary>
    static XElement Colored(Sheet sheet, XElement paragraph, string color)
    {
        var name = sheet.Add("text", "Report_" + color[1..], () => Made("text", "Report_" + color[1..], new XElement(Style("text-properties"), new XAttribute(Fo("color"), color))));
        var span = new XElement(Text("span"), new XAttribute(Text("style-name"), name));
        paragraph.Add(span);
        return span;
    }

    /// <summary>Puts a text into a paragraph: line ends, tabs, blanks in a row, and the numbers of the pages, which are fields.</summary>
    static void Put(XElement paragraph, string text)
    {
        var plain = new StringBuilder();
        void Flush()
        {
            if (plain.Length > 0)
                paragraph.Add(new XText(plain.ToString()));
            plain.Clear();
        }
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c == ' ' && (i == 0 || i == text.Length - 1 || text[i - 1] is ' ' or '\n' or '\t'))
            {
                Flush();
                var from = i;
                while (i + 1 < text.Length && text[i + 1] == ' ')
                    i++;
                paragraph.Add(new XElement(Text("s"), i > from ? new XAttribute(Text("c"), i - from + 1) : null));
                continue;
            }
            if (c is '\r' && i + 1 < text.Length && text[i + 1] == '\n' || char.IsSurrogate(c) && !(char.IsHighSurrogate(c) ? i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]) : i > 0 && char.IsHighSurrogate(text[i - 1])))
                continue;
            if (c is '\n' or '\r' or '\t' or OdfReportFormula.PageNumber or OdfReportFormula.PageCount)
            {
                Flush();
                paragraph.Add(c switch
                {
                    '\t' => new XElement(Text("tab")), OdfReportFormula.PageNumber => new XElement(Text("page-number"), new XAttribute(Text("select-page"), "current"), "1"),
                    OdfReportFormula.PageCount => new XElement(Text("page-count"), "1"), _ => new XElement(Text("line-break")),
                });
            }
            else if (c is >= ' ' and not ('\uFFFE' or '\uFFFF'))
                plain.Append(c);
        }
        Flush();
    }

    // ---------------------------------------------------------------- pages

    /// <summary>The master page of pages with a header and a footer: one for all that show the same there.</summary>
    string Master(Sheet sheet, OdfReportPage page)
    {
        static string Said(object? value) => value switch
        {
            null => "", byte[] bytes => Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(bytes)),
            // A chart is another one where its rows have to be like something else.
            (string Name, object? Value)[] links => string.Concat(links.Select(l => $"{l.Name}\u0004{Said(l.Value)}\u0005")), _ => OdfReportValues.Raw(value),
        };
        var key = new StringBuilder();
        foreach (var print in page.Repeated.Prepend(page.Header).Append(page.Footer))
        {
            if (print == null)
                key.Append('-');
            for (var i = 0; i < print?.Values.Length; i++)
                key.Append(print.Looks?[i]).Append('\u0002').Append(Said(print.Values[i])).Append('\u0001');
            key.Append('\u0003');
        }
        if (masters.TryGetValue(key.ToString(), out var name))
            return name;
        name = masters[key.ToString()] = masters.Count == 0 ? "Standard" : "Standard" + (masters.Count - 1).ToString(CultureInfo.InvariantCulture);
        List<OdfReportPrint> top = [.. new[] { page.Header }.Concat(page.Repeated).OfType<OdfReportPrint>()], bottom = page.Footer != null ? [page.Footer] : [];
        masterPages.Add(new XElement(Style("master-page"), new XAttribute(Style("name"), name), new XAttribute(Style("page-layout-name"), Layout(sheet, top, bottom)),
            top.Count > 0 ? new XElement(Style("header"), top.Select(p => Table(sheet, [p], null))) : null, bottom.Count > 0 ? new XElement(Style("footer"), bottom.Select(p => Table(sheet, [p], null))) : null));
        return name;
    }

    /// <summary>The layout of pages whose header and footer are as high as their tables, without a distance to the text.</summary>
    string Layout(Sheet sheet, List<OdfReportPrint> top, List<OdfReportPrint> bottom)
    {
        (double Height, bool Grows) Sum(List<OdfReportPrint> prints) => prints.SelectMany(p => p.Section.Rows).Select(Height).Aggregate((Height: 0.0, Grows: false), (a, b) => (a.Height + b.Height, a.Grows || b.Grows));
        var (above, below) = (Sum(top), Sum(bottom));
        var key = string.Create(CultureInfo.InvariantCulture, $"{top.Count > 0} {above} {bottom.Count > 0} {below}");
        if (layouts.TryGetValue(key, out var name))
            return name;
        name = layouts[key] = "Page" + (layouts.Count + 1).ToString(CultureInfo.InvariantCulture);
        var layout = Layout(name);
        layout.Elements(Style("header-style")).Remove();
        layout.Elements(Style("footer-style")).Remove();
        foreach (var (kind, prints, (height, grows), side) in new[] { ("header", top, above, "bottom"), ("footer", bottom, below, "top") })
        {
            layout.Add(new XElement(Style(kind + "-style"), prints.Count == 0 ? null : new XElement(Style("header-footer-properties"), new XAttribute(grows ? Fo("min-height") : OdfNs.Svg + "height", OdfUnits.Centimeters(height)),
                new XAttribute(Fo("margin-left"), "0cm"), new XAttribute(Fo("margin-right"), "0cm"), new XAttribute(Fo("margin-" + side), "0cm"))));
        }
        sheet.Element.AddFirst(layout);
        return name;
    }
}
