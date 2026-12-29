using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate.Odf;

/// <summary>How a report shows its values.</summary>
static class OdfReportValues
{
    /// <summary>A number, a logical value, a day or a time by the code of a number format.</summary>
    public static string Shown(object value, string code, Culture culture) => Shown(value, NumberFormat.Parse(code), culture).Text;

    public static FormattedValue Shown(object value, NumberFormat format, Culture culture)
    {
        var number = Number(value);
        // Cells have a calendar of their own before March 1900, and none before that year. The same day of the week and the month comes every 400 years.
        if (number is < 61 and > -693_000 && format.NumberSections is [{ ShowsDay: true }, ..])
        {
            var day = new DateTime(1899, 12, 30).AddDays(Math.Floor(number));
            var later = NumberFormat.Parse(Yearless(format.Code, day.Year.ToString("0000", CultureInfo.InvariantCulture)));
            return later.Format(CellValue.From(number + 146_097 * 5), culture);
        }
        return format.Format(CellValue.From(number), culture);
    }

    /// <summary>The code of a date with the year written out.</summary>
    static string Yearless(string code, string year)
    {
        var (made, quoted) = (new System.Text.StringBuilder(), false);
        for (var i = 0; i < code.Length; i++)
        {
            quoted ^= code[i] == '"';
            if (!quoted && code[i] == '\\' && i + 1 < code.Length)
                made.Append(code[i++]).Append(code[i]);
            else if (!quoted && char.ToLowerInvariant(code[i]) == 'y')
            {
                var from = i;
                while (i + 1 < code.Length && char.ToLowerInvariant(code[i + 1]) == 'y')
                    i++;
                made.Append('"').Append(i - from > 1 ? year : year[2..]).Append('"');
            }
            else
                made.Append(code[i]);
        }
        return made.ToString();
    }

    /// <summary>The data styles of a number format, and the name of the one that says it all.</summary>
    /// <param name="prefix">What their names begin with.</param>
    public static (List<XElement> Styles, string Name) DataStyles(NumberFormat format, string prefix, Culture culture)
    {
        var data = Xlsx.Xlsb.Markup.Piece();
        var (main, _) = new OdsNumberStyles(data, culture, Workbook.Create("1").Styles).Style(format);
        var declared = string.Concat(OdfNs.Usual.Select(u => $" xmlns:{u.Prefix}=\"{u.Name.NamespaceName}\""));
        var styles = XElement.Parse($"<x{declared}>{System.Text.Encoding.UTF8.GetString(data.Written)}</x>", LoadOptions.PreserveWhitespace).Elements().Select(s => new XElement(s)).ToList();
        foreach (var name in styles.DescendantsAndSelf().Attributes().Where(a => a.Name == OdfNs.Style + "name" || a.Name == OdfNs.Style + "apply-style-name").ToList())
            name.Value = prefix + name.Value;
        return (styles, prefix + main);
    }

    /// <summary>A value as the number a cell holds: a day is the number of days since the first one, true is one.</summary>
    public static double Number(object value) => value switch
    {
        decimal number => (double)number, double real => real, bool logical => logical ? 1 : 0, DateTime moment => OdfReportFormula.Serial(moment), TimeSpan time => time.TotalDays, _ => 0,
    };

    /// <summary>
    /// A number, a day or a time without a format: with at most two places, and by powers of ten where it is very great (measured).
    /// </summary>
    public static string Plain(object value, Culture culture)
    {
        var number = Number(value);
        if (Math.Abs(number) > 1e15)
            return Shown(number, "0.00E+00", culture);
        return Math.Round((decimal)number, 2, MidpointRounding.AwayFromZero).ToString("0.##", CultureInfo.InvariantCulture).Replace('.', culture.DecimalSeparator);
    }

    /// <summary>A value in a cell of texts: as databases write it.</summary>
    public static string Raw(object value) => value switch
    {
        string text => text, bool logical => logical ? "true" : "false", decimal number => number.ToString(CultureInfo.InvariantCulture), double real => Digits(real),
        DateTime { TimeOfDay.Ticks: 0 } day => day.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), DateTime moment => moment.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + (moment.Ticks % 10_000_000 == 0 ? ".0" : moment.ToString(".FFFFFFF", CultureInfo.InvariantCulture)),
        TimeSpan time => time.ToString("hh\\:mm\\:ss", CultureInfo.InvariantCulture), _ => "",
    };

    /// <summary>The digits of a double as Java's decimal numbers keep and write them (measured): "100.0", "0.000010", but "12345678" and "1.0E+20".</summary>
    static string Digits(double real)
    {
        var text = OdfStatement.Java(real);
        if (!double.IsFinite(real))
            return text;
        var (sign, parts) = (text.StartsWith('-') ? "-" : "", text.TrimStart('-').Split('E'));
        var behind = parts[0].Length - parts[0].IndexOf('.', StringComparison.Ordinal) - 1 - (parts.Length > 1 ? int.Parse(parts[1], CultureInfo.InvariantCulture) : 0);
        var digits = parts[0].Replace(".", "", StringComparison.Ordinal).TrimStart('0') is { Length: > 0 } known ? known : "0";
        var power = digits.Length - 1 - behind;
        if (behind < 0 || power < -6)
            return $"{sign}{digits[..1]}{(digits.Length > 1 ? "." + digits[1..] : "")}E{(power > 0 ? "+" : "")}{power.ToString(CultureInfo.InvariantCulture)}";
        digits = digits.PadLeft(behind + 1, '0');
        return behind == 0 ? sign + digits : $"{sign}{digits[..^behind]}.{digits[^behind..]}";
    }
}

/// <summary>The rows of a chart, given what they have to be like; null where there are none to ask for.</summary>
delegate Xlsx.Databases.DatabaseRows? OdfReportAsk(OdfReportChart chart, IReadOnlyList<(string Name, object? Value)> links);

/// <summary>
/// Makes the document of a printed report, as LibreOffice's report builder does: a text whose sections are tables one below the other, with the headers
/// and footers of the pages in those of its master pages; or a spreadsheet of one sheet.
/// </summary>
sealed partial class OdfReportWriter
{
    static XName Table(string name) => OdfNs.Table + name;
    static XName Text(string name) => OdfNs.Text + name;
    static XName Style(string name) => OdfNs.Style + name;
    static XName Fo(string name) => OdfNs.Fo + name;
    static XName Draw(string name) => OdfNs.Draw + name;
    static XName Office(string name) => OdfNs.Office + name;

    const double Centimeter = 72 / 2.54;

    readonly OdfReport report;
    readonly OdfReportRun run;
    readonly Culture culture;
    readonly OdfReportAsk ask;
    readonly OdsStyles formats = new() { ByOthers = true };

    /// <summary>The automatic styles of the report by family and name, and its data styles.</summary>
    readonly Dictionary<(string Family, string Name), XElement> looks = [];
    readonly Dictionary<string, XElement> data = new(StringComparer.Ordinal);

    readonly Dictionary<string, (NumberFormat? Format, string Kind)> known = new(StringComparer.Ordinal);

    OdfReportWriter(OdfReport report, OdfReportRun run, Culture culture, OdfReportAsk ask)
    {
        (this.report, this.run, this.culture, this.ask) = (report, run, culture, ask);
        formats.Read(report.Content, content: true);
        if (report.Styles != null)
            formats.Read(report.Styles, content: false);
        foreach (var style in report.Content.Elements(Office("automatic-styles")).Elements())
        {
            if ((string?)style.Attribute(Style("name")) is not { } name)
                continue;
            if (style.Name == Style("style"))
                looks.TryAdd(((string?)style.Attribute(Style("family")) ?? "", name), style);
            else if (style.Name.Namespace == OdfNs.Number)
                data.TryAdd(name, style);
        }
    }

    XElement? Look(string family, string? name) => name != null ? looks.GetValueOrDefault((family, name)) : null;

    /// <summary>The number format of a cell style and what kind it is; no format where the style names none, which is something else than the usual one.</summary>
    (NumberFormat? Format, string Kind) Format(string? style)
    {
        if (style == null || formats.Find(style, "table-cell")?.DataStyle is not { } name)
            return (null, "");
        if (known.TryGetValue(name, out var format))
            return format;
        if (formats.DataStyle(name) is not { } said)
            return known[name] = (NumberFormat.General, "number");
        var code = OdsNumberFormats.Code(formats, said);
        format = (formats.Dates.Contains(code) ? NumberFormat.Parse(OdsNumberFormats.InOrder(code, culture)) : NumberFormat.Entered(code, culture) ?? NumberFormat.General, said.Kind);
        return known[name] = format;
    }

    /// <summary>What a value says in the attributes of a cell beside its text.</summary>
    static IEnumerable<XAttribute> Said(object value, string kind)
    {
        static string Number(double number) => number.ToString("R", CultureInfo.InvariantCulture);
        var number = OdfReportValues.Number(value);
        XAttribute Type(string name) => new(Office("value-type"), name);
        switch (kind)
        {
            case "date" when number is > -657_000 and < 2_958_466:
                var day = new DateTime(1899, 12, 30).AddDays(Math.Floor(number)).AddSeconds(Math.Round((number - Math.Floor(number)) * 86_400));
                return [Type("date"), new(Office("date-value"), day.ToString(day.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : "yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture))];
            case "time" when Math.Abs(number) < 1_000_000:
                var seconds = (long)Math.Round(Math.Abs(number) * 86_400);
                return [Type("time"), new(Office("time-value"), $"{(number < 0 ? "-" : "")}PT{seconds / 3600:00}H{seconds / 60 % 60:00}M{seconds % 60:00}S")];
            case "boolean":
                return [Type("boolean"), new(Office("boolean-value"), number != 0 ? "true" : "false")];
            case "percentage":
                return [Type("percentage"), new(Office("value"), Number(number))];
            default:
                return [Type("float"), new(Office("value"), Number(number))];
        }
    }

    // ---------------------------------------------------------------- the styles of the document

    /// <summary>The automatic styles of a part, each of the report's own copied where it is used.</summary>
    sealed class Sheet(OdfReportWriter writer)
    {
        readonly HashSet<(string, string)> has = [];

        public XElement Element { get; } = new(Office("automatic-styles"));

        /// <summary>Adds a style unless there is one of its name.</summary>
        public string Add(string family, string name, Func<XElement> make)
        {
            if (has.Add((family, name)))
                Element.Add(make());
            return name;
        }

        /// <summary>Takes a style of the report over as it is; null where the report has none of the name.</summary>
        public string? Take(string family, string? name)
        {
            if (writer.Look(family, name) is not { } style)
                return null;
            return Add(family, name!, () =>
            {
                Data((string?)style.Attribute(Style("data-style-name")));
                return new XElement(style);
            });
        }

        /// <summary>Takes a data style over, with those its conditions apply.</summary>
        public void Data(string? name)
        {
            if (name == null || !writer.data.TryGetValue(name, out var style) || !has.Add(("data", name)))
                return;
            foreach (var map in style.Elements(Style("map")))
                Data((string?)map.Attribute(Style("apply-style-name")));
            Element.Add(new XElement(style));
        }

        /// <summary>All styles shapes may name.</summary>
        public void TakeShapes()
        {
            foreach (var ((family, name), _) in writer.looks)
            {
                if (family is "graphic" or "paragraph" or "text")
                    Take(family, name);
            }
            foreach (var list in writer.report.Content.Elements(Office("automatic-styles")).Elements(Text("list-style")))
                Add("list", (string?)list.Attribute(Style("name")) ?? "", () => new XElement(list));
        }
    }

    static XElement Made(string family, string name, params object?[] content) => new(Style("style"), new XAttribute(Style("name"), name), new XAttribute(Style("family"), family), content);

    /// <summary>The style of a cell of a text: how the report has it, or as a condition wants it, with the number format it has itself in any case (measured).</summary>
    string? CellStyle(Sheet sheet, string? own, string? look)
    {
        var from = look ?? own;
        if (Look("table-cell", from) is not { } style)
            return null;
        var format = (string?)Look("table-cell", own)?.Attribute(Style("data-style-name"));
        var name = look == null || look == own ? from! : from + "_" + own;
        return sheet.Add("table-cell", name, () =>
        {
            sheet.Data(format);
            return Made("table-cell", name, format != null ? new XAttribute(Style("data-style-name"), format) : null, style.Elements(Style("table-cell-properties")).Select(p => new XElement(p)));
        });
    }

    /// <summary>The style of the paragraph in a cell: what the cell's style says of letters and paragraphs stands there in a text.</summary>
    string ParagraphStyle(Sheet sheet, string? own, string? look)
    {
        if (Look("table-cell", look ?? own) is not { } style)
            return "Standard";
        return sheet.Add("paragraph", "Text_" + (look ?? own), () =>
        {
            var made = Made("paragraph", "Text_" + (look ?? own), new XAttribute(Style("parent-style-name"), "Standard"));
            made.Add(style.Elements(Style("paragraph-properties")).Select(p => new XElement(p)), style.Elements(Style("text-properties")).Select(p => new XElement(p)));
            return made;
        });
    }

    /// <summary>The widths of the columns of a section in points.</summary>
    double[] Widths(OdfReportSection section) =>
        [.. section.Columns.Select(c => OdfUnits.Points((string?)Look("table-column", c)?.Element(Style("table-column-properties"))?.Attribute(Style("column-width")), 0))];

    /// <summary>The height a row is given in points, and whether it grows with what stands in it.</summary>
    (double Height, bool Grows) Height(OdfReportRow row)
    {
        var said = Look("table-row", row.Style)?.Element(Style("table-row-properties"));
        return OdfUnits.Points((string?)said?.Attribute(Style("row-height"))) is { } height ? (height, false) : (OdfUnits.Points((string?)said?.Attribute(Style("min-row-height")), 0), true);
    }

    // ---------------------------------------------------------------- pictures

    readonly List<(byte[] Bytes, string Name, string Type)> pictures = [];

    /// <summary>The path a picture gets in the document, and its size in points, a pixel being the 96th of an inch whatever its file says (measured); null for bytes that are none.</summary>
    (string Path, double Width, double Height)? Picture(byte[] bytes)
    {
        if (OfficeParts.Kind(bytes) is not ({ } ending, var type))
            return null;
        var (width, height) = new CellPicture(null, null, bytes).Size is { Width: > 0, Height: > 0 } pixels ? (pixels.Width * 0.75, pixels.Height * 0.75) : OdfPictures.Size(bytes) ?? default;
        if (width <= 0 || height <= 0)
            return null;
        var name = pictures.Find(p => ReferenceEquals(p.Bytes, bytes) || p.Bytes.AsSpan().SequenceEqual(bytes)).Name;
        if (name == null)
            pictures.Add((bytes, name = $"Pictures/{pictures.Count + 1}.{ending}", type));
        return (name, width, height);
    }

    /// <summary>A picture in a cell as large as its item asks for: in its own size, fitted into the cell or filling it. All stand at the cell's top, in its middle (measured).</summary>
    XElement? Frame(Sheet sheet, byte[] bytes, string? scale, double width, double height)
    {
        if (Picture(bytes) is not { } picture)
            return null;
        var (wide, high) = (picture.Width, picture.Height);
        if (scale == "anisotropic" && width > 0 && height > 0)
            (wide, high) = (width, height);
        else if (scale == "isotropic" && width > 0 && height > 0 && Math.Min(width / wide, height / high) is var by)
            (wide, high) = (wide * by, high * by);
        var style = sheet.Add("graphic", "Report_picture", () => Made("graphic", "Report_picture", new XElement(Style("graphic-properties"), new XAttribute(Style("horizontal-pos"), "center"), new XAttribute(Style("horizontal-rel"), "paragraph"),
            new XAttribute(Style("vertical-pos"), "top"), new XAttribute(Style("vertical-rel"), "paragraph"), new XAttribute(Style("wrap"), "none"), new XAttribute(Fo("padding"), "0cm"), new XAttribute(Fo("border"), "none"))));
        return new XElement(Draw("frame"), new XAttribute(Draw("style-name"), style), new XAttribute(Draw("name"), $"Picture {++shapes}"), new XAttribute(Text("anchor-type"), "paragraph"),
            new XAttribute(OdfNs.Svg + "width", OdfUnits.Centimeters(wide)), new XAttribute(OdfNs.Svg + "height", OdfUnits.Centimeters(high)),
            new XElement(Draw("image"), new XAttribute(OdfNs.XLink + "href", picture.Path), new XAttribute(OdfNs.XLink + "type", "simple"), new XAttribute(OdfNs.XLink + "show", "embed"), new XAttribute(OdfNs.XLink + "actuate", "onLoad")));
    }

    int shapes;

    // ---------------------------------------------------------------- charts

    /// <summary>The most values the charts of a document have.</summary>
    const long MaxPoints = 1_000_000;

    readonly List<(string Folder, OdfReportChart Chart, XElement Content)> charts = [];
    long points;

    /// <summary>A shape as it is printed at one place: as the report has it, a chart with the rows it has there; null for a chart that has none to show or whose document is missing.</summary>
    /// <exception cref="InvalidDataException">The charts have more values than a document holds.</exception>
    XElement? Shape(Sheet sheet, OdfReportPrint print, XElement shape, OdfReportItem? item)
    {
        if (item?.Chart is not { } chart)
            return new XElement(shape);
        if (print.Values[item.Index] is not (string, object?)[] links)
            return null;
        // A chart that brings its numbers has nothing to ask for.
        var rows = chart.IsAsking ? ask(chart, links) : null;
        if ((points += 1 + (rows?.Rows.Count ?? 0) * (long)(rows?.Columns.Count ?? 0)) > MaxPoints)
            throw new InvalidDataException("The charts of the report have more values than a document holds.");
        if (chart.IsAsking && rows == null || chart.Filled(rows, culture) is not { } content)
            return null;
        var folder = $"Object {charts.Count + 1}";
        charts.Add((folder, chart, content));
        // It stands where it was put, on the section however high its rows are; of the looks of its frame nothing is printed (measured).
        return chart.Framed("./" + folder, sheet.Add("graphic", "Report_chart", () => Made("graphic", "Report_chart", new XElement(Style("graphic-properties"), new XAttribute(Style("horizontal-pos"), "from-left"),
            new XAttribute(Style("horizontal-rel"), "paragraph"), new XAttribute(Style("vertical-pos"), "from-top"), new XAttribute(Style("vertical-rel"), "paragraph"), new XAttribute(Style("wrap"), "run-through"),
            new XAttribute(Style("run-through"), "foreground"), new XAttribute(Style("flow-with-text"), "false"), new XAttribute(Fo("padding"), "0cm"), new XAttribute(Fo("border"), "none"), new XAttribute(Draw("stroke"), "none"),
            new XAttribute(Draw("fill"), "none")))));
    }

    /// <summary>Puts the package of the document together.</summary>
    byte[] Package(string kind, XElement content, XElement styles, string? title)
    {
        var package = new OdfPackageWriter("application/vnd.oasis.opendocument." + kind);
        package.Add("content.xml", content);
        package.Add("styles.xml", styles);
        if (kind == "text")
            package.Add("settings.xml", Settings());
        if (title != null)
            package.Add("meta.xml", Root("document-meta", new XElement(Office("meta"), new XElement(OdfNs.Dc + "title", title))));
        foreach (var (bytes, name, type) in pictures)
            package.Add(name, type, bytes);
        foreach (var (folder, chart, inner) in charts)
        {
            package.Folder(folder + "/", OdfChartWriter.MediaType);
            package.Add(folder + "/content.xml", inner);
            if (chart.Styles != null)
                package.Add(folder + "/styles.xml", chart.Styles);
            foreach (var (name, type, bytes) in chart.Parts)
                package.Add(folder + "/" + name, type, bytes);
        }
        return package.ToArray();
    }

    /// <summary>How LibreOffice has the texts of its report builder laid out: as those of old files, whatever new texts are like (measured).</summary>
    static XElement Settings()
    {
        string[] yes = ["AddParaTableSpacing", "AddParaTableSpacingAtStart", "AdjustTableLineHeightsToGridHeight", "AlignTabStopPosition", "ClipAsCharacterAnchoredWriterFlyFrames", "DoNotJustifyLinesWithManualBreak",
            "DoNotResetParaAttrsForNumFont", "IgnoreFirstLineIndentInNumbering", "SmallCapsPercentage66", "SubtractFlysAnchoredAtFlys", "TableRowKeep", "TabsRelativeToIndent", "UnxForceZeroExtLeading", "UseFormerLineSpacing",
            "UseFormerObjectPositioning", "UseFormerTextWrapping", "UseOldNumbering"];
        string[] no = ["AddExternalLeading", "AddFrameOffsets", "AddParaLineSpacingToTableCells", "AddParaSpacingToTableCells", "AddVerticalFrameOffsets", "CollapseEmptyCellPara", "FootnoteInColumnToPageEnd",
            "IgnoreTabsAndBlanksForLineCalculation", "MinRowHeightInclBorder", "PropLineSpacingShrinksFirstLine", "TabAtLeftIndentForParagraphsInList", "TabOverMargin", "TabOverSpacing", "TabOverflow",
            "TreatSingleColumnBreakAsPageBreak", "UnbreakableNumberings", "UseOldPrinterMetrics"];
        static XElement Item(string name, string type, string value) => new(OdfNs.Config + "config-item", new XAttribute(OdfNs.Config + "name", name), new XAttribute(OdfNs.Config + "type", type), value);
        return Root("document-settings", new XAttribute(XNamespace.Xmlns + "ooo", "http://openoffice.org/2004/office"), new XElement(Office("settings"), new XElement(OdfNs.Config + "config-item-set", new XAttribute(OdfNs.Config + "name", "ooo:configuration-settings"),
            yes.Select(n => (Name: n, Value: "true")).Concat(no.Select(n => (Name: n, Value: "false"))).OrderBy(i => i.Name, StringComparer.Ordinal).Select(i => Item(i.Name, "boolean", i.Value)),
            Item("PrinterIndependentLayout", "string", "disabled"))));
    }

    static XElement Root(string name, params object?[] content) => new(Office(name),
        OdfNs.Usual.Take(24).Where(u => u.Prefix is not ("xforms" or "xhtml" or "dom" or "smil" or "anim" or "presentation" or "db")).Select(u => new XAttribute(XNamespace.Xmlns + u.Prefix, u.Name.NamespaceName)),
        new XAttribute(Office("version"), OdfPackageWriter.Version), content);

    /// <summary>The fonts the report declares, and the one of texts that name none.</summary>
    XElement Fonts(string usual, string kind)
    {
        var faces = new XElement(Office("font-face-decls"));
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (var face in report.Content.Elements(Office("font-face-decls")).Concat(report.Styles?.Elements(Office("font-face-decls")) ?? []).Elements(Style("font-face")))
        {
            if ((string?)face.Attribute(Style("name")) is { } name && names.Add(name))
                faces.Add(new XElement(face));
        }
        if (names.Add(usual))
        {
            faces.Add(new XElement(Style("font-face"), new XAttribute(Style("name"), usual), new XAttribute(OdfNs.Svg + "font-family", $"'{usual}'"), new XAttribute(Style("font-family-generic"), kind),
                new XAttribute(Style("font-pitch"), "variable")));
        }
        return faces;
    }

    /// <summary>The layout of the report's pages, as its first master page has it; A4 with margins of two centimeters for one that says none.</summary>
    XElement Layout(string name)
    {
        var master = report.Styles?.Elements(Office("master-styles")).Elements(Style("master-page")).FirstOrDefault();
        var layouts = report.Styles?.Elements(Office("automatic-styles")).Elements(Style("page-layout")).ToList() ?? [];
        var said = layouts.Find(l => (string?)l.Attribute(Style("name")) == (string?)master?.Attribute(Style("page-layout-name"))) ?? layouts.FirstOrDefault();
        var layout = said != null ? new XElement(said) : new XElement(Style("page-layout"), new XElement(Style("page-layout-properties"), new XAttribute(Fo("page-width"), "21cm"), new XAttribute(Fo("page-height"), "29.7cm"),
            new XAttribute(Style("num-format"), "1"), new XAttribute(Style("print-orientation"), "portrait"), new XAttribute(Fo("margin"), "2cm")));
        layout.SetAttributeValue(Style("name"), name);
        return layout;
    }
}
