using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Databases;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Odf;

/// <summary>
/// A chart in a report (rpt:sub-document). The report builder keeps it as a small report within the report: a chart whose own table has one row of fields, and
/// the table, query or statement that gives the rows it is printed with; fields may tie them to the place where the chart stands.
/// </summary>
sealed class OdfReportChart
{
    static readonly XNamespace Rpt = OdfNs.Report;

    /// <summary>The row the ranges of a design go on to, however many there will be.</summary>
    const string Open = "$65535";

    readonly XElement frame;
    readonly string address;

    /// <summary>The document of the chart as its author designed it; null for one that is missing or can not be read.</summary>
    XElement? design;

    OdfReportChart(XElement frame, string address) => (this.frame, this.address) = (frame, address);

    /// <summary>The fields that tie its rows to the place: the column or parameter of its own, and the field of the report that says what it has to be.</summary>
    public required IReadOnlyList<(string Name, string Field)> Links { get; init; }

    /// <summary>What names the table, the query or the statement its rows come from.</summary>
    public string Command { get; private set; } = "";

    /// <summary>Whether that is a statement.</summary>
    public bool IsStatement { get; private set; }

    /// <summary>What has to hold for a row to be shown; null for nothing.</summary>
    public string? Filter { get; private set; }

    /// <summary>Whether it asks for rows; else it has its numbers with it.</summary>
    public bool IsAsking { get; private set; }

    /// <summary>The styles of its document, and the other parts that lie beside it.</summary>
    public XElement? Styles { get; private set; }
    public List<(string Name, string Type, byte[] Bytes)> Parts { get; } = [];

    /// <summary>The chart a shape of a report is.</summary>
    /// <param name="holder">What it stands in there (rpt:sub-document), which names the fields that tie it to the report; null for nothing.</param>
    /// <returns>Null for a shape that is none.</returns>
    public static OdfReportChart? Of(XElement shape, XElement? holder) =>
        shape.Name == OdfNs.Draw + "frame" && shape.Elements().FirstOrDefault(IsObject) is { } held && (string?)held.Attribute(OdfNs.XLink + "href") is { Length: > 0 } address ? new(shape, address)
        {
            Links = [.. from link in holder?.Element(Rpt + "master-detail-fields")?.Elements(Rpt + "master-detail-field") ?? []
                        let master = (string?)link.Attribute(Rpt + "master")
                        where master is { Length: > 0 }
                        select ((string?)link.Attribute(Rpt + "detail") is { Length: > 0 } detail ? detail : master, master)],
        } : null;

    static bool IsObject(XElement e) => e.Name.Namespace == OdfNs.Draw && e.Name.LocalName is "object" or "object-ole";

    /// <summary>Reads its document, which lies in a folder of that of the report.</summary>
    public void Read(OdfPackage package, string folder)
    {
        if (design != null)
            return;
        var place = folder + (address.StartsWith("./", StringComparison.Ordinal) ? address[2..] : address).TrimEnd('/') + "/";
        try
        {
            if (package.TryRead(place + "content.xml") is not { Length: > 0 } bytes || OdfPackage.Xml(bytes).Root is not { } root || root.Element(OdfNs.Office + "body")?.Elements().FirstOrDefault() is not { } body
                || body.Element(OdfNs.Chart + "chart") == null)
                return;
            if (body.Name != OdfNs.Office + "chart")
            {
                if (body.Name != OdfNs.Office + "report")
                    return;
                string? Text(string name) => (string?)body.Attribute(Rpt + name) is { Length: > 0 } text ? text : null;
                // One without a word on what it names has a statement.
                (IsAsking, Command, IsStatement, Filter) = (true, Text("command") ?? "", Text("command-type") is not ("table" or "query"), Text("filter"));
            }
            Styles = package.Beside(place + "styles.xml");
            foreach (var name in package.Names.Where(n => n.StartsWith(place, StringComparison.Ordinal) && n.Length > place.Length && n[^1] != '/' && n[place.Length..] is not ("content.xml" or "styles.xml" or "meta.xml" or "settings.xml")).ToList())
                Parts.Add((name[place.Length..], package.TypeOf(name), package.Read(name)));
            design = root;
        }
        catch (Exception e) when (e is InvalidDataException or XmlException)
        {
            // One that can not be read is not shown, as in other documents.
        }
    }

    /// <summary>The shape it is printed as, with its document in the place of the design.</summary>
    /// <param name="place">The address of the document.</param>
    /// <param name="style">The style it has, instead of its own.</param>
    public XElement Framed(string place, string style)
    {
        var made = new XElement(frame);
        made.SetAttributeValue(OdfNs.Draw + "style-name", style);
        made.SetAttributeValue(OdfNs.Draw + "text-style-name", null);
        made.Elements(OdfNs.Draw + "image").Remove();
        made.Elements().First(IsObject).ReplaceWith(new XElement(OdfNs.Draw + "object", new XAttribute(OdfNs.XLink + "href", place), new XAttribute(OdfNs.XLink + "type", "simple"),
            new XAttribute(OdfNs.XLink + "show", "embed"), new XAttribute(OdfNs.XLink + "actuate", "onLoad")));
        return made;
    }

    /// <summary>The content of its document with a row in its table for each it is given.</summary>
    /// <param name="rows">Its rows; null for one that has its numbers with it.</param>
    /// <returns>Null for a chart that is missing or damaged.</returns>
    public XElement? Filled(DatabaseRows? rows, Culture culture)
    {
        if (design == null)
            return null;
        var made = new XElement(design);
        var body = made.Element(OdfNs.Office + "body")!.Elements().First();
        var chart = body.Element(OdfNs.Chart + "chart")!;
        if (rows == null)
            return made;
        foreach (var section in chart.Elements().Where(e => e.Name.Namespace == Rpt).ToList())
            section.ReplaceWith(section.Elements(OdfNs.Table + "table"));
        body.ReplaceWith(new XElement(OdfNs.Office + "chart", chart));
        chart = made.Element(OdfNs.Office + "body")!.Element(OdfNs.Office + "chart")!.Element(OdfNs.Chart + "chart")!;
        var table = chart.Element(OdfNs.Table + "table");
        // What the designer noted beside its cells is nothing of the chart's.
        table?.Descendants(OdfNs.Draw + "g").Remove();
        if (table?.Descendants(OdfNs.Table + "table-row").FirstOrDefault(r => r.Descendants(Rpt + "formatted-text").Any()) is { } pattern)
        {
            var names = Column(chart.Descendants(OdfNs.Chart + "categories").FirstOrDefault());
            var fields = pattern.Elements().Where(c => c.Name == OdfNs.Table + "table-cell").Select((c, i) => (IsName: i == names || (string?)c.Attribute(OdfNs.Office + "value-type") == "string" && i > 0,
                Formula: OdfReportFormula.Parse((string?)c.Descendants(Rpt + "formatted-text").FirstOrDefault()?.Attribute(Rpt + "formula")))).ToList();
            object?[] row = [];
            var state = new OdfReportState { Culture = culture, Field = name => rows.Find(name) is >= 0 and var column ? row[column] : null };
            var lines = new List<XElement>(rows.Rows.Count);
            foreach (var next in rows.Rows)
            {
                row = [.. next];
                lines.Add(new XElement(OdfNs.Table + "table-row", fields.Select(f => Cell(f.Formula?.Value(state), f.IsName, culture))));
            }
            pattern.ReplaceWith(lines);
        }
        // Where nobody set the size of the plot it was that for the rows of the designer: its names and numbers take what room they need now.
        if (chart.Element(OdfNs.Chart + "plot-area") is { } plot && made.Element(OdfNs.Office + "automatic-styles")?.Elements(OdfNs.Style + "style")
            .FirstOrDefault(s => (string?)s.Attribute(OdfNs.Style + "name") == (string?)plot.Attribute(OdfNs.Chart + "style-name"))?.Element(OdfNs.Style + "chart-properties")?.Attribute(OdfNs.Chart + "auto-size")?.Value == "true")
            plot.Elements().Where(e => e.Name.LocalName == "coordinate-region").Remove();
        // The ranges end with the rows there are.
        var last = "$" + (Math.Max(rows.Rows.Count, 1) + 1).ToString(CultureInfo.InvariantCulture);
        foreach (var range in chart.Descendants().Attributes().Where(a => a.Value.EndsWith(Open, StringComparison.Ordinal) && a.Name.LocalName.EndsWith("address", StringComparison.Ordinal)))
            range.Value = range.Value[..^Open.Length] + last;
        return made;
    }

    /// <summary>The column of the chart's table a range names first; -1 for none.</summary>
    static int Column(XElement? names) => Xlsx.Ods.OdsReader.Addresses((string?)names?.Attribute(OdfNs.Table + "cell-range-address")) is [var first, ..] ? first.Range.Column : -1;

    static XElement Cell(object? value, bool isName, Culture culture)
    {
        var made = new XElement(OdfNs.Table + "table-cell");
        void Say(string type, string? number, string text)
        {
            made.Add(new XAttribute(OdfNs.Office + "value-type", type), number != null ? new XAttribute(OdfNs.Office + "value", number) : null, new XElement(OdfNs.Text + "p", text));
        }
        if (isName)
            Say("string", null, Name(value, culture));
        else if (value is null or string or byte[] || OdfReportValues.Number(value) is var number && !double.IsFinite(number))
            Say("float", "NaN", "NaN");
        else
            Say("float", number.ToString("R", CultureInfo.InvariantCulture), number.ToString("R", CultureInfo.InvariantCulture));
        return made;
    }

    /// <summary>A value as the name of a point: a number, a day or a time as the language writes it. LibreOffice shows all of them as days (measured), so that numbers are none there.</summary>
    static string Name(object? value, Culture culture) => value switch
    {
        null or byte[] => "",
        string text => text,
        bool logical => logical ? culture.TrueText : culture.FalseText,
        DateTime { TimeOfDay.Ticks: 0 } => OdfReportValues.Shown(value, NumberFormat.BuiltIn(14, culture), culture).Text,
        DateTime => OdfReportValues.Shown(value, NumberFormat.BuiltIn(22, culture), culture).Text,
        TimeSpan => OdfReportValues.Shown(value, NumberFormat.BuiltIn(21, culture), culture).Text,
        _ => OdfReportValues.Shown(value, NumberFormat.General, culture).Text,
    };
}
