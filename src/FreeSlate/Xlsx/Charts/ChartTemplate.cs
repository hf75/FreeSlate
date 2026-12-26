using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;
using static FreeSlate.Xlsx.Charts.ChartXml;

namespace FreeSlate.Xlsx;

/// <summary>
/// The kinds, looks and settings of a chart without what it shows, for other charts to take over (<see cref="Chart.Apply"/>): what Excel, PowerPoint and Word keep in
/// files that end in .crtx.
/// </summary>
public sealed class ChartTemplate
{
    const string Place = "/chart/chart.xml", Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/", OverrideType = "application/vnd.openxmlformats-officedocument.themeOverride+xml";

    readonly byte[] file;

    ChartTemplate(byte[] file, ChartKind kind) => (this.file, Kind) = (file, kind);

    /// <summary>The kind charts get from it; <see cref="ChartKind.Other"/> for a combination of several.</summary>
    public ChartKind Kind { get; }

    /// <summary>Reads a file with a template.</summary>
    /// <exception cref="InvalidDataException">The file is none, or holds no chart.</exception>
    public static ChartTemplate Open(byte[] file)
    {
        ArgumentNullException.ThrowIfNull(file);
        using var package = OpcPackage.Open(file);
        var kinds = GroupsOf(package.ReadXml(PartIn(package)).Root!).Select(g => KindOf(g)).Distinct().ToList();
        return new([.. file], kinds is [var only] ? only : ChartKind.Other);
    }

    /// <summary>The file, as it is written to a disk.</summary>
    public byte[] ToArray() => [.. file];

    internal static IEnumerable<XElement> GroupsOf(XElement root) => root.Element(C + "chart")?.Element(C + "plotArea")?.Elements().Where(e => Groups.Contains(e.Name.LocalName)) ?? [];

    static string PartIn(OpcPackage package) => package.FirstRelationship("/", "officeDocument") is { External: false } main && package.Exists(main.Target)
        && package.ReadXml(main.Target).Root is { } root && root.Name == C + "chartSpace" && GroupsOf(root).Any() ? main.Target : throw new InvalidDataException("The file holds no template of a chart.");

    internal static ChartTemplate Of(Chart chart)
    {
        if (chart.Extended)
            throw new InvalidOperationException($"A chart of the kind {chart.Kind} makes no template.");
        var book = chart.Sheet.Workbook;
        var root = new XElement(chart.Root);
        Empty(root, book.Culture);
        using var made = new MemoryStream();
        using (var zip = new ZipArchive(made, ZipArchiveMode.Create, true))
        {
            Write("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"" + Place + "\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/></Types>");
            Write("_rels/.rels", $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Relations}officeDocument\" Target=\"chart/chart.xml\"/></Relationships>");
            Write(Place[1..], "<a/>");

            void Write(string name, string text)
            {
                using var entry = zip.CreateEntry(name).Open();
                entry.Write(Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" + text));
            }
        }
        using var package = OpcPackage.Open(made.ToArray());
        SheetParts.TakeRelated(book.Package, chart.Part, package, new(StringComparer.OrdinalIgnoreCase) { [chart.Part] = Place });
        // Data that lies inside the file, as that of a chart of another program, does not come along.
        foreach (var data in package.Relationships(Place).Where(r => r.Is("package") || r.Is("oleObject")).ToList())
            SheetParts.Remove(package, Place, data);
        if (package.FirstRelationship(Place, "themeOverride") == null && book.ThemeOverride() is { } colors)
        {
            // Its colors stay what they are in workbooks of other themes.
            SheetParts.Add(package, Place, "/chart/theme/themeOverride1.xml", Encoding.UTF8.GetBytes(colors.ToString(SaveOptions.DisableFormatting)), Relations + "themeOverride", OverrideType);
            Put(root, new XElement(C + "clrMapOvr", new[] { "bg1=lt1", "tx1=dk1", "bg2=lt2", "tx2=dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink" }
                .Select(n => n.Split('=')).Select(n => new XAttribute(n[0], n[^1]))), Space);
        }
        package.Replace(Place, PackageParts.Bytes(new XDocument(root)));
        using var saved = new MemoryStream();
        package.Save(saved);
        return new(saved.ToArray(), chart.Kind);
    }

    /// <summary>Takes away what a chart shows and leaves the places for it, as Excel does.</summary>
    static void Empty(XElement root, Culture culture)
    {
        foreach (var series in root.Descendants(C + "ser").ToList())
        {
            foreach (var (name, inside) in new[] { ("tx", "strRef"), ("cat", "strRef"), ("xVal", "strRef"), ("val", "numRef"), ("yVal", "numRef"), ("bubbleSize", "numRef") })
            {
                if (series.Element(C + name) is { } data)
                    data.ReplaceNodes(new XElement(C + inside));
            }
        }
        // Cells that labels take their words from, and series and categories that are left out.
        root.Descendants(C + "ext").Where(e => e.Elements().Any(x => x.Name.LocalName is "datalabelsRange" or "categoryFilterExceptions" || x.Name.LocalName.StartsWith("filtered", StringComparison.Ordinal))).Remove();
        foreach (var title in root.Descendants(C + "title").ToList())
            Put(title, Chart.TextFor(title, culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Titel" : "Title"), Title);
        foreach (var name in new[] { "externalData", "pivotSource", "printSettings", "protection" })
            root.Elements(C + name).Remove();
        root.Element(C + "chart")?.Elements(C + "pivotFmts").Remove();
    }

    /// <summary>Puts the template in the place of what a chart is, with its parts beside it: the chart's element and its relationships.</summary>
    internal void Lay(Chart chart, XElement root)
    {
        using var package = OpcPackage.Open(file);
        var (from, book, part) = (PartIn(package), chart.Sheet.Workbook, chart.Part);
        var own = book.Package.FirstRelationship(part, "chartUserShapes")?.Target;
        foreach (var had in book.Package.Relationships(part).Where(r => !r.External && !r.Is("chartUserShapes")).ToList())
            SheetParts.Remove(book.Package, part, had);
        var template = package.ReadXml(from).Root!;
        // What somebody drew over the chart stays, what lay over the one the template was made of does not come.
        template.Elements(C + "userShapes").Remove();
        template.Elements(C + "printSettings").Remove();
        foreach (var drawn in package.Relationships(from).Where(r => r.Is("chartUserShapes")).ToList())
            SheetParts.Remove(package, from, drawn);
        SheetParts.TakeRelated(package, from, book.Package, new(StringComparer.OrdinalIgnoreCase) { [from] = part });
        var kept = root.Elements(C + "printSettings").Select(e => new XElement(e)).ToList();
        root.ReplaceAttributes(template.Attributes());
        root.ReplaceNodes(template.Nodes());
        foreach (var setting in kept)
            Put(root, setting, Space);
        if (own != null)
            Put(root, new XElement(C + "userShapes", new XAttribute((XNamespace)Relations.TrimEnd('/') + "id", SheetParts.Relate(book.Package, part, own, Relations + "chartUserShapes"))), Space);
    }
}

public sealed partial class Chart
{
    /// <summary>Adds a series of another chart, or of this one: its cells and its name and, where they are wanted, its kind and its looks.</summary>
    /// <exception cref="InvalidOperationException">The series cannot stand with those of this chart.</exception>
    public ChartSeries AddCopy(ChartSeries series, bool looks = true)
    {
        ArgumentNullException.ThrowIfNull(series);
        var source = series.Source;
        if (Extended || series.Extended)
            return AddSeries(source.Values, source.Name is { } name ? "=" + name : series.IsNamed ? series.Name : null, source.Categories, source.Sizes);
        var made = AddSeries();
        if (looks && series.Kind != ChartKind.Other)
            made.Kind = series.Kind;
        var (from, own) = (new XElement(series.Element), made.Element);
        Change(() =>
        {
            Show(own, made.Group.Name.LocalName, from);
            if (!looks || made.Group.Name != series.Group.Name)
                return;
            foreach (var piece in from.Elements().Where(e => e.Name.LocalName is not ("idx" or "order" or "tx" or "cat" or "val" or "xVal" or "yVal" or "bubbleSize" or "extLst")).GroupBy(e => e.Name).ToList())
            {
                Put(own, new XElement(piece.First()), ChartXml.Series);
                own.Element(piece.Key)!.AddAfterSelf(piece.Skip(1).Select(e => new XElement(e)));
            }
        }, true);
        return made;
    }

    /// <summary>What other charts can take over of this one: its kinds, its looks, its settings, without what it shows.</summary>
    /// <exception cref="InvalidOperationException">The chart is of one of the newer kinds, which make no templates.</exception>
    public ChartTemplate ToTemplate() => ChartTemplate.Of(this);

    /// <summary>
    /// Takes over the kinds, looks and settings of another chart, as Excel applies a template: the series keep their cells and names, each gets what the one in its place has
    /// there, and those beyond the last get the kind of the first and the looks of their place. The title keeps the words of the chart's own where the template has one, those of axes
    /// do not. A chart without series gets those of the template, for the cells it is given (measured).
    /// </summary>
    /// <exception cref="InvalidOperationException">The chart cannot show its series so.</exception>
    public void Apply(ChartTemplate template)
    {
        ArgumentNullException.ThrowIfNull(template);
        var pivot = PivotTable;
        if (pivot != null)
            Pivot.ModelCharts.Check(template.Kind);
        if (Extended)
            Kind = ChartKind.Column;
        var hidden = AllSeries.Where(s => s.Filtered).Select(s => s.Index).ToHashSet();
        foreach (var series in AllSeries.Where(s => s.Filtered).ToList())
            series.Filtered = false;
        var had = Series.Select(s => (s.Source, Element: new XElement(s.Element))).ToList();
        ChartMarkup.Check(template.Kind == ChartKind.Other ? ChartKind.Column : template.Kind, had.Count);
        var title = TitleOf(Body);

        var before = styling;
        styling = true;
        try
        {
            Change(() =>
            {
                template.Lay(this, Root);
                // The places for cells that the template leaves.
                Root.Descendants().Where(e => e.Name.LocalName is "strRef" or "numRef" && e.Element(C + "f") == null).Select(e => e.Parent!).Where(e => e.Parent!.Name == C + "ser").ToList().ForEach(e => e.Remove());
                var made = Series;
                for (var i = 0; i < had.Count; i++)
                {
                    if (i < made.Count)
                    {
                        Show(made[i].Element, made[i].Group.Name.LocalName, had[i].Element);
                        continue;
                    }
                    var group = Plot.Elements().First(e => ChartXml.Groups.Contains(e.Name.LocalName));
                    var points = ChartSource.Of(Sheet, [had[i].Source]).Points;
                    var more = ChartMarkup.Parse(ChartMarkup.Series(ChartXml.KindOf(group), had[i].Source, i, points));
                    // Beyond the template's series the looks are those a series has by itself.
                    more.Elements(C + "spPr").Remove();
                    more.Elements(C + "marker").Remove();
                    if (group.Elements(C + "ser").FirstOrDefault() is { } first)
                    {
                        // Whether lines and points have signs, a line and curves is part of their kind.
                        if (Val(first.Element(C + "marker"), "symbol") == "none")
                            Put(more, new XElement(C + "marker", new XElement(C + "symbol", new XAttribute("val", "none"))), ChartXml.Series);
                        if (group.Name.LocalName == "scatterChart" && first.Element(C + "spPr")?.Element(A + "ln") is { } line && line.Element(A + "noFill") != null)
                            Put(more, new XElement(C + "spPr", new XElement(A + "ln", line.Attribute("w"), new XElement(A + "noFill"))), ChartXml.Series);
                        if (first.Element(C + "smooth") is { } smooth)
                            Put(more, new XElement(smooth), ChartXml.Series);
                    }
                    Show(more, group.Name.LocalName, had[i].Element);
                    if (group.Elements(C + "ser").LastOrDefault() is { } last)
                        last.AddAfterSelf(more);
                    else
                        Put(group, more, Group);
                }
                for (var i = had.Count; i < made.Count && had.Count > 0; i++)
                    ChartKinds.Remove(this, made[i].Element);
                var place = 0;
                foreach (var series in Series)
                {
                    Set(series.Element, "idx", place.ToString(CultureInfo.InvariantCulture), ChartXml.Series);
                    Set(series.Element, "order", place++.ToString(CultureInfo.InvariantCulture), ChartXml.Series);
                }
                if (title != null && Body.Element(C + "title") != null)
                    SetTitle(Body, title, null, ChartXml.Body, () => throw new InvalidOperationException());
            }, true);
        }
        finally
        {
            styling = before;
        }
        foreach (var series in AllSeries.Where((_, i) => hidden.Contains(i)).ToList())
            series.Filtered = true;
        if (pivot is { OnSheet: false })
            Pivot.SheetlessCharts.Follow(pivot);
    }

    // The cells of a series under the names its group has for them: of points they are x and y values.
    static void Show(XElement series, string group, XElement from)
    {
        var points = group is "scatterChart" or "bubbleChart";
        Take("tx", "tx", "tx");
        Take(points ? "xVal" : "cat", "cat", "xVal");
        Take(points ? "yVal" : "val", "val", "yVal");
        if (group == "bubbleChart")
            Take("bubbleSize", "bubbleSize", "bubbleSize");
        series.Elements(points ? C + "cat" : C + "xVal").Remove();
        series.Elements(points ? C + "val" : C + "yVal").Remove();

        void Take(string name, string one, string other)
        {
            series.Elements(C + name).Remove();
            if ((from.Element(C + one) ?? from.Element(C + other)) is { } data)
                Put(series, new XElement(C + name, data.Nodes()), ChartXml.Series);
            else if (name == "bubbleSize")
                Put(series, new XElement(C + name, new XElement(C + "numLit", new XElement(C + "ptCount", new XAttribute("val", 1)), new XElement(C + "pt", new XAttribute("idx", 0), new XElement(C + "v", 1)))), ChartXml.Series);
        }
    }
}
