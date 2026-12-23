using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Charts;

using static ExtendedXml;

/// <summary>Charts of the newer kinds put on a sheet, changed and turned into others (measured, questions/make/37-newer-charts).</summary>
static class ExtendedCharts
{
    static string Int(int value) => value.ToString(CultureInfo.InvariantCulture);

    /// <summary>
    /// Puts the parts of a new chart into the package: its own, and beside it those of its style and its colors, without
    /// which Excel does not open the workbook. The relationship by which the drawing names it.
    /// </summary>
    public static string Add(Workbook book, string drawing, ChartKind kind, XDocument document)
    {
        var package = book.Package;
        var part = SheetParts.Free(package, "/xl/charts/chartEx", ".xml");
        var relationship = SheetParts.Add(package, drawing, part, PackageParts.Bytes(document), ExtendedMarkup.RelationshipType, ExtendedMarkup.ContentType);
        SheetParts.Add(package, part, SheetParts.Free(package, "/xl/charts/style", ".xml"), Encoding.UTF8.GetBytes(ExtendedMarkup.Style(kind)), ExtendedMarkup.StyleRelationship, ExtendedMarkup.StyleContentType);
        SheetParts.Add(package, part, SheetParts.Free(package, "/xl/charts/colors", ".xml"), Encoding.UTF8.GetBytes(ExtendedMarkup.Colors()), ExtendedMarkup.ColorsRelationship, ExtendedMarkup.ColorsContentType);
        return relationship;
    }

    /// <summary>The whole part of a new chart of cells.</summary>
    public static XDocument Make(Worksheet sheet, ChartKind kind, ChartSource source) =>
        ExtendedMarkup.Chart(kind, source, ExtendedNames.Giver(sheet.Workbook, kind, null), r => ChartValues.Shown(sheet, r) ?? "", sheet.Workbook.Culture);

    /// <summary>Gives the references a chart takes in their names.</summary>
    static Func<string, string> Names(Chart chart) => ExtendedNames.Giver(chart.Sheet.Workbook, KindOf(chart.Region), chart.Root);

    // --- Titles ---------------------------------------------------------------------------------------------------------

    /// <summary>Gives a chart or an axis a title: a text, a cell's, or none; one it has keeps its look.</summary>
    public static void SetTitle(Chart chart, XElement parent, string? text, string? reference, string[] order, string made)
    {
        if (text == null && reference == null)
        {
            parent.Elements(Cx + "title").Remove();
            return;
        }
        if (parent.Element(Cx + "title") is not { } title)
        {
            title = Parse(made);
            Put(parent, title, order);
        }
        SetText(chart, title, text, reference);
    }

    static readonly XNamespace A = ChartMarkup.A;

    /// <summary>Gives a title, or a series, a text or the cell to take it from. Letters written out beside the text say the new one.</summary>
    static void SetText(Chart chart, XElement element, string? text, string? reference)
    {
        var name = reference == null ? null : Names(chart)(reference);
        var said = text ?? ChartValues.Shown(chart.Sheet, reference!) ?? "";
        // The letters of a text of several looks give theirs, the first ones', to the new one.
        if (element.Element(Cx + "tx")?.Element(Cx + "rich") is { } rich && element.Element(Cx + "txPr") == null)
            Put(element, new XElement(Cx + "txPr", rich.Elements()), element.Name.LocalName == "series" ? Series : Title);
        Put(element, Text(said, name), element.Name.LocalName == "series" ? Series : Title);
        if (element.Element(Cx + "txPr") is not { } looks || looks.Descendants(A + "r").FirstOrDefault() is not { } run)
            return;
        looks.Elements(A + "p").Skip(1).Remove();
        run.Parent!.Elements().Where(e => e != run && e.Name.LocalName is "r" or "br" or "fld").ToList().ForEach(e => e.Remove());
        if (run.Element(A + "t") is { } letters)
            letters.Value = said;
    }

    public static void SetName(Chart chart, XElement series, string? text, string? reference)
    {
        if (text == null && reference == null)
            series.Elements(Cx + "tx").Remove();
        else
            SetText(chart, series, text, reference);
        if (reference != null && KindOf(chart.Region) == ChartKind.RegionMap && DimensionOf(DataOf(series), false) is { } values)
            Put(values, new XElement(Cx + "nf", Names(chart)(reference)), Dimension);
    }

    /// <summary>The cell a title is taken from, with an equals sign; null for a text of its own.</summary>
    public static string? FormulaOf(Chart chart, XElement? title) => ExtendedNames.Resolve(chart.Sheet.Workbook, ExtendedXml.FormulaOf(title)) is { } formula ? "=" + formula : null;

    /// <summary>Where the legend stands: a legend at the right that begins at the top is the one in the corner.</summary>
    public static LegendPosition? Legend(XElement body) => body.Element(Cx + "legend") is not { } legend ? null
        : (string?)legend.Attribute("pos") switch { "l" => LegendPosition.Left, "t" => LegendPosition.Top, "b" => LegendPosition.Bottom, _ => (string?)legend.Attribute("align") == "min" ? LegendPosition.TopRight : LegendPosition.Right };

    public static void SetLegend(XElement body, LegendPosition? value)
    {
        if (value is not { } position)
        {
            body.Elements(Cx + "legend").Remove();
            return;
        }
        var made = body.Element(Cx + "legend") == null;
        var legend = SheetSections.Child(body, "legend", Body);
        legend.SetAttributeValue("pos", position switch { LegendPosition.Left => "l", LegendPosition.Top => "t", LegendPosition.Bottom => "b", _ => "r" });
        legend.SetAttributeValue("align", position == LegendPosition.TopRight ? "min" : "ctr");
        if (made)
            legend.SetAttributeValue("overlay", "0");
    }

    // --- Series ---------------------------------------------------------------------------------------------------------

    /// <summary>The cells of a series' values or categories.</summary>
    public static string? ReferenceOf(Chart chart, XElement series, bool categories) =>
        ExtendedNames.Resolve(chart.Sheet.Workbook, DimensionOf(DataOf(series), categories)?.Element(Cx + "f")?.Value);

    /// <summary>What a series is made of, to make it anew in another kind.</summary>
    public static SeriesSource SourceOf(Chart chart, XElement series, int index)
    {
        var (values, places) = (ReferenceOf(chart, series, false) ?? "", ReferenceOf(chart, series, true));
        var data = DataOf(series);
        return new SeriesSource(values, null, places, null, places == null ? CategoryKind.Texts : ChartSource.KindOf(chart.Sheet, places), index)
        {
            CategoryName = ExtendedNames.Resolve(chart.Sheet.Workbook, DimensionOf(data, true)?.Element(Cx + "nf")?.Value), Words = DimensionOf(data, false)?.Name.LocalName == "strDim",
        };
    }

    /// <summary>A point of a series, made at its place in their order.</summary>
    public static XElement Point(XElement series, int index)
    {
        var made = new XElement(Cx + "dataPt", new XAttribute("idx", Int(index)));
        if (series.Elements(Cx + "dataPt").LastOrDefault(p => Number(p, "idx") < index) is { } before)
            before.AddAfterSelf(made);
        else if (series.Elements(Cx + "dataPt").FirstOrDefault() is { } after)
            after.AddBeforeSelf(made);
        else
            Put(series, made, Series);
        return made;
    }

    /// <summary>What the labels of a series say; null for none.</summary>
    public static DataLabels? Labels(XElement series)
    {
        if (series.Element(Cx + "dataLabels") is not { } labels)
            return null;
        var said = labels.Element(Cx + "visibility");
        var shown = new DataLabels
        {
            Value = SheetSections.Flag(said, "value", false), Category = SheetSections.Flag(said, "categoryName", false), Series = SheetSections.Flag(said, "seriesName", false), Separator = labels.Element(Cx + "separator")?.Value,
            Position = (DataLabelPosition)Math.Max(0, Array.IndexOf(ChartSeries.Places, (string?)labels.Attribute("pos"))),
            NumberFormat = labels.Element(Cx + "numFmt") is { } format && !SheetSections.Flag(format, "sourceLinked", false) ? (string?)format.Attribute("formatCode") : null,
        };
        return shown.Value || shown.Category || shown.Series ? shown : null;
    }

    /// <summary>Gives the points of a series labels, or none. A share, a size of bubbles and the sign of the legend is nothing the newer kinds show.</summary>
    public static void SetLabels(Chart chart, XElement series, DataLabels? labels)
    {
        var kind = KindOf(chart.Region);
        // Every kind takes every other place (measured).
        if (labels is { Position: DataLabelPosition.BestFit })
            throw new InvalidOperationException($"The labels of a chart of the kind {kind} cannot stand there.");
        if (labels is { } more && (more.Percent || more.BubbleSize || more.LegendKey))
            throw new InvalidOperationException($"The labels of a chart of the kind {kind} show names and values alone.");
        chart.Change(() =>
        {
            if (labels is not { } said || !(said.Value || said.Category || said.Series))
            {
                series.Elements(Cx + "dataLabels").Remove();
                return;
            }
            var made = SheetSections.Child(series, "dataLabels", Series);
            made.SetAttributeValue("pos", said.Position == DataLabelPosition.Automatic ? ExtendedMarkup.LabelPlace(kind) : ChartSeries.Places[(int)said.Position]);
            if (said.NumberFormat is { } code)
                Put(made, new XElement(Cx + "numFmt", new XAttribute("formatCode", code), new XAttribute("sourceLinked", "0")), ExtendedXml.Labels);
            else
                made.Elements(Cx + "numFmt").Remove();
            var visibility = SheetSections.Child(made, "visibility", ExtendedXml.Labels);
            foreach (var (name, shown) in new[] { ("seriesName", said.Series), ("categoryName", said.Category), ("value", said.Value) })
                visibility.SetAttributeValue(name, shown ? "1" : "0");
            made.Elements(Cx + "separator").Remove();
            if (said.Separator is { } between)
                Put(made, new XElement(Cx + "separator", between), ExtendedXml.Labels);
        });
    }

    /// <summary>Gives the chart other cells to show: the series it has keep their looks, more are added, those left over go.</summary>
    public static void SetData(Chart chart, ChartSource source)
    {
        var region = chart.Region!;
        var kind = KindOf(region);
        for (var i = 0; i < source.Series.Count; i++)
        {
            var from = source.Series[i];
            if (SeriesOf(region).ElementAtOrDefault(i) is not { } series)
            {
                AddSeries(chart, from, null);
                continue;
            }
            var data = OwnData(series);
            data.ReplaceNodes(Parse(ExtendedMarkup.Data(kind, from, 0, Names(chart))).Nodes());
            SetName(chart, series, null, from.Name);
        }
        foreach (var left in SeriesOf(region).Skip(source.Series.Count).ToList())
            Remove(chart, left);
    }


    /// <summary>The data of a series, one of its own where it shared some with another.</summary>
    static XElement OwnData(XElement series)
    {
        var data = DataOf(series) ?? throw new InvalidOperationException("The series has no data.");
        var space = data.Parent!;
        var shared = series.Document!.Descendants(Cx + "dataId").Count(d => (string?)d.Attribute("val") == (string?)data.Attribute("id")) > 1;
        if (!shared)
            return data;
        var own = new XElement(data);
        var id = space.Elements(Cx + "data").Select(d => (int)(Number(d, "id") ?? 0)).DefaultIfEmpty(-1).Max() + 1;
        own.SetAttributeValue("id", Int(id));
        space.Elements(Cx + "data").Last().AddAfterSelf(own);
        series.Element(Cx + "dataId")!.SetAttributeValue("val", Int(id));
        return own;
    }

    /// <summary>Gives a series other cells for its values or its categories; categories of none go.</summary>
    public static void Refer(Chart chart, XElement series, string? reference, bool categories)
    {
        var data = OwnData(series);
        var had = DimensionOf(data, categories);
        if (reference == null)
        {
            had?.Remove();
            return;
        }
        var kind = KindOf(chart.Region);
        var fresh = Parse($"<cx:f{ExtendedMarkup.Along(reference)}>{ChartMarkup.Escape(Names(chart)(reference))}</cx:f>");
        if (had == null)
        {
            had = new XElement(Cx + (categories ? "strDim" : "numDim"), new XAttribute("type", categories ? "cat" : ValueType(kind)));
            // The categories stand before the values.
            if (categories)
                data.AddFirst(had);
            else if (data.Element(Cx + "strDim") is { } names)
                names.AddAfterSelf(had);
            else
                data.AddFirst(had);
        }
        had.Elements(Cx + "lvl").Remove();
        Put(had, fresh, Dimension);
    }

    /// <summary>Adds a series of the kind of the last one, laid out as that.</summary>
    public static XElement AddSeries(Chart chart, SeriesSource source, string? name)
    {
        var region = chart.Region ?? throw new InvalidOperationException("The chart has no plot area to add a series to.");
        var kind = KindOf(region);
        var book = chart.Sheet.Workbook;
        var space = chart.Root.Element(Cx + "chartData")!;
        var last = SeriesOf(region).LastOrDefault();
        var all = region.Elements(Cx + "series").ToList();
        // Several series say their numbers.
        var index = all.Select(IndexOf).DefaultIfEmpty(-1).Max() + 1;
        var id = space.Elements(Cx + "data").Select(d => (int)(Number(d, "id") ?? 0)).DefaultIfEmpty(-1).Max() + 1;
        var names = Names(chart);
        space.Add(Parse(ExtendedMarkup.Data(kind, source, id, names)));
        var made = XElement.Parse($"<r xmlns:cx=\"{Namespace}\">{ExtendedMarkup.Series(kind, source, index, id, all.Count == 0, names, r => ChartValues.Shown(chart.Sheet, r) ?? "", book.Culture)}</r>").Elements().ToList();
        foreach (var piece in made)
            piece.Remove();
        if (last != null)
        {
            if (!ExtendedMarkup.ShowsAll(kind))
                all.ForEach(s => s.SetAttributeValue("formatIdx", Int(IndexOf(s))));
            foreach (var piece in new[] { "dataLabels", "layoutPr" })
            {
                made[0].Elements(Cx + piece).Remove();
                if (last.Element(Cx + piece) is { } like)
                    Put(made[0], new XElement(like), Series);
            }
            // A total is one of the points of its own series.
            made[0].Element(Cx + "layoutPr")?.Element(Cx + "subtotals")?.RemoveNodes();
        }
        // One without any other shows itself.
        if (!SeriesOf(region).Any(s => !SheetSections.Flag(s, "hidden", false)))
            made[0].SetAttributeValue("hidden", null);
        if (all.Count > 0)
            all[^1].AddAfterSelf(made);
        else if (region.Element(Cx + "plotSurface") is { } surface)
            surface.AddAfterSelf(made);
        else
            region.AddFirst(made);
        if (name != null)
            SetName(chart, made[0], name, null);
        Renumber(region);
        return made[0];
    }

    /// <summary>
    /// Takes a series out of its chart with its data. Those left keep their numbers, and with them their colors; where the only
    /// one shown goes, the next one shows.
    /// </summary>
    public static void Remove(Chart chart, XElement series) => Remove(chart.Region!, series);

    static void Remove(XElement region, XElement series)
    {
        Drop(region, series);
        if (!ExtendedMarkup.ShowsAll(KindOf(region)) && SeriesOf(region).ToList() is [var next, ..] left && left.TrueForAll(s => SheetSections.Flag(s, "hidden", false)))
            next.SetAttributeValue("hidden", null);
    }

    static void Drop(XElement region, XElement series)
    {
        foreach (var one in region.Elements(Cx + "series").ToList())
            one.SetAttributeValue("formatIdx", Int(IndexOf(one)));
        var place = region.Elements(Cx + "series").ToList().IndexOf(series);
        region.Elements(Cx + "series").Where(s => IsParetoLine(s) && Number(s, "ownerIdx") == place).Remove();
        var data = DataOf(series);
        series.Remove();
        if (data != null && !data.Document!.Descendants(Cx + "dataId").Any(d => (string?)d.Attribute("val") == (string?)data.Attribute("id")))
            data.Remove();
        if (!region.Elements(Cx + "series").Any())
        {
            // A chart without any series has no data and no axes, but still its title and its legend (measured).
            region.Parent!.Elements(Cx + "axis").Remove();
            region.Document!.Root!.Elements(Cx + "chartData").Remove();
            return;
        }
        Renumber(region);
    }

    static bool Lost(Workbook book, string? formula) =>
        ExtendedNames.Resolve(book, formula) is { } reference && ChartValues.Split(reference.Trim('(', ')')).All(r => r.Contains("#REF!", StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// What an edit of cells leaves of the charts whose cells it took (measured): a series whose values went goes itself, and
    /// with it a line of sums on it; the others keep their numbers, and where the one shown went, the next one shows. Categories
    /// and names of no cells any more stay as Sheet1!#REF!, the name with an empty text.
    /// </summary>
    public static void Settle(Workbook book) => Each(book, root =>
    {
        if (root.Element(Cx + "chart")?.Element(Cx + "plotArea")?.Element(Cx + "plotAreaRegion") is not { } region)
            return false;
        var changed = false;
        foreach (var series in SeriesOf(region).Where(s => Lost(book, DimensionOf(DataOf(s), false)?.Element(Cx + "f")?.Value)).ToList())
        {
            Remove(region, series);
            changed = true;
        }
        foreach (var text in root.Descendants(Cx + "txData").Where(d => d.Element(Cx + "v") is { Value.Length: > 0 } && Lost(book, d.Element(Cx + "f")?.Value)))
        {
            text.Element(Cx + "v")!.Value = "";
            changed = true;
        }
        return changed;
    });

    /// <summary>
    /// What a sheet that goes leaves of the charts of its cells on other sheets (measured): the series stay with what they are
    /// called, but without any references, and with values of no points.
    /// </summary>
    public static void Unhook(Workbook book, Worksheet sheet) => Each(book, root =>
    {
        bool Of(string? formula) => ExtendedNames.Resolve(book, formula) is { } reference
            && ChartValues.Split(reference.Trim('(', ')')).All(r => string.Equals(ChartValues.SheetOf(r).Sheet, sheet.Name, StringComparison.OrdinalIgnoreCase));

        var lost = root.Descendants().Where(e => (e.Name == Cx + "f" || e.Name == Cx + "nf") && Of(e.Value)).ToList();
        foreach (var formula in lost)
        {
            var from = formula.Parent!;
            formula.Remove();
            if (from.Name.LocalName is not ("strDim" or "numDim") || formula.Name.LocalName == "nf")
                continue;
            from.Elements(Cx + "lvl").Remove();
            from.AddFirst(new XElement(Cx + "lvl", new XAttribute("ptCount", "0")));
        }
        return lost.Count > 0;
    });

    /// <summary>Has every chart of a newer kind changed by an edit; false from it leaves the part as it is.</summary>
    static void Each(Workbook book, Func<XElement, bool> change)
    {
        var any = false;
        foreach (var part in ExtendedNames.Parts(book).ToList())
        {
            if (!book.Package.ContentType(part).Contains("chartex", StringComparison.OrdinalIgnoreCase) || book.Parts.Read(part).Root is not { } root || root.Name.Namespace != Cx || !change(root))
                continue;
            book.Parts.Write(part, root.Document!);
            any = true;
        }
        if (any)
            ExtendedNames.Sweep(book);
    }

    /// <summary>Counts the data of the series through, names the owners of the lines of sums by their places, and leaves out the numbers that say no more than the place.</summary>
    static void Renumber(XElement region)
    {
        var all = region.Elements(Cx + "series").ToList();
        for (var i = 0; i < all.Count; i++)
        {
            if (IsParetoLine(all[i]) && i > 0)
                all[i].SetAttributeValue("ownerIdx", Int(i - 1));
        }
        if (region.Document?.Root?.Element(Cx + "chartData") is not { } space)
            return;
        var order = all.Select(DataOf).OfType<XElement>().Distinct().ToList();
        var ids = order.Select((data, i) => (Data: data, Old: (string?)data.Attribute("id") ?? "", New: Int(i))).ToList();
        var named = all.Select(s => s.Element(Cx + "dataId")).OfType<XElement>().ToList();
        var fresh = named.Select(d => ids.Find(i => i.Old == (string?)d.Attribute("val")).New).ToList();
        for (var i = 0; i < named.Count; i++)
        {
            if (fresh[i] is { } id)
                named[i].SetAttributeValue("val", id);
        }
        foreach (var (data, _, id) in ids)
            data.SetAttributeValue("id", id);
        var rest = space.Elements(Cx + "data").Where(d => !order.Contains(d)).ToList();
        rest.ForEach(d => d.Remove());
        foreach (var data in order)
            data.Remove();
        space.Add(order);
        // Extensions stand behind the data.
        if (space.Element(Cx + "extLst") is { } more)
        {
            more.Remove();
            space.Add(more);
        }
        var box = ExtendedMarkup.ShowsAll(KindOf(region));
        if ((all.Count == 1 || box || all.Count == 2 && IsParetoLine(all[1])) && all.Select((s, i) => IndexOf(s) == i).All(same => same))
            all.ForEach(s => s.SetAttributeValue("formatIdx", null));
    }

    /// <summary>Puts the series of a chart in another order; each keeps its number.</summary>
    public static void Order(Chart chart, List<XElement> order)
    {
        var region = chart.Region!;
        var all = region.Elements(Cx + "series").ToList();
        all.ForEach(s => s.SetAttributeValue("formatIdx", Int(IndexOf(s))));
        var lines = order.ToDictionary(s => s, s => all.Where(l => IsParetoLine(l) && Number(l, "ownerIdx") == all.IndexOf(s)).ToList());
        var before = all[0].PreviousNode;
        all.ForEach(s => s.Remove());
        var placed = order.SelectMany(s => lines[s].Prepend(s)).ToList();
        if (before != null)
            before.AddAfterSelf(placed);
        else
            region.AddFirst(placed);
        Renumber(region);
    }

    // --- Other kinds ----------------------------------------------------------------------------------------------------

    /// <summary>
    /// Gives a chart another kind, where it or the new one is a newer one. Its series keep their cells, their names, and the
    /// colors and labels of their own; the chart its title and its legend. Excel's window does so, while a program gets a kind
    /// known for long out of a newer one only, not the other way round.
    /// </summary>
    public static void Convert(Chart chart, ChartKind kind)
    {
        var (sheet, book, was) = (chart.Sheet, chart.Sheet.Workbook, chart.Kind);
        sheet.Drawable();
        var series = chart.Series;
        ChartMarkup.Check(kind, series.Count);
        if (chart.Extended && ExtendedMarkup.Is(kind))
        {
            chart.Change(() => Turn(book, chart.Root.Document!, kind), true);
            chart.Drawing.Require(ExtendedMarkup.Needs(kind));
            return;
        }
        var source = ChartSource.Of(sheet, series.Select(s => s.Source));
        var titled = chart.HasTitle;
        var (title, formula, overlay, legend) = (chart.Title, chart.TitleFormula, chart.TitleOverlay, chart.Legend);
        var axes = new[] { chart.CategoryAxis, chart.ValueAxis }.Select(a => (a?.Title, a?.TitleFormula)).ToList();
        var gap = chart.Extended ? chart.Groups[0].GapWidth : null;
        var looks = series.Select(s => (s.Name, s.NameFormula, Color: OwnColor(s), Points: OwnColors(s), s.Labels)).ToList();
        if (ExtendedMarkup.Is(kind))
            Exchange(chart, kind, Make(sheet, kind, source));
        else
        {
            var document = ChartMarkup.Chart(kind, source);
            ChartCaches.Renew(document, sheet);
            Exchange(chart, kind, document);
        }
        if (!titled)
            chart.Title = null;
        else if (formula != null)
            chart.TitleFormula = formula;
        else if (title != null)
            chart.Title = title;
        if (titled && overlay)
            chart.TitleOverlay = true;
        chart.Legend = legend;
        foreach (var (axis, (text, cell)) in new[] { chart.CategoryAxis, chart.ValueAxis }.Zip(axes))
        {
            if (axis != null && cell != null)
                axis.TitleFormula = cell;
            else if (axis != null && text != null)
                axis.Title = text;
        }
        if (gap != null && chart.Groups[0].GapWidth != null)
        {
            // Columns that stood alone in their places lie beside one another now (measured).
            chart.Groups[0].GapWidth = gap;
            chart.Change(() => chart.Groups[0].Overlap = null);
        }
        foreach (var (made, look) in chart.Series.Zip(looks))
        {
            if (look.NameFormula == null && look.Name.Length > 0)
                made.Name = look.Name;
            if (look.Color is { } color)
                made.Color = color;
            foreach (var (point, own) in look.Points)
                made.Point(point).Look.Fill = own;
            if (look.Labels is { } labels)
            {
                var said = labels with { Position = DataLabelPosition.Automatic };
                if (ExtendedMarkup.Is(kind))
                {
                    said = said with { Percent = false, BubbleSize = false, LegendKey = false, Position = made.Labels?.Position ?? DataLabelPosition.Automatic };
                    said = said.Value || said.Category || said.Series ? said : said with { Value = true };
                }
                made.Labels = said;
            }
        }
        ExtendedNames.Sweep(book);
    }

    /// <summary>The color a series was given; null for that of its place.</summary>
    static Styles.StyleColor? OwnColor(ChartSeries series) =>
        series.Color is { } color && (series.Extended || !XNode.DeepEquals(ShapeColors.Fill(color), ChartMarkup.Parse(ChartMarkup.Accent(series.Index)))) ? color : null;

    /// <summary>The colors points were given; those of a pie's slices are the ones of their places.</summary>
    static List<(int Index, Styles.StyleColor Color)> OwnColors(ChartSeries series)
    {
        var own = new List<(int, Styles.StyleColor)>();
        if (ChartMarkup.IsPie(series.Kind))
            return own;
        foreach (var point in series.Element.Elements().Where(e => e.Name.LocalName is "dPt" or "dataPt").Take(1 << 12))
        {
            var index = (int)((series.Extended ? Number(point, "idx") : ChartXml.Number(point, "idx")) ?? -1);
            if (index >= 0 && series.Point(index).Look.Fill is { } color)
                own.Add((index, color));
        }
        return own;
    }

    /// <summary>Puts a chart's new part and its frame in the place of those it has.</summary>
    public static void Exchange(Chart chart, ChartKind kind, XDocument document)
    {
        var book = chart.Sheet.Workbook;
        chart.Drawing.Exchange((part, id, name, box) => ExtendedMarkup.Is(kind)
            ? ExtendedMarkup.Frame(kind, id, name, Add(book, part, kind, document), box, book.Culture)
            : Drawings.DrawingMarkup.Chart(id, name, ChartMarkup.Add(book, part, document)));
    }

    /// <summary>
    /// Turns what a chart of a newer kind says into another of them as Excel does (measured, all fifty-six pairs): the title, the
    /// legend, the labels, the looks and the style stay, and with them the axes where both kinds have some; what tells how the
    /// old kind alone is laid out gives way to what the new one says to begin with.
    /// </summary>
    static void Turn(Workbook book, XDocument document, ChartKind kind)
    {
        var plot = document.Root!.Element(Cx + "chart")!.Element(Cx + "plotArea")!;
        var region = plot.Element(Cx + "plotAreaRegion")!;
        var had = KindOf(region);
        var names = ExtendedNames.Giver(book, kind, null);
        foreach (var formula in document.Root.Descendants().Where(e => e.Name == Cx + "f" || e.Name == Cx + "nf").ToList())
        {
            if (ExtendedNames.Resolve(book, formula.Value) is { } reference)
                formula.Value = names(reference);
        }
        foreach (var values in document.Root.Elements(Cx + "chartData").Elements(Cx + "data").Elements(Cx + "numDim"))
            values.SetAttributeValue("type", ValueType(kind));
        // The lines of sums are a Pareto chart's alone, and only there series name the axes they stand on.
        foreach (var line in region.Elements(Cx + "series").Where(IsParetoLine).ToList())
        {
            foreach (var later in line.ElementsAfterSelf(Cx + "series").Where(s => Number(s, "formatIdx") != null))
                later.SetAttributeValue("formatIdx", Int(IndexOf(later) - 1));
            line.Remove();
        }
        region.Elements(Cx + "series").Elements(Cx + "axisId").Remove();
        if (had == ChartKind.Pareto)
            plot.Elements(Cx + "axis").Where(a => (string?)a.Attribute("id") == "2").Remove();
        var series = SeriesOf(region).ToList();
        for (var i = 0; i < series.Count; i++)
        {
            var one = series[i];
            one.SetAttributeValue("layoutId", ExtendedMarkup.LayoutId(kind));
            if (ExtendedMarkup.ShowsAll(kind) != ExtendedMarkup.ShowsAll(had))
                SheetSections.Flag(one, "hidden", i > 0 && !ExtendedMarkup.ShowsAll(kind), false);
            var layout = SheetSections.Child(one, "layoutPr", Series);
            // Intervals stay from a histogram to a Pareto chart and back.
            var counts = kind is ChartKind.Histogram or ChartKind.Pareto && had is ChartKind.Histogram or ChartKind.Pareto;
            layout.Elements().Where(e => e.Name.LocalName is "statistics" or "geography" or "subtotals" || e.Name.LocalName is "aggregation" or "binning" && !counts).Remove();
            var named = DimensionOf(DataOf(one), true) != null;
            foreach (var piece in Parse($"<cx:r>{ExtendedMarkup.Layout(kind, named, book.Culture)}</cx:r>").Elements().Elements().Where(e => e.Name.LocalName is not ("visibility" or "parentLabelLayout")).ToList())
            {
                if (!(counts && piece.Name.LocalName is "aggregation" or "binning"))
                    Put(layout, new XElement(piece), Layout);
            }
            if (!layout.HasElements)
                layout.Remove();
            // Columns that count have no names to show.
            if (kind is ChartKind.Histogram or ChartKind.Pareto && one.Element(Cx + "dataLabels")?.Element(Cx + "visibility") is { } shown && SheetSections.Flag(shown, "categoryName", false))
            {
                shown.SetAttributeValue("categoryName", "0");
                shown.SetAttributeValue("value", "1");
            }
        }
        // The axes. A kind without any gives the next one bare ones, that of the values first.
        var (places, sizes) = kind switch { ChartKind.Treemap or ChartKind.Sunburst or ChartKind.RegionMap => (false, false), ChartKind.Funnel => (true, false), _ => (true, true) };
        XElement? Axis(bool values) => plot.Elements(Cx + "axis").FirstOrDefault(a => (a.Element(Cx + "valScaling") != null) == values);
        if (!places)
            plot.Elements(Cx + "axis").Remove();
        else if (!sizes)
            plot.Elements(Cx + "axis").Where(a => a.Element(Cx + "valScaling") != null).Remove();
        if (places && Axis(false) == null)
            Append(Parse("<cx:axis id=\"1\"><cx:catScaling/><cx:tickLabels/></cx:axis>"));
        if (sizes && Axis(true) == null)
            Axis(false)!.AddBeforeSelf(Parse("<cx:axis id=\"0\"><cx:valScaling/><cx:tickLabels/></cx:axis>"));
        if (kind != ChartKind.Pareto)
            return;
        var on = (string?)Axis(true)!.Attribute("id") ?? "1";
        for (var i = 0; i < series.Count; i++)
        {
            Put(series[i], new XElement(Cx + "axisId", new XAttribute("val", on)), Series);
            if (series.Count > 1)
                series[i].SetAttributeValue("formatIdx", Int(2 * i));
            series[i].AddAfterSelf(Parse(ExtendedMarkup.Sums(2 * i, i, series.Count == 1)));
        }
        Append(Parse(ExtendedMarkup.SumsAxis));

        void Append(XElement axis)
        {
            if (plot.Elements(Cx + "axis").LastOrDefault() is { } last)
                last.AddAfterSelf(axis);
            else
                region.AddAfterSelf(axis);
        }
    }
}
