using System.Xml.Linq;
using FreeSlate.Pptx.Charts;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Charts.Looks;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.IO;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Pivot
{
    /// <summary>What a chart shows of a pivot table: a series for each column but the totals, its points the rows but the totals.</summary>
    /// <param name="Series">The names of the series.</param>
    /// <param name="Categories">The names of the points, those of several fields below one another, the innermost first.</param>
    /// <param name="Levels">The names of the points by fields, the outermost first; an item that is closed has none for the fields inside it.</param>
    /// <param name="Values">The values of each series.</param>
    /// <param name="Formats">The number format of each series.</param>
    /// <param name="Rows">The places of the points among the rows of the values.</param>
    /// <param name="Columns">The places of the series among the columns of the values.</param>
    sealed record PivotPlot(List<string> Series, List<string> Categories, List<string[]> Levels, List<CellValue[]> Values, List<string> Formats, List<int> Rows, List<int> Columns);

    /// <summary>
    /// The charts that show a pivot table of a sheet, wherever they stand. They name it ("[Book1.xlsx]Sheet1!PivotTable1") and follow it: whatever is laid out anew, sorted, filtered or refreshed there
    /// gives them other series and points, those that are still there with the looks somebody gave them (measured: vbaexcel3/28-pivotcharts).
    /// </summary>
    static class PivotCharts
    {
        static readonly XNamespace C = ChartMarkup.C;
        static readonly XNamespace C14 = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart", C16 = "http://schemas.microsoft.com/office/drawing/2014/chart";
        const string Zones = "{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}", Opening = "{E28EC0CA-F0BB-4C9C-879D-F8772B89E7AC}";

        /// <summary>Whether a chart shows a pivot table of a sheet, or did when it was saved.</summary>
        public static bool Is(XElement chart) => chart.Element(C + "pivotSource") != null;

        /// <summary>The charts of a table, on every sheet.</summary>
        public static List<Chart> Of(PivotTable table) => SheetEdits.ChartParts(table.Workbook.Package).Any()
            ? [.. table.Workbook.Sheets.SelectMany(s => s.Charts).Where(c => !c.Extended && Is(c.Root) && SheetlessCharts.TableOf(c) == table)] : [];

        /// <summary>The table some of the cells a chart is to show are of; null for none. A chart of one cell of it is a chart of the table (measured, also for cells beside it).</summary>
        public static PivotTable? At(Worksheet home, string data)
        {
            if (home.Workbook.PivotTables.Count == 0)
                return null;
            var sheet = home;
            foreach (var part in ChartValues.Split(data.Trim().TrimStart('=').TrimStart('(').TrimEnd(')')))
            {
                var (prefix, address) = ChartValues.SheetOf(part);
                if (prefix != null)
                    sheet = home.Workbook.Sheet(prefix);
                if (sheet != null && RangeRef.TryParse(address, out var range) && sheet.PivotTables.FirstOrDefault(t => t.Filled.Exists(range.Intersects)) is { } table)
                    return table;
            }
            return null;
        }

        /// <summary>How a chart names a table.</summary>
        static string NameOf(PivotTable table) => $"[{(table.Workbook.FileName is { } path ? LinkPath.Split(path).File : "Book1.xlsx").Replace('[', '(').Replace(']', ')')}]{table.Sheet.Name}!{table.Name}";

        /// <summary>Makes a chart one of a table; the series it has keep their looks by their places.</summary>
        /// <exception cref="InvalidOperationException">The chart is of a kind that shows no pivot table.</exception>
        public static void Show(Chart chart, PivotTable table)
        {
            if (!table.OnSheet || table.Workbook != chart.Sheet.Workbook)
                throw new ArgumentException("A chart shows a PivotTable report of a sheet of its own workbook.", nameof(table));
            ModelCharts.Check(chart.Kind);
            foreach (var group in chart.Groups)
                ModelCharts.Check(group.Kind);
            // Each chart of a table has a number, by which the table's formats for charts are told apart.
            var number = Of(table).Where(c => c != chart).Select(c => (int?)ChartXml.Number(c.Root.Element(C + "pivotSource"), "fmtId") ?? 0).DefaultIfEmpty(-1).Max() + 1;
            chart.Change(() =>
            {
                ChartXml.Put(chart.Root, new XElement(C + "pivotSource", new XElement(C + "name", NameOf(table)), new XElement(C + "fmtId", new XAttribute("val", number))), ChartXml.Space);
                Buttons(chart, ChartFieldButtons.All, true);
            });
            table.Root.SetAttributeValue("chartFormat", number + 1);
            table.Write();
            Follow(chart, PivotLayout.Plotted(table), table, true);
        }

        /// <summary>
        /// Gives the charts of a table what it shows now: nothing where all its fields were taken from it (measured: vbaexcel3/28; Excel may
        /// draw such charts anew a little later, macros then still find the series that were).
        /// </summary>
        public static void Follow(PivotTable table)
        {
            if (Of(table) is not { Count: > 0 } charts)
                return;
            var plot = PivotLayout.Plotted(table);
            charts.ForEach(chart => Follow(chart, plot, table, false));
        }

        /// <param name="chart">The chart.</param>
        /// <param name="plot">What it is to show.</param>
        /// <param name="table">The table.</param>
        /// <param name="byPlace">Whether the series there are stand for the new ones by their places; else by their names: an item keeps its look wherever it goes, and loses it when it goes.</param>
        static void Follow(Chart chart, PivotPlot plot, PivotTable table, bool byPlace)
        {
            var groups = ChartXml.Ordered(chart.Plot.Elements().Where(e => ChartXml.Groups.Contains(e.Name.LocalName))).ToList();
            if ((groups.Count > 0 ? groups[0].Parent : chart.Plot.Elements().FirstOrDefault(e => ChartXml.Groups.Contains(e.Name.LocalName))) is not { } first)
                return;
            // The kinds of the series and their axes stay at their places while there are as many as before; else all are what the first group of the file is (measured: vbaexcel3/28, KindsKept).
            var kinds = groups.ConvertAll(s => (Kind: chart.KindOf(s.Parent!, s), Second: ChartKinds.OnSecondAxis(chart, s.Parent!)));
            if (kinds.Count != plot.Series.Count && chart.Plot.Elements().First(e => ChartXml.Groups.Contains(e.Name.LocalName)) is var front)
                kinds = [.. Enumerable.Repeat((chart.KindOf(front), ChartKinds.OnSecondAxis(chart, front)), plot.Series.Count)];
            chart.Change(() =>
            {
                var kind = chart.KindOf(first);
                var had = groups;
                var names = had.ConvertAll(s => s.Element(C + "tx")?.Descendants(C + "v").FirstOrDefault()?.Value ?? "");
                var points = had.Count > 0 ? PointNames(had[0]) : [];
                var shown = new List<XElement>();
                for (var i = 0; i < plot.Series.Count; i++)
                {
                    var from = byPlace ? i < had.Count ? i : -1 : names.FindIndex(n => n == plot.Series[i]);
                    XElement series;
                    if (from >= 0 && !shown.Contains(had[from]))
                    {
                        series = had[from];
                        chart.Reseat(series, i, plot.Rows.Count);
                        if (!byPlace)
                            MovePoints(series, points, plot.Categories);
                    }
                    else
                    {
                        series = chart.Made(ChartMarkup.Series(kind, new SeriesSource("$A$1", "$A$1", "$A$1"), i, plot.Rows.Count));
                        ChartXml.Set(series, "idx", ChartXml.Text(i), ChartXml.Series);
                        if (first.Elements(C + "ser").LastOrDefault() is { } last)
                            last.AddAfterSelf(series);
                        else
                            ChartXml.Put(first, series, ChartXml.Group);
                    }
                    shown.Add(series);
                }
                foreach (var gone in had.Except(shown).ToList())
                    ChartKinds.Remove(chart, gone);
                for (var i = 0; i < shown.Count; i++)
                {
                    ChartXml.Set(shown[i], "order", ChartXml.Text(i), ChartXml.Series);
                    Fill(shown[i], plot, i, table);
                }
                foreach (var group in shown.Select(s => s.Parent!).Distinct().ToList())
                    InOrder(group, shown);
                ChartCaches.Formats(chart.Root, chart.Sheet);
            });
            if (plot.Series.Count == 0)
                chart.Remember(chart.Kind);
            var others = byPlace ? [] : Enumerable.Range(0, plot.Series.Count).Where(i => chart.AllSeries[i] is var s && (s.Kind != kinds[i].Kind || s.OnSecondAxis != kinds[i].Second)).ToList();
            others.ForEach(i => ChartKinds.Move(chart, chart.AllSeries[i], kinds[i].Kind, kinds[i].Second));
            // One of another kind is made anew, without what it held of the table.
            if (others.Count > 0)
                chart.Change(() => others.ForEach(i => Fill(chart.AllSeries[i].Element, plot, i, table)));
        }

        /// <summary>The series of a group, one after the other as the chart shows them.</summary>
        static void InOrder(XElement group, List<XElement> shown)
        {
            var series = shown.Where(s => s.Parent == group).ToList();
            if (group.Elements(C + "ser").SequenceEqual(series))
                return;
            var before = group.Elements(C + "ser").First().ElementsBeforeSelf().LastOrDefault();
            series.ForEach(s => s.Remove());
            if (before != null)
                before.AddAfterSelf(series);
            else
                group.AddFirst(series);
        }

        /// <summary>The names of the points a series kept, those of several levels below one another, the innermost first.</summary>
        public static List<string> PointNames(XElement series)
        {
            var levels = series.Element(C + "cat") is { } names ? names.Descendants(C + "lvl").ToList() is { Count: > 0 } several ? several : [names] : [];
            var count = (int)(levels.SelectMany(_ => series.Element(C + "cat")!.Descendants(C + "ptCount")).Select(c => SheetSections.Number(c, "val")).FirstOrDefault() ?? 0);
            var made = new List<string>();
            // A name of an outer level stands for the points behind it, too.
            var texts = levels.ConvertAll(l => l.Descendants(C + "pt").GroupBy(p => (int)(SheetSections.Number(p, "idx") ?? 0)).ToDictionary(p => p.Key, p => p.First().Value));
            var last = new string?[levels.Count];
            for (var point = 0; point < Math.Min(count, 1 << 16); point++)
            {
                for (var level = levels.Count - 1; level >= 0; level--)
                {
                    if (texts[level].TryGetValue(point, out var text))
                        last[level] = text;
                    else if (level == 0)
                        last[level] = null;
                }
                made.Add(string.Join("\n", last.OfType<string>()));
            }
            return made;
        }

        /// <summary>Has what was said of single points go with their items; a point that is gone takes it along.</summary>
        static void MovePoints(XElement series, List<string> before, List<string> now)
        {
            if (before.SequenceEqual(now) || LookPlaces.Varies(series))
                return;
            foreach (var piece in series.Elements(C + "dPt").Concat(series.Elements(C + "dLbls").Elements(C + "dLbl")).ToList())
            {
                var had = (int)(ChartXml.Number(piece, "idx") ?? 0);
                var at = had < before.Count ? now.IndexOf(before[had]) : -1;
                if (at < 0)
                    piece.Remove();
                else
                    piece.Element(C + "idx")!.SetAttributeValue("val", at);
            }
        }

        /// <summary>Gives a series the cells of a column of the table and what they show.</summary>
        static void Fill(XElement series, PivotPlot plot, int index, PivotTable table)
        {
            var report = new PivotReport(table);
            var (body, data) = (report.Body, report.ValuesArea);
            var column = data.Column + plot.Columns[index];
            string Cells(int row, int left, int lastRow, int right) => table.Sheet.Absolute(new RangeRef(row, left, lastRow, right));
            Put("tx", new XElement(C + "strRef", new XElement(C + "f", Cells(body.Row, column, Math.Max(body.Row, data.Row - 1), column)),
                new XElement(C + "strCache", Points(1, [(0, plot.Series[index])]))));
            // The labels beside the values, or where there are none the values themselves (measured).
            var labels = new XElement(C + "f", data.Column > body.Column ? Cells(data.Row, body.Column, data.LastRow, data.Column - 1) : Cells(data.Row, column, data.LastRow, column));
            var depth = plot.Levels.Select(l => l.Length).DefaultIfEmpty(1).Max();
            if (depth < 2)
                Put("cat", new XElement(C + "strRef", labels, new XElement(C + "strCache", Points(plot.Categories.Count, plot.Categories.Select((text, i) => (i, text))))));
            else
            {
                // An item of an outer field is named at the first of its points.
                Put("cat", new XElement(C + "multiLvlStrRef", labels, new XElement(C + "multiLvlStrCache", new XElement(C + "ptCount", new XAttribute("val", plot.Levels.Count)),
                    Enumerable.Range(0, depth).Reverse().Select(level => new XElement(C + "lvl", plot.Levels.Select((names, i) => (Index: i, Names: names))
                        .Where(p => level < p.Names.Length && (level == p.Names.Length - 1 || p.Index == 0 || !plot.Levels[p.Index - 1].Take(level + 1).SequenceEqual(p.Names.Take(level + 1))))
                        .Select(p => Point(p.Index, p.Names[level])))))));
            }
            var values = plot.Rows.Select(row => table.Sheet[data.Row + row, column]).ToList();
            Put("val", new XElement(C + "numRef", new XElement(C + "f", Cells(data.Row, column, data.LastRow, column)), new XElement(C + "numCache", new XElement(C + "formatCode", plot.Formats[index]),
                Points(values.Count, values.Select((value, i) => (i, value)).Where(p => p.value.Kind != ValueKind.Empty).Select(p => (p.i, p.value.Kind switch
                {
                    ValueKind.Number => ChartCaches.Number(p.value.Number),
                    ValueKind.Logical => p.value.Logical ? "1" : "0",
                    ValueKind.Error when p.value.Error == CellError.NotAvailable => "#N/A",
                    // The text of an empty cell counts as zero, as every text does (measured).
                    _ => "0",
                }))))));

            void Put(string element, XElement content) => ChartXml.Put(series, new XElement(C + element, content), ChartXml.Series);
        }

        static XElement Point(int index, string text) => new(C + "pt", new XAttribute("idx", index), new XElement(C + "v", text));

        static IEnumerable<XElement> Points(int count, IEnumerable<(int Index, string Text)> points) =>
            points.Select(p => Point(p.Index, p.Text)).Prepend(new XElement(C + "ptCount", new XAttribute("val", count)));

        /// <summary>Has the charts of a table that goes keep what they show, as values of their own (measured).</summary>
        /// <param name="table">The table.</param>
        /// <param name="with">The sheet that goes with it, with its charts.</param>
        public static void Leave(PivotTable table, Worksheet? with = null)
        {
            foreach (var chart in Of(table).Where(c => c.Sheet != with))
            {
                chart.Change(() =>
                {
                    chart.Root.Elements(C + "pivotSource").Remove();
                    chart.Root.Elements(C + "chart").Elements(C + "pivotFmts").Remove();
                    foreach (var extension in chart.Root.Elements(C + "extLst").Elements(C + "ext").Where(e => (string?)e.Attribute("uri") is Zones or Opening).ToList())
                    {
                        var list = extension.Parent!;
                        extension.Remove();
                        if (!list.HasElements)
                            list.Remove();
                    }
                    foreach (var series in chart.Plot.Descendants(C + "ser").ToList())
                    {
                        var points = PointNames(series).ConvertAll(n => string.Join(" ", n.Split('\n').Reverse()));
                        if (series.Element(C + "tx") is { } name)
                            name.ReplaceNodes(new XElement(C + "v", name.Descendants(C + "v").FirstOrDefault()?.Value ?? ""));
                        series.Element(C + "cat")?.ReplaceNodes(new XElement(C + "strLit", Points(points.Count, points.Select((text, i) => (i, text)))));
                        if (series.Element(C + "val") is { } values && values.Descendants(C + "numCache").FirstOrDefault() is { } cache)
                            values.ReplaceNodes(new XElement(C + "numLit", cache.Elements()));
                    }
                });
                chart.Root.AddAnnotation(left);
            }
        }

        static readonly object left = new();

        /// <summary>Whether a chart has lost its pivot table since the workbook was opened: the formulas of its series still tell what they show (measured: vbaexcel3/28).</summary>
        public static bool HasLost(Chart chart) => chart.Root.Annotations<object>().Contains(left);

        /// <summary>Has charts name a sheet, or a table of it, by its new name.</summary>
        /// <param name="book">The workbook.</param>
        /// <param name="sheet">The name the sheet had.</param>
        /// <param name="name">The name it has now.</param>
        /// <param name="table">The table that is renamed, and its new name; null where the sheet is.</param>
        /// <param name="parts">The charts, or null for all of the workbook.</param>
        public static void Renamed(Workbook book, string sheet, string name, (string Before, string Now)? table = null, IEnumerable<string>? parts = null)
        {
            foreach (var part in (parts ?? SheetEdits.ChartParts(book.Package)).ToList())
            {
                var document = book.Package.ReadXml(part);
                if (document.Root?.Element(C + "pivotSource")?.Element(C + "name") is not { } source || source.Value.LastIndexOf('!') is not (>= 0 and var bang))
                    continue;
                var place = source.Value[..bang].Trim('\'').Replace("''", "'", StringComparison.Ordinal);
                var bracket = place.IndexOf(']') + 1;
                if (!string.Equals(place[bracket..], sheet, StringComparison.OrdinalIgnoreCase) || table is { } one && !string.Equals(source.Value[(bang + 1)..], one.Before, StringComparison.OrdinalIgnoreCase))
                    continue;
                source.Value = place[..bracket] + name + "!" + (table?.Now ?? source.Value[(bang + 1)..]);
                book.Package.Replace(part, PackageParts.Bytes(document));
            }
        }

        // ---- The buttons of the table's fields

        static readonly (ChartFieldButtons Button, string Name)[] zones =
            [(ChartFieldButtons.Filters, "dropZoneFilter"), (ChartFieldButtons.Axis, "dropZoneCategories"), (ChartFieldButtons.Values, "dropZoneData"), (ChartFieldButtons.Legend, "dropZoneSeries")];

        static XElement? Extension(XElement root, string uri) => root.Elements(C + "extLst").Elements(C + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == uri);

        /// <summary>The buttons a chart part names, and whether any are shown.</summary>
        public static (ChartFieldButtons Buttons, bool Shown) Buttons(XElement root)
        {
            var options = Extension(root, Zones)?.Element(C14 + "pivotOptions");
            bool On(XElement? parent, XName name) => parent?.Element(name) is { } said && SheetSections.Flag(said, "val", true);
            var buttons = zones.Where(z => On(options, C14 + z.Name)).Aggregate(ChartFieldButtons.None, (all, z) => all | z.Button);
            if (On(Extension(root, Opening)?.Element(C16 + "pivotOptions16"), C16 + "showExpandCollapseFieldButtons"))
                buttons |= ChartFieldButtons.Opening;
            return (buttons, On(options, C14 + "dropZonesVisible"));
        }

        /// <summary>Tells who draws the part of a chart which fields its buttons stand for, as the table has them now.</summary>
        public static void Name(XElement root, Workbook book)
        {
            root.RemoveAnnotations<FieldButtons>();
            if (Buttons(root) is not (var shown, true) || SheetlessCharts.TableOf(root, book) is not { } table)
                return;
            List<FieldButtons.Button> Named(IEnumerable<PivotField> fields) => [.. fields.Select((f, i) => new FieldButtons.Button(f.IsValues ? table.ValuesField.Caption : f.Caption, i, !f.IsValues))];
            root.AddAnnotation(new FieldButtons
            {
                Filters = shown.HasFlag(ChartFieldButtons.Filters) ? Named(table.PageFields) : [],
                Values = shown.HasFlag(ChartFieldButtons.Values) ? [.. table.DataFields.Select((d, i) => new FieldButtons.Button(d.Caption, i, false))] : [],
                Axis = Named(table.RowFields),
                Series = Named(table.ColumnFields),
                ShowsAxis = shown.HasFlag(ChartFieldButtons.Axis),
                ShowsSeries = shown.HasFlag(ChartFieldButtons.Legend),
            });
        }

        public static void Buttons(Chart chart, ChartFieldButtons buttons, bool shown)
        {
            foreach (var uri in new[] { Zones, Opening })
                Extension(chart.Root, uri)?.Remove();
            var list = ChartExtensions.List(chart.Root);
            if (buttons.HasFlag(ChartFieldButtons.Opening) && shown)
                list.AddFirst(new XElement(C + "ext", new XAttribute("uri", Opening), new XAttribute(XNamespace.Xmlns + "c16", C16.NamespaceName),
                    new XElement(C16 + "pivotOptions16", new XElement(C16 + "showExpandCollapseFieldButtons", new XAttribute("val", "1")))));
            var named = zones.Where(z => buttons.HasFlag(z.Button)).Select(z => z.Name).Concat(shown ? ["dropZonesVisible"] : []).ToList();
            if (named.Count > 0)
                list.AddFirst(new XElement(C + "ext", new XAttribute("uri", Zones), new XAttribute(XNamespace.Xmlns + "c14", C14.NamespaceName),
                    new XElement(C14 + "pivotOptions", named.Select(n => new XElement(C14 + n, new XAttribute("val", "1"))))));
            if (!list.HasElements)
                list.Remove();
        }
    }
}

namespace FreeSlate.Xlsx
{
    using static Charts.ChartXml;

    /// <summary>The buttons a chart of a pivot table shows for the fields of the table (<see cref="Chart.FieldButtons"/>).</summary>
    [Flags]
    public enum ChartFieldButtons
    {
        None = 0,

        /// <summary>The fields the table is filtered by.</summary>
        Filters = 1,

        /// <summary>The fields on the rows, which name the points.</summary>
        Axis = 2,

        /// <summary>The fields on the columns, which name the series.</summary>
        Legend = 4,

        /// <summary>The data fields.</summary>
        Values = 8,

        /// <summary>The signs that open and close all items of a field.</summary>
        Opening = 16,

        All = Filters | Axis | Legend | Values | Opening,
    }

    public sealed partial class Worksheet
    {
        /// <summary>
        /// Puts a chart of a pivot table on the sheet, over cells: <c>sheet.AddPivotChart(ChartKind.Column, table, "E2:L17")</c>. It has a series for each column of the table but the totals, and follows
        /// the table whatever is done with it. A chart of any cells of the table (<see cref="AddChart(ChartKind, string, string, bool?)"/>) is such a chart, too.
        /// </summary>
        /// <param name="kind">The kind; points by two numbers, stocks and the kinds since 2016 show no pivot table.</param>
        /// <param name="table">The table, on this sheet or another.</param>
        /// <param name="at">The cells to stand over, or the one to begin at.</param>
        public Chart AddPivotChart(ChartKind kind, PivotTable table, string at)
        {
            ArgumentNullException.ThrowIfNull(table);
            ArgumentNullException.ThrowIfNull(at);
            ModelCharts.Check(kind);
            if (!table.OnSheet || table.Workbook != Workbook)
                throw new ArgumentException("A chart shows a PivotTable report of a sheet of its own workbook.", nameof(table));
            var chart = AddEmptyChart(kind, at);
            PivotCharts.Show(chart, table);
            // Whatever the table has, its items stand in a legend, whose buttons choose among them.
            chart.Legend = LegendPosition.Right;
            return chart;
        }
    }

    public sealed partial class Chart
    {
        /// <summary>Whether the chart shows a pivot table of a sheet: its series are the table's, and nothing of them can be said but how they look.</summary>
        internal bool OfTable => !Extended && PivotCharts.Is(Root) && PivotTable != null;

        /// <summary>Refuses what a chart of a pivot table has from the table.</summary>
        internal void Free()
        {
            if (OfTable)
                throw new InvalidOperationException("The series of a chart of a PivotTable report are those of the report.");
        }

        /// <summary>Which buttons of a pivot table's fields the chart has; they are seen where <see cref="ShowsFieldButtons"/> is on.</summary>
        /// <exception cref="InvalidOperationException">Set for a chart that shows no pivot table.</exception>
        public ChartFieldButtons FieldButtons
        {
            get => Extended ? ChartFieldButtons.None : PivotCharts.Buttons(Root).Buttons;
            set => Button(value, PivotCharts.Buttons(Root).Shown);
        }

        /// <summary>Whether the chart shows the buttons of the pivot table's fields.</summary>
        /// <exception cref="InvalidOperationException">Set for a chart that shows no pivot table.</exception>
        public bool ShowsFieldButtons
        {
            get => !Extended && PivotCharts.Buttons(Root).Shown;
            // No file keeps the signs that open and close the items while no button shows, so that they come back with the others.
            set => Button(PivotCharts.Buttons(Root) is var (buttons, shown) && value && !shown ? buttons | ChartFieldButtons.Opening : buttons, value);
        }

        void Button(ChartFieldButtons buttons, bool shown)
        {
            if (PivotTable == null)
                throw new InvalidOperationException("Only a chart of a PivotTable report has buttons of fields.");
            Change(() => PivotCharts.Buttons(this, buttons, shown));
        }

        /// <summary>Gives a series another place among all; its color goes with the place unless somebody gave it one.</summary>
        internal void Reseat(XElement series, int index, int points)
        {
            var had = (int)(Number(series, "idx") ?? 0);
            if (had == index)
                return;
            var usual = LookOf(series) ?? ChartMarkup.Parse(ChartMarkup.Series(KindOf(series.Parent!, series), new SeriesSource("$A$1", "$A$1", "$A$1"), had, points)).Element(C + "spPr");
            var own = series.Element(C + "spPr") is { } said && !Dressing.Same(said, usual);
            Set(series, "idx", ChartXml.Text(index), ChartXml.Series);
            if (own || series.Element(C + "spPr") == null)
                return;
            var made = Made(ChartMarkup.Series(KindOf(series.Parent!, series), new SeriesSource("$A$1", "$A$1", "$A$1"), index, points));
            foreach (var name in new[] { "spPr", "marker" })
            {
                if (made.Element(C + name) is { } look)
                    Put(series, new XElement(look), ChartXml.Series);
            }
            Freshen(series);
        }
    }
}
