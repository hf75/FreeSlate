using System.IO.Compression;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Slides;

// Charts: made of values, changed with their cells, and the workbooks behind them.
public sealed partial class SlideSteps
{
    static readonly object?[,] Sales = { { null, "2025", "2026", "2027" }, { "North", 12, 14, 15.5 }, { "South", 9, 11, 7 }, { "East", 5, 8.5, 10 }, { "West", 7, 6, 9 } };

    /// <summary>A chart in short: its kind, its title, its legend, its series with their names and the values their cells have.</summary>
    static string Charted(SlideShape? shape)
    {
        if (shape?.Chart is not { } chart)
            return "no chart";
        string Cells(string? reference) => RangeRef.TryParse(reference?[(reference.LastIndexOf('!') + 1)..] ?? "", out var range)
            ? string.Join(' ', Enumerable.Range(range.Row, range.Rows).SelectMany(r => Enumerable.Range(range.Column, range.Columns).Select(c => chart.Sheet[r, c].IsEmpty ? "-" : $"{chart.Sheet[r, c]}"))) : "?";
        return $"{chart.Kind}{(chart.Title is { } title ? $" '{title}'" : "")} {chart.Legend?.ToString() ?? "without"} " + string.Join("; ", chart.Series.Select(s => $"{s.Name} [{Cells(s.Values)}]"));
    }

    /// <summary>The numbers a chart's part keeps of its cells, series by series.</summary>
    static string Kept(PresentationDocument deck, int number)
    {
        var root = System.Xml.Linq.XElement.Parse(System.Text.Encoding.UTF8.GetString(Bytes(deck, $"ppt/charts/chart{number}.xml")).TrimStart('\uFEFF'));
        return string.Join("; ", root.Descendants().Where(e => e.Name.LocalName is "numCache" && e.Parent?.Parent?.Name.LocalName == "val").Select(c => string.Join(' ', c.Elements().Where(e => e.Name.LocalName == "pt").Select(e => e.Value))));
    }

    /// <summary>The workbook behind a chart, read from the file: its cells row by row.</summary>
    static string Behind(PresentationDocument deck, SlideShape shape)
    {
        using var archive = new ZipArchive(new MemoryStream(deck.ToArray()));
        var sheet = shape.Chart?.Sheet ?? throw new InvalidOperationException("It is no chart.");
        var used = sheet.UsedRange;
        return archive.Entries.Count(e => e.FullName.StartsWith("ppt/embeddings/", StringComparison.Ordinal)) + " " + sheet.Name + (used is not { } range ? "" : " "
            + string.Join(" / ", Enumerable.Range(range.Row, range.Rows).Select(r => string.Join(',', Enumerable.Range(range.Column, range.Columns).Select(c => $"{sheet[r, c]}")))));
    }

    void Charts()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        SlideShape Its(PresentationDocument d, int number, int index = 0) => d.Objects(d.Slides[number])[index];
        string One(PresentationDocument d) => Told(Its(d, 1)) + " " + Charted(Its(d, 1)) + " " + Behind(d, Its(d, 1));

        Does("a chart", deck, () => deck.AddChart(slide, ChartKind.Column, Sales, seriesInRows: false), One,
            "Chart 'Chart 1' 160,56.67 640x426.67 Column Bottom 2025 [12 9 5 7]; 2026 [14 11 8.5 6]; 2027 [15.5 7 10 9] 1 Sheet1  ,2025,2026,2027 / North,12,14,15.5 / South,9,11,7 / East,5,8.5,10 / West,7,6,9");
        Asks("Slides[2].Shapes[1].HasChart", -1);
        Asks("Slides[2].Shapes[1].Chart.ChartType", 51);
        Asks("Slides[2].Shapes[1].Chart.ChartStyle", 201);
        Asks("Slides[2].Shapes[1].Chart.HasTitle", 0);
        Asks("Slides[2].Shapes[1].Chart.HasLegend", -1);
        Asks("Slides[2].Shapes[1].Chart.SeriesCollection().Count", 3);
        Asks("Slides[2].Shapes[1].Chart.SeriesCollection(2).Name", "2026");
        // The formula of a series is not to be asked: PowerPoint 365 ends at the question, of its own charts too.
        Refused<InvalidOperationException>("a change of the chart that is read", () => Its(deck, 1).Chart!.Title = "Sales");
        Refused<InvalidOperationException>("a kind that wants other cells", () => deck.AddChart(slide, ChartKind.StockHighLowClose, new object?[,] { { null, "a" }, { "x", 1 } }));

        // One change, however many members are set; the workbook behind stays what it was where no cell changes.
        slide = deck.AddSlide(2, deck.Layouts[6].Part);
        var shape = deck.AddChart(slide, ChartKind.Column, Sales, 40, 40, 600, 400, false);
        string Two(PresentationDocument d) => Charted(Its(d, 2));
        var book = Bytes(deck, "ppt/embeddings/Microsoft_Excel_Worksheet2.xlsx");
        Does("its title, its legend and its style", deck, () => shape.ChangeChart(chart =>
        {
            chart.Style = 209;
            chart.Title = "Sales";
            chart.Legend = LegendPosition.Right;
        }), Two, "Column 'Sales' Right 2025 [12 9 5 7]; 2026 [14 11 8.5 6]; 2027 [15.5 7 10 9]");
        Is("the workbook behind it", "the same", Bytes(deck, "ppt/embeddings/Microsoft_Excel_Worksheet2.xlsx").AsSpan().SequenceEqual(book) ? "the same" : "another");
        Does("its cells", deck, () => shape.ChangeChart(chart =>
        {
            chart.Sheet["B2"] = 20;
            chart.Sheet["C1"] = "Now";
        }), Two, "Column 'Sales' Right 2025 [20 9 5 7]; Now [14 11 8.5 6]; 2027 [15.5 7 10 9]");
        Is("the values it keeps of them", "20 9 5 7; 14 11 8.5 6; 15.5 7 10 9", Kept(deck, 2));
        Asks("Slides[3].Shapes[1].Chart.ChartTitle.Text", "Sales");
        Asks("Slides[3].Shapes[1].Chart.Legend.Position", -4152);
        Asks("Slides[3].Shapes[1].Chart.ChartStyle", 209);
        Asks("Slides[3].Shapes[1].Chart.SeriesCollection(2).Name", "Now");
        Asks("Slides[3].Shapes[1].Width", 600);

        // Another kind, other numbers.
        slide = deck.AddSlide(3, deck.Layouts[6].Part);
        shape = deck.AddChart(slide, ChartKind.Column, Sales, seriesInRows: false);
        string Three(PresentationDocument d) => Charted(Its(d, 3));
        Does("another kind", deck, () => shape.ChangeChart(chart => chart.Kind = ChartKind.LineMarkers), Three, "LineMarkers Bottom 2025 [12 9 5 7]; 2026 [14 11 8.5 6]; 2027 [15.5 7 10 9]");
        Does("other numbers", deck, () => shape.SetChartData(new object?[,] { { null, "One", "Two" }, { "a", 1, 4 }, { "b", 2, null }, { "c", 3, 6 } }, false), d => Three(d) + " " + Behind(d, Its(d, 3)),
            "LineMarkers Bottom One [1 2 3]; Two [4 - 6] 3 Sheet1  ,One,Two / a,1,4 / b,2, / c,3,6");
        Asks("Slides[4].Shapes[1].Chart.ChartType", 65);
        Asks("Slides[4].Shapes[1].Chart.SeriesCollection().Count", 2);
        Asks("Slides[4].Shapes[1].Chart.SeriesCollection(1).Name", "One");
        Refused<InvalidOperationException>("a chart that is deleted on its sheet", () => shape.ChangeChart(chart => chart.Drawing.Delete()));
        Is("after that", "LineMarkers Bottom One [1 2 3]; Two [4 - 6]", Three(deck));

        // Into a placeholder.
        slide = deck.AddSlide(4, deck.Layouts[1].Part);
        var place = deck.Placeholder(slide, PlaceholderKind.Content) ?? deck.Objects(slide)[1];
        var (box, named) = (Place(place), place.Name);
        Does("a chart in a placeholder", deck, () => place.SetChart(ChartKind.Pie, new object?[,] { { null, "Shares" }, { "North", 4 }, { "South", 3 }, { "East", 2 } }), d => Told(Its(d, 4, 1)) + " " + Charted(Its(d, 4, 1)),
            $"Chart '{named}' {box} Pie Bottom Shares [4 3 2]");
        Asks("Slides[5].Shapes[2].Type", 14);
        Asks("Slides[5].Shapes[2].PlaceholderFormat.ContainedType", 3);
        Asks("Slides[5].Shapes[2].Chart.ChartType", 5);

        // One of the kinds of Office 2016 has a part and a frame of its own; the numbers and the workbook stay.
        slide = deck.AddSlide(5, deck.Layouts[6].Part);
        shape = deck.AddChart(slide, ChartKind.Column, new object?[,] { { null, "Now" }, { "a", 5 }, { "b", -2 }, { "c", 4 } }, 100, 100, 400, 300);
        shape.Description = "What came and went";
        string Six(PresentationDocument d) => $"{Told(Its(d, 5))} {Charted(Its(d, 5))} {Its(d, 5).Description} {d.Objects(d.Slides[5]).Count}";
        Does("a chart turned into one of the newer kinds", deck, () => shape.ChangeChart(chart => chart.Kind = ChartKind.Waterfall), Six, "Chart 'Chart 1' 100,100 400x300 Waterfall without Now [5 -2 4] What came and went 1");
        Does("its cells", deck, () => shape.ChangeChart(chart => chart.Sheet["B3"] = -3), Six, "Chart 'Chart 1' 100,100 400x300 Waterfall without Now [5 -3 4] What came and went 1");
        Does("and back", deck, () => shape.ChangeChart(chart => chart.Kind = ChartKind.Bar), Six, "Chart 'Chart 1' 100,100 400x300 Bar without Now [5 -3 4] What came and went 1");
        Is("no part is left over", "1 0", $"{Entries(deck, "ppt/charts/chart").Count(n => n.Contains("chart5", StringComparison.Ordinal))} {Entries(deck, "ppt/charts/chartEx").Count()}");
        Asks("Slides[6].Shapes.Count", 1);
        Asks("Slides[6].Shapes[1].Chart.ChartType", 57);
        Asks("Slides[6].Shapes[1].AlternativeText", "What came and went");

        // What lies in a chart has parts of its own.
        slide = deck.AddSlide(6, deck.Layouts[6].Part);
        shape = deck.AddChart(slide, ChartKind.Area, Sales, seriesInRows: false);
        var entries = Entries(deck, "ppt/").Count();
        Does("a text box and a picture in a chart", deck, () => shape.ChangeChart(chart =>
        {
            chart.AddTextBox("Mind the gap", 40, 20, 120, 30);
            chart.PlotLook.SetPicture(Small);
        }), d => $"{Charted(Its(d, 6))} {string.Join(',', Its(d, 6).Chart!.Shapes.Select(s => s.Text))} {Its(d, 6).Chart!.PlotLook.Picture?.Length} {Entries(d, "ppt/").Count() - entries}",
            $"Area Bottom 2025 [12 9 5 7]; 2026 [14 11 8.5 6]; 2027 [15.5 7 10 9] Mind the gap {Small.Length} 2");
        Asks("Slides[7].Shapes[1].Chart.Shapes.Count", 1);
        Keep("charts", deck);

        // A copy has a chart and a workbook of its own, in another presentation as well.
        using var other = PresentationDocument.Open(Corpus("text-basic"));
        var copy = shape.CopyTo(deck, deck.Slides[1]);
        copy.ChangeChart(chart => chart.Sheet["B2"] = 1);
        Is("a copy and what it was made of", "Area Bottom 2025 [1 9 5 7]; 2026 [14 11 8.5 6]; 2027 [15.5 7 10 9] | Area Bottom 2025 [12 9 5 7]; 2026 [14 11 8.5 6]; 2027 [15.5 7 10 9]", Charted(copy) + " | " + Charted(shape));
        var there = shape.CopyTo(other, other.Slides[0]);
        Is("one in another presentation", "Area Bottom 2025 [12 9 5 7]; 2026 [14 11 8.5 6]; 2027 [15.5 7 10 9]", Charted(there));
        Asks($"Slides[1].Shapes[{other.Objects(other.Slides[0]).Count}].Chart.SeriesCollection().Count", 3);
        Keep("charts-copied", other);
    }

    /// <summary>One chart of every kind, with cells that suit it.</summary>
    void ChartsOfAllKinds()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        object?[,] points = { { "Height", "Weight", "Age" }, { 1, 3, 5 }, { 2, 5, 9 }, { 3, 4, 12 }, { 4, 8, 7 } }, prices = { { null, "Volume", "Open", "High", "Low", "Close" }, { new DateTime(2026, 1, 5), 70, 44, 55, 11, 25 },
            { new DateTime(2026, 1, 6), 120, 25, 57, 12, 38 }, { new DateTime(2026, 1, 7), 150, 38, 57, 13, 50 }, { new DateTime(2026, 1, 8), 135, 50, 58, 11, 35 } };
        var number = 1;
        foreach (var kind in Enum.GetValues<ChartKind>().Where(k => k is >= ChartKind.Column and < ChartKind.Other))
        {
            var name = kind.ToString();
            var stock = name.StartsWith("Stock", StringComparison.Ordinal);
            var data = stock ? Columns(prices, [0, .. name.Contains("Volume", StringComparison.Ordinal) ? new[] { 1 } : [], .. name.Contains("Open", StringComparison.Ordinal) ? new[] { 2 } : [], 3, 4, 5])
                : name.StartsWith("Scatter", StringComparison.Ordinal) ? Columns(points, [0, 1]) : name.StartsWith("Bubble", StringComparison.Ordinal) ? points
                : name is "Histogram" or "Pareto" or "BoxWhisker" or "Waterfall" or "Funnel" or "Treemap" or "Sunburst" or "RegionMap" or "Pie" or "Doughnut" ? Columns(Sales, [0, 1]) : Sales;
            var slide = deck.AddSlide(number++, deck.Layouts[6].Part);
            string Look(PresentationDocument d) => d.Objects(slide).FirstOrDefault()?.Chart is { } chart ? $"{chart.Kind} {chart.Series.Count()}" : "nothing";
            var series = name.StartsWith("Bubble", StringComparison.Ordinal) ? 1 : data.GetLength(1) - 1;
            Does($"a chart of the kind {kind}", deck, () => deck.AddChart(slide, kind, data, seriesInRows: false), Look, $"{kind} {series}");
            Asks($"Slides[{number}].Shapes[1].HasChart", -1);
            Asks($"Slides[{number}].Shapes[1].Chart.SeriesCollection().Count", series);
        }
        Keep("charts-kinds", deck);

        static object?[,] Columns(object?[,] data, int[] columns)
        {
            var made = new object?[data.GetLength(0), columns.Length];
            for (var r = 0; r < made.GetLength(0); r++)
                for (var c = 0; c < columns.Length; c++)
                    made[r, c] = data[r, columns[c]];
            return made;
        }
    }

    /// <summary>A chart whose workbook is missing has the values it keeps; the first change of a cell gives it a workbook again.</summary>
    void ChartsBare()
    {
        var file = File.ReadAllBytes(Corpus("charts"));
        using (var held = new MemoryStream())
        {
            held.Write(file);
            using (var archive = new ZipArchive(held, ZipArchiveMode.Update, leaveOpen: true))
            {
                foreach (var entry in archive.Entries.Where(e => e.FullName.StartsWith("ppt/embeddings/", StringComparison.Ordinal)).ToList())
                    entry.Delete();
                // Nor does anything name them: PowerPoint opens no file that names what is not there.
                foreach (var entry in archive.Entries.Where(e => e.FullName.StartsWith("ppt/charts/", StringComparison.Ordinal)).ToList())
                {
                    string text;
                    using (var reader = new StreamReader(entry.Open()))
                        text = reader.ReadToEnd();
                    var bare = BookLink().Replace(ExternalData().Replace(text, ""), "");
                    if (bare == text)
                        continue;
                    using var writer = entry.Open();
                    writer.SetLength(0);
                    writer.Write(System.Text.Encoding.UTF8.GetBytes(bare));
                }
            }
            file = held.ToArray();
        }
        using var deck = PresentationDocument.Open(file);
        var shape = deck.Objects(deck.Slides[0]).First(s => s.Kind == SlideShapeKind.Chart);
        var number = deck.Slides.ToList().FindIndex(s => s.Id == shape.Slide);
        using var whole = PresentationDocument.Open(Corpus("charts"));
        Is("a chart without its workbook", Charted(whole.Shape(whole.Slides[number], shape.Id)), Charted(shape));
        shape.ChangeChart(c => c.Title = "Alone");
        Is("no workbook as long as no cell changes", 0, Entries(deck, "ppt/embeddings/").Count());
        shape.ChangeChart(c => c.Sheet["B2"] = 9);
        Is("a workbook once one does", "1 9", $"{Entries(deck, "ppt/embeddings/").Count()} {shape.Chart!.Sheet["B2"]}");
        Asks($"Slides[{number + 1}].Shapes(\"{shape.Name}\").Chart.ChartTitle.Text", "Alone");
        Keep("charts-bare", deck);

        // Charts whose workbook stands outside of the presentation: linked until a cell changes. What a waterfall names in one row is read across.
        byte[] linked;
        using (var made = PresentationDocument.New())
        {
            var on = made.AddSlide(1, "Blank");
            made.AddChart(on, ChartKind.Column, new object?[,] { { null, "a", "b", "c" }, { "n", 1, 2, 3 } }, 20, 20, 400, 250);
            made.AddChart(on, ChartKind.Waterfall, new object?[,] { { null, "a", "b", "c" }, { "n", 1, 2, 3 } }, 440, 20, 400, 250);
            linked = made.ToArray();
        }
        using (var archive = new ZipArchive(new MemoryStream(linked)))
        {
            foreach (var name in archive.Entries.Select(e => e.FullName).Where(n => n.StartsWith("ppt/charts/", StringComparison.Ordinal) && (n.EndsWith(".rels", StringComparison.Ordinal) || n.EndsWith("1.xml", StringComparison.Ordinal))).ToList())
                linked = Rewritten(linked, name, x => BookLink().Replace(x, m => System.Text.RegularExpressions.Regex.Match(m.Value, "Id=\"[^\"]*\"").Value is var id
                    ? $"<Relationship {id} Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject\" Target=\"file:///C:\\nowhere\\numbers.xlsx\" TargetMode=\"External\"/>" : "").Replace(" dir=\"row\"", "").Replace("Sheet1!", "Numbers!"));
        }
        using var outside = PresentationDocument.Open(linked);
        var page = outside.Slides[1].Id;
        string Books(PresentationDocument d)
        {
            var (written, parts) = (d.ToArray(), Entries(d, "ppt/"));
            int Holding(string text) => parts.Count(n => n.StartsWith("ppt/charts/_rels/", StringComparison.Ordinal) && System.Text.Encoding.UTF8.GetString(Entry(written, n)).Contains(text, StringComparison.Ordinal));
            var kept = parts.Where(n => n is "ppt/charts/chart1.xml" or "ppt/charts/chartEx1.xml").Select(n => string.Join('|', System.Xml.Linq.XElement.Parse(System.Text.Encoding.UTF8.GetString(Entry(written, n)).TrimStart('\uFEFF'))
                .Descendants().Where(e => e.Elements().Any(p => p.Name.LocalName == "pt")).Select(l => string.Join(',', l.Elements().Where(p => p.Name.LocalName == "pt").Select(p => p.Value)))));
            return $"{string.Join(' ', d.Objects(page).Select(s => $"{s.Chart!.Title} {s.Chart.Sheet.Name}"))}; {string.Join("; ", kept)}; {Holding("numbers.xlsx")} outside, {Holding("embeddings")} within";
        }
        Does("titles of charts whose workbooks are elsewhere", outside, () => outside.Together(() => outside.Objects(page).ToList().ForEach(s => s.ChangeChart(c => c.Title = "T"))), Books, "T Numbers T Numbers; n|a,b,c|1,2,3; a,b,c|1,2,3; 2 outside, 0 within");
        Does("a cell of the first", outside, () => outside.Objects(page)[0].ChangeChart(c => c.Sheet["B2"] = 7), Books, "T Numbers T Numbers; n|a,b,c|7,2,3; a,b,c|1,2,3; 1 outside, 1 within");
        Does("a cell of the second", outside, () => outside.Objects(page)[1].ChangeChart(c => c.Sheet["B2"] = 5), Books, "T Numbers T Numbers; n|a,b,c|7,2,3; a,b,c|5,2,3; 0 outside, 2 within");
        outside.Undo();
        outside.Undo();
        Asks("Slides[2].Shapes[1].Chart.ChartTitle.Text", "T");
        Keep("charts-linked", outside);
    }

    [System.Text.RegularExpressions.GeneratedRegex("<c:externalData .*?</c:externalData>", System.Text.RegularExpressions.RegexOptions.Singleline)]
    private static partial System.Text.RegularExpressions.Regex ExternalData();

    [System.Text.RegularExpressions.GeneratedRegex("<Relationship [^>]*relationships/package\"[^>]*>(</Relationship>)?")]
    private static partial System.Text.RegularExpressions.Regex BookLink();

    /// <summary>Charts PowerPoint made, changed.</summary>
    void ChartsTheirs()
    {
        foreach (var name in new[] { "charts", "charts-more", "charts-details" })
        {
            using var deck = PresentationDocument.Open(Corpus(name));
            var shapes = deck.Slides.SelectMany(s => deck.Objects(s)).Where(s => s.Kind == SlideShapeKind.Chart).ToList();
            foreach (var shape in shapes)
            {
                var (part, file) = ($"slide {deck.Slides.ToList().FindIndex(s => s.Id == shape.Slide) + 1}", deck.ToArray());
                Is($"{name}, {part}: reading alone changes nothing", "", shape.Chart is { } read && read.Series.Count() >= 0 ? Other(file, deck.ToArray()) : "no chart");
                shape.ChangeChart(_ => { });
                Is($"{name}, {part}: a change that changes nothing", "", Other(file, deck.ToArray()));
                Does($"{name}, {part}: a title", deck, () => shape.ChangeChart(c => c.Title = "Another title"), d => d.Shape(shape.Slide, shape.Id)?.Chart?.Title ?? "none", "Another title");
                var changed = Other(file, deck.ToArray());
                Is($"{name}, {part}: the only part changed", "a chart's", changed.StartsWith("ppt/charts/chart", StringComparison.Ordinal) && !changed.Contains(' ') ? "a chart's" : changed);
                Asks($"Slides[{deck.Slides.ToList().FindIndex(s => s.Id == shape.Slide) + 1}].Shapes(\"{shape.Name}\").Chart.ChartTitle.Text", "Another title");
            }
            Keep(name + "-theirs", deck);
        }
    }
}
