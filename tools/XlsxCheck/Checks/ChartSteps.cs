using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// Charts without Excel: the newer kinds made, saved and opened; what follows edits of cells and sheets; the values a file
/// keeps, and which parts stay byte for byte; charts in groups and on sheets of their own; letters; refusals; everything undone.
/// What Excel does was measured with the scripts 11 to 13 and 37 to 39.
/// </summary>
public sealed class ChartSteps : SmallSteps
{
    public override string Name => "charts";

    static readonly ChartKind[] Kinds =
    [
        ChartKind.Waterfall, ChartKind.Funnel, ChartKind.Treemap, ChartKind.Sunburst, ChartKind.Histogram, ChartKind.Pareto, ChartKind.BoxWhisker, ChartKind.RegionMap,
    ];

    public override void Run(string folder)
    {
        foreach (var steps in new Action[] { Newer, Followed, Copied, Kept, Untouched, Alone, Letters, Single, Odd, Layered, Formats, Refusals, Undone })
        {
            try
            {
                steps();
            }
            catch (Exception e)
            {
                Is("the steps go through", "", e.ToString());
            }
        }
    }

    /// <summary>A workbook with names in A and numbers in B and C, rows 2 to 6.</summary>
    static Workbook Data()
    {
        var book = Workbook.Create();
        Fill(book.Sheets[0]);
        return book;
    }

    static void Fill(Worksheet sheet)
    {
        string[] names = ["Item", "a", "b", "c", "d", "e"];
        for (var i = 0; i < names.Length; i++)
        {
            sheet.Enter($"A{i + 1}", names[i]);
            sheet.Enter($"B{i + 1}", i == 0 ? "One" : (i * 10).ToString(System.Globalization.CultureInfo.InvariantCulture));
            sheet.Enter($"C{i + 1}", i == 0 ? "Two" : (60 - i * 7).ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
    }

    static Workbook Saved(Workbook book) => Workbook.Open(book.ToArray());

    static string[] ChartParts(Workbook book) => [.. book.PartNames.Where(p => p.StartsWith("/xl/charts/chart", StringComparison.OrdinalIgnoreCase))];

    static string Markup(Workbook book, string part) => Encoding.UTF8.GetString(book.ReadPart(part)!);

    static string Refers(Chart chart) => string.Join(" ", chart.Series.Select(s => $"{s.Name}:{s.Categories}:{s.Values}"));

    static string HiddenNames(Workbook book) => string.Join(" ", XDocument.Parse(Markup(book, "/xl/workbook.xml")).Descendants().Where(e => e.Name.LocalName == "definedName").Select(e => $"{(string?)e.Attribute("name")}={e.Value}"));

    void Newer()
    {
        foreach (var kind in Kinds)
        {
            using var book = Data();
            var sheet = book.Sheets[0];
            var chart = sheet.AddChart(kind, "A1:B6", "E2:K16");
            Is($"{kind}: its kind", kind, chart.Kind);
            var refers = Refers(chart);
            using var again = Saved(book);
            var opened = again.Sheets[0].Charts.Single();
            Is($"{kind}: the kind after opening", kind, opened.Kind);
            Is($"{kind}: the cells after opening", refers, Refers(opened));
            Is($"{kind}: one part of the newer sort", 1, again.PartNames.Count(p => p.StartsWith("/xl/charts/chartEx", StringComparison.Ordinal)));
            Is($"{kind}: nothing written anew", string.Join(' ', again.PartNames.Select(p => p + again.ReadPart(p)!.Length)), string.Join(' ', Saved(again).PartNames.Select(p => p + again.ReadPart(p)!.Length)));
            // To a classic kind and back.
            opened.Kind = ChartKind.Column;
            Is($"{kind}: made columns", (ChartKind.Column, refers), (opened.Kind, Refers(opened)));
            using var classic = Saved(again);
            Is($"{kind}: no part of the newer sort is left", 0, classic.PartNames.Count(p => p.StartsWith("/xl/charts/chartEx", StringComparison.Ordinal)));
            Is($"{kind}: and none of its names", "", HiddenNames(classic));
            var back = classic.Sheets[0].Charts.Single();
            back.Kind = kind;
            Is($"{kind}: made one of these again", (kind, refers), (back.Kind, Refers(back)));
            back.Drawing.Delete();
            using var gone = Saved(classic);
            Is($"{kind}: deleted with all its parts", (0, ""), (ChartParts(gone).Length, HiddenNames(gone)));
        }
    }

    void Followed()
    {
        foreach (var kind in new[] { ChartKind.Column, ChartKind.Waterfall })
        {
            using var book = Data();
            var sheet = book.Sheets[0];
            var chart = sheet.AddChart(kind, "A1:B6", "E2:K16");
            sheet.InsertRows(3, 2);
            Is($"{kind}: rows inserted", "One:Sheet1!$A$2:$A$8:Sheet1!$B$2:$B$8", Refers(chart));
            sheet.InsertColumns(1, 1);
            Is($"{kind}: a column inserted", "One:Sheet1!$A$2:$A$8:Sheet1!$C$2:$C$8", Refers(chart));
            book.RenameSheet(sheet, "My data");
            Is($"{kind}: the sheet renamed", "One:'My data'!$A$2:$A$8:'My data'!$C$2:$C$8", Refers(chart));
            using var again = Saved(book);
            Is($"{kind}: after opening", "One:'My data'!$A$2:$A$8:'My data'!$C$2:$C$8", Refers(again.Sheets[0].Charts.Single()));
            var other = again.AddSheet("Other");
            var moved = again.Sheets[0].Charts.Single();
            moved.MoveTo(other);
            Is($"{kind}: on another sheet", ("Other", 0, 1), (moved.Sheet.Name, again.Sheets[0].Charts.Count(), other.Charts.Count()));
            again.DeleteSheet(again.Sheets[0]);
            using var left = Saved(again);
            Is($"{kind}: without its cells it is still there", (1, kind), (left.Sheets[0].Charts.Count(), left.Sheets[0].Charts.Single().Kind));
        }
    }

    void Copied()
    {
        foreach (var kind in new[] { ChartKind.Column, ChartKind.Treemap })
        {
            using var book = Data();
            var sheet = book.Sheets[0];
            sheet.AddChart(kind, "A1:B6", "E2:K16");
            var copy = book.CopySheet(sheet, after: sheet);
            Is($"{kind}: the copy shows its own sheet's cells", $"One:'{copy.Name}'!$A$2:$A$6:'{copy.Name}'!$B$2:$B$6", Refers(copy.Charts.Single()));
            using var again = Saved(book);
            Is($"{kind}: two parts", 2, ChartParts(again).Length);
            Is($"{kind}: the first one's cells", "One:Sheet1!$A$2:$A$6:Sheet1!$B$2:$B$6", Refers(again.Sheets[0].Charts.Single()));
            again.DeleteSheet(again.Sheets[1]);
            using var one = Saved(again);
            Is($"{kind}: one part after the copy is deleted", 1, ChartParts(one).Length);
        }
    }

    void Kept()
    {
        using var book = Data();
        var sheet = book.Sheets[0];
        sheet.Enter("D1", "Sum");
        sheet.Enter("D2", "=B2+C2");
        sheet.Enter("D3", "=B3+C3");
        sheet.AddChart(ChartKind.Column, "D1:D3", "F2:K16");
        book.Calculate();
        string Values(Workbook of) => string.Join(" ", XDocument.Parse(Markup(of, ChartParts(of).Single())).Descendants().Where(e => e.Name.LocalName == "val").Descendants().Where(e => e.Name.LocalName == "v").Select(e => e.Value));
        using var first = Saved(book);
        Is("values of formulas", "63 66", Values(first));
        first.Sheets[0].Enter("B2", "20");
        first.Calculate();
        using var second = Saved(first);
        Is("values after a calculation", "73 66", Values(second));
        second.Sheets[0].Enter("A9", "beside");
        using var third = Saved(second);
        Is("a cell of the sheet no chart shows leaves the part", true, second.ReadPart(ChartParts(second).Single())!.AsSpan().SequenceEqual(third.ReadPart(ChartParts(third).Single())));
        second.Sheets[0].HideRows(2, 2);
        using var hidden = Saved(second);
        Is("a hidden row is left out", "73", Values(hidden));
    }

    void Untouched()
    {
        // A part Excel wrote with what no command of ours makes stays as it is, whatever is done to the rest of the workbook.
        using var book = Data();
        var sheet = book.Sheets[0];
        sheet.AddChart(ChartKind.Column, "A1:B6", "E2:K16");
        sheet.AddChart(ChartKind.Waterfall, "A1:B6", "E20:K36");
        var other = book.AddSheet("Other");
        using var opened = Saved(book);
        var before = ChartParts(opened).ToDictionary(p => p, p => opened.ReadPart(p)!);
        opened.Sheets[1].Enter("A1", "something");
        opened.Sheets[1].AddChart(ChartKind.Pie, "Sheet1!A1:B6", "B2:H12");
        using var after = Saved(opened);
        Is("the parts of charts nobody touched", "", string.Join(" ", before.Where(b => !b.Value.AsSpan().SequenceEqual(after.ReadPart(b.Key))).Select(b => b.Key)));
        Is("and the new one beside them", before.Count + 1, ChartParts(after).Length);
    }

    void Alone()
    {
        using var book = Data();
        var sheet = book.Sheets[0];
        var chart = sheet.AddChart(ChartKind.Line, "A1:C6", "E2:K16");
        var own = chart.MoveToNewSheet("Curve");
        Is("a sheet of its own", (SheetKind.Chart, "Curve", 0, 1), (own.Kind, own.Name, book.Sheets.ToList().IndexOf(own), own.Charts.Count()));
        using var again = Saved(book);
        Is("after opening", (SheetKind.Chart, 2), (again.Sheets[0].Kind, again.Sheets[0].Charts.Single().Series.Count));
        again.Sheets[1].Enter("B2", "99");
        using var changed = Saved(again);
        Is("its values follow their cells", true, Markup(changed, ChartParts(changed).Single()).Contains("<c:v>99</c:v>", StringComparison.Ordinal));
        var back = changed.Sheets[0].Charts.Single();
        back.MoveTo(changed.Sheets[1]);
        Is("back among cells, its sheet gone", (1, 1), (changed.Sheets.Count, changed.Sheets[0].Charts.Count()));
        using var newer = Data();
        var funnel = newer.Sheets[0].AddChart(ChartKind.Funnel, "A1:B6", "E2:K16");
        funnel.MoveToNewSheet();
        using var opened = Saved(newer);
        Is("a newer chart on a sheet of its own", (SheetKind.Chart, ChartKind.Funnel, 1), (opened.Sheets[0].Kind, opened.Sheets[0].Charts.Single().Kind, ChartParts(opened).Count(p => p.StartsWith("/xl/charts/chartEx", StringComparison.Ordinal))));
    }

    void Letters()
    {
        using var book = Data();
        var sheet = book.Sheets[0];
        var chart = sheet.AddChart(ChartKind.Waterfall, "A1:B6", "E2:K16");
        Is("a title Excel makes up has no text", null, chart.Title);
        chart.TitleText.FontSize = 18;
        chart.ValueAxis!.Text.Bold = true;
        chart.Series[0].LabelText.FontSize = 12;
        chart.LegendText.Italic = true;
        using var again = Saved(book);
        var opened = again.Sheets[0].Charts.Single();
        Is("the letters of its pieces", (18.0, true, 12.0, true), (opened.TitleText.FontSize, opened.ValueAxis!.Text.Bold, opened.Series[0].LabelText.FontSize, opened.LegendText.Italic));
        Is("the title has its words now", "Chart Title", opened.Title);
        opened.Text.FontSize = 10;
        Is("letters for all of it", (12.0, 10.0, 10.0), (opened.TitleText.FontSize, opened.ValueAxis!.Text.FontSize, opened.Series[0].LabelText.FontSize));
    }

    /// <summary>The labels of single points of the newer kinds, and formats of numbers, which their parts keep in the language of the workbook.</summary>
    void Single()
    {
        using var book = Data();
        var sheet = book.Sheets[0];
        var chart = sheet.AddChart(ChartKind.Waterfall, "A1:B6", "E2:K16");
        var series = chart.Series[0];
        series.Point(1).Label = null;
        series.Point(2).Label = series.Point(2).Label! with { Category = true, Position = DataLabelPosition.Center };
        series.Point(3).LabelText.FontSize = 14;
        series.Point(3).LabelLook.Fill = StyleColor.FromRgb(0xFFFF00);
        using var again = Saved(book);
        var opened = again.Sheets[0].Charts.Single().Series[0];
        var usual = opened.Labels!;
        Is("a label hidden", null, opened.Point(1).Label);
        Is("a label with a name, elsewhere", usual with { Category = true, Position = DataLabelPosition.Center }, opened.Point(2).Label);
        Is("a label with a look says what all say", usual, opened.Point(3).Label);
        Is("letters of one label", (14.0, null), (opened.Point(3).LabelText.FontSize, opened.Point(0).LabelText.FontSize));
        Is("the box of one label", (true, false), (opened.Point(3).LabelLook.Fill != null, opened.LabelLook.Fill != null));
        opened.Point(1).Label = usual;
        opened.Point(2).Label = usual;
        Is("shown again, and as the others", (usual, usual), (opened.Point(1).Label, opened.Point(2).Label));
        Is("nothing is left of what they said", false, Markup(again, ChartParts(again).Single()).Contains("dataLabelHidden", StringComparison.Ordinal));
        Refused<InvalidOperationException>("a text of its own", () => opened.Point(1).Caption = "x");
        Refused<InvalidOperationException>("a share", () => opened.Point(1).Label = usual with { Percent = true });
        again.Culture = Culture.DeDE;
        opened.Labels = usual with { NumberFormat = "#,##0.00" };
        again.Sheets[0].Charts.Single().ValueAxis!.NumberFormat = "0.0";
        Is("formats in the language of the workbook", (true, true), (Markup(again, ChartParts(again).Single()).Contains("formatCode=\"#.##0,00\"", StringComparison.Ordinal), Markup(again, ChartParts(again).Single()).Contains("formatCode=\"0,0\"", StringComparison.Ordinal)));
        Is("and in the notation of files", ("#,##0.00", "0.0"), (opened.Labels!.NumberFormat, again.Sheets[0].Charts.Single().ValueAxis!.NumberFormat));
        // One label where a series has none: the others go on saying nothing.
        using var bare = Data();
        var bins = bare.Sheets[0].AddChart(ChartKind.Histogram, "B1:B6", "E2:K16").Series[0];
        Is("a new histogram has no labels", (null, null), (bins.Labels, bins.Point(0).Label));
        bins.Point(1).Label = new DataLabels { Value = false, Category = true };
        Is("one label alone", (null, null, (false, true)), (bins.Labels, bins.Point(0).Label, (bins.Point(1).Label!.Value, bins.Point(1).Label!.Category)));
        var shows = XDocument.Parse(Markup(bare, ChartParts(bare).Single())).Descendants().Where(e => e.Name.LocalName == "visibility" && e.Parent!.Name.LocalName is "dataLabels" or "dataLabel").Select(e => string.Concat(e.Attributes().Select(a => a.Value)));
        Is("what the file says of all and of the one", "000 010", string.Join(' ', shows));
    }

    /// <summary>What no program writes but a file may say: the page is drawn all the same, and soon.</summary>
    void Odd()
    {
        using var powers = Data();
        var line = powers.Sheets[0].AddChart(ChartKind.Line, "A1:C6", "E2:K16");
        line.ValueAxis!.LogBase = 10;
        line.Series[0].AddTrendline(new Trendline(TrendlineKind.Linear) { Forward = 2 });
        Drawn("a scale of powers from zero", powers, "<c:logBase val=\"10\" /><c:orientation val=\"minMax\" />", "<c:logBase val=\"10\" /><c:orientation val=\"minMax\" /><c:min val=\"0\" />");
        Drawn("a scale of powers below zero", powers, "<c:logBase val=\"10\" /><c:orientation val=\"minMax\" />", "<c:logBase val=\"10\" /><c:orientation val=\"minMax\" /><c:max val=\"-3\" /><c:min val=\"-5\" />");
        Drawn("powers of next to nothing", powers, "<c:logBase val=\"10\" />", "<c:logBase val=\"1.0000001\" />");
        Drawn("a trend line far ahead", powers, "<c:forward val=\"2\" />", "<c:forward val=\"4000000000\" />");
        using var bins = Data();
        bins.Sheets[0].AddChart(ChartKind.Histogram, "B1:B6", "E2:K16").Groups[0].Bins = new ChartBins(BinKind.Width, 10);
        Drawn("bins of next to nothing", bins, "<cx:binSize val=\"10\" />", "<cx:binSize val=\"1E-300\" />");
        using var nets = Data();
        nets.Sheets[0].Enter("A3", "");
        nets.Sheets[0].AddChart(ChartKind.Radar, "A1:C6", "E2:K16");
        Drawn("a net with a corner that has no name", nets, "<c:radarStyle ", "<c:radarStyle ");

        void Drawn(string what, Workbook book, string old, string text)
        {
            using var file = new MemoryStream();
            file.Write(book.ToArray());
            var found = false;
            using (var package = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true))
            {
                foreach (var entry in package.Entries.Where(e => e.FullName.StartsWith("xl/charts/chart", StringComparison.Ordinal)).ToList())
                {
                    using var part = entry.Open();
                    var markup = new StreamReader(part, Encoding.UTF8, leaveOpen: true).ReadToEnd();
                    if (!markup.Contains(old, StringComparison.Ordinal))
                        continue;
                    found = true;
                    part.Position = 0;
                    part.SetLength(0);
                    part.Write(Encoding.UTF8.GetBytes(markup.Replace(old, text, StringComparison.Ordinal)));
                }
            }
            Is($"{what}: said", true, found);
            var page = Task.Run(() => { using var opened = Workbook.Open(file.ToArray()); return XlsxConverter.ToHtml(opened).Contains("<svg", StringComparison.Ordinal); });
            Is($"{what}: drawn", true, page.Wait(TimeSpan.FromSeconds(30)) && page.Result);
        }
    }

    /// <summary>
    /// The kinds lie over one another in an order of their own, wherever the file has them, and one on the second axes over the same kind on the first; the legend names them so
    /// (measured in Excel: ten mixtures, each with its groups in three orders).
    /// </summary>
    void Layered()
    {
        foreach (var (series, wanted) in new[] { ("Dots Rope Posts Field", "Field Posts Rope Dots"), ("Rope High Posts Field", "Field Posts High Rope"), ("Rope Posts Cake Field", "Cake Field Posts Rope"), ("Rope Posts Net", "Posts Rope Net"), ("Rope Veil Field", "Field Veil Rope") })
        {
            using var book = Workbook.Create();
            var (sheet, names) = (book.Sheets[0], series.Split(' '));
            for (var row = 0; row < 9; row++)
            {
                sheet[row, 0] = row == 0 ? "" : "n" + row;
                for (var i = 0; i < names.Length; i++)
                    sheet[row, i + 1] = row == 0 ? names[i] : 2.0 + (row * (i + 2) + i) % 7;
            }
            var chart = sheet.AddChart(ChartKind.Column, $"A1:{(char)('A' + names.Length)}9", "J2:R24");
            foreach (var one in chart.Series.ToList())
            {
                one.Kind = one.Name switch { "Dots" => ChartKind.ScatterLines, "Rope" => ChartKind.Line, "Field" or "Veil" => ChartKind.Area, "Cake" => ChartKind.Pie, "Net" => ChartKind.Radar, _ => ChartKind.Column };
                if (one.Name is "High" or "Veil")
                    chart.Series.First(s => s.Name == one.Name).OnSecondAxis = true;
            }
            chart.Legend = LegendPosition.Bottom;
            var bytes = book.ToArray();
            foreach (var turned in new[] { false, true })
            {
                using var opened = Workbook.Open(turned ? Reversed(bytes) : bytes);
                var page = XlsxConverter.ToHtml(opened);
                Is($"the kinds of {series}{(turned ? ", turned round in the file" : "")}", wanted, string.Join(' ', names.OrderBy(n => page.LastIndexOf(">" + n + "<", StringComparison.Ordinal))));
            }
        }

        // The same workbook with the groups of its chart in the opposite order.
        static byte[] Reversed(byte[] bytes)
        {
            using var file = new MemoryStream();
            file.Write(bytes);
            using (var package = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true))
            {
                using var part = package.Entries.First(e => e.FullName.StartsWith("xl/charts/chart", StringComparison.Ordinal)).Open();
                var chart = XDocument.Load(part);
                var groups = chart.Descendants().Where(e => e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal) && e.Parent!.Name.LocalName == "plotArea").ToList();
                var before = groups[0].ElementsBeforeSelf().Last();
                groups.ForEach(g => g.Remove());
                before.AddAfterSelf(groups.AsEnumerable().Reverse());
                part.Position = 0;
                part.SetLength(0);
                chart.Save(part);
            }
            return file.ToArray();
        }
    }

    /// <summary>Every number of a chart stands there in the format of its own cell (measured in Excel: 22 charts with 14 mixtures of formats).</summary>
    void Formats()
    {
        string[] codes = ["0.00", "0%", "0.0\" x\"", "General", "#,##0.0"];
        using (var book = Mixed(out var sheet))
        {
            var chart = sheet.AddChart(ChartKind.Column, "A1:B6", "F2:M18");
            chart.Series[0].Labels = new() { Value = true };
            Shows("labels", book, ["3.50", "200%", "4.0 x", "8", "6.5"]);
            chart.Series[0].Labels = new() { Value = true, NumberFormat = "0.000" };
            Shows("labels with a format of their own", book, ["3.500", "2.000", "4.000", "8.000", "6.500"]);
            // The axis takes the format of the first cell, whatever stands in it.
            (chart.ValueAxis!.Maximum, chart.ValueAxis.MajorUnit) = (10, 5);
            Shows("the axis", book, ["0.00", "5.00", "10.00"]);
        }
        using (var book = Mixed(out var sheet))
        {
            for (var row = 1; row <= 5; row++)
                sheet[row, 0] = row * 1.5;
            Format(sheet, 0, 1);
            sheet.AddChart(ChartKind.Column, "A1:B6", "F2:M18").Series[0].Categories = "=$A$2:$A$6";
            Shows("names", book, ["150%", "3.0 x", "4.5", "6.0", "7.50"]);
            sheet.Charts.Single().DataTable = new();
            Shows("the table beneath", book, ["3.50", "200%", "4.0 x", "8", "6.5"]);
        }
        using (var book = Mixed(out var sheet))
        {
            Format(sheet, 1, 2);
            Format(sheet, 2, 0);
            var points = sheet.AddChart(ChartKind.Scatter, "C1:C6", "F2:M18");
            (points.Series[0].Categories, points.Series[0].Values, points.Legend) = ("=$B$2:$B$6", "=$C$2:$C$6", null);
            (points.CategoryAxis!.Minimum, points.CategoryAxis.Maximum, points.CategoryAxis.MajorUnit) = (0, 9, 3);
            Shows("the axis across of points, by the first number across", book, ["0.0 x", "3.0 x", "6.0 x", "9.0 x"]);
            points.Series[0].Labels = new() { Value = true };
            Shows("labels of points", book, ["1.25", "625%", "4.2 x", "2.5", "7.3"]);
        }
        using (var book = Mixed(out var sheet))
        {
            // A name from a cell without words is none; the room of the title stays.
            sheet.AddChart(ChartKind.Column, "A1:B6", "F2:M18").Title = "x";
            var bytes = Reworked(book.ToArray(), root => root.Descendants().First(e => e.Name.LocalName == "title").Elements().Where(e => e.Name.LocalName == "tx").Remove());
            Shows("a title by its only series", Workbook.Open(bytes), ["North"]);
            using var opened = Workbook.Open(bytes);
            opened.Sheets[0]["B1"] = CellValue.Empty;
            Is("a title by a cell without words", false, Regex.IsMatch(XlsxConverter.ToHtml(opened), "Chart Title|Diagrammtitel"));
        }

        void Format(Worksheet sheet, int column, int from)
        {
            for (var row = 0; row < 5; row++)
                sheet.SetNumberFormat(row + 1, column, codes[(row + from) % 5]);
        }

        Workbook Mixed(out Worksheet sheet)
        {
            var book = Workbook.Create("Data");
            (book.Culture, sheet) = (Culture.Get("en-US"), book.Sheets[0]);
            (sheet["B1"], sheet["C1"]) = ("North", "South");
            double[] north = [3.5, 2, 4, 8, 6.5], south = [1.25, 6.25, 4.2, 2.5, 7.25];
            for (var row = 0; row < 5; row++)
                (sheet[row + 1, 0], sheet[row + 1, 1], sheet[row + 1, 2]) = ("n" + (row + 1), north[row], south[row]);
            Format(sheet, 1, 0);
            return book;
        }

        void Shows(string what, Workbook book, string[] wanted)
        {
            // The cells themselves show the same words: only what is drawn counts.
            var words = Regex.Matches(string.Concat(Regex.Matches(XlsxConverter.ToHtml(book), "<svg.*?</svg>", RegexOptions.Singleline).Select(m => m.Value)), ">([^<>]+)</(?:text|tspan)>").Select(m => m.Groups[1].Value.Replace('\u00A0', ' ')).ToHashSet();
            Is(what, "", string.Join(", ", wanted.Where(w => !words.Contains(w))));
        }
    }

    static byte[] Reworked(byte[] bytes, Action<XElement> change)
    {
        using var file = new MemoryStream();
        file.Write(bytes);
        using (var package = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true))
        {
            using var part = package.Entries.First(e => e.FullName.StartsWith("xl/charts/chart", StringComparison.Ordinal)).Open();
            var chart = XDocument.Load(part);
            change(chart.Root!);
            part.Position = 0;
            part.SetLength(0);
            chart.Save(part);
        }
        return file.ToArray();
    }

    void Refusals()
    {
        using var book = Data();
        var sheet = book.Sheets[0];
        var funnel = sheet.AddChart(ChartKind.Funnel, "A1:B6", "E2:K16");
        var column = sheet.AddChart(ChartKind.Column, "A1:B6", "E20:K36");
        var before = string.Join(' ', ChartParts(book).Select(p => Markup(book, p)));
        Refused<InvalidOperationException>("bins of a funnel", () => funnel.Groups[0].Bins = new ChartBins(BinKind.Count, 4));
        Refused<InvalidOperationException>("a trend line of a funnel", () => funnel.Series[0].AddTrendline(new Trendline(TrendlineKind.Linear)));
        Refused<InvalidOperationException>("a total of a column", () => column.Series[0].Point(1).IsTotal = true);
        Refused<InvalidOperationException>("boxes of a column", () => column.Series[0].Box = new BoxDetails());
        // Lines and bars a kind has none of are passed over without a word (measured, 39-chart-pieces).
        column.Groups[0].UpDownBars = true;
        Refused<InvalidOperationException>("a floor of a flat chart", () => _ = column.Floor.Look.Fill);
        // 255 columns make as many series, one more is refused (measured).
        var wide = book.AddSheet("Wide");
        for (var i = 0; i < 256 * 257; i++)
            wide.SetValue(i / 256, i % 256, i % 97);
        Refused<InvalidOperationException>("a chart of 256 series", () => wide.AddChart(ChartKind.Column, "A1:IV257", "B2:J20"));
        Refused<InvalidOperationException>("256 series for a chart", () => column.SetData("Wide!A1:IV257"));
        Is("nothing changed", before, string.Join(' ', ChartParts(book).Select(p => Markup(book, p))));
        var full = wide.AddChart(ChartKind.Column, "A1:IU257", "B2:J20");
        Is("255 series", 255, full.Series.Count);
        Refused<InvalidOperationException>("one more", () => full.AddSeries("Wide!A1:A5"));
        full.Series[3].Filtered = true;
        Refused<InvalidOperationException>("256 series for a chart that hides one", () => full.SetData("A1:IV257"));
        Is("which stays hidden", (254, 255), (full.Series.Count, full.AllSeries.Count));
    }

    void Undone()
    {
        using var book = Data();
        var sheet = book.Sheets[0];
        using var opened = Saved(book);
        sheet = opened.Sheets[0];
        // Which sheet is in front is what the window shows, and no step.
        string All()
        {
            opened.ActiveSheet = opened.Sheets[0];
            var saved = Saved(opened);
            return string.Join('\n', saved.PartNames.Where(p => !p.StartsWith("/docProps", StringComparison.Ordinal)).Select(p => p + ": " + Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(saved.ReadPart(p)!))[..12]));
        }
        void Step(string what, Action act)
        {
            var before = All();
            opened.History.Begin(what);
            act();
            var after = All();
            Is($"{what}: something changed", false, before == after);
            opened.History.Undo();
            Is($"{what}: undone", before, All());
            opened.History.Redo();
            Is($"{what}: done again", after, All());
        }
        Step("a waterfall", () => sheet.AddChart(ChartKind.Waterfall, "A1:B6", "E2:K16"));
        Step("its total", () => sheet.Charts.First().Series[0].Point(4).IsTotal = true);
        Step("its connectors", () => sheet.Charts.First().Groups[0].ConnectorLines = false);
        Step("its title", () => sheet.Charts.First().Title = "Steps");
        Step("another kind", () => sheet.Charts.First().Kind = ChartKind.Treemap);
        Step("a classic kind", () => sheet.Charts.First().Kind = ChartKind.Column);
        Step("a second chart", () => sheet.AddChart(ChartKind.Line, "A1:C6", "E20:K36"));
        Step("a data table", () => sheet.Charts.Last().DataTable = new ChartTable());
        Step("a series set aside", () => sheet.Charts.Last().Series[1].Filtered = true);
        Step("a sheet of its own", () => sheet.Charts.Last().MoveToNewSheet());
        Step("back again", () => opened.Sheets[0].Charts.First().MoveTo(sheet));
        Step("a cell", () => sheet.Enter("B3", "77"));
        Step("a sheet deleted", () => { var copy = opened.CopySheet(sheet, after: sheet); opened.DeleteSheet(sheet); copy.Enter("B2", "5"); });
    }
}
