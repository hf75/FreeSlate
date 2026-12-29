using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// Charts of OpenDocument spreadsheets: what comes back of a chart that was written, what has to stand in the file for other
/// programs to draw it, and charts as those programs write them.
/// </summary>
public sealed partial class OdfChartSteps : SmallSteps
{
    public override string Name => "odfcharts";

    static readonly StyleColor Red = StyleColor.FromRgb(0xFF0000);

    public override void Run(string folder)
    {
        Kinds();
        Axes();
        Lines();
        Series();
        Round();
        Parts();
        Deep();
        Mixed();
        Tables();
        Places(folder);
        Others();
        Percent();
        Words();
        Pairs();
    }

    // --- There and back -------------------------------------------------------------------------------------------------

    /// <summary>A workbook with names, numbers and days, and a chart of some of them.</summary>
    static Workbook Book(ChartKind kind, string data, out Chart chart)
    {
        var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        (sheet["B1"], sheet["C1"], sheet["D1"], sheet["E1"], sheet["G1"], sheet["H1"]) = ("North", "South", "West", "East", "Up", "Down");
        double[,] numbers = { { 3, 5, 0.25, 40 }, { 6, 2, 0.5, 20 }, { 4, 7, 0.125, 30 }, { 8, 3, 0.75, 10 }, { 5, 6, 0.375, 25 } };
        for (var row = 0; row < 5; row++)
        {
            sheet[row + 1, 0] = "abcde"[row] + " name";
            for (var column = 0; column < 4; column++)
                sheet[row + 1, column + 1] = numbers[row, column];
            sheet[row + 1, 5] = new DateTime(2026, 3, 1).AddDays(row * 2).ToOADate();
            sheet.SetNumberFormat(row + 1, 5, "dd.mm.yyyy");
            (sheet[row + 1, 6], sheet[row + 1, 7]) = (0.5 + row * 0.25, 1.5 - row * 0.25);
        }
        chart = sheet.AddChart(kind, data, 20, 130, 360, 216);
        return book;
    }

    /// <summary>Changes a chart, saves the workbook as .ods, opens that and looks whether the chart says the same; then looks at the markup.</summary>
    /// <param name="written">What has to stand in the chart's file, and how often (0 for not at all).</param>
    void Loop(string what, ChartKind kind, string data, Action<Chart> change, Func<Chart, object?> tell, params (string Pattern, int Times)[] written)
    {
        using var book = Book(kind, data, out var chart);
        change(chart);
        var wanted = Told(tell(chart));
        var bytes = book.ToArray(WorkbookFormat.OpenDocument);
        using (var again = Workbook.Open(bytes))
            Is(what, wanted, again.Sheets[0].Charts.Count() == 1 ? Told(tell(again.Sheets[0].Charts.Single())) : "no chart");
        var text = Content(bytes);
        foreach (var (pattern, times) in written)
            Is($"{what}: {pattern}", times, Regex.Count(text, pattern));
    }

    /// <summary>The same of a chart whose markup is changed first, in a way the methods of this engine do not offer.</summary>
    void Edited(string what, ChartKind kind, string data, string pattern, string markup, Func<Chart, object?> tell, params (string Pattern, int Times)[] written)
    {
        byte[] changed;
        using (var book = Book(kind, data, out _))
            changed = Markup(book.ToArray(), pattern, markup);
        using var said = Workbook.Open(changed);
        var wanted = Told(tell(said.Sheets[0].Charts.Single()));
        var bytes = said.ToArray(WorkbookFormat.OpenDocument);
        using (var again = Workbook.Open(bytes))
            Is(what, wanted, Told(tell(again.Sheets[0].Charts.Single())));
        var text = Content(bytes);
        foreach (var (part, times) in written)
            Is($"{what}: {part}", times, Regex.Count(text, part));
    }

    static byte[] Markup(byte[] package, string pattern, string markup)
    {
        using var stream = new MemoryStream();
        stream.Write(package);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            var part = zip.Entries.First(e => e.FullName.StartsWith("xl/charts/chart", StringComparison.Ordinal));
            string said;
            using (var reader = new StreamReader(part.Open()))
                said = reader.ReadToEnd();
            var made = Regex.Replace(said, pattern, markup.Replace("$", "$$", StringComparison.Ordinal), RegexOptions.Singleline);
            if (made == said)
                throw new InvalidOperationException("The chart holds nothing like " + pattern);
            var name = part.FullName;
            part.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(name).Open());
            writer.Write(made);
        }
        return stream.ToArray();
    }

    static string Told(object? value) => value switch
    {
        null => "none",
        string text => text,
        IFormattable number => number.ToString(null, CultureInfo.InvariantCulture),
        System.Collections.IEnumerable all => "[" + string.Join("; ", all.Cast<object?>().Select(Told)) + "]",
        System.Runtime.CompilerServices.ITuple parts => "(" + string.Join(", ", Enumerable.Range(0, parts.Length).Select(i => Told(parts[i]))) + ")",
        _ => value.ToString() ?? "",
    };

    static string Content(byte[] package, string part = "Object 1/content.xml")
    {
        using var zip = new ZipArchive(new MemoryStream(package));
        using var reader = new StreamReader((zip.GetEntry(part) ?? throw new InvalidOperationException("no " + part)).Open());
        return reader.ReadToEnd();
    }

    static IEnumerable<XElement> All(XContainer holder, string name) => holder.Descendants().Where(e => e.Name.LocalName == name);

    /// <summary>What the series of a chart are made of.</summary>
    static object Made(Chart chart) => chart.Series.Select(s => (s.Kind, s.OnSecondAxis, s.Values, s.Categories, s.Sizes, s.NameFormula, s.Name)).ToList();

    void Kinds()
    {
        foreach (var kind in Enum.GetValues<ChartKind>().Where(k => k < ChartKind.Waterfall))
        {
            // Points and bubbles have numbers along both axes; what prices a stock had needs three to five series.
            var data = kind is >= ChartKind.Scatter and <= ChartKind.ScatterLinesMarkers ? "B1:C6" : kind is ChartKind.Bubble or ChartKind.Bubble3D ? "B1:D6"
                : kind is ChartKind.StockHighLowClose ? "A1:D6" : kind is ChartKind.StockOpenHighLowClose or ChartKind.StockVolumeHighLowClose ? "A1:E6" : kind is ChartKind.StockVolumeOpenHighLowClose ? "A1:F6"
                : kind is ChartKind.Pie or ChartKind.PieExploded or ChartKind.Pie3D or ChartKind.Pie3DExploded or ChartKind.PieOfPie or ChartKind.BarOfPie ? "A1:B6" : "A1:D6";
            Loop($"kind {kind}", kind, data, _ => { }, c => (c.Kind, Made(c)));
        }
    }

    void Axes()
    {
        static object Scale(Chart c) => new[] { c.CategoryAxis, c.ValueAxis, c.SecondValueAxis }.Select(a => a == null ? null : (object)(a.Minimum, a.Maximum, a.MajorUnit, a.MinorUnit, a.LogBase, a.Reversed, a.NumberFormat, a.Visible));
        Loop("scale", ChartKind.Column, "A1:C6", c =>
        {
            var a = c.ValueAxis!;
            (a.Minimum, a.Maximum, a.MajorUnit, a.MinorUnit, a.Reversed, a.NumberFormat) = (-2, 12, 4, 1, true, "0.00");
        }, Scale);
        Loop("logarithmic", ChartKind.Column, "A1:C6", c => c.ValueAxis!.LogBase = 10, Scale);
        Loop("another base", ChartKind.Column, "A1:C6", c => c.ValueAxis!.LogBase = 2, Scale);
        foreach (var format in new[] { "General", "0%", "0.0 %", "#,##0.00", "0\" pcs\"", "0.00E+00" })
            Loop($"format {format}", ChartKind.Column, "A1:C6", c => c.ValueAxis!.NumberFormat = format, Scale);
        Loop("numbers of shares without the sign", ChartKind.ColumnPercent, "A1:C6", c => c.ValueAxis!.NumberFormat = "0.00", Scale);
        Loop("turned category axis", ChartKind.Bar, "A1:C6", c => (c.CategoryAxis!.Reversed, c.CategoryAxis.LabelEvery) = (true, 2), c => (c.CategoryAxis!.Reversed, c.CategoryAxis.LabelEvery));
        Loop("ticks, labels and lines", ChartKind.Line, "A1:C6", c =>
        {
            var (across, up) = (c.CategoryAxis!, c.ValueAxis!);
            (across.MajorTicks, across.MinorTicks, across.Labels, across.GridLines) = (TickMarks.Cross, TickMarks.Inside, TickLabels.Low, true);
            (up.MajorTicks, up.MinorTicks, up.Labels, up.GridLines, up.MinorGridLines) = (TickMarks.None, TickMarks.Outside, TickLabels.High, false, true);
        }, c => new[] { c.CategoryAxis!, c.ValueAxis! }.Select(a => (a.MajorTicks, a.MinorTicks, a.Labels, a.GridLines, a.MinorGridLines)));
        Loop("where the axes cross", ChartKind.Line, "A1:C6", c => (c.ValueAxis!.CrossesAt, c.CategoryAxis!.BetweenMarks) = (4, false), c => (c.ValueAxis!.CrossesAt, c.CategoryAxis!.CrossesAt, c.CategoryAxis.BetweenMarks, c.ValueAxis.BetweenMarks));
        Loop("titles", ChartKind.Column, "A1:C6", c => (c.Title, c.CategoryAxis!.Title, c.ValueAxis!.Title) = ("All of it", "across", "up"), c => (c.Title, c.TitleFormula, c.CategoryAxis!.Title, c.ValueAxis!.Title));
        Loop("titles from cells", ChartKind.Column, "A1:C6", c => (c.TitleFormula, c.ValueAxis!.TitleFormula) = ("=$D$1", "=$E$1"), c => (c.Title, c.TitleFormula, c.ValueAxis!.Title, c.ValueAxis.TitleFormula));
        Loop("days", ChartKind.Line, "F1:F6", c => c.Series[0].Categories = "=$F$2:$F$6", c => (c.CategoryAxis!.ShowsDates, c.CategoryAxis.Kind), ("axis-type=\"date\"", 1));
        Loop("days as names", ChartKind.Line, "F1:F6", c => (c.Series[0].Categories, c.CategoryAxis!.Kind) = ("=$F$2:$F$6", AxisKind.Categories), c => c.CategoryAxis!.ShowsDates, ("axis-type=\"text\"", 1));
        // Whether the names decide of which kind the axis is; numbers counted as days are said to be days.
        Loop("a kind left to the names", ChartKind.Column, "A1:C6", c => c.CategoryAxis!.Kind = AxisKind.Automatic, c => (c.CategoryAxis!.ShowsDates, c.CategoryAxis.Kind), ("axis-type=\"text\" c:auto=\"1\"", 1));
        Loop("a kind that is said", ChartKind.Column, "A1:C6", c => c.CategoryAxis!.Kind = AxisKind.Categories, c => (c.CategoryAxis!.ShowsDates, c.CategoryAxis.Kind), ("c:auto=\"[01]\"", 0));
        Loop("numbers counted as days", ChartKind.Line, "B1:C6", c => (c.Series[0].Categories, c.CategoryAxis!.Kind) = ("=$B$2:$B$6", AxisKind.Dates), c => (c.CategoryAxis!.ShowsDates, c.CategoryAxis.Kind), ("axis-type=\"date\"", 1));
        // LibreOffice knows thousands and their powers; of other units it is given the numbers themselves, without the unit's name.
        foreach (var unit in new[] { 1000.0, 1e6, 250 })
            Loop($"counted in units of {unit}", ChartKind.Column, "A1:C6", c => (c.ValueAxis!.DisplayUnit, c.ValueAxis.NumberFormat) = (unit, "0.000"), c => (c.ValueAxis!.DisplayUnit, c.ValueAxis.DisplayUnitLabel, c.ValueAxis.NumberFormat),
                ("number:display-factor=", unit == 250 ? 0 : 1), ("<chart:title [^>]*c:dispUnitsLbl", unit == 250 ? 0 : 1), ("<c:title [^>]*c:dispUnitsLbl", unit == 250 ? 1 : 0));
        Loop("a unit that is not named", ChartKind.Column, "A1:C6", c => (c.ValueAxis!.DisplayUnit, c.ValueAxis.DisplayUnitLabel) = (100, false), c => (c.ValueAxis!.DisplayUnit, c.ValueAxis.DisplayUnitLabel, c.ValueAxis.Title));
    }

    void Lines()
    {
        static object Bars(Chart c) => c.Series.Select(s => (s.ErrorBars, s.HorizontalErrorBars)).ToList();
        foreach (var amount in new[] { ErrorAmount.Fixed, ErrorAmount.Percent, ErrorAmount.StandardDeviation, ErrorAmount.StandardError })
            Loop($"error bars {amount}", ChartKind.Column, "A1:C6", c => c.Series[0].ErrorBars = new(amount, amount == ErrorAmount.StandardError ? 1 : 2) { Minus = amount != ErrorAmount.Percent }, Bars);
        Loop("error bars without caps", ChartKind.Column, "A1:C6", c => c.Series[0].ErrorBars = new(ErrorAmount.Fixed, 1) { Cap = false }, Bars);
        Loop("error bars from cells", ChartKind.Line, "A1:B6", c => c.Series[0].ErrorBars = new(ErrorAmount.Custom) { PlusValues = "=Data!$G$2:$G$6", MinusValues = "=Data!$H$2:$H$6" }, Bars);
        Loop("error bars of points", ChartKind.Scatter, "B1:C6", c => (c.Series[0].ErrorBars, c.Series[0].HorizontalErrorBars) = (new(ErrorAmount.Fixed, 1) { Minus = false }, new(ErrorAmount.Percent, 10) { Plus = false }), Bars);
        // A single number goes for all points: written as an amount for all, which other programs read so too.
        static string Literal(params double[] numbers) => $"<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val=\"{numbers.Length}\"/>{string.Concat(numbers.Select((n, i) => $"<c:pt idx=\"{i}\"><c:v>{n.ToString(CultureInfo.InvariantCulture)}</c:v></c:pt>"))}</c:numLit>";
        static string Own(double[] plus, double[] minus) =>
            $"</c:tx><c:spPr/><c:errBars><c:errDir val=\"y\"/><c:errBarType val=\"both\"/><c:errValType val=\"cust\"/><c:noEndCap val=\"0\"/><c:plus>{Literal(plus)}</c:plus><c:minus>{Literal(minus)}</c:minus></c:errBars>";
        Edited("one number for all", ChartKind.Column, "A1:B6", "</c:tx><c:spPr>.*?</c:spPr>", Own([2], [1]), c => c.Series[0].ErrorBars?.Amount,
            ("chart:error-category=\"constant\"", 1), ("chart:error-upper-limit=\"2\"", 1), ("chart:error-lower-limit=\"1\"", 1), ("table:name=\"local-table\"", 0));
        // Several numbers stand in the chart's own table, and with them all the others of the chart.
        Edited("numbers of its own for each", ChartKind.Column, "A1:B6", "</c:tx><c:spPr>.*?</c:spPr>", Own([2, 1, 0.5, 1, 2], [1, 1, 1, 1, 1]), c => (c.Series[0].ErrorBars?.Amount, Made(c)),
            ("chart:error-category=\"cell-range\"", 1), ("table:name=\"local-table\"", 1));

        static object Trends(Chart c) => c.Series.Select(s => (s.Trendlines, s.Trendlines.Select((_, i) => (s.TrendlineWords(i), s.TrendlineFormat(i))).ToList())).ToList();
        foreach (var kind in Enum.GetValues<TrendlineKind>())
            Loop($"trend line {kind}", ChartKind.Scatter, "B1:C6", c => c.Series[0].AddTrendline(new(kind, 3)
            {
                Name = "tends", Forward = kind == TrendlineKind.MovingAverage ? 0 : 1.5, Backward = kind is TrendlineKind.Linear ? 0.5 : 0, ShowEquation = kind is TrendlineKind.Linear or TrendlineKind.Polynomial, ShowRSquared = kind is TrendlineKind.Linear or TrendlineKind.Power,
            }), Trends, ("<chart:equation [^>]*svg:x=\"[^\"]*\" svg:y=\"[^\"]*\" c:auto=\"1\"", kind is TrendlineKind.Linear or TrendlineKind.Polynomial or TrendlineKind.Power ? 1 : 0),
                // Other programs show all digits where nothing else is said.
                ("c:formatCode=\"General\"", kind is TrendlineKind.Linear or TrendlineKind.Polynomial or TrendlineKind.Power ? 1 : 0));
        Loop("words and format of a trend line", ChartKind.Scatter, "B1:C6", c =>
        {
            c.Series[0].AddTrendline(new(TrendlineKind.Linear) { ShowEquation = true, Intercept = 2 });
            c.Series[0].AddTrendline(new(TrendlineKind.Logarithmic) { ShowEquation = true });
            c.Series[0].SetTrendlineWords(0, "goes up");
            c.Series[0].SetTrendlineFormat(1, "0.000");
        }, Trends);

        Loop("the mean", ChartKind.Column, "A1:C6", c =>
        {
            c.Series[1].ShowsMean = true;
            (c.Series[1].MeanLook.LineColor, c.Series[1].MeanLook.LineWidth) = (Red, 2.25);
        }, c => c.Series.Select(s => (s.ShowsMean, s.ShowsMean ? s.MeanLook.LineColor?.Argb & 0xFFFFFF : null, s.ShowsMean ? s.MeanLook.LineWidth : 0)), ("chart:mean-value=\"true\"", 1), ("<chart:mean-value ", 1));
        using (var book = Book(ChartKind.Pie, "A1:B6", out var pie))
            Refused<InvalidOperationException>("the mean of a pie", () => pie.Series[0].ShowsMean = true);
        using (var book = Book(ChartKind.Line, "A1:B6", out var line))
        {
            line.Series[0].ShowsMean = true;
            using (var again = Workbook.Open(book.ToArray()))
                Is("the mean in .xlsx", true, again.Sheets[0].Charts.Single().Series[0].ShowsMean);
            line.Series[0].ShowsMean = false;
            Is("no mean any more", false, line.Series[0].ShowsMean);
            Refused<InvalidOperationException>("the look of no mean", () => _ = line.Series[0].MeanLook);
        }
    }

    void Series()
    {
        // LibreOffice takes a name of a series only in quotation marks.
        Loop("typed names", ChartKind.Column, "A1:C6", c => (c.Series[0].Name, c.Series[1].Name) = ("plain", "with \"marks\""), Made, ("loext:label-string=\"&quot;plain&quot;\"", 1), ("loext:label-string=\"&quot;with &quot;&quot;marks&quot;&quot;&quot;\"", 1));
        Loop("looks", ChartKind.LineMarkers, "A1:C6", c =>
        {
            var s = c.Series[0];
            (s.Marker, s.MarkerSize, s.Smooth, s.Color) = (MarkerSymbol.Diamond, 9, true, Red);
            (s.Look.LineWidth, s.Look.LineDash) = (3, LineDash.Dash);
            c.Series[1].Marker = MarkerSymbol.None;
        }, c => (c.Series[0].Color?.Argb & 0xFFFFFF, c.Series.Select(s => (s.Marker, s.Marker == MarkerSymbol.None ? 0 : s.MarkerSize, s.Smooth, s.Look.LineWidth, s.Look.LineDash))));
        Loop("points", ChartKind.Column, "A1:C6", c =>
        {
            c.Series[0].Point(2).Look.Fill = Red;
            c.Series[0].Labels = new() { Value = true, Category = true, Position = DataLabelPosition.InsideEnd, Separator = "; ", NumberFormat = "0.0" };
            c.Series[1].Point(1).Label = new() { Value = true };
            c.Series[1].Point(3).Caption = "look here";
        }, c => (c.Series[0].Point(2).Look.Fill?.Argb & 0xFFFFFF, c.Series[0].Point(1).Look.Fill?.Argb == Red.Argb, c.Series[0].Labels, c.Series[1].Labels, c.Series[1].Point(1).Label != null, c.Series[1].Point(3).Caption));
        Loop("gaps", ChartKind.Column, "A1:C6", c => (c.Groups[0].GapWidth, c.Groups[0].Overlap, c.EmptyCells) = (35, -20, EmptyCells.Zero), c => (c.Groups[0].GapWidth, c.Groups[0].Overlap, c.EmptyCells));
        Loop("rows as series", ChartKind.Column, "A1:D4", c => c.SetData("A1:D4", true), Made);

        // A series whose column is hidden is not drawn, whatever the file format.
        using var book = Book(ChartKind.Column, "A1:D6", out var chart);
        book.Sheets[0].HideColumns(2, 2);
        foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.OpenDocument })
        {
            using var again = Workbook.Open(book.ToArray(format));
            var drawn = XlsxConverter.ToHtml(again);
            Is($"names in the legend with a hidden column, {format}", (true, false, true), (Shown(drawn, "North", 2), Shown(drawn, "South", 1), Shown(drawn, "West", 2)));
        }

        static bool Shown(string page, string word, int times) => Regex.Count(page, $@"\b{word}\b") >= times;
    }

    void Round()
    {
        // LibreOffice draws a ring only where its series call themselves pies.
        Loop("ring", ChartKind.Doughnut, "A1:C6", c => (c.Groups[0].HoleSize, c.Groups[0].FirstSliceAngle) = (60, 90), c => (c.Kind, c.Groups[0].HoleSize, c.Groups[0].FirstSliceAngle, Made(c)),
            ("<chart:chart [^>]*chart:class=\"chart:ring\"", 1), ("<chart:series [^>]*chart:class=\"chart:circle\"", 2), ("<chart:series [^>]*chart:class=\"chart:ring\"", 0));
        // "90deg" is where both programs begin at the top; a plain number counts from the right and against the clock.
        Loop("pie from the top", ChartKind.Pie, "A1:B6", _ => { }, c => c.Groups[0].FirstSliceAngle ?? 0, ("chart:angle-offset=\"90deg\"", 2));
        Loop("pie from elsewhere", ChartKind.Pie, "A1:B6", c => c.Groups[0].FirstSliceAngle = 60, c => c.Groups[0].FirstSliceAngle ?? 0, ("chart:angle-offset=\"30\"", 2));
        Loop("pie pulled apart", ChartKind.Pie, "A1:B6", c => (c.Series[0].Point(1).Explosion, c.Series[0].Labels) = (20, new() { Value = false, Percent = true, Category = true, Position = DataLabelPosition.OutsideEnd, Separator = ", " }), c => (c.Kind, c.Series[0].Point(1).Explosion, c.Series[0].Point(0).Explosion, c.Series[0].Labels));
        Loop("entries left out of a ring's legend", ChartKind.Doughnut, "A1:B6", c => c.HiddenLegendEntries = [1, 3], c => c.HiddenLegendEntries, ("loext:hide-legend=\"true\"", 2));
        Loop("pie of pie", ChartKind.PieOfPie, "A1:B6", c =>
        {
            var g = c.Groups[0];
            (g.Split, g.SecondPlotSize, g.GapWidth) = (new(PieSplitKind.Value, 5), 60, 80);
        }, c => (c.Groups[0].Split, c.Groups[0].SecondPlotSize, c.Groups[0].GapWidth, c.Groups[0].SeriesLines));
        Loop("bar of pie without lines", ChartKind.BarOfPie, "A1:B6", c => (c.Groups[0].Split, c.Groups[0].SeriesLines) = (new(PieSplitKind.Position, 3), false), c => (c.Kind, c.Groups[0].Split, c.Groups[0].SeriesLines));
        // By the standard, and in LibreOffice, a net goes against the clock unless its axis is reversed.
        Loop("net", ChartKind.Radar, "A1:C6", _ => { }, c => (c.CategoryAxis!.Reversed, Made(c)), ("chart:reverse-direction=\"true\"", 1));
        Loop("net the other way", ChartKind.RadarMarkers, "A1:C6", c => c.CategoryAxis!.Reversed = true, c => (c.CategoryAxis!.Reversed, c.Series.Select(s => s.Marker)), ("chart:reverse-direction=\"true\"", 0));
        Loop("filled net", ChartKind.RadarFilled, "A1:C6", c => c.Series[0].Color = Red, c => (c.Kind, c.Series[0].Color?.Argb & 0xFFFFFF), ("chart:filled-radar", 0));
        Loop("bubbles", ChartKind.Bubble, "B1:D6", c =>
        {
            (c.Groups[0].BubbleScale, c.Groups[0].SizesAreWidths, c.Groups[0].ShowsNegativeBubbles) = (150, true, true);
            c.Series[0].Labels = new() { Value = true, BubbleSize = true, Position = DataLabelPosition.Above, Separator = "; " };
        }, c => (c.Groups[0].BubbleScale, c.Groups[0].SizesAreWidths, c.Groups[0].ShowsNegativeBubbles, c.Series[0].Labels, Made(c)));
    }

    void Parts()
    {
        Loop("lines between and below", ChartKind.Line, "A1:C6", c =>
        {
            var g = c.Groups[0];
            (g.DropLines, g.HighLowLines, g.UpDownBars, g.GapWidth) = (true, true, true, 70);
            (g.UpBarLook.Fill, g.DropLineLook.LineColor) = (Red, Red);
        }, c => (c.Groups[0].DropLines, c.Groups[0].HighLowLines, c.Groups[0].UpDownBars, c.Groups[0].GapWidth, c.Groups[0].UpBarLook.Fill?.Argb & 0xFFFFFF, c.Groups[0].DropLineLook.LineColor?.Argb & 0xFFFFFF));
        // The table beneath a chart stands directly in the chart: LibreOffice finds it nowhere else.
        Loop("data table", ChartKind.Column, "A1:C6", c => c.DataTable = new() { VerticalLines = false, LegendKeys = false }, c => c.DataTable, ("<loext:data-table |<chart:data-table ", 1), ("<chart:plot-area.*<(loext|chart):data-table .*</chart:plot-area>", 0));
        foreach (var place in Enum.GetValues<LegendPosition>())
            Loop($"legend {place}", ChartKind.Column, "A1:C6", c => c.Legend = place, c => (c.Legend, c.LegendOverlay));
        Loop("legend over the plot", ChartKind.Column, "A1:C6", c => (c.Legend, c.LegendOverlay) = (LegendPosition.Right, true), c => (c.Legend, c.LegendOverlay));
        Loop("no legend", ChartKind.Column, "A1:C6", c => c.Legend = null, c => c.Legend);
        Loop("an entry left out of the legend", ChartKind.Column, "A1:D6", c => c.HiddenLegendEntries = [1], c => c.HiddenLegendEntries);
        static string Placed(ChartPlace? p) => p == null ? "none" : string.Create(CultureInfo.InvariantCulture, $"{p.Left:0.00} {p.Top:0.00} {p.Width:0.00} {p.Height:0.00} {p.Inside}");
        Loop("places", ChartKind.Column, "A1:C6", c => (c.Title, c.TitlePlace, c.PlotPlace, c.LegendPlace) = ("Here", new(0.1, 0.05), new(0.2, 0.25, 0.5, 0.5) { Inside = true }, new(0.75, 0.4, 0.2, 0.3)), c => (Placed(c.PlotPlace), Placed(c.LegendPlace), c.TitlePlace is { } t ? $"{t.Left:0.00} {t.Top:0.00}" : "none"));
        Loop("round corners", ChartKind.Column, "A1:C6", c => c.RoundedCorners = true, c => c.RoundedCorners);
    }

    void Deep()
    {
        Loop("columns in depth", ChartKind.Column3DDeep, "A1:C6", c => (c.View, c.DepthPercent, c.HeightPercent, c.RightAngleAxes, c.Groups[0].GapDepth) = ((25, 40), 150, 60, false, 80), c => (c.Kind, c.View, c.DepthPercent, c.HeightPercent, c.RightAngleAxes, c.Groups[0].GapDepth));
        Loop("lines in depth", ChartKind.Line3D, "A1:C6", c => c.Series[0].Color = Red, c => (c.Kind, c.Series[0].Color?.Argb & 0xFFFFFF, c.View));
        Loop("walls", ChartKind.Column3D, "A1:C6", c => (c.Floor.Look.Fill, c.BackWall.Look.Fill) = (Red, StyleColor.FromRgb(0x00FF00)), c => (c.Floor.Look.Fill?.Argb & 0xFFFFFF, c.BackWall.Look.Fill?.Argb & 0xFFFFFF));
        Loop("bodies", ChartKind.Column3D, "A1:C6", c => (c.Series[0].Shape, c.Series[1].Shape) = (ColumnShape.Cylinder, ColumnShape.Cone), c => c.Series.Select(s => s.Shape));
    }

    /// <summary>What titles, labels and names say beyond the words the standard has for them.</summary>
    void Words()
    {
        static string Of(XElement? element, string name) => (string?)element?.Attribute(name) ?? "none";
        static XElement Letters(string words) => XElement.Parse($"<c:txPr xmlns:c=\"{ChartMarkup}\" xmlns:a=\"{DrawingMarkup}\"><a:bodyPr {words}/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr/></a:p></c:txPr>");
        static XElement Rich(string paragraphs) => XElement.Parse($"<c:tx xmlns:c=\"{ChartMarkup}\" xmlns:a=\"{DrawingMarkup}\"><c:rich><a:bodyPr/><a:lstStyle/>{paragraphs}</c:rich></c:tx>");
        static XElement Framed() => XElement.Parse($"<c:spPr xmlns:c=\"{ChartMarkup}\" xmlns:a=\"{DrawingMarkup}\"><a:solidFill><a:srgbClr val=\"FFFF00\"/></a:solidFill><a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln></c:spPr>");

        Marked("a unit with words, a place and a frame of its own", ChartKind.Column, "A1:C6", c => c.ValueAxis!.DisplayUnit = 1000, root =>
        {
            var label = All(root, "dispUnitsLbl").Single();
            label.ReplaceNodes(XElement.Parse($"<c:layout xmlns:c=\"{ChartMarkup}\"><c:manualLayout><c:x val=\"0.1\"/><c:y val=\"0.05\"/></c:manualLayout></c:layout>"), Rich("<a:p><a:r><a:rPr b=\"0\"/><a:t>in heaps</a:t></a:r></a:p>"), Framed());
        }, root => All(root, "dispUnitsLbl").Select(l => (string.Concat(All(l, "t").Select(t => t.Value)), All(l, "srgbClr").Take(2).Select(s => Of(s, "val")).ToList(), All(l, "manualLayout").Elements().Select(v => Of(v, "val")).ToList())));
        Marked("lines of a title at the right", ChartKind.Column, "A1:C6", c => c.Title = "x", root =>
            All(root, "title").First().Elements().First(e => e.Name.LocalName == "tx").ReplaceWith(Rich("<a:p><a:pPr algn=\"r\"/><a:r><a:t>A longer line</a:t></a:r></a:p><a:p><a:pPr algn=\"r\"/><a:r><a:t>brief</a:t></a:r></a:p>")),
            root => All(All(root, "title").First(), "r").Select(r => Of(All(r.Parent!, "pPr").FirstOrDefault(), "algn")).Distinct());
        Marked("letters of labels one upon the other", ChartKind.Column, "A1:C6", c => c.Series[0].Labels = new() { Value = true }, root =>
        {
            var labels = All(root, "dLbls").First(l => l.Parent!.Name.LocalName == "ser");
            All(labels, "txPr").ToList().ForEach(e => e.Remove());
            All(labels, "showLegendKey").First().AddBeforeSelf(Letters("rot=\"0\" vert=\"wordArtVert\""));
        }, root => All(root, "dLbls").SelectMany(l => All(l, "bodyPr")).Select(e => Of(e, "vert")).Distinct());
        // Where it crosses at zero because that is said its title keeps its side.
        Marked("crossing where zero is said", ChartKind.Column, "A1:C6", _ => { }, root =>
        {
            var crosses = All(root, "catAx").Single().Elements().Single(e => e.Name.LocalName == "crosses");
            crosses.ReplaceWith(new XElement(crosses.Name.Namespace + "crossesAt", new XAttribute("val", 0)));
        }, root => All(root, "catAx").Single().Elements().Where(e => e.Name.LocalName.StartsWith("crosses", StringComparison.Ordinal)).Select(e => (e.Name.LocalName, Of(e, "val"))));
        // Numbers a chart holds itself, each in a format of its own; a pie shows its names so.
        static XElement Numbers(XNamespace c, params (double Number, string? Format)[] points) => new(c + "numLit", new XElement(c + "formatCode", "0.0"), new XElement(c + "ptCount", new XAttribute("val", points.Length)),
            points.Select((p, i) => new XElement(c + "pt", new XAttribute("idx", i), p.Format != null ? new XAttribute("formatCode", p.Format) : null, new XElement(c + "v", p.Number.ToString(CultureInfo.InvariantCulture)))));
        foreach (var kind in new[] { ChartKind.Column, ChartKind.Pie })
        {
            Marked($"numbers of a {kind} in formats of their own", kind, "A1:B6", c => c.Series[0].Labels = new() { Value = true }, root =>
            {
                XNamespace c = ChartMarkup;
                All(root, "cat").Single().ReplaceNodes(Numbers(c, (1.5, null), (2, "0%"), (3, "0.00\" x\"")));
                All(root, "val").Single().ReplaceNodes(Numbers(c, (4, "0.00"), (5, null), (6, "0\" y\"")));
            }, root => new[] { "cat", "val" }.Select(n => All(root, n).Single()).Select(n => All(n, "pt").Select(p => ((string?)p.Attribute("formatCode") ?? All(n, "formatCode").First().Value, p.Value.Trim())).ToList()));
        }
        // One point has no label where the others have theirs, another shows its numbers in a way of its own; shares beside values have the values' format.
        foreach (var kind in new[] { ChartKind.Column, ChartKind.Line, ChartKind.Pie })
        {
            Marked($"labels of single points of a {kind}", kind, "A1:B6", c => c.Series[0].Labels = new() { Value = true, Percent = kind == ChartKind.Pie }, root =>
            {
                XNamespace c = ChartMarkup;
                XElement Say(string name, object value) => new(c + name, new XAttribute("val", value));
                XElement Own(int index, string code, bool value, bool share) => new(c + "dLbl", Say("idx", index), new XElement(c + "numFmt", new XAttribute("formatCode", code), new XAttribute("sourceLinked", 0)), Say("showLegendKey", 0),
                    Say("showVal", value ? 1 : 0), Say("showCatName", 0), Say("showSerName", 0), Say("showPercent", share ? 1 : 0), Say("showBubbleSize", 0));
                var pie = kind == ChartKind.Pie;
                All(root, "dLbls").First().AddFirst(new XElement(c + "dLbl", Say("idx", 1), Say("delete", 1)), Own(2, "0.00%", true, pie), pie ? Own(3, "0.0%", false, true) : null);
            }, root => (All(root, "dLbl").Select(l => (l.Element(XName.Get("idx", ChartMarkup))!.Attribute("val")!.Value, All(l, "delete").Count(), (string?)All(l, "numFmt").SingleOrDefault()?.Attribute("formatCode"))).ToList(),
                All(root, "dLbls").First().Elements().Count(e => e.Name.LocalName == "numFmt" && (string?)e.Attribute("sourceLinked") == "0")));
        }
        Loop("labels beyond the end of the axis", ChartKind.Column, "A1:B6", _ => { }, c => c.Root.Descendants().Where(e => e.Name.LocalName == "showDLblsOverMax").Select(e => (string?)e.Attribute("val")).ToList(), ("c:showDLblsOverMax=\"0\"", 1));
        // Names at the second axes may be others than those at the first.
        Loop("other names at the second axes", ChartKind.Column, "A1:C6", c => (c.Series[1].Kind, c.Series[1].OnSecondAxis, c.Series[1].Categories) = (ChartKind.Line, true, "=$G$2:$G$6"), Made, ("<chart:categories ", 2));
        Loop("the same names at both axes", ChartKind.Column, "A1:C6", c => (c.Series[1].Kind, c.Series[1].OnSecondAxis) = (ChartKind.Line, true), Made, ("<chart:categories table:cell-range-address=\"Data\\.\\$A\\$2:", 2));
        Marked("typed names at the second axes", ChartKind.Column, "A1:C6", c => (c.Series[1].Kind, c.Series[1].OnSecondAxis) = (ChartKind.Line, true), root =>
        {
            XNamespace c = ChartMarkup;
            All(root, "cat").Last().ReplaceNodes(new XElement(c + "strLit", new XElement(c + "ptCount", new XAttribute("val", 5)), Enumerable.Range(0, 5).Select(i => new XElement(c + "pt", new XAttribute("idx", i), new XElement(c + "v", "vwxyz"[i])))));
        }, root => All(root, "cat").Select(n => string.Concat(All(n, "v").Select(v => v.Value))));
    }

    const string ChartMarkup = "http://schemas.openxmlformats.org/drawingml/2006/chart", DrawingMarkup = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>A chart whose markup is changed before the workbook is saved, and what the markup says after it was written as .ods and read again.</summary>
    void Marked(string what, ChartKind kind, string data, Action<Chart> change, Action<XElement> markup, Func<XElement, object?> tell, params (string Pattern, int Times)[] written)
    {
        using var book = Book(kind, data, out var chart);
        change(chart);
        using var said = Workbook.Open(Rewritten(book.ToArray(), markup));
        var wanted = Told(tell(said.Sheets[0].Charts.Single().Root));
        var bytes = said.ToArray(WorkbookFormat.OpenDocument);
        using (var again = Workbook.Open(bytes))
            Is(what, wanted, Told(tell(again.Sheets[0].Charts.Single().Root)));
        var text = Content(bytes);
        foreach (var (pattern, times) in written)
            Is($"{what}: {pattern}", times, Regex.Count(text, pattern));
    }

    static byte[] Rewritten(byte[] package, Action<XElement> markup)
    {
        using var stream = new MemoryStream();
        stream.Write(package);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            using var part = zip.Entries.First(e => e.FullName.StartsWith("xl/charts/chart", StringComparison.Ordinal)).Open();
            var chart = XDocument.Load(part);
            markup(chart.Root!);
            part.Position = 0;
            part.SetLength(0);
            chart.Save(part);
        }
        return stream.ToArray();
    }

    /// <summary>Shapes on a chart: what lies more across than along is anchored by its box turned by a quarter.</summary>
    void Pairs()
    {
        using var book = Book(ChartKind.Column, "A1:C6", out var chart);
        foreach (var (turn, i) in new[] { 0, 30, 44, 46, 90, 134, 136, 200, 270, 300 }.Select((t, i) => (t, i)))
            chart.AddShape(i % 2 == 0 ? "homePlate" : "rect", 20 + i % 5 * 65, 20 + i / 5 * 90, 50, 24, "T" + turn).Rotation = turn;
        static string Tell(Chart of) => string.Join(" | ", of.Shapes.Select(s => string.Create(CultureInfo.InvariantCulture, $"{s.Text} {s.Left:0} {s.Top:0} {s.Width:0} {s.Height:0} at {s.Rotation:0}")));
        using var again = Workbook.Open(book.ToArray(WorkbookFormat.OpenDocument));
        Is("turned shapes on a chart", Tell(chart), Tell(again.Sheets[0].Charts.Single()));
    }

    void Mixed()
    {
        // Excel wants to be told the names at the second axes too, where they are the same.
        Loop("lines over columns", ChartKind.Column, "A1:D6", c => (c.Series[1].Kind, c.Series[2].Kind, c.Series[2].OnSecondAxis) = (ChartKind.Line, ChartKind.Area, true), Made, ("<chart:categories table:cell-range-address=\"Data\\.\\$A\\$2:", 2));
        // A pie among others stands on axes of its own, which are not drawn; other programs find it as they write it themselves.
        Loop("a pie beside columns", ChartKind.Column, "A1:C6", c => c.Series[1].Kind = ChartKind.Pie, c => (Made(c), c.CategoryAxis != null, c.ValueAxis != null));
        Loop("a ring beside columns", ChartKind.Column, "A1:C6", c => c.Series[1].Kind = ChartKind.Doughnut, Made);
        // Only the kind of the first series is stacked for LibreOffice: it leads where one is, and what is said of the whole goes for it.
        Loop("stacked areas behind columns", ChartKind.Column, "A1:D6", c => c.Series[1].Kind = c.Series[2].Kind = ChartKind.AreaStacked, Made, ("(?s)<chart:plot-area[^>]*>(?:(?!<chart:series ).)*<chart:series [^>]*chart:class=\"chart:area\"", 1), ("chart:stacked=\"true\"", 2));
        Loop("areas behind stacked columns", ChartKind.ColumnStacked, "A1:D6", c => c.Series[0].Kind = ChartKind.Area, Made, ("(?s)<chart:plot-area[^>]*>(?:(?!<chart:series ).)*<chart:series [^>]*chart:class=\"chart:bar\"", 1), ("chart:stacked=\"true\"", 2));
        // LibreOffice shows only what stands in a chart's own table once anything does: there all of its numbers are written, and this engine finds the cells again.
        Edited("typed numbers beside cells", ChartKind.Column, "A1:C6", "(?<=<c:idx val=\"1\".*<c:val>)<c:numRef>.*?</c:numRef>", "<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val=\"5\"/>" + string.Concat(Enumerable.Range(0, 5).Select(i => $"<c:pt idx=\"{i}\"><c:v>{i + 4}</c:v></c:pt>")) + "</c:numLit>", c => (c.Series.Select(s => (s.Values, s.Categories, s.NameFormula)), c.Series.Select(s => s.Name)),
            ("table:name=\"local-table\"", 1), ("chart:values-cell-range-address=\"Data\\.", 0), ("c:values-cell-range-address=\"", 1));
        Loop("all from cells", ChartKind.Column, "A1:C6", _ => { }, Made, ("table:name=\"local-table\"", 0));
        // Numbers of the chart's own table have no formats in LibreOffice: those their cells give them are said as chosen there, and are as they were here.
        foreach (var own in new[] { false, true })
        {
            Marked(own ? "formats of cells in the chart's own table" : "formats of cells", ChartKind.Column, "A1:D6", c =>
            {
                for (var row = 1; row <= 5; row++)
                    c.Sheet.SetNumberFormat(row, 3, "0.0%");
                c.Series[0].Values = "=$D$2:$D$6";
                c.Series[0].Labels = new() { Value = true };
            }, root =>
            {
                XNamespace c = ChartMarkup;
                if (own)
                    All(root, "val").Last().ReplaceNodes(new XElement(c + "numLit", new XElement(c + "formatCode", "General"), new XElement(c + "ptCount", new XAttribute("val", 5)), Enumerable.Range(0, 5).Select(i => new XElement(c + "pt", new XAttribute("idx", i), new XElement(c + "v", i)))));
            }, root => (All(root, "dLbls").First().Elements().Count(e => e.Name.LocalName == "numFmt" && (string?)e.Attribute("sourceLinked") == "0"), All(root, "valAx").Single().Elements().Where(e => e.Name.LocalName == "numFmt").Select(e => (string?)e.Attribute("sourceLinked")).ToList()),
                ("chart:data-label-number=\"value\"[^>]*chart:link-data-style-to-source=\"" + (own ? "false\" c:sourceLinked=\"1\"" : "true\""), 1));
        }
    }

    /// <summary>Charts of pivot tables: the table gives the series again, and the buttons are as they were.</summary>
    void Tables()
    {
        foreach (var (shown, buttons) in new[] { (true, ChartFieldButtons.All), (true, ChartFieldButtons.Axis | ChartFieldButtons.Values), (false, ChartFieldButtons.All) })
        {
            using var book = Workbook.Create("Data");
            var data = book.Sheets[0];
            (data["A1"], data["B1"], data["C1"]) = ("Region", "Kind", "Sales");
            for (var row = 1; row <= 12; row++)
                (data[row, 0], data[row, 1], data[row, 2]) = (row % 3 == 0 ? "North" : row % 3 == 1 ? "South" : "West", row % 2 == 0 ? "Tea" : "Milk", row * 10);
            var sheet = book.AddSheet("Report");
            var table = sheet.AddPivotTable("A3", "Data!A1:C13");
            table.AddRowField("Region");
            table.AddColumnField("Kind");
            table.AddDataField("Sales");
            var chart = sheet.AddPivotChart(ChartKind.Column, table, "G2:M16");
            (chart.FieldButtons, chart.ShowsFieldButtons) = (buttons, shown);
            static string Tell(Worksheet of) => of.Charts.SingleOrDefault() is { } c ? $"{c.PivotTable?.Name} {c.FieldButtons} {c.ShowsFieldButtons} " + string.Join(" ", c.Series.Select(s => $"{s.Name} {s.Values} {s.Categories}")) : "no chart";
            var wanted = Tell(sheet);
            var bytes = book.ToArray(WorkbookFormat.OpenDocument);
            using var again = Workbook.Open(bytes);
            Is($"chart of a pivot table, buttons {buttons} {shown}", wanted, Tell(again.Sheets[1]));
            Is("its table named in the file", 1, Regex.Count(Content(bytes), $"loext:data-pilot-source=\"{table.Name}\""));
            // The totals of the table are no series of it: the cells named in the chart leave them out.
            Is("cells of the totals", 0, Regex.Count(Content(bytes), "Grand Total|Gesamtergebnis"));
        }
    }

    /// <summary>Where objects stand: turned ones, and a chart on a sheet of its own.</summary>
    void Places(string folder)
    {
        // Other programs stretch an object to its end cell, which for a turned one means the box before it was turned, put where its corner came to lie.
        using (var book = Workbook.Create("Data"))
        {
            var sheet = book.Sheets[0];
            sheet.AddShape("rect", 100, 60, 200, 80).Rotation = 30;
            sheet.AddShape("rect", 100, 260, 200, 80);
            var bytes = book.ToArray(WorkbookFormat.OpenDocument);
            using (var again = Workbook.Open(bytes))
                Is("a turned shape", "100 60 200 80 at 30 | 100 260 200 80 at 0", string.Join(" | ", again.Sheets[0].Drawings.Select(d => string.Create(CultureInfo.InvariantCulture, $"{d.Left:0} {d.Top:0} {d.Width:0} {d.Height:0} at {d.Rotation:0}"))));
            var text = Content(bytes, "content.xml");
            Is("both with an end", 2, Regex.Count(text, "table:end-cell-address=\"[^\"]+\" table:end-x=\"[^\"]+\" table:end-y=\"[^\"]+\""));
            Is("the turned one by its corner", 1, Regex.Count(text, "draw:transform=\"[^\"]*rotate"));
        }
        using (var book = Book(ChartKind.Column, "A1:C6", out var chart))
        {
            chart.Title = "On its own";
            chart.MoveToNewSheet("Picture");
            var bytes = book.ToArray(WorkbookFormat.OpenDocument);
            using var again = Workbook.Open(bytes);
            var sheet = again.Sheets.FirstOrDefault(s => s.Name == "Picture");
            Is("a chart sheet", ("On its own", "Data!$B$2:$B$6"), (sheet?.Charts.SingleOrDefault()?.Title, sheet?.Charts.SingleOrDefault()?.Series[0].Values));
            // OpenDocument has no sheets without cells: the chart fills the one page of its sheet.
            var file = Path.Combine(folder, "picture.ods");
            File.WriteAllBytes(file, bytes);
            Is("its pages", 1, XlsxConverter.ToScenes(file, sheet: "Picture").Count);
        }
    }

    // --- As others write them -------------------------------------------------------------------------------------------

    const string Names = "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" "
        + "xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" "
        + "xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:chart=\"urn:oasis:names:tc:opendocument:xmlns:chart:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\" "
        + "xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\"";

    /// <summary>A flat spreadsheet with numbers and a chart, as another program says it.</summary>
    static Workbook Open(bool byOffice, string kind, string series, string styles = "", string plot = "", string whole = "", string? axes = null, string legend = "")
    {
        var rows = string.Concat(new[] { ("", "Up", "Across", "Size"), ("a", "3", "10", "1"), ("b", "6", "20", "4"), ("c", "4", "30", "2") }.Select(r =>
            $"<table:table-row>{Cell(r.Item1)}{Cell(r.Item2)}{Cell(r.Item3)}{Cell(r.Item4)}</table:table-row>"));
        static string Cell(string value) => double.TryParse(value, CultureInfo.InvariantCulture, out _) ? $"<table:table-cell office:value-type=\"float\" office:value=\"{value}\"><text:p>{value}</text:p></table:table-cell>"
            : value.Length > 0 ? $"<table:table-cell office:value-type=\"string\"><text:p>{value}</text:p></table:table-cell>" : "<table:table-cell/>";
        axes ??= "<chart:axis chart:dimension=\"x\" chart:name=\"primary-x\"><chart:categories table:cell-range-address=\"Data.A2:Data.A4\"/></chart:axis><chart:axis chart:dimension=\"y\" chart:name=\"primary-y\"/>";
        var chart = $"<office:document {Names} office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.chart\"><office:automatic-styles>{styles}</office:automatic-styles><office:body><office:chart>"
            + $"<chart:chart svg:width=\"12cm\" svg:height=\"8cm\" xlink:href=\"..\" xlink:type=\"simple\" chart:class=\"{kind}\"{whole}>{legend}<chart:plot-area{plot} table:cell-range-address=\"Data.A1:Data.D4\" chart:data-source-has-labels=\"both\">{axes}{series}<chart:wall/></chart:plot-area></chart:chart></office:chart></office:body></office:document>";
        return Workbook.Open(Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document {Names} office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.spreadsheet\">"
            + $"<office:meta><meta:generator>{(byOffice ? "MicrosoftOffice/15.0 MicrosoftExcel" : "LibreOffice/25.8.0.1$Linux_X86_64 LibreOffice_project/0")}</meta:generator></office:meta><office:body><office:spreadsheet><table:table table:name=\"Data\">"
            + $"<table:shapes><draw:frame svg:width=\"12cm\" svg:height=\"8cm\" svg:x=\"8cm\" svg:y=\"0.3cm\"><draw:object>{chart}</draw:object></draw:frame></table:shapes><table:table-column table:number-columns-repeated=\"4\"/>{rows}</table:table></office:spreadsheet></office:body></office:document>"));
    }

    static string One(string column, string kind, string more = "", string inner = "") =>
        $"<chart:series chart:values-cell-range-address=\"Data.{column}2:Data.{column}4\" chart:label-cell-address=\"Data.{column}1:Data.{column}1\" chart:class=\"{kind}\"{more}>{inner}</chart:series>";

    static string Style(string name, string words) => $"<style:style style:name=\"{name}\" style:family=\"chart\"><style:chart-properties {words}/></style:style>";

    static T Of<T>(Workbook book, Func<Chart, T> tell)
    {
        using (book)
            return tell(book.Sheets[0].Charts.Single());
    }

    void Others()
    {
        foreach (var office in new[] { false, true })
        {
            var who = office ? "Excel" : "LibreOffice";
            // LibreOffice says of the series of a ring that they are pies, Excel that they are rings.
            Is($"ring of {who}", (ChartKind.Doughnut, 2), Of(Open(office, "chart:ring", One("B", office ? "chart:ring" : "chart:circle") + One("C", office ? "chart:ring" : "chart:circle")), c => (c.Kind, c.Series.Count)));
            // Where a pie begins: against the clock for both, by the standard from the right, for Excel from the top.
            foreach (var (angle, wanted) in office ? [("0", 0), ("60", 300)] : new[] { ("90", 0), ("60", 30), ("0", 90), ("", 0) })
                Is($"pie of {who} from {angle}", wanted, Of(Open(office, "chart:circle", One("B", "chart:circle"), Style("p", angle.Length > 0 ? $"chart:angle-offset=\"{angle}\"" : ""), " chart:style-name=\"p\""), c => c.Groups[0].FirstSliceAngle ?? 0));
            // Nets: by the standard against the clock, for Excel with it.
            foreach (var turned in new[] { false, true })
                Is($"net of {who}, reversed {turned}", turned != !office, Of(Open(office, "chart:radar", One("B", "chart:radar"), Style("x", $"chart:reverse-direction=\"{(turned ? "true" : "false")}\" chart:display-label=\"true\""), axes:
                    "<chart:axis chart:dimension=\"x\" chart:name=\"primary-x\" chart:style-name=\"x\"><chart:categories table:cell-range-address=\"Data.A2:Data.A4\"/></chart:axis><chart:axis chart:dimension=\"y\" chart:name=\"primary-y\"/>"), c => c.CategoryAxis!.Reversed));
            // Bubbles: the first place is that upward by the standard, that across for Excel.
            var places = "<chart:domain table:cell-range-address=\"Data.B2:Data.B4\"/><chart:domain table:cell-range-address=\"Data.C2:Data.C4\"/>";
            Is($"bubbles of {who}", office ? ("Data!$B$2:$B$4", "Data!$C$2:$C$4") : ("Data!$C$2:$C$4", "Data!$B$2:$B$4"), Of(Open(office, "chart:bubble", One("D", "chart:bubble", inner: places),
                axes: "<chart:axis chart:dimension=\"x\" chart:name=\"primary-x\"/><chart:axis chart:dimension=\"y\" chart:name=\"primary-y\"/>"), c => (c.Series[0].Categories?.TrimStart('='), c.Series[0].Values?.TrimStart('='))));
        }
        Layers();
        // A name from a cell without words keeps its cell; LibreOffice calls the series by its column then.
        var blank = One("B", "chart:bar").Replace("Data.B1:Data.B1", "Data.F1:Data.F1", StringComparison.Ordinal);
        Is("a name from a cell without words", ("=Data!$F$1", ""), Of(Open(false, "chart:bar", blank), c => (c.Series[0].NameFormula, c.Series[0].Name)));
        using (var book = Open(false, "chart:bar", blank, whole: " chart:style-name=\"w\""))
        {
            book.Sheets[0].Charts.Single().Legend = LegendPosition.Right;
            Is("what it is called in the legend", true, Regex.IsMatch(XlsxConverter.ToHtml(book), ">(Column|Spalte) B<"));
        }
        var unnamed = One("B", "chart:bar").Replace("chart:label-cell-address=\"Data.B1:Data.B1\"", "loext:label-string=\"&quot;my &quot;&quot;own&quot;&quot; name&quot;\"", StringComparison.Ordinal);
        Is("typed name of LibreOffice", "my \"own\" name", Of(Open(false, "chart:bar", unnamed), c => c.Series[0].Name));
        Is("mean of LibreOffice", (true, false), Of(Open(false, "chart:bar", One("B", "chart:bar", " chart:style-name=\"m\"", "<chart:mean-value/>") + One("C", "chart:bar", "", "<chart:mean-value/>"), Style("m", "chart:mean-value=\"true\"")), c => (c.Series[0].ShowsMean, c.Series[1].ShowsMean)));
    }

    /// <summary>What LibreOffice makes of several kinds in one chart, and of second axes.</summary>
    void Layers()
    {
        const string Piles = " chart:style-name=\"p\"", Own = " chart:style-name=\"o\"";
        var styles = Style("p", "chart:stacked=\"true\"") + Style("o", "chart:stacked=\"true\"") + Style("a", "chart:display-label=\"true\"");
        string Kinds(string series, string plot) => Of(Open(false, "chart:bar", series, styles, plot), c => string.Join(" ", c.Series.Select(s => $"{s.Name} {s.Kind}")));
        // Stacked is the kind of the first series, whichever the chart names, and what a series says of itself is passed over.
        Is("areas first are stacked", "Up AreaStacked Across AreaStacked Size Column", Kinds(One("B", "chart:area") + One("C", "chart:area") + One("D", "chart:bar"), Piles));
        Is("columns first are stacked", "Up ColumnStacked Across ColumnStacked Size Line", Kinds(One("B", "chart:bar") + One("C", "chart:bar") + One("D", "chart:line", Own), Piles));
        Is("none is stacked", "Up Column Across Column Size Line", Kinds(One("B", "chart:bar", Own) + One("C", "chart:bar", Own) + One("D", "chart:line", Own), ""));
        // The legend lists each kind as a whole, also over both axes, a stacked one from the top down, and each series with its lines behind it.
        const string Second = " chart:attached-axis=\"secondary-y\"", Trend = "<chart:regression-curve chart:style-name=\"t\"/>";
        const string Both = "<chart:axis chart:dimension=\"x\" chart:name=\"primary-x\" chart:style-name=\"a\"><chart:categories table:cell-range-address=\"Data.A2:Data.A4\"/></chart:axis><chart:axis chart:dimension=\"y\" chart:name=\"primary-y\" chart:style-name=\"a\"/><chart:axis chart:dimension=\"y\" chart:name=\"secondary-y\" chart:style-name=\"a\"/>";
        string Listed(string series, string plot, string? axes = null)
        {
            using var book = Open(false, "chart:bar", series, styles + Style("t", "chart:regression-type=\"linear\""), plot, axes: axes, legend: "<chart:legend chart:legend-position=\"end\"/>");
            return string.Join(" ", Regex.Matches(XlsxConverter.ToHtml(book), @">(Up|Across|Size|Linear \((?:Up|Across|Size)\))<").Select(m => m.Groups[1].Value).Skip(3).Distinct());
        }
        Is("legend of columns and lines", "Up Size Across", Listed(One("B", "chart:bar") + One("C", "chart:line") + One("D", "chart:bar"), ""));
        Is("legend of stacked columns and lines", "Size Up Across", Listed(One("B", "chart:bar") + One("C", "chart:line") + One("D", "chart:bar"), Piles));
        Is("legend of lines before columns", "Size Across Up", Listed(One("B", "chart:line") + One("C", "chart:line") + One("D", "chart:bar"), Piles));
        Is("legend of columns on both axes", "Size Across Up", Listed(One("B", "chart:bar") + One("C", "chart:bar") + One("D", "chart:bar", Second), Piles, Both));
        Is("legend with trend lines", "Up Linear (Up) Across Size Linear (Size)", Listed(One("B", "chart:bar", inner: Trend) + One("C", "chart:bar") + One("D", "chart:bar", inner: Trend), ""));
        // Filled nets lie with the areas beneath columns, nets of lines above them, whatever order the file has (measured with Excel).
        Is("legend of columns and a filled net", "Across Up", Listed(One("B", "chart:bar") + One("C", "chart:filled-radar"), ""));
        Is("legend of a net and columns", "Across Up", Listed(One("B", "chart:radar") + One("C", "chart:bar"), ""));
        // Columns on the second axes begin at their zero, not at the axis above; those whose axis lies at the start begin there.
        string Crossing(string axes, string series, int which) => Of(Open(false, "chart:bar", series, styles + Style("s", "chart:display-label=\"true\" chart:axis-position=\"start\""), axes: axes),
            c => c.Root.Descendants().Where(e => e.Name.LocalName == "catAx").Select(e => $"{e.Elements().First(x => x.Name.LocalName == "crosses").Attribute("val")!.Value} {e.Elements().First(x => x.Name.LocalName == "tickLblPos").Attribute("val")!.Value}").ElementAt(which));
        Is("columns on second axes", "autoZero none", Crossing(Both, One("B", "chart:bar") + One("C", "chart:bar", Second), 1));
        Is("lines on second axes", "max none", Crossing(Both, One("B", "chart:bar") + One("C", "chart:line", Second), 1));
        Is("columns on second axes with names", "autoZero high", Crossing(Both + "<chart:axis chart:dimension=\"x\" chart:name=\"secondary-x\" chart:style-name=\"a\"/>", One("B", "chart:bar") + One("C", "chart:bar", Second), 1));
        Is("columns from the start of the axis", "min nextTo", Crossing(Both.Replace("\"primary-x\" chart:style-name=\"a\"", "\"primary-x\" chart:style-name=\"s\"", StringComparison.Ordinal), One("B", "chart:bar"), 0));
        // The entries of a legend beside the plot stand closer than Office's, a line and at least a millimetre apart.
        foreach (var (what, office, more, wanted) in new[] { ("LibreOffice", false, "", "9 3.05 1"), ("larger letters", false, " chart:style-name=\"l\"", "9 3.07 1.88"), ("Excel", true, "", "9 3 none") })
        {
            var place = Of(Open(office, "chart:bar", One("B", "chart:bar") + One("C", "chart:bar"), "<style:style style:name=\"l\" style:family=\"chart\"><style:text-properties fo:font-size=\"20pt\"/></style:style>",
                legend: $"<chart:legend chart:legend-position=\"end\" svg:x=\"9cm\" svg:y=\"3cm\"{more}/>"), c => c.LegendPlace);
            Is($"the legend's place: {what}", wanted, place is { } p ? string.Join(' ', new[] { p.Left * 12, p.Top * 8, p.Height * 8 }.Select(v => v is { } said ? Math.Round(said, 2).ToString(CultureInfo.InvariantCulture) : "none")) : "none at all");
        }
        // A pie with a second plot beside it goes beyond the box the file says: its middle stands three eighths of the box left of the box's.
        foreach (var (beside, wide) in new[] { ("bar", 8.0), ("pie", 7.5) })
        {
            var place = Of(Open(false, "chart:circle", One("B", "chart:circle"), whole: $" loext:sub-{beside}=\"true\"",
                axes: "<chart:coordinate-region svg:x=\"3.2cm\" svg:y=\"0.35cm\" svg:width=\"6cm\" svg:height=\"6cm\"/><chart:axis chart:dimension=\"x\" chart:name=\"primary-x\"/><chart:axis chart:dimension=\"y\" chart:name=\"primary-y\"/>"), c => c.PlotPlace);
            Is($"the box of a pie with a {beside} beside it", $"1.95 0.35 {wide.ToString(CultureInfo.InvariantCulture)} 6 True",
                place is { } p ? string.Join(' ', new[] { p.Left * 12, p.Top * 8, (p.Width ?? 0) * 12, (p.Height ?? 0) * 8 }.Select(v => Math.Round(v, 2).ToString(CultureInfo.InvariantCulture))) + " " + p.Inside : "none");
        }
        // A chart without series is there all the same.
        foreach (var kind in new[] { "chart:bar", "chart:circle", "chart:scatter" })
        {
            using var book = Open(false, kind, "", axes: "");
            Is($"{kind} without series", (1, 0), (book.Sheets[0].Charts.Count(), book.Sheets[0].Charts.Sum(c => c.Series.Count)));
            using var again = Workbook.Open(book.ToArray());
            Is($"{kind} without series, as .xlsx", 1, again.Sheets[0].Charts.Count());
            using var back = Workbook.Open(book.ToArray(WorkbookFormat.OpenDocument));
            Is($"{kind} without series, as .ods", 1, back.Sheets[0].Charts.Count());
        }
        // A width or a color of a line is enough for one to be drawn.
        static string Lined(string words) => $"<style:style style:name=\"g\" style:family=\"chart\"><style:graphic-properties {words}/></style:style>";
        foreach (var (words, wanted) in new[] { ("draw:fill-color=\"#993366\"", false), ("svg:stroke-width=\"0.035cm\" draw:fill-color=\"#993366\"", true), ("svg:stroke-color=\"#ff0000\"", true), ("draw:stroke=\"none\" svg:stroke-width=\"0.035cm\"", false) })
            Is($"edge of columns with {words}", wanted, Of(Open(false, "chart:bar", One("B", "chart:bar", " chart:style-name=\"g\""), Lined(words)), c => c.Series[0].Look.Lined));
        // Columns nothing stands upon keep their labels above them, though the chart is stacked.
        Is("labels above a column alone", ("ColumnStacked", "Column", "outEnd"), Of(Open(false, "chart:bar", One("B", "chart:bar") + One("C", "chart:bar") + One("D", "chart:bar", Second + " chart:style-name=\"l\""), styles + Style("l", "chart:data-label-number=\"value\" chart:label-position=\"outside\""), Piles, axes: Both),
            c => (c.Series[0].Kind.ToString(), c.Series[2].Kind.ToString(), c.Root.Descendants().First(e => e.Name.LocalName == "dLblPos").Attribute("val")!.Value)));
    }

    /// <summary>A sign of percent stands for a hundredth also behind a space.</summary>
    void Percent()
    {
        foreach (var space in new[] { "", " ", "\u00A0" })
        {
            var text = $"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document {Names} xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.spreadsheet\"><office:automatic-styles>"
                + $"<number:percentage-style style:name=\"N1\"><number:number number:decimal-places=\"1\" number:min-decimal-places=\"1\" number:min-integer-digits=\"1\"/><number:text>{space}%</number:text></number:percentage-style>"
                + "<style:style style:name=\"ce1\" style:family=\"table-cell\" style:data-style-name=\"N1\"/></office:automatic-styles><office:body><office:spreadsheet><table:table table:name=\"Data\"><table:table-column/><table:table-row>"
                + $"<table:table-cell table:style-name=\"ce1\" office:value-type=\"percentage\" office:value=\"0.125\"><text:p>12.5{space}%</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document>";
            using var book = Workbook.Open(Encoding.UTF8.GetBytes(text));
            book.Culture = Culture.Get("en-US");
            Is($"a percentage with {(space.Length == 0 ? "no space" : space == " " ? "a space" : "a space that does not break")}", $"12.5{space}%", book.Sheets[0].Text(0, 0));
        }
    }
}
