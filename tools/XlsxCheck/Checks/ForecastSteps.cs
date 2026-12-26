using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>What Excel 16 puts into its forecast sheets (questions/forecasts.tsv, a line for each cell: the sheet, the cell, its number format, formula and value), and into the charts beside them.</summary>
sealed class ForecastSteps : SmallSteps
{
    public override string Name => "forecasts";

    static double Day(int year, int month, int day) => new DateTime(year, month, day).ToOADate();

    public override void Run(string folder)
    {
        var told = File.ReadLines(Path.Combine(Repo.Corpus, "questions", "forecasts.tsv")).Select(l => l.Split('\t')).ToLookup(l => l[0]);
        double[] sold = [10, 14, 19, 13, 12, 16, 22, 15, 14, 19, 25, 17], twice = [3, 1, 2, 2, 4, 5, 7, 8, 9, 10, 11, 12, 13, 14];
        static double Weekly(int i) => 20 + i % 7 * 3 + i / 4.0;
        Same("forecast", Enumerable.Range(1, 12).Select(i => (Day(2024, i, 1), sold[i - 1])), new() { End = Day(2025, 4, 1), Statistics = true }, dates: true);
        Same("fore-days", Enumerable.Range(0, 30).Select(i => (i + 1.0, Weekly(i))), new());
        Same("fore-months", Enumerable.Range(0, 18).Select(i => (Day(2023 + i / 12, i % 12 + 1, 1), Weekly(i))), new(), dates: true, headed: false);
        Same("fore-early", Enumerable.Range(0, 24).Select(i => (i + 1.0, Weekly(i))),
            new() { Start = 20, End = 30, Confidence = 0.9, Seasonality = 7, MissingAsZero = true, Aggregation = ForecastAggregation.Sum, Columns = true, Statistics = true });
        Same("fore-twice", twice.Select((t, i) => (t, 20 + t % 3 * 3 + i)), new() { End = 18, MissingAsZero = true, Aggregation = ForecastAggregation.Sum }, formats: ("0.0", "#,##0.000"));
        Same("fore-across", Enumerable.Range(1, 14).Select(i => (Day(2024, 1, 7) + 7 * (i - 1), 20 + i % 4 * 3 + i / 7.0)), new() { Start = Day(2024, 3, 1), End = Day(2024, 5, 1), Statistics = true },
            dates: true, across: true, time: "When");

        void Same(string name, IEnumerable<(double Time, double Value)> data, ForecastOptions options, bool dates = false, bool headed = true, bool across = false, (string, string)? formats = null, string? time = null)
        {
            using var book = Workbook.Create("Data");
            book.Culture = Culture.Get("de-DE");
            var from = book.Sheets[0];
            var lines = data.ToList();
            void Put(int place, int line, CellValue value, string? code)
            {
                var (row, column) = across ? (line, place) : (place, line);
                from[row, column] = value;
                if (code != null)
                    from.SetNumberFormat(row, column, code);
            }
            Put(0, 0, time ?? (dates && headed ? "Month" : "Day"), null);
            Put(0, 1, across ? "Sold (net)" : "Sold", null);
            for (var i = 0; i < lines.Count; i++)
            {
                Put(i + 1, 0, lines[i].Time, formats?.Item1 ?? (dates ? "m/d/yyyy" : null));
                Put(i + 1, 1, lines[i].Value, formats?.Item2);
            }
            var first = headed ? 0 : 1;
            RangeRef Line(int line) => across ? new(line, first, line, lines.Count) : new(first, line, lines.Count, line);
            var made = book.AddForecastSheet(from, Line(0), Line(1), options);
            book.Recalculate();
            Is($"{name}: before the sheet of the values, and in front", (0, true), (book.Sheets.ToList().IndexOf(made), book.ActiveSheet == made));
            var wrong = new List<string>();
            foreach (var cell in told[name])
            {
                var at = CellRef.Parse(cell[1]);
                var value = made[at.Row, at.Column];
                var same = double.TryParse(cell[4], NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? value.IsNumber && Math.Abs(value.Number - number) <= 1e-6 * Math.Max(1, Math.Abs(number)) : value.ToString() == cell[4];
                var formula = made.Formula(at.Row, at.Column)?[1..].Replace("_xlfn.", "", StringComparison.Ordinal) ?? "";
                if (!same || formula != cell[3] || made.Style(at.Row, at.Column).NumberFormatCode != cell[2])
                    wrong.Add($"{cell[1]} {value} {formula} {made.Style(at.Row, at.Column).NumberFormatCode}, not {cell[4]} {cell[3]} {cell[2]}");
            }
            Is($"{name}: the cells as Excel makes them", "", string.Join("; ", wrong.Take(3)));
            Is($"{name}: and no others", told[name].Count(), made.FilledCells().Count(c => c.Value.Kind != ValueKind.Empty));
        }
    }
}
