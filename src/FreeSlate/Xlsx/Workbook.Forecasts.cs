using System.Globalization;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate
{
    public sealed partial class Workbook
    {
        /// <summary>
        /// Adds a sheet that carries a line of values on, as Excel's forecast sheet does: a table of the times and values, sorted, joined and filled in, with the forecasts of
        /// FORECAST.ETS and their bounds behind them, and a chart of it. The sheet stands before that of the values, and is the active one (all measured).
        /// </summary>
        /// <param name="sheet">The sheet of the cells.</param>
        /// <param name="times">A column or a row of times or numbers, with a heading or without.</param>
        /// <param name="values">As many cells with the values.</param>
        /// <exception cref="ArgumentException">The cells are no two lines of one length, or show no times in equal steps.</exception>
        public Worksheet AddForecastSheet(Worksheet sheet, RangeRef times, RangeRef values, ForecastOptions? options = null)
        {
            ArgumentNullException.ThrowIfNull(sheet);
            return ForecastSheet.Make(sheet, times, values, options ?? new());
        }

        /// <summary>Adds a sheet that carries a line of values on: <see cref="AddForecastSheet(Worksheet, RangeRef, RangeRef, ForecastOptions)"/> with cells by their addresses.</summary>
        public Worksheet AddForecastSheet(Worksheet sheet, string times, string values, ForecastOptions? options = null) => AddForecastSheet(sheet, RangeRef.Parse(times), RangeRef.Parse(values), options);
    }
}

namespace FreeSlate.Xlsx
{
    /// <summary>How the values of one time are joined.</summary>
    public enum ForecastAggregation
    {
        Average = 1,
        /// <summary>The number of values.</summary>
        Count,
        /// <summary>The number of cells that are not empty.</summary>
        CountAll,
        Highest,
        Median,
        Lowest,
        Sum,
    }

    /// <summary>What a forecast is made of, and what is shown of it (<see cref="Workbook.AddForecastSheet(Worksheet, RangeRef, RangeRef, ForecastOptions)"/>).</summary>
    public sealed record ForecastOptions
    {
        /// <summary>The last time whose value is taken as known, a date as its number; null for the last there is. Those behind it are shown beside their forecasts.</summary>
        public double? Start { get; init; }

        /// <summary>The time the forecast goes to; null for the last there is, which leaves nothing to foretell but from <see cref="Start"/> on.</summary>
        public double? End { get; init; }

        /// <summary>How likely the values are to lie between the bounds, more than 0 and less than 1.</summary>
        public double Confidence { get; init; } = 0.95;

        /// <summary>After how many steps the values repeat; 1 to have it found, 0 for not at all.</summary>
        public int Seasonality { get; init; } = 1;

        /// <summary>Whether missing values count as 0; they lie between their neighbours otherwise.</summary>
        public bool MissingAsZero { get; init; }

        public ForecastAggregation Aggregation { get; init; } = ForecastAggregation.Average;

        /// <summary>Whether the chart shows columns, with their bounds as error bars, in place of lines.</summary>
        public bool Columns { get; init; }

        /// <summary>Whether a second table tells how good the forecast is.</summary>
        public bool Statistics { get; init; }
    }

    /// <summary>Makes the sheets.</summary>
    static class ForecastSheet
    {
        static readonly string[] Measures = ["Alpha", "Beta", "Gamma", "MASE", "SMAPE", "MAE", "RMSE"];

        public static Worksheet Make(Worksheet from, RangeRef times, RangeRef values, ForecastOptions options)
        {
            var count = times.Rows * times.Columns;
            if (times.Rows > 1 && times.Columns > 1 || values.Rows > 1 && values.Columns > 1 || values.Rows * values.Columns != count)
                throw new ArgumentException("Times and values stand in two rows or columns of one length.", nameof(times));
            if (options.Confidence is not (> 0 and < 1))
                throw new ArgumentException("The share of values between the bounds is more than 0 and less than 1.", nameof(options));
            var book = from.Workbook;
            CellRef At(RangeRef line, int place) => line.Rows > 1 ? new(line.Row + place, line.Column) : new(line.Row, line.Column + place);
            var headed = from[At(times, 0)].IsText;
            var known = Enumerable.Range(headed ? 1 : 0, Math.Max(0, count - (headed ? 1 : 0))).Where(i => from[At(times, i)].IsNumber && from[At(values, i)].IsNumber).ToList();
            var line = known.Count < 2 ? null : Timeline.Read([.. known.Select(i => from[At(values, i)].Number)], [.. known.Select(i => from[At(times, i)].Number)], !options.MissingAsZero, (int)options.Aggregation);
            if (line == null)
                throw new ArgumentException("The times are too few, or not in equal steps.", nameof(times));

            var all = Enumerable.Range(1 - line.Values.Length, line.Values.Length).Select(line.TimeOf).ToList();
            var (start, end) = (options.Start ?? all[^1], options.End ?? all[^1]);
            // What counts as known goes to the start; without any there is nothing to go on from.
            var last = all.FindLastIndex(t => t <= start);
            if (last < 1)
                throw new ArgumentException("The forecast begins before there are values to make it from.", nameof(options));
            for (var step = 1; all[^1] < end; step++)
            {
                if (all.Count + 2 > Grid.Rows)
                    throw new ArgumentException("The forecast goes further than a sheet has rows.", nameof(options));
                all.Add(Math.Min(line.TimeOf(step), end));
            }

            var german = book.Culture.Language.Name == "de";
            var (time, name) = headed ? (from.Text(At(times, 0).Row, At(times, 0).Column), from.Text(At(values, 0).Row, At(values, 0).Column)) : german ? ("Zeitachse", "Werte") : ("Timeline", "Values");
            string Of(string word) => headed ? $"{word}({name})" : word;
            string[] heads = options.Columns
                ? [time, name, Of(german ? "Schätzer" : "Forecast"), Of(german ? "Konfidenzintervall" : "Confidence Interval")]
                : [time, name, Of(german ? "Schätzer" : "Forecast"), Of(german ? "Untere Konfidenzgrenze" : "Lower Confidence Bound"), Of(german ? "Obere Konfidenzgrenze" : "Upper Confidence Bound")];

            var sheet = book.AddSheet(before: from);
            var first = known[0];
            for (var i = 0; i < heads.Length; i++)
                sheet[0, i] = heads[i];
            for (var i = 0; i < all.Count; i++)
            {
                sheet[i + 1, 0] = all[i];
                if (i < line.Values.Length)
                    sheet[i + 1, 1] = line.Values[i];
            }
            string Invariant(double number) => number.ToString("R", CultureInfo.InvariantCulture);
            var cells = $"$B$2:$B${last + 2},$A$2:$A${last + 2}";
            var rest = $"{options.Seasonality.ToString(CultureInfo.InvariantCulture)},{(options.MissingAsZero ? 0 : 1)}";
            string Interval(int row) => $"FORECAST.ETS.CONFINT(A{row},{cells},{Invariant(options.Confidence)},{rest})";
            var table = sheet.AddTable(new RangeRef(0, 0, all.Count, heads.Length - 1));
            string[] formulas = options.Columns ? [$"FORECAST.ETS(A2,{cells},{rest})", Interval(2)] : [$"FORECAST.ETS(A2,{cells},{rest})", "C2-" + Interval(2), "C2+" + Interval(2)];
            for (var i = 0; i < formulas.Length && last + 1 < all.Count; i++)
            {
                table.Columns[i + 2].Formula = formulas[i];
                // Up to where the forecast begins there is none.
                for (var row = 1; row <= last + 1; row++)
                    sheet[row, i + 2] = CellValue.Empty;
            }
            // The lines go on from the last value that is known.
            for (var i = 2; i < heads.Length && !options.Columns; i++)
                sheet[last + 1, i] = line.Values[last];

            // The formats are those of the first time and the first value; bounds have two places where that has none of its own.
            var (day, amount) = (Format(At(times, first)), Format(At(values, first)));
            for (var row = 1; row <= all.Count; row++)
            {
                for (var i = 0; i < heads.Length; i++)
                {
                    var holds = i == 0 || (i == 1 ? row <= line.Values.Length : row > (options.Columns ? last + 1 : last));
                    if (holds && (i == 0 ? day : amount == "General" && i > 2 && !options.Columns ? "0.00" : amount) is var code && code != "General")
                        sheet.PutNumberFormat(row, i, code);
                }
            }
            string Format(CellRef cell) => from.Style(cell.Row, cell.Column).NumberFormatCode;

            if (options.Statistics)
            {
                var at = heads.Length + (options.Columns ? 2 : 1);
                (sheet[0, at], sheet[0, at + 1]) = german ? ("Statistik", "Wert") : ("Statistic", "Value");
                for (var i = 0; i < Measures.Length; i++)
                {
                    sheet[i + 1, at] = Measures[i];
                    sheet.SetFormula(i + 1, at + 1, $"FORECAST.ETS.STAT({cells},{(i + 1).ToString(CultureInfo.InvariantCulture)},{rest})");
                    sheet.PutNumberFormat(i + 1, at + 1, "#,##0.00");
                }
                sheet.AddTable(new RangeRef(0, at, Measures.Length, at + 1));
                sheet.AutoFitColumns(at, at + 1);
            }
            for (var i = 0; i < heads.Length; i++)
            {
                var usual = sheet.ColumnPixels(i);
                sheet.AutoFitColumns(new RangeRef(0, i, all.Count, i), needed => needed[0] = needed[0] > usual ? needed[0] : 0);
            }
            Draw(sheet, all.Count + 1, options.Columns);
            book.ActiveSheet = sheet;
            return sheet;
        }

        static void Draw(Worksheet sheet, int rows, bool columns)
        {
            string Down(char column) => $"{column}2:{column}{rows.ToString(CultureInfo.InvariantCulture)}";
            // About where Excel puts it: over the bounds and beside them, below the head of the table.
            var chart = sheet.AddChart(columns ? ChartKind.Column : ChartKind.Line, Down('B'), 348, 61.125, 490.5, 231);
            chart.Series[0].Name = "=B1";
            for (var column = 'C'; column <= (columns ? 'C' : 'E'); column++)
                chart.AddSeries(Down(column), $"={column}1", Down('A'));
            chart.Title = null;
            chart.Legend = LegendPosition.Bottom;
            chart.CategoryAxis!.Labels = TickLabels.Low;
            if (columns)
            {
                (chart.Groups[0].GapWidth, chart.Groups[0].Overlap) = (0, 100);
                foreach (var series in chart.Series)
                    (series.Look.LineColor, series.Look.LineWidth) = (StyleColor.FromRgb(0xFFFFFF), 1);
                chart.Series[1].ErrorBars = new(ErrorAmount.Custom) { PlusValues = Down('D'), MinusValues = Down('D') };
                chart.Series[1].ErrorBarLook.LineColor = StyleColor.FromRgb(0x595959);
                chart.Series[1].ErrorBarLook.LineTransparency = 0.6;
                return;
            }
            var accent = sheet.Workbook.Theme.Colors[5];
            chart.Series[1].Look.LineWidth = 2;
            foreach (var bound in chart.Series.Skip(2))
                (bound.Look.LineColor, bound.Look.LineWidth) = (StyleColor.FromRgb(accent & 0xFFFFFF), 1);
        }
    }
}
