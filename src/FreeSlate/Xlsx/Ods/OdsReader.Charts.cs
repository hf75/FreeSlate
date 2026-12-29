using FreeSlate.Odf;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Ods;

// Charts: what reads those of presentations reads them, with the cells of the sheets for their numbers.
sealed partial class OdsReader
{
    /// <summary>Has the charts that show a pivot table follow it, now that the tables are there.</summary>
    static void Charted(Workbook book)
    {
        foreach (var chart in book.Sheets.SelectMany(s => s.Charts).Where(c => !c.Extended).ToList())
        {
            var (pivot, buttons) = (chart.Root.Attribute(Docx.Wml.Own + "pivot"), chart.Root.Attribute(Docx.Wml.Own + "buttons"));
            if (pivot == null)
                continue;
            chart.Change(() =>
            {
                pivot.Remove();
                buttons?.Remove();
            });
            if (book.PivotTable(pivot.Value) is not { } table)
                continue;
            Try(() =>
            {
                // What the file calls the series stays where it is this engine's: a total is named in the language of who wrote it.
                var called = buttons != null ? chart.AllSeries.Select(Called).ToList() : [];
                PivotCharts.Show(chart, table);
                var said = buttons?.Value.Split(' ') ?? [];
                var shown = (ChartFieldButtons)(OdfUnits.Whole(said.FirstOrDefault()) ?? 0);
                chart.Change(() =>
                {
                    PivotCharts.Buttons(chart, shown, shown != ChartFieldButtons.None && said.Length < 2);
                    var series = chart.AllSeries;
                    for (var i = 0; i < series.Count && series.Count == called.Count; i++)
                    {
                        if (called[i] is { } name && Called(series[i]) is { } now && now != name)
                            series[i].Element.Element(Ns.C + "tx")!.Descendants(Ns.C + "v").First().Value = name;
                    }
                });
            });
        }
    }

    static string? Called(ChartSeries series) => series.Element.Element(Ns.C + "tx")?.Descendants(Ns.C + "v").FirstOrDefault()?.Value;

    /// <summary>The workbook's cells as its charts show them.</summary>
    /// <param name="renamed">The sheets the workbook names otherwise than the file.</param>
    sealed class ChartSheets(Workbook book, Dictionary<string, string> renamed) : IChartSheets
    {
        public bool From1904 => book.Date1904;

        public ChartRange? Find(string address)
        {
            var areas = Addresses(address);
            var named = new List<string>();
            foreach (var (name, range) in areas)
            {
                if (book.Sheets.FirstOrDefault(s => s.Name == (renamed.GetValueOrDefault(name) ?? name)) is not { } home)
                    return null;
                named.Add(home.Absolute(range));
            }
            if (named.Count == 0)
                return null;
            var formula = named.Count == 1 ? named[0] : $"({string.Join(",", named)})";
            if (ChartCells.Of(book.Sheets[0], formula)?.Read(visibleOnly: false) is not { } cells)
                return null;
            var first = areas[0].Range;
            var german = book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);
            var called = first is { Rows: 1, Columns: > 1 } ? $"{(german ? "Zeile" : "Row")} {first.Row + 1}" : $"{(german ? "Spalte" : "Column")} {CellRef.ColumnName(first.Column)}";
            return new ChartRange(formula, cells.Count, areas.Count == 1 && first is { Rows: > 1, Columns: > 1 } ? first.Columns : 1, called, cells.Filled.Select(held =>
                (held.Index, held.Value.Kind == ValueKind.Number ? held.Value.Number : (double?)null, ChartCells.Text(held, book), NumberFormat.Parse(held.Format).IsDateTime)));
        }
    }
}
