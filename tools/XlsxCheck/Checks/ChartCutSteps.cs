using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// What Excel 16 makes of 602 blocks of cells selected for a chart (questions/cuts.tsv): the cells row by row, T a text, V a
/// number, D a date and N nothing, then the number of series and the cells the first takes its name, categories and values from.
/// </summary>
sealed class ChartCutSteps : SmallSteps
{
    public override string Name => "chartcuts";

    public override void Run(string folder)
    {
        foreach (var line in File.ReadLines(Path.Combine(Repo.Corpus, "questions", "cuts.tsv")))
        {
            var said = line.Split('\t');
            var rows = said[0].Split('/');
            using var book = Workbook.Create("One");
            var sheet = book.Sheets[0];
            for (var r = 0; r < rows.Length; r++)
                for (var c = 0; c < rows[r].Length; c++)
                {
                    if (rows[r][c] != 'N')
                        sheet[r, c] = rows[r][c] == 'T' ? CellValue.From($"t{r}{c}") : CellValue.From(rows[r][c] == 'D' ? 45292.0 + 31 * r + c : 1.0 + 10 * r + c);
                    if (rows[r][c] == 'D')
                        sheet.SetNumberFormat(r, c, "d/m/yyyy");
                }
            var chart = sheet.AddChart(ChartKind.Column, $"A1:{(char)('A' + rows[0].Length - 1)}{rows.Length}", 500, 10);
            var first = chart.Series[0];
            Is(said[0], string.Join(' ', said[1..]), $"{chart.Series.Count} {Cells(first.NameFormula)} {Cells(first.Categories)} {Cells(first.Values)}");
        }

        static string Cells(string? formula) => formula == null ? "" : formula[(formula.LastIndexOf('!') + 1)..].Replace("$", "", StringComparison.Ordinal);
    }
}
