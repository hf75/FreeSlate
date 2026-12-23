using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Cube;

/// <summary>What the cells of a file of questions show when the engine calculates them.</summary>
static class CubeCells
{
    /// <summary>The value and the text of each cell with a formula, as the answers of Excel are written (<see cref="CubeExcel"/>).</summary>
    public static Dictionary<string, string> Shown(CubeBook book, CubeQuestions file)
    {
        var questions = file.Questions.Where(q => q.Asked == CubeAsked.Cell).ToList();
        using var made = Workbook.Open(book.Workbook("own-" + file.Name, questions));
        made.Culture = Culture.Get("de-DE");
        made.Recalculate();
        // The file keeps what stands behind the values: opened again the cells show the same, and formulas that look at others find the members in them.
        var saved = book.PathOf("kept-" + file.Name);
        made.Save(saved);
        using var again = Workbook.Open(saved);
        again.Culture = made.Culture;
        var shown = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var question in questions)
        {
            var place = CellRef.Parse(question.Cell);
            var now = Written(made.Sheets[0], place.Row, place.Column);
            var then = Written(again.Sheets[0], place.Row, place.Column);
            shown[question.Cell] = now == then ? now : $"{now}, saved {then}";
        }
        foreach (var question in questions.Where(q => q.Places.Count > 0))
        {
            var place = CellRef.Parse(question.Cell);
            again.Sheets[0].SetFormula(place.Row, place.Column, question.What);
            again.Calculate();
            var then = Written(again.Sheets[0], place.Row, place.Column);
            if (!shown[question.Cell].StartsWith(then, StringComparison.Ordinal))
                shown[question.Cell] += $", calculated again {then}";
        }
        return shown;
    }

    static string Written(Worksheet sheet, int row, int column)
    {
        var value = sheet[row, column];
        var text = value.Kind switch
        {
            ValueKind.Number => value.Number.ToString("R", CultureInfo.InvariantCulture),
            ValueKind.Text => $"\"{value.Text}\"",
            ValueKind.Logical => value.Logical ? "TRUE" : "FALSE",
            ValueKind.Error => value.Error.Text(),
            _ => "empty",
        };
        return $"{text}  «{sheet.Text(row, column)}»  {sheet.Style(row, column).NumberFormat(sheet.Workbook.Culture).Code}";
    }
}
