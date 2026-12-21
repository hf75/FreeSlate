using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// Holds the engine against the way Excel keeps formulas typed into cells (tests/corpus/xlsx/questions/stored.tsv,
/// made by `XlsxCheck prefixes`): each function's name with the prefix files give it, the at sign, the hash, a function
/// given by its name alone, and whether the formula is kept as a dynamic array formula or one of the older kind.
/// </summary>
public static class TypedCheck
{
    public static int Run(string? file, bool verbose)
    {
        var path = file ?? Path.Combine(Repo.Root, "tests", "corpus", "xlsx", "questions", "stored.tsv");
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        const int row = 999, column = 25;
        var (same, otherwise) = (0, new List<string>());
        foreach (var line in File.ReadLines(path))
        {
            var parts = line.Split('\t');
            if (parts.Length < 3)
                continue;
            // A function's line has the formula Excel kept; it was typed without the prefixes.
            var (typed, stored, kind) = parts[0] == "typed" && parts.Length >= 4
                ? (parts[1], parts[2], parts[3])
                : ("=" + parts[1].Replace("_xlfn._xlws.", "").Replace("_xlfn.", "").Replace("_xlpm.", "").Replace("_xleta.", ""), parts[1], parts[2]);
            var dynamic = kind.Contains("cm=1", StringComparison.Ordinal);
            string mine;
            bool mineDynamic;
            try
            {
                sheet.SetFormulaLocal(row, column, typed);
                mine = sheet.Formula(row, column)?[1..] ?? "";
                mineDynamic = sheet.IsDynamicArray(row, column);
            }
            catch (FormatException e)
            {
                (mine, mineDynamic) = (e.Message, false);
            }
            if (mine == stored && mineDynamic == dynamic)
                same++;
            else
                otherwise.Add($"{typed}\n      Excel  {stored}{(dynamic ? "  (dynamic)" : "")}\n      engine {mine}{(mineDynamic ? "  (dynamic)" : "")}");
            sheet[row, column] = CellValue.Empty;
        }
        foreach (var line in verbose ? otherwise : otherwise.Take(60))
            Console.WriteLine("  " + line);
        Console.WriteLine($"typed: {same + otherwise.Count} formulas, {same} kept as Excel keeps them, {otherwise.Count} otherwise");
        return otherwise.Count == 0 ? 0 : 1;
    }
}
