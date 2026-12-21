using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.Checks;

/// <summary>
/// Holds the engine against what Excel makes of texts typed into cells (tests/corpus/xlsx/questions/entries.tsv, made
/// by `XlsxCheck entries`): the value, the formula, the number format as the file keeps it, the mark of an apostrophe.
/// The cell's format before is given in Excel's own notation, as the user picked it; "then:" names a text typed first.
/// </summary>
public static class EnteredCheck
{
    public static int Run(string? file, bool verbose)
    {
        var path = file ?? Path.Combine(Repo.Root, "tests", "corpus", "xlsx", "questions", "entries.tsv");
        var (same, otherwise) = (0, new List<string>());
        // One workbook, a row for each line, as Excel was asked: what one entry leaves in the workbook (the spelling
        // of a function Excel does not have) counts for the next.
        using var book = Workbook.Create("Tabelle1");
        book.Culture = Culture.DeDE;
        book.Clock = () => new DateTime(2026, 6, 1);
        var sheet = book.Sheets[0];
        var row = 0;
        foreach (var line in File.ReadLines(path))
        {
            var parts = line.Split('\t');
            if (parts.Length < 8)
                continue;
            row++;
            var (before, typed, kind, value, stored) = (Entries.Unescape(parts[0]), Entries.Unescape(parts[1]), parts[2], Entries.Unescape(parts[3]), Entries.Unescape(parts[4]));
            var excel = $"{kind} {value} | {Code(stored)}";
            string mine;
            try
            {
                mine = Enter(sheet, row - 1, before, typed);
            }
            catch (FormatException e)
            {
                mine = kind == "refused" ? excel : "refused: " + e.Message;
            }
            if (mine == excel)
                same++;
            else
                otherwise.Add($"[{before}] {typed}\n      Excel  {excel}\n      engine {mine}");
        }
        foreach (var line in verbose ? otherwise : otherwise.Take(80))
            Console.WriteLine("  " + line);
        Console.WriteLine($"entered: {same + otherwise.Count} texts, {same} taken as Excel takes them, {otherwise.Count} otherwise");
        return otherwise.Count == 0 ? 0 : 1;
    }

    /// <summary>What the engine makes of a typed text in a cell of a workbook of German Excel, in the file's form of the answers.</summary>
    static string Enter(Worksheet sheet, int row, string before, string typed)
    {
        if (before.StartsWith("then:", StringComparison.Ordinal))
            sheet.Enter(row, 0, before[5..]);
        else if (before != "Standard")
            sheet.SetNumberFormat(row, 0, FreeSlate.Xlsx.Formats.NumberFormat.FromLocal(before, Culture.DeDE) ?? throw new InvalidDataException($"'{before}' is no format"));
        sheet.Enter(row, 0, typed);
        // Formulas as Excel's Formula2 shows them: in English, the at sign and the hash as typed.
        var held = sheet.Formula(row, 0) != null ? ("f", sheet.Shown(row, 0, Culture.EnUS, braces: false) ?? "") : Held(sheet[row, 0]);
        var style = sheet.Style(row, 0);
        var id = style.NumberFormatId;
        var code = id < 164 ? id.ToString(CultureInfo.InvariantCulture) : style.NumberFormatCode;
        return $"{held.Item1} {held.Item2} | {Code(code + (style.QuotePrefix ? " quoted" : ""))}";
    }

    /// <summary>
    /// A stored format as the check compares it: a built-in format's number, else the code as German Excel shows it,
    /// which leaves aside how a file escapes the characters of a code the user typed (Excel writes a blank as "\ ").
    /// </summary>
    static string Code(string stored)
    {
        var quoted = stored.EndsWith(" quoted", StringComparison.Ordinal);
        var code = quoted ? stored[..^7] : stored;
        if (!int.TryParse(code, NumberStyles.None, CultureInfo.InvariantCulture, out _))
            code = "[" + FreeSlate.Xlsx.Formats.NumberFormat.ToLocal(code, Culture.DeDE) + "]";
        return quoted ? code + " quoted" : code;
    }

    static (string, string) Held(CellValue value) => value.Kind switch
    {
        ValueKind.Empty => ("empty", ""),
        ValueKind.Number => ("n", value.Number.ToString("R", CultureInfo.InvariantCulture)),
        ValueKind.Text => ("s", value.Text),
        ValueKind.Logical => ("b", value.Logical ? "TRUE" : "FALSE"),
        ValueKind.Error => ("e", CellErrors.Text(value.Error)),
        _ => ("?", value.ToString() ?? ""),
    };
}
