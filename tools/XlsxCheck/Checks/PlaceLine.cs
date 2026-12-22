using System.Text.RegularExpressions;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// A question of where a sheet leads (see tests/corpus/xlsx/questions/README.md): "?region B3" the cells around a cell,
/// "?end B3 right" where Ctrl and an arrow key go, "?special A1:F9 blanks" the cells of a kind, "?complete A7 \"Ap\"" what
/// a typed text is completed to, "?valid B2" whether a cell's value is one its validation allows.
/// </summary>
public sealed partial record PlaceLine(string Kind, string Target, string Word)
{
    static readonly string[] Kinds = ["blanks", "visible", "constants", "formulas"], Values = ["numbers", "texts", "logicals", "errors"];

    [GeneratedRegex(@"^\?(region|end|special|complete|valid) (\S+)(?: (.+))?$")]
    private static partial Regex Pattern();

    public static PlaceLine? Parse(string line, int number)
    {
        if (Pattern().Match(line) is not { Success: true } match)
            return null;
        var place = new PlaceLine(match.Groups[1].Value, match.Groups[2].Value, match.Groups[3].Value is ['"', .. var word, '"'] ? word : match.Groups[3].Value);
        var fine = place.Kind switch
        {
            "end" => place.Word is "left" or "up" or "right" or "down",
            "special" => Kinds.Contains(place.Word) || Array.Exists(Values, v => place.Word == v || place.Word == "formula-" + v),
            "complete" => place.Word.Length > 0,
            _ => place.Word.Length == 0,
        };
        return fine && Questions.IsRange(place.Target) ? place : throw new FormatException($"Line {number}: '{line}' asks for no place.");
    }

    public static PlaceLine Read(string text) => Parse("?" + text, 0)!;

    public override string ToString() => Kind == "complete" ? $"{Kind} {Target} \"{Word}\"" : $"{Kind} {Target} {Word}".TrimEnd();

    /// <summary>Excel's number for the kind of value a word names (XlSpecialCellsValue).</summary>
    public static int ValueOf(string word) => word[(word.IndexOf('-') + 1)..] switch { "numbers" => 1, "texts" => 2, "logicals" => 4, _ => 16 };

    /// <summary>Cells as each row's runs, however they were put together: "A1:C1,A2:C2,E5".</summary>
    public static string Told(IEnumerable<RangeRef> ranges)
    {
        var cells = new SortedSet<(int Row, int Column)>();
        foreach (var range in ranges)
        {
            for (var r = range.Row; r <= range.LastRow; r++)
            {
                for (var c = range.Column; c <= range.LastColumn; c++)
                    cells.Add((r, c));
            }
        }
        var runs = new List<RangeRef>();
        foreach (var (row, column) in cells)
        {
            if (runs.Count > 0 && runs[^1] is var last && last.Row == row && last.LastColumn == column - 1)
                runs[^1] = last with { LastColumn = column };
            else
                runs.Add(new RangeRef(row, column, row, column));
        }
        return string.Join(",", runs.Select(r => r.IsSingleCell ? r.First.ToString() : r.ToString()));
    }

    public string Ask(Worksheet sheet)
    {
        var at = RangeRef.Parse(Target);
        switch (Kind)
        {
            case "region":
                return sheet.CurrentRegion(at.Row, at.Column) is var region && region.IsSingleCell ? region.First.ToString() : region.ToString();
            case "end":
                return sheet.Jump(at.Row, at.Column, Word switch { "left" => Direction.Left, "up" => Direction.Up, "right" => Direction.Right, _ => Direction.Down }).ToString();
            case "complete":
                return sheet.CompleteEntry(at.Row, at.Column, Word) ?? "";
            case "valid":
                return sheet.Accepts(at.Row, at.Column, sheet[at.Row, at.Column]) ? "yes" : "no";
        }
        var value = Word[(Word.IndexOf('-') + 1)..] switch
        {
            "numbers" => ValueKind.Number, "texts" => ValueKind.Text, "logicals" => ValueKind.Logical, "errors" => ValueKind.Error, _ => (ValueKind?)null,
        };
        var kind = Word switch { "blanks" => SpecialCells.Blanks, "visible" => SpecialCells.Visible, _ => Word.StartsWith("formula", StringComparison.Ordinal) ? SpecialCells.Formulas : SpecialCells.Constants };
        return Told(sheet.Special(at, kind, value));
    }
}
