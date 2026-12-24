using System.Text;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Filling;

/// <summary>
/// Flash Fill on a sheet (see <see cref="Worksheet.FlashFill(RangeRef)"/>): reads the columns beside the one to be filled as their cells show
/// them, has a rule found for the cells that are filled in (<see cref="RuleSearch"/>) and enters what it makes of the other rows.
/// </summary>
static class FlashFiller
{
    /// <summary>What Excel says where several columns are to be filled at once.</summary>
    const string OneColumn = "Only one column can be filled by example at a time.";

    /// <summary>So many columns beside the one to be filled are read, the nearest ones.</summary>
    const int MostColumns = 32;

    /// <summary>So many different kinds of rows get rules of their own.</summary>
    const int MostRules = 4;

    /// <summary>What would be entered, cell by cell from the top; null where nothing explains the examples or nothing is left to fill.</summary>
    public static List<(CellRef Cell, string Text)>? Suggest(Worksheet sheet, RangeRef range, out CellRef example)
    {
        example = default;
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        if (range.Columns != 1)
            throw new InvalidOperationException(OneColumn);
        sheet.Load();
        var column = range.Column;
        // One cell stands for its column in the cells around it; several are taken as they are (measured).
        if (range.IsSingleCell)
        {
            var region = sheet.CurrentRegion(range.Row, column);
            // A cell below the others belongs to no row of theirs (measured).
            if (!Enumerable.Range(region.Column, region.Columns).Any(c => TextOf(sheet, range.Row, c).Length > 0))
                return null;
            range = new RangeRef(region.Row, column, region.LastRow, column);
        }
        range = range with { LastRow = Math.Min(range.LastRow, sheet.Cells.RowCount - 1) };
        if (range.LastRow <= range.Row)
            return null;
        var columns = Beside(sheet, range);
        if (columns.Count == 0)
            return null;
        // The rows with their texts: those that are hidden or say nothing are left alone, and so are formulas (measured).
        var (examples, others) = (new List<(SourceText[] Row, string Text)>(), new List<(int Row, SourceText[] Texts)>());
        for (var row = range.Row; row <= range.LastRow; row++)
        {
            if (sheet.IsRowHidden(row) || sheet.HasFormula(row, column))
                continue;
            var texts = new SourceText[columns.Count];
            for (var i = 0; i < texts.Length; i++)
                texts[i] = new SourceText(TextOf(sheet, row, columns[i]));
            if (texts.All(t => t.Text.Length == 0))
                continue;
            if (TextOf(sheet, row, column) is not { Length: > 0 } typed)
                others.Add((row, texts));
            else
            {
                if (examples.Count == 0)
                    example = new CellRef(row, column);
                examples.Add((texts, typed));
            }
        }
        if (examples.Count == 0 || others.Count == 0 || Rules(examples) is not { } rules)
            return null;
        var found = new List<(CellRef, string)>();
        foreach (var (row, texts) in others)
        {
            // A row like some of the examples goes by their rule, any other by that of the most of them.
            var rule = rules.Count == 1 ? rules[0].Rule : (rules.Find(r => r.Kinds.Contains(Kind(texts))) is { Rule: { } own } ? own : rules[0].Rule);
            if (rule.Apply(texts) is { Length: > 0 } text)
                found.Add((new CellRef(row, column), text));
        }
        return found.Count == 0 ? null : found;
    }

    /// <summary>The columns beside the one to be filled that hang together with it, none that are hidden, from the left (measured: a blank column ends them).</summary>
    static List<int> Beside(Worksheet sheet, RangeRef range)
    {
        var columns = new List<int>();
        for (var c = range.Column - 1; c >= 0 && Holds(c); c--)
            columns.Insert(0, c);
        for (var c = range.Column + 1; c < Grid.Columns && Holds(c); c++)
            columns.Add(c);
        columns.RemoveAll(sheet.IsColumnHidden);
        while (columns.Count > MostColumns)
            columns.RemoveAt(range.Column - columns[0] > columns[^1] - range.Column ? 0 : columns.Count - 1);
        return columns;

        bool Holds(int column)
        {
            for (var row = range.Row; row <= range.LastRow; row++)
            {
                if (sheet.Cells.TryGet(row, column, out var cell) && cell.Kind != ValueKind.Empty)
                    return true;
            }
            return false;
        }
    }

    /// <summary>The text a cell shows where its column is wide enough: numbers and days go by what is seen of them (measured).</summary>
    static string TextOf(Worksheet sheet, int row, int column) =>
        sheet.Cells.TryGet(row, column, out var cell) && cell.Kind != ValueKind.Empty ? sheet.Shown(cell.Value, row, column, 100_000, 100) : "";

    /// <summary>
    /// One rule for all examples, or else one for each kind of rows: a heading above them ("Name", "First") has its own, as have rows built
    /// otherwise than the others. Rows of the same kind that no rule explains together end the search (measured: "John" for "John Smith" and
    /// "Miller" for "Ann Miller" are refused).
    /// </summary>
    static List<(FillRule Rule, HashSet<string> Kinds)>? Rules(List<(SourceText[] Row, string Text)> examples)
    {
        if (RuleSearch.Find(examples) is { } one)
            return [(one, [])];
        var kinds = examples.GroupBy(e => Kind(e.Row)).OrderByDescending(g => g.Count()).ThenByDescending(g => examples.FindIndex(e => Kind(e.Row) == g.Key)).ToList();
        if (kinds.Count < 2)
            return null;
        var rules = new List<(FillRule Rule, HashSet<string> Kinds, List<(SourceText[] Row, string Text)> Examples)>();
        foreach (var kind in kinds)
        {
            var joined = false;
            for (var i = 0; i < rules.Count && !joined; i++)
            {
                List<(SourceText[] Row, string Text)> together = [.. rules[i].Examples, .. kind];
                if (RuleSearch.Find(together) is not { } common)
                    continue;
                rules[i].Kinds.Add(kind.Key);
                rules[i] = (common, rules[i].Kinds, together);
                joined = true;
            }
            if (joined)
                continue;
            if (rules.Count == MostRules || RuleSearch.Find([.. kind]) is not { } own)
                return null;
            rules.Add((own, [kind.Key], [.. kind]));
        }
        return [.. rules.Select(r => (r.Rule, r.Kinds))];
    }

    /// <summary>How the texts of a row are built: a letter for each run of letters (as they are written) and of digits, and the signs between them.</summary>
    static string Kind(SourceText[] row)
    {
        var kind = new StringBuilder();
        foreach (var source in row)
        {
            var last = '\0';
            foreach (var c in source.Text)
            {
                var sign = char.IsDigit(c) ? '9' : char.IsUpper(c) ? 'A' : char.IsLetter(c) ? 'a' : char.IsWhiteSpace(c) ? ' ' : c;
                if (sign != last)
                    kind.Append(sign);
                last = sign;
            }
            kind.Append('\n');
        }
        return kind.ToString();
    }

    public static bool Fill(Worksheet sheet, RangeRef range)
    {
        Refusals.Unshared(sheet.Workbook);
        if (Suggest(sheet, range, out var example) is not { } found)
            return false;
        foreach (var (cell, _) in found)
        {
            var filled = new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column);
            RangeEditor.Locked(sheet, filled);
            RangeEditor.Refuse(sheet, filled, merges: true, contents: true);
        }
        // What a user would have typed is entered as if typed, and looks as the first example does, its font, fill and number format (measured). An example that is a text though it reads
        // as a number or a day ("005", "10115") keeps the others texts: they get the format the notation would have brought. Excel reads such
        // a text as an English one does, whatever the user's language (measured with a German Excel: 02/01/2003 stays a text, 02.01.2003 does not).
        var book = sheet.Workbook;
        var typed = sheet[example.Row, example.Column];
        string? brought = null;
        var texts = false;
        if (typed.Kind == ValueKind.Text)
        {
            var year = (book.Clock?.Invoke() ?? DateTime.Now).Year;
            texts = Culture.EnUS.ReadEntry(typed.Text, book.Date1904, year, true, out var shape).Kind == ValueKind.Number;
            brought = texts ? Culture.EnUS.EntryFormat(shape) : null;
            // An amount with its currency stays a text, too, and brings no format.
            if (!texts && book.Culture.ReadEntry(typed.Text, book.Date1904, year, true, out var own).Kind == ValueKind.Number && own is EntryShape.Currency or EntryShape.CurrencyDecimals)
                (texts, brought) = (true, null);
        }
        foreach (var (cell, text) in found)
        {
            if (texts || text[0] is '=' or '\'')
                sheet.SetValue(cell.Row, cell.Column, CellValue.From(text));
            else
                sheet.Take(cell.Row, cell.Column, text);
        }
        RangeEditor.LookLike(sheet, [.. found.Select(f => f.Cell)], example);
        if (brought != null)
        {
            foreach (var (cell, _) in found)
                sheet.PutNumberFormat(cell.Row, cell.Column, brought);
        }
        RangeEditor.Done(book, [sheet]);
        return true;
    }
}
