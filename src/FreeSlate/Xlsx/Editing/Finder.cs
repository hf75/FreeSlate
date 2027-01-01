using System.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Editing;

/// <summary>Looks for a text in the cells of a sheet and replaces it (see <see cref="Worksheet.Find"/>).</summary>
sealed class Finder
{
    readonly Worksheet sheet;
    readonly FindOptions options;
    readonly SearchText? wanted;
    readonly Culture? culture;
    RangeRef range;
    readonly List<RangeRef> filtered = [];
    readonly Dictionary<long, string> notes = [];

    public Finder(Worksheet sheet, string text, FindOptions options)
    {
        ArgumentNullException.ThrowIfNull(text);
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        sheet.Load();
        (this.sheet, this.options) = (sheet, options);
        culture = options.Culture == null || ReferenceEquals(options.Culture, sheet.Workbook.Culture) ? null : options.Culture;
        wanted = text.Length == 0 ? null : new SearchText(text, options.WholeCell, options.MatchCase);
        var used = sheet.UsedRange;
        if (Beside)
        {
            foreach (var (place, words) in options.In == FindIn.Notes ? sheet.Notes.Select(n => (n.Cell, n.Text)) : sheet.Comments.Select(t => (t.Cell, string.Join('\n', t.Comments.Select(c => c.Text)))))
            {
                notes[Grid.Key(place.Row, place.Column)] = words;
                var cell = new RangeRef(place, place);
                used = used is { } cells ? cells.Union(cell) : cell;
            }
        }
        range = used is { } bounds ? (options.Range is { } asked ? asked.Intersect(bounds) : bounds) ?? None : None;
        if (options.In == FindIn.Contents)
            Filtering.Buttons(sheet, filtered);
    }

    static readonly RangeRef None = new(0, 0, -1, -1);

    /// <summary>Whether the text is looked for beside the cells, in their notes or comments.</summary>
    bool Beside => options.In is FindIn.Notes or FindIn.Comments;

    /// <summary>The columns of a row that may hold what is looked for, from the left.</summary>
    List<int> Columns(int r)
    {
        var columns = new List<int>();
        if (Beside || wanted == null)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
                columns.Add(c);
            return columns;
        }
        if (sheet.Cells.Row(r) is { } row)
        {
            for (var i = 0; i < row.Count; i++)
            {
                if (row.Cells[i].Column >= range.Column && row.Cells[i].Column <= range.LastColumn)
                    columns.Add(row.Cells[i].Column);
            }
        }
        return columns;
    }

    /// <summary>Whether a row is one not looked at: what was entered is passed over where a filter hides it, what is shown wherever it is hidden.</summary>
    bool Passed(int r)
    {
        if (Beside || sheet.Cells.Row(r) is not { } row || (row.Flags & RowFlags.Hidden) == 0)
            return false;
        return options.In == FindIn.Values || filtered.Any(f => r > f.Row && r <= f.LastRow);
    }

    /// <summary>What a cell has to look at; null where nothing.</summary>
    string? Text(int r, int c) => options.In switch
    {
        FindIn.Notes or FindIn.Comments => notes.GetValueOrDefault(Grid.Key(r, c)),
        FindIn.Values => sheet.ColumnHidden(c) || sheet[r, c] is not { IsEmpty: false } value ? null
            : culture == null ? sheet.Shown(value, r, c, 1 << 15, 100) : sheet.Style(r, c).NumberFormat(culture).Format(value, culture, sheet.Workbook.Date1904).Text,
        _ => sheet.Entered(r, c, culture),
    };

    /// <summary>A cell's rich value where its text and fields are looked at, null for any other cell: of a formula its text is, where contents are looked for.</summary>
    RichValue? Rich(int r, int c) =>
        !Beside && sheet[r, c].Rich is { Kind: not RichKind.Error } rich && !(options.In == FindIn.Values ? sheet.ColumnHidden(c) : sheet.HasFormula(r, c)) ? rich : null;

    bool Fits(int r, int c)
    {
        if (options.Format is { } format && !format(sheet.Style(r, c)))
            return false;
        // A rich value is found by any of its words, never by a text it is to be as a whole (measured).
        if (Rich(r, c) is { } rich)
            return wanted == null ? options.Format != null : !options.WholeCell && RichShown.Words(rich, sheet.Workbook.Culture, sheet.Workbook.Date1904, options.In != FindIn.Values).Any(wanted.Found);
        if (wanted == null)
            return options.Format != null || string.IsNullOrEmpty(Text(r, c)) && sheet.Filling(r, c) == null;
        return Text(r, c) is { Length: > 0 } text && wanted.Found(text);
    }

    /// <summary>
    /// The next empty cell, which is what an empty text finds: among all columns asked for, but down to the row below the last one in use only (measured: below A4,
    /// the last cell that holds something, A5 is found and A6 is not), and none in a sheet that holds nothing.
    /// </summary>
    CellRef? NextEmpty(CellRef? after)
    {
        if (sheet.UsedRange is not { } used)
            return null;
        var last = Math.Min(used.LastRow + 1, Grid.Rows - 1);
        if (new RangeRef(0, 0, last, Grid.Columns - 1).Intersect(options.Range ?? new RangeRef(0, 0, last, Grid.Columns - 1)) is not { } area)
            return null;
        var (rows, columns) = ((long)area.Rows, (long)area.Columns);
        var (from, count) = (after ?? (options.Backwards ? area.First : area.Last), rows * columns);
        // A cell of the area by its number, counted row by row or column by column.
        var (row, column) = (Math.Clamp(from.Row, area.Row, area.LastRow) - area.Row, Math.Clamp(from.Column, area.Column, area.LastColumn) - area.Column);
        var start = options.ByColumns ? column * rows + row : row * columns + column;
        for (var i = 1L; i <= count; i++)
        {
            var at = ((start + (options.Backwards ? -i : i)) % count + count) % count;
            var (r, c) = options.ByColumns ? (area.Row + (int)(at % rows), area.Column + (int)(at / rows)) : (area.Row + (int)(at / columns), area.Column + (int)(at % columns));
            if (!Passed(r) && Fits(r, c))
                return new CellRef(r, c);
        }
        return null;
    }

    public CellRef? Next(CellRef? after)
    {
        if (wanted == null && options.Format == null && !Beside)
            return NextEmpty(after);
        if (range.Rows <= 0)
            return null;
        if (options.ByColumns)
        {
            var all = All();
            if (all.Count == 0 || after is not { } from)
                return all.Count == 0 ? null : all[0];
            var at = all.ToList().FindIndex(c => options.Backwards ? (c.Column, c.Row).CompareTo((from.Column, from.Row)) < 0 : (c.Column, c.Row).CompareTo((from.Column, from.Row)) > 0);
            return all[Math.Max(at, 0)];
        }
        // Each row once, the one begun in twice: first what lies behind the cell, at last what lies before it.
        var start = after ?? (options.Backwards ? new CellRef(range.Row, range.Column) : new CellRef(range.LastRow, range.LastColumn));
        var count = range.Rows;
        var first = Math.Clamp(start.Row, range.Row, range.LastRow);
        for (var i = 0; i <= count; i++)
        {
            var r = range.Row + ((first - range.Row + (options.Backwards ? -i : i)) % count + count) % count;
            if (Passed(r))
                continue;
            var columns = Columns(r);
            if (options.Backwards)
                columns.Reverse();
            foreach (var c in columns)
            {
                var beyond = options.Backwards ? (r, c).CompareTo((start.Row, start.Column)) < 0 : (r, c).CompareTo((start.Row, start.Column)) > 0;
                if (!(i == 0 && !beyond || i == count && beyond) && Fits(r, c))
                    return new CellRef(r, c);
            }
        }
        return null;
    }

    public IReadOnlyList<CellRef> All()
    {
        var found = new List<CellRef>();
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            if (!Passed(r))
                found.AddRange(Columns(r).Where(c => Fits(r, c)).Select(c => new CellRef(r, c)));
        }
        if (options.ByColumns)
            found = [.. found.OrderBy(c => c.Column).ThenBy(c => c.Row)];
        if (options.Backwards)
            found.Reverse();
        return found;
    }

    /// <param name="replacement">What comes in the place of the text.</param>
    /// <param name="told">Is given the cells that changed, for whoever wants to know them.</param>
    public int Replace(string replacement, List<CellRef>? told = null)
    {
        var changes = new List<(CellRef Cell, string Text)>();
        // Blank cells are filled from the first of the range or the sheet on to the last in use (measured: A1:E8 as far as D6 where B2 and D6 hold something).
        if (wanted == null && options.Format == null && sheet.UsedRange is { } used)
            range = new RangeRef(0, 0, used.LastRow, used.LastColumn).Intersect(options.Range ?? used with { Row = 0, Column = 0 }) ?? range;
        foreach (var cell in All())
        {
            if (wanted == null)
                changes.Add((cell, replacement));
            else if (Rich(cell.Row, cell.Column) != null)
                continue;
            else if (sheet.Entered(cell.Row, cell.Column, culture) is { } text && wanted.Replaced(text, replacement) is { } changed && changed != text)
                changes.Add((cell, changed));
        }
        if (Refusals.Protection(sheet) != null && changes.Any(c => !sheet.CanEdit(c.Cell.Row, c.Cell.Column)))
            throw new InvalidOperationException(Refusals.Protected);
        var done = 0;
        foreach (var (cell, text) in changes)
        {
            var (r, c) = (cell.Row, cell.Column);
            // The other cells of an array formula's range read as the formula: it is replaced once.
            if (sheet.Filling(r, c) is var (first, _, _) && (first.Row != r || first.Column != c))
                continue;
            try
            {
                if (sheet.Arrays.TryGetValue(Grid.Key(r, c), out var array) && !array.Dynamic && text.StartsWith('='))
                    sheet.SetArrayFormulaLocal(array.Range, text, ReferenceStyle.A1, culture);
                else if (!sheet.HasFormula(r, c) && sheet[r, c].IsText && sheet.Style(r, c).QuotePrefix)
                    sheet.SetValue(r, c, CellValue.From(text));
                else if (text.StartsWith('\''))
                    sheet.Quote(r, c, text[1..]);
                else if (culture != null)
                    sheet.Give(r, c, text, new Worksheet.Given(culture, ReferenceStyle.A1, sheet.IsDynamicArray(r, c)));
                else
                    sheet.Take(r, c, text);
                done++;
                told?.Add(cell);
            }
            catch (FormatException)
            {
                // No formula: the cell stays as it is, and a macro replaces nothing in those behind it (measured).
                if (culture != null)
                    break;
            }
        }
        return done;
    }
}

/// <summary>
/// A text to look for as Excel's Find takes it: ? is any character, * any characters, as few as can be but all that are
/// left at the end; ~ keeps the character behind it from meaning more. Letters are compared one by one, without regard
/// to their case but not to accents (measured: "ss" does not find "ß", nor "e" "é").
/// </summary>
sealed class SearchText
{
    /// <summary>A question mark, an asterisk, or a stretch of text ('a').</summary>
    readonly List<(char Kind, string Text)> parts = [];
    readonly StringComparison comparison;
    readonly bool whole;
    /// <summary>Whether the text ends with a ~ that keeps nothing: that finds nothing (measured).</summary>
    readonly bool nothing;

    public SearchText(string pattern, bool whole, bool matchCase)
    {
        this.whole = whole;
        comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        var text = new StringBuilder();
        void Flush()
        {
            if (text.Length > 0)
                parts.Add(('a', text.ToString()));
            text.Clear();
        }
        for (var i = 0; i < pattern.Length; i++)
        {
            var c = pattern[i];
            if (c is '*' or '?')
            {
                Flush();
                // Asterisks in a row are one.
                if (c == '?' || parts.Count == 0 || parts[^1].Kind != '*')
                    parts.Add((c, ""));
                continue;
            }
            if (c == '~')
            {
                if (++i == pattern.Length)
                {
                    nothing = true;
                    break;
                }
                c = pattern[i];
            }
            text.Append(c);
        }
        Flush();
    }

    public bool Found(string text) => Next(text, 0, out _) >= 0;

    /// <summary>The text with every place replaced; null where there is none.</summary>
    public string? Replaced(string text, string replacement)
    {
        StringBuilder? made = null;
        var at = 0;
        while (at < text.Length && Next(text, at, out var end) is >= 0 and var from)
        {
            made ??= new StringBuilder();
            made.Append(text, at, from - at).Append(replacement);
            at = end;
        }
        return made?.Append(text, at, text.Length - at).ToString();
    }

    int Next(string text, int from, out int end)
    {
        for (var at = from; at < text.Length && (at == 0 || !whole) && !nothing; at++)
        {
            if ((end = End(text, at, 0)) >= 0)
                return at;
        }
        end = -1;
        return -1;
    }

    /// <summary>Where the text looked for ends that begins at a place; -1 where it does not begin there, -2 where no later asterisk's taking more helps.</summary>
    int End(string text, int at, int part)
    {
        for (; part < parts.Count; part++)
        {
            var (kind, stretch) = parts[part];
            if (kind == '*')
            {
                if (part == parts.Count - 1)
                    return text.Length;
                for (; at <= text.Length; at++)
                {
                    if (End(text, at, part + 1) is not -1 and var end)
                        return end;
                }
                return -2;
            }
            if (kind == '?')
            {
                if (at >= text.Length)
                    return -1;
                at++;
                continue;
            }
            if (at + stretch.Length > text.Length || string.Compare(text, at, stretch, 0, stretch.Length, comparison) != 0)
                return -1;
            at += stretch.Length;
        }
        return whole && at != text.Length ? -1 : at;
    }
}
