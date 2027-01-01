using FreeSlate.Vba;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Vba;

// Cells found by what they hold: Find and Replace, cells of a kind, cells that differ.
sealed partial class RangeObject
{
    static void DescribeFinding(VbaTypeBuilder<RangeObject> t)
    {
        t.Method("Find(What, [After], [LookIn], [LookAt], [SearchOrder], [SearchDirection As XlSearchDirection = 1], [MatchCase], [MatchByte], [SearchFormat]) As Range", (o, a) => o.Find(a));
        t.Method("FindNext([After]) As Range", (o, a) => o.FindAgain(a, false));
        t.Method("FindPrevious([After]) As Range", (o, a) => o.FindAgain(a, true));
        t.Method("Replace(What, Replacement, [LookAt], [SearchOrder], [MatchCase], [MatchByte], [SearchFormat], [ReplaceFormat], [FormulaVersion]) As Boolean", (o, a) => o.ReplaceAsync(a));
        t.Method("_Replace(What, Replacement, [LookAt], [SearchOrder], [MatchCase], [MatchByte], [SearchFormat], [ReplaceFormat]) As Boolean", (o, a) => o.ReplaceAsync(a));
        t.Method("SpecialCells(Type As XlCellType, [Value]) As Range", (o, a) => o.Special(a[0].ToInt32(), a.Has(1) ? a[1].ToInt32() : 23));
        t.Method("ColumnDifferences(Comparison) As Range", (o, a) => o.Different(a.Range(0), true));
        t.Method("RowDifferences(Comparison) As Range", (o, a) => o.Different(a.Range(0), false));
    }

    // ---- Find

    VbaValue Find(VbaArguments a)
    {
        var search = Excel.Search;
        var after = Starting(a, 1);
        if (a.Has(2))
        {
            search.In = a[2].ToInt32() switch
            {
                // xlFormulas, and xlFormulas2, which Excel writes into every macro it records today.
                -4123 or -4185 => FindIn.Contents,
                -4163 => FindIn.Values,
                -4144 => FindIn.Notes,
                -4184 => FindIn.Comments,
                _ => throw ExcelErrors.OutOfRange(),
            };
        }
        Look(a, 3, 4, 6);
        search.ByFormat = a.Flag(8, false);
        search.Text = Sought(a[0]);
        return Found(after, a.Whole(5, 1) == 2);
    }

    VbaValue FindAgain(VbaArguments a, bool back) => Excel.Search.Text == null ? VbaValue.Nothing : Found(Starting(a, 0), back);

    /// <summary>The cell the search begins behind: one of the range's; its first where none is given.</summary>
    /// <exception cref="VbaException">Error 13: several cells, or one outside.</exception>
    CellRef Starting(VbaArguments a, int index)
    {
        if (a.RangeOrNull(index) is not { } after)
            return Area.First;
        if (!after.Area.IsSingleCell || after.HasSeveral || after.Sheet != Sheet || !Areas.Any(r => r.Contains(after.Area)))
            throw ExcelErrors.Mismatch();
        return after.Area.First;
    }

    /// <summary>What Find and Replace both take over from their arguments for the next time; whether capital letters differ is asked anew each time (measured of both).</summary>
    void Look(VbaArguments a, int whole, int order, int matchCase)
    {
        var search = Excel.Search;
        if (a.Has(whole))
            search.WholeCell = a[whole].ToInt32() switch { 1 => true, 2 => false, _ => throw ExcelErrors.OutOfRange() };
        if (a.Has(order))
            search.ByColumns = a[order].ToInt32() switch { 1 => false, 2 => true, _ => throw ExcelErrors.OutOfRange() };
        search.MatchCase = a.Flag(matchCase, false);
    }

    /// <summary>What is looked for as a text: numbers, dates and truth values as an American Excel writes them, which is how macros find and replace (measured).</summary>
    static string Sought(VbaValue what)
    {
        if (what.AsObject is { } held)
            what = held.GetDefault();
        return what.Kind switch
        {
            VbaKind.String => what.ToText(),
            VbaKind.Empty or VbaKind.Null => "",
            VbaKind.Boolean => Culture.EnUS.Logical(what.ToBoolean()),
            VbaKind.Error => Culture.EnUS.ErrorText(CellValues.ErrorOf(what.ErrorNumber)),
            VbaKind.Date => Formats.NumberFormat.BuiltIn(14, Culture.EnUS).Format(CellValue.From(what.ToDouble()), Culture.EnUS).Text,
            _ => Culture.EnUS.General(what.ToDouble(), 21),
        };
    }

    FindOptions Options(RangeRef area, bool back)
    {
        var search = Excel.Search;
        return new FindOptions
        {
            In = search.In,
            WholeCell = search.WholeCell,
            ByColumns = search.ByColumns,
            MatchCase = search.MatchCase,
            Backwards = back,
            Range = area,
            Format = search.ByFormat && !Excel.FindFormat.IsEmpty ? Excel.FindFormat.Fits : null,
            Culture = Culture.EnUS,
        };
    }

    /// <summary>The next cell with what was looked for last, behind a cell and at the end from the beginning again; Nothing where there is none.</summary>
    VbaValue Found(CellRef after, bool back)
    {
        Excel.Settle(Book);
        var text = Excel.Search.Text ?? "";
        if (!HasSeveral)
            return sheet.Find(text, after, Options(first, back)) is { } cell ? On(new RangeRef(cell)) : VbaValue.Nothing;
        // Areas one after another: first the rest of the one it begins in, at last what of it lies before.
        var begin = Array.FindIndex(all!, r => r.Contains(after.Row, after.Column));
        for (var i = 0; i <= all!.Length; i++)
        {
            var area = all[((begin + (back ? -i : i)) % all.Length + all.Length) % all.Length];
            CellRef? from = i == 0 ? after : null;
            if (sheet.Find(text, from, Options(area, back)) is not { } cell)
                continue;
            // Round again within the area it began in: that is for the end.
            if (i == 0 && (back ? cell.CompareTo(after) >= 0 : cell.CompareTo(after) <= 0))
                continue;
            return On(new RangeRef(cell));
        }
        return VbaValue.Nothing;
    }

    // ---- Replace

    async ValueTask<VbaValue> ReplaceAsync(VbaArguments a)
    {
        Look(a, 2, 3, 4);
        var search = Excel.Search;
        var (what, with) = (Sought(a[0]), Sought(a[1]));
        var byFormat = a.Flag(6, false) && !Excel.FindFormat.IsEmpty;
        var look = a.Flag(7, false) && !Excel.ReplaceFormat.IsEmpty ? Excel.ReplaceFormat : null;
        Excel.Settle(Book);
        var changed = new List<CellRef>();
        // On a protected sheet nothing is replaced, not in cells that can be changed either, and nothing is said of it (measured).
        if (Refusals.Protection(Sheet) != null)
            return true;
        foreach (var area in Areas)
        {
            var options = Options(area, false) with { In = FindIn.Contents, ByColumns = false, Format = byFormat ? Excel.FindFormat.Fits : null };
            IReadOnlyList<CellRef> found = look == null ? [] : sheet.FindAll(what, options);
            // Without a text only the formats are changed.
            if (what.Length > 0 || !byFormat)
                new Finder(sheet, what, options).Replace(with, changed);
            foreach (var cell in found)
                look!.Give(sheet, new RangeRef(cell));
        }
        if (search.ByColumns)
            changed.Sort((x, y) => x.Column != y.Column ? x.Column.CompareTo(y.Column) : x.Row.CompareTo(y.Row));
        // Each cell is an event of its own (measured).
        if (changed.Count == 0)
            return true;
        if (!Excel.Listens("Change", "SheetChange"))
        {
            await Excel.Placed(sheet, [.. changed.Select(c => new RangeRef(c))]);
            return true;
        }
        var there = sheet;
        await Excel.PlacedAsync([.. changed.Select(c => (there, new[] { new RangeRef(c) }))]);
        return true;
    }

    // ---- Cells of a kind

    /// <summary>All cells of a sheet.</summary>
    static readonly RangeRef Everything = new(0, 0, Grid.Rows - 1, Grid.Columns - 1);

    /// <summary>The cells of a kind among those of the range; for one cell among all in use.</summary>
    /// <exception cref="VbaException">Error 1004: there are none.</exception>
    RangeObject Special(int type, int values)
    {
        Excel.Settle(Book);
        var alone = !HasSeveral && Area.IsSingleCell;
        if (type == 11)
            return On(new RangeRef(LastUsed()));
        var within = alone && type != 12 ? [Used(sheet) ?? first] : Areas;
        // Asked of one cell, what is visible is so of the whole sheet, but for a sheet with nothing hidden (measured).
        if (alone && type == 12 && sheet.Special(Everything, SpecialCells.Visible) is not [{ Count: Grid.Rows * (long)Grid.Columns }])
            within = [Everything];
        var found = new List<RangeRef>();
        switch (type)
        {
            case 4:
                foreach (var area in within)
                {
                    found.AddRange(sheet.Special(area, SpecialCells.Blanks));
                    // The cells in use reach as far as the notes do, and there all are empty.
                    if (Used(sheet) is not { } all || all.Equals(sheet.UsedRange))
                        continue;
                    foreach (var rest in sheet.UsedRange is { } held ? Pivot.PivotConditions.Without(all, held) : [all])
                    {
                        if (rest.Intersect(area) is { } empty)
                            found.Add(empty);
                    }
                }
                return Together(found, sheet.Cells.Bounds());
            case 2 or -4123:
                if ((values & 23) == 0)
                    throw None();
                foreach (var area in within)
                {
                    foreach (var (bit, kind) in new[] { (1, ValueKind.Number), (2, ValueKind.Text), (4, ValueKind.Logical), (16, ValueKind.Error) })
                    {
                        if ((values & bit) != 0)
                            found.AddRange(sheet.Special(area, type == 2 ? SpecialCells.Constants : SpecialCells.Formulas, kind));
                    }
                }
                break;
            case 12:
                foreach (var area in within)
                    found.AddRange(AreaTiles.Of(sheet.Special(area, SpecialCells.Visible)));
                return found.Count > 0 ? new RangeObject(sheet, found) : throw None();
            case -4144:
                foreach (var area in within)
                    found.AddRange(sheet.Special(area, SpecialCells.Notes));
                break;
            case -4172:
                foreach (var area in within)
                    found.AddRange(sheet.Special(area, SpecialCells.Conditions));
                break;
            case -4174:
                // Rule by rule (measured), not row by row.
                foreach (var area in Excel.ValidationsOf(sheet).SelectMany(v => v.Ranges).SelectMany(r => within.Select(w => w.Intersect(r))).OfType<RangeRef>())
                    AreaLists.Add(found, area);
                return found.Count > 0 ? new RangeObject(sheet, found) : throw None();
            case -4173:
                {
                    var here = Areas[0].First;
                    var rules = sheet.ConditionalRules.Where(r => r.Ranges.Any(x => x.Contains(here.Row, here.Column))).ToHashSet();
                    var others = sheet.ConditionalRules.Where(r => !rules.Contains(r)).SelectMany(r => r.Ranges).ToArray();
                    if (rules.Count > 0)
                        found.AddRange(rules.SelectMany(r => r.Ranges).Where(r => rules.All(x => x.Ranges.Contains(r)) && !others.Any(o => o.Intersects(r))));
                    break;
                }
            case -4175:
                {
                    var here = Areas[0].First;
                    if (sheet.Validations.FirstOrDefault(v => v.Ranges.Any(r => r.Contains(here.Row, here.Column))) is { } same)
                        found.AddRange(same.Ranges);
                    break;
                }
            default:
                throw ExcelErrors.CannotGet("SpecialCells", "Range");
        }
        return Together(found, null);

        // Beside the cells in use Excel takes the empty columns in one piece with their first row, and the empty rows at the end.
        RangeObject Together(List<RangeRef> areas, RangeRef? filled)
        {
            if (areas.Count == 0)
                throw None();
            if (filled is not { } bounds)
                return new RangeObject(sheet, AreaTiles.Of(areas));
            var inside = new List<RangeRef>();
            var beside = new List<RangeRef>();
            foreach (var area in areas)
            {
                if (area.Intersect(bounds) is { } part)
                    inside.Add(part);
                if (area.LastRow > bounds.LastRow)
                    beside.Add(area with { Row = Math.Max(area.Row, bounds.LastRow + 1) });
                if (area.Row < bounds.Row)
                    inside.Add(area with { LastRow = Math.Min(area.LastRow, bounds.Row - 1) });
                if (area.LastColumn > bounds.LastColumn && area.Row <= bounds.LastRow && area.LastRow >= bounds.Row)
                    beside.Add(new RangeRef(Math.Max(area.Row, bounds.Row), Math.Max(area.Column, bounds.LastColumn + 1), Math.Min(area.LastRow, bounds.LastRow), area.LastColumn));
                if (area.Column < bounds.Column && area.Row <= bounds.LastRow && area.LastRow >= bounds.Row)
                    inside.Add(new RangeRef(Math.Max(area.Row, bounds.Row), area.Column, Math.Min(area.LastRow, bounds.LastRow), Math.Min(area.LastColumn, bounds.Column - 1)));
            }
            var tiles = AreaTiles.Of(inside);
            foreach (var area in AreaTiles.Of(beside))
            {
                var at = tiles.FindIndex(t => t.LastRow > (area.Row > bounds.LastRow ? area.LastRow : area.Row));
                tiles.Insert(at < 0 ? tiles.Count : at, area);
            }
            return new RangeObject(sheet, tiles);
        }

        static VbaException None() => ExcelErrors.Failed("No cells were found.");
    }

    /// <summary>The last cell of the part of the sheet that is in use: Ctrl+End.</summary>
    CellRef LastUsed() => Used(sheet)?.Last ?? default;

    /// <summary>The cells in use as macros are told them: those with notes are among them (measured); null where there are none.</summary>
    internal static RangeRef? Used(Worksheet sheet)
    {
        var used = sheet.UsedRange;
        foreach (var note in sheet.Notes)
            used = used is { } known ? known.Union(new RangeRef(note.Cell)) : new RangeRef(note.Cell);
        return used;
    }

    // ---- Cells that differ

    /// <summary>The cells that hold something else than the one of their column in the row of a cell, or the one of their row in its column.</summary>
    RangeObject Different(RangeObject comparison, bool byColumns)
    {
        var from = comparison.Area.First;
        if (comparison.Sheet != Sheet || !Areas.Any(r => byColumns ? from.Row >= r.Row && from.Row <= r.LastRow : from.Column >= r.Column && from.Column <= r.LastColumn))
            throw ExcelErrors.MethodFailed(byColumns ? "ColumnDifferences" : "RowDifferences", "Range");
        Excel.Settle(Book);
        var other = new List<RangeRef>();
        foreach (var area in Areas)
        {
            // Below the last row that holds anything all are alike: one more row says how they are, for all of them.
            var last = Math.Min(area.LastRow, Math.Max(sheet.Cells.RowCount, from.Row));
            for (var r = area.Row; r <= last; r++)
            {
                for (var c = area.Column; c <= area.LastColumn; c++)
                {
                    if (!Same(r, c, byColumns ? from.Row : r, byColumns ? c : from.Column))
                        other.Add(new RangeRef(r, c, r == last ? area.LastRow : r, c));
                }
            }
        }
        return other.Count > 0 ? new RangeObject(sheet, AreaTiles.Of(other)) : throw ExcelErrors.Failed("No cells were found.");

        // Formulas are alike that say the same of the cells around them.
        bool Same(int r, int c, int row, int column)
        {
            if (r == row && c == column)
                return true;
            var (one, two) = (sheet.Formula(r, c, ReferenceStyle.R1C1), sheet.Formula(row, column, ReferenceStyle.R1C1));
            return one == two && (one != null || sheet[r, c].Equals(sheet[row, column]));
        }
    }
}
