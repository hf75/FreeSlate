using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Auditing;

/// <summary>
/// What the auditing commands draw on a sheet: arrows between formulas and the cells they read, circles around cells that break their rules.
/// Excel saves neither. How arrows are added level by level, numbered, taken away and what edits end them was asked of Excel with NavigateArrow
/// (tests/corpus/xlsx/questions/vba/vbacommands/01-arrows).
/// </summary>
sealed class SheetMarks(Worksheet sheet)
{
    /// <summary>The most circles Excel draws at once (measured with 600 invalid cells).</summary>
    const int MostCircles = 255;

    /// <summary>The most arrows of a sheet: a screen that is black with them helps nobody (decided).</summary>
    const int MostArrows = 10_000;

    /// <summary>The most cells with formulas of one range that are followed to their own precedents.</summary>
    const int MostFollowed = 10_000;

    /// <summary>
    /// An arrow, in the order they were drawn: from cells to a formula, or the one arrow a cell has from other sheets or to them. It is red where the cells it
    /// comes from held an error when it was drawn, and stays so (measured).
    /// </summary>
    internal sealed record Arrow(RangeRef From, CellRef To, TraceDirection Direction, bool IsError, Formula? Formula);

    readonly List<Arrow> arrows = [];
    readonly HashSet<(RangeRef, CellRef, TraceDirection)> joined = [];
    readonly List<RangeRef> circles = [];

    /// <summary>The changes of the workbook the arrows were looked at with last, and the last edit that had moved cells then.</summary>
    int seen = -1;
    EditTrail trail = sheet.Workbook.Trail;

    /// <summary>Whether cells of other sheets were moved since: formulas that name them are written anew then without anybody having entered one.</summary>
    bool rewritten;

    /// <summary>The cells circled, a merged range as a whole.</summary>
    public IReadOnlyList<RangeRef> Circles
    {
        get
        {
            Follow();
            return circles;
        }
    }

    /// <summary>Where rows, columns or cells of the sheet were put in, taken out or moved, nothing of the marks stays (measured).</summary>
    void Follow()
    {
        while (trail.Next is { } next)
        {
            trail = next;
            if (ReferenceEquals(next.Edit!.Sheet, sheet) || next.Edit is BlockMove move && ReferenceEquals(move.Target, sheet))
            {
                ClearArrows();
                ClearCircles();
            }
            else
                rewritten = true;
        }
    }

    /// <summary>The arrows there are now: those into a formula that was changed are gone, and with them those into what it read (measured).</summary>
    public IReadOnlyList<Arrow> Arrows
    {
        get
        {
            Follow();
            if (arrows.Count == 0 || seen == sheet.Workbook.Changes)
                return arrows;
            for (var i = 0; i < arrows.Count; i++)
            {
                var (arrow, now) = (arrows[i], FormulaOf(arrows[i].To));
                if (arrow.Direction == TraceDirection.ToOtherSheets || ReferenceEquals(now, arrow.Formula))
                    continue;
                if (rewritten && now != null && Read(arrow.To) is var read && (arrow.Direction == TraceDirection.Cells ? read.Own.Contains(arrow.From) : read.Others.Count > 0))
                {
                    arrows[i] = arrow with { Formula = now };
                    continue;
                }
                Cut(arrow.To);
                i = -1;
            }
            Remove(a => a.Direction == TraceDirection.ToOtherSheets && Abroad(a).Count == 0);
            (seen, rewritten) = (sheet.Workbook.Changes, false);
            return arrows;
        }
    }

    public void ClearArrows()
    {
        arrows.Clear();
        joined.Clear();
    }

    int Remove(Predicate<Arrow> which) => arrows.RemoveAll(a => which(a) && joined.Remove((a.From, a.To, a.Direction)));

    public void ClearCircles() => circles.Clear();

    // ---------------------------------------------------------------- what formulas read, and who reads them

    Formula? FormulaOf(CellRef cell)
    {
        ref readonly var found = ref sheet.Cells.Find(cell.Row, cell.Column);
        return Unsafe.IsNullRef(in found) ? null : found.Formula;
    }

    /// <summary>The cell whose formula gives a cell its value: the first of a spilled range or an array for the others.</summary>
    CellRef Anchor(CellRef cell) => FormulaOf(cell) == null && sheet.ArrayRange(cell.Row, cell.Column) is { } array ? array.First : cell;

    /// <summary>What the formula behind a cell names, in the order it names it: that of the sheet itself, then that of others. A formula that reads itself has no arrow for that (measured).</summary>
    (List<RangeRef> Own, List<SheetRange> Others) Read(CellRef cell)
    {
        var (own, others) = (new List<RangeRef>(), new List<SheetRange>());
        var from = Anchor(cell);
        if (FormulaOf(from) is not { } formula)
            return (own, others);
        foreach (var named in NamedCells.Of(formula, sheet, from))
        {
            if (!ReferenceEquals(named.Sheet, sheet))
                others.Add(named);
            else if (named.Range != new RangeRef(cell))
                own.Add(named.Range);
        }
        return (own, others);
    }

    /// <summary>
    /// The formulas that read a cell. Of the sheet itself first those that name it alone, column by column, then those that name it in a range, range by range; then
    /// those of other sheets (measured by the numbers of the arrows).
    /// </summary>
    (List<CellRef> Own, List<SheetRange> Others) Readers(CellRef cell)
    {
        var (own, others) = (new List<(CellRef Cell, RangeRef Named)>(), new List<SheetRange>());
        foreach (var reader in sheet.Dependents(cell.Row, cell.Column))
        {
            var place = reader.Range.First;
            if (!ReferenceEquals(reader.Sheet, sheet))
            {
                others.Add(reader);
                continue;
            }
            if (place == cell || FormulaOf(place) is not { } formula)
                continue;
            RangeRef? first = null;
            foreach (var named in NamedCells.Of(formula, sheet, place))
            {
                if (ReferenceEquals(named.Sheet, sheet) && named.Range.Contains(cell.Row, cell.Column) && (first is not { } had || Order(named.Range, had) < 0))
                    first = named.Range;
            }
            if (first is { } range)
                own.Add((place, range));
        }
        own.Sort((a, b) => Order(a.Named, b.Named) is not 0 and var order ? order : a.Cell.Column != b.Cell.Column ? a.Cell.Column.CompareTo(b.Cell.Column) : a.Cell.Row.CompareTo(b.Cell.Row));
        return ([.. own.Select(o => o.Cell)], others);

        static int Order(RangeRef a, RangeRef b) =>
            (!a.IsSingleCell, a.Row, a.Column, a.LastRow, a.LastColumn).CompareTo((!b.IsSingleCell, b.Row, b.Column, b.LastRow, b.LastColumn));
    }

    /// <summary>The cells of other sheets an arrow leads to or comes from: as they are now, for it follows them (measured).</summary>
    public IReadOnlyList<SheetRange> Abroad(Arrow arrow) => arrow.Direction switch
    {
        TraceDirection.FromOtherSheets => Read(arrow.To).Others,
        TraceDirection.ToOtherSheets => Readers(arrow.From.First).Others,
        _ => [],
    };

    /// <summary>The cells of a range that hold formulas, row by row.</summary>
    IEnumerable<CellRef> Formulas(RangeRef range)
    {
        if (range.IsSingleCell)
        {
            if (FormulaOf(range.First) != null)
                yield return range.First;
            yield break;
        }
        if (sheet.Cells.Bounds() is not { } used || used.Intersect(range) is not { } filled)
            yield break;
        var count = 0;
        for (var r = filled.Row; r <= filled.LastRow; r++)
        {
            for (var c = filled.Column; c <= filled.LastColumn; c++)
            {
                if (FormulaOf(new CellRef(r, c)) == null)
                    continue;
                if (++count > MostFollowed)
                    yield break;
                yield return new CellRef(r, c);
            }
        }
    }

    // ---------------------------------------------------------------- what a file keeps

    /// <summary>Takes in an arrow a file keeps: as it was drawn, if there is a formula it can belong to.</summary>
    public void Take(RangeRef from, CellRef to, TraceDirection direction, bool error)
    {
        var formula = direction == TraceDirection.ToOtherSheets ? null : FormulaOf(to);
        if (arrows.Count < MostArrows && (direction == TraceDirection.ToOtherSheets || FormulaOf(Anchor(to)) != null) && joined.Add((from, to, direction)))
            arrows.Add(new Arrow(from, to, direction, error, formula));
    }

    /// <summary>Takes in a circle a file keeps.</summary>
    public void Circle(CellRef cell)
    {
        var range = sheet.MergedRange(cell.Row, cell.Column) ?? new RangeRef(cell);
        if (circles.Count < MostCircles && !circles.Contains(range))
            circles.Add(range);
    }

    // ---------------------------------------------------------------- drawing arrows

    bool Add(RangeRef from, CellRef to, TraceDirection direction)
    {
        if (arrows.Count >= MostArrows || !joined.Add((from, to, direction)))
            return false;
        var error = direction == TraceDirection.FromOtherSheets
            ? Read(to).Others.Exists(o => FirstError(o.Sheet, o.Range) != null) : FirstError(sheet, from) != null;
        arrows.Add(new Arrow(from, to, direction, error, direction == TraceDirection.ToOtherSheets ? null : FormulaOf(to)));
        return true;
    }

    /// <summary>Draws the arrows into a cell that are missing.</summary>
    bool Into(CellRef cell)
    {
        var (own, others) = Read(cell);
        var added = false;
        foreach (var range in own)
            added |= Add(range, cell, TraceDirection.Cells);
        if (others.Count > 0)
            added |= Add(new RangeRef(cell), cell, TraceDirection.FromOtherSheets);
        return added;
    }

    bool OutOf(CellRef cell)
    {
        var (own, others) = Readers(cell);
        var added = false;
        foreach (var reader in own)
            added |= Add(new RangeRef(cell), reader, TraceDirection.Cells);
        if (others.Count > 0)
            added |= Add(new RangeRef(cell), cell, TraceDirection.ToOtherSheets);
        return added;
    }

    /// <summary>
    /// Draws the first level of arrows that is not there yet: those into the cell, then those into the formulas it reads, of a range into each formula of it, and so on
    /// (measured); false where there are no more.
    /// </summary>
    public bool Show(CellRef cell, bool precedents)
    {
        _ = Arrows;
        var (met, level) = (new HashSet<CellRef> { cell }, new List<CellRef> { cell });
        while (level.Count > 0)
        {
            var added = false;
            foreach (var one in level)
                added |= precedents ? Into(one) : OutOf(one);
            if (added)
                return true;
            var next = new List<CellRef>();
            foreach (var one in level)
                next.AddRange((precedents ? Read(one).Own.SelectMany(Formulas) : Readers(one).Own).Where(met.Add));
            level = next;
        }
        return false;
    }

    /// <summary>Takes away the level of arrows that is farthest from a cell, whoever drew them (measured); false where the cell has none.</summary>
    public bool Hide(CellRef cell, bool precedents)
    {
        var shown = Arrows;
        var (met, level, last) = (new HashSet<CellRef> { cell }, new List<CellRef> { cell }, new List<Arrow>());
        var taken = new HashSet<Arrow>();
        while (level.Count > 0)
        {
            var at = level.ToHashSet();
            List<Arrow> own = precedents
                ? [.. shown.Where(a => a.Direction != TraceDirection.ToOtherSheets && at.Contains(a.To) && taken.Add(a))]
                : [.. shown.Where(a => a.Direction != TraceDirection.FromOtherSheets && at.Contains(a.From.First) && taken.Add(a))];
            if (own.Count == 0)
                break;
            last = own;
            level = precedents
                ? [.. shown.Where(a => a.Direction == TraceDirection.Cells && own.Exists(o => o.Direction == TraceDirection.Cells && o.From.Contains(a.To.Row, a.To.Column))).Select(a => a.To).Where(met.Add)]
                : [.. own.Where(o => o.Direction == TraceDirection.Cells).Select(o => o.To).Where(met.Add)];
        }
        return Remove(last.Contains) > 0;
    }

    /// <summary>
    /// Follows an error back to the cell it comes from: at each step to the first cell the formula names that holds an error, as long as that is the same error; there the
    /// arrows of all that cell reads are drawn (measured: =IFERROR(D7,1)+B7 with #N/A in D7 and #DIV/0! in B7 is its own beginning). The cell itself where no arrow is new.
    /// </summary>
    public CellRef ShowErrors(CellRef cell)
    {
        _ = Arrows;
        if (sheet[cell.Row, cell.Column] is not { IsError: true } value)
            return cell;
        var (at, met, added) = (cell, new HashSet<CellRef> { cell }, false);
        while (true)
        {
            if (FormulaOf(at) is not { } formula)
                break;
            var source = NamedCells.Of(formula, sheet, at).Select(n => (n.Sheet, Cell: FirstError(n.Sheet, n.Range))).FirstOrDefault(s => s.Cell != null);
            if (source is not { Cell: { } next } || !ReferenceEquals(source.Sheet, sheet) || sheet[next.Row, next.Column].Error != value.Error || !met.Add(next))
                break;
            added |= Add(new RangeRef(next), at, TraceDirection.Cells);
            at = next;
        }
        added |= Into(at);
        return added ? at : cell;
    }

    /// <summary>The first cell of a range that holds an error, row by row.</summary>
    static CellRef? FirstError(Worksheet sheet, RangeRef range)
    {
        if (range.IsSingleCell)
            return sheet[range.Row, range.Column].IsError ? range.First : null;
        if (sheet.Cells.Bounds() is not { } used || used.Intersect(range) is not { } filled)
            return null;
        for (var r = filled.Row; r <= filled.LastRow; r++)
        {
            for (var c = filled.Column; c <= filled.LastColumn; c++)
            {
                if (sheet.Cells.TryGet(r, c, out var cell) && cell.Value.IsError)
                    return new CellRef(r, c);
            }
        }
        return null;
    }

    /// <summary>Takes away the arrows into a cell and into all they come from, over and over.</summary>
    void Cut(CellRef cell)
    {
        var open = new Stack<CellRef>([cell]);
        while (open.TryPop(out var to))
        {
            var into = arrows.FindAll(a => a.Direction != TraceDirection.ToOtherSheets && a.To == to);
            if (into.Count == 0)
                continue;
            Remove(into.Contains);
            foreach (var arrow in into.Where(a => a.Direction == TraceDirection.Cells))
            {
                foreach (var next in arrows.Where(a => a.Direction != TraceDirection.ToOtherSheets && arrow.From.Contains(a.To.Row, a.To.Column)).Select(a => a.To).Distinct())
                    open.Push(next);
            }
        }
    }

    /// <summary>The arrows that end or begin at a cell, the one drawn last first, as Excel numbers them; an arrow from a range begins at its first cell.</summary>
    public List<Arrow> At(CellRef cell, bool precedents) =>
        [.. Arrows.Where(a => precedents ? a.Direction != TraceDirection.ToOtherSheets && a.To == cell : a.Direction != TraceDirection.FromOtherSheets && a.From.First == cell).Reverse()];

    // ---------------------------------------------------------------- circles

    /// <summary>
    /// Circles the cells that hold what their rules do not take, row by row, 255 at most: values typed before there was a rule, results of formulas, and blank cells
    /// whose rule does not ignore them.
    /// </summary>
    public void CircleInvalid()
    {
        circles.Clear();
        var rules = sheet.ReadRules();
        var used = sheet.Cells.Bounds();
        var found = new SortedSet<CellRef>(Comparer<CellRef>.Create((a, b) => a.Row != b.Row ? a.Row.CompareTo(b.Row) : a.Column.CompareTo(b.Column)));
        foreach (var (rule, ranges, _) in rules.Rules)
        {
            foreach (var range in ranges)
            {
                var own = 0;
                var area = rule.IgnoreBlank ? used?.Intersect(range) : range;
                if (area is not { } looked)
                    continue;
                for (var r = looked.Row; r <= looked.LastRow && own < MostCircles; r++)
                {
                    for (var c = looked.Column; c <= looked.LastColumn && own < MostCircles; c++)
                    {
                        var value = sheet[r, c];
                        if (value.IsEmpty && (rule.IgnoreBlank || sheet.MergedRange(r, c) is { } merged && merged.First != new CellRef(r, c)) || sheet.Passes(r, c, value, rules))
                            continue;
                        found.Add(new CellRef(r, c));
                        own++;
                    }
                }
            }
        }
        circles.AddRange(found.Take(MostCircles).Select(c => sheet.MergedRange(c.Row, c.Column) ?? new RangeRef(c)));
    }
}
