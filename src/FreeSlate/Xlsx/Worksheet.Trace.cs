using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx;

/// <summary>Cells of a sheet, as formulas name them.</summary>
public readonly record struct SheetRange(Worksheet Sheet, RangeRef Range)
{
    /// <summary>The range with its sheet, as formulas write it (Data!A1:B9).</summary>
    public override string ToString() => Culture.EnUS.SheetName(Sheet.Name) + "!" + Range.ToMarkup();
}

// What a formula reads and what reads a cell: what Excel's arrows show (Formulas, Trace Precedents and Trace Dependents).
public sealed partial class Worksheet
{
    /// <summary>
    /// The cells and ranges a cell's formula names, in the order of the sheets and their cells; none for a cell without
    /// a formula. Names and tables are followed to their cells; what functions reach by themselves (OFFSET, INDIRECT)
    /// is not among them.
    /// </summary>
    public IReadOnlyList<SheetRange> Precedents(int row, int column)
    {
        Check(row, column);
        Load();
        ref readonly var cell = ref Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell) || cell.Formula is not { } formula)
            return [];
        var index = Workbook.Calculator.Index();
        return index.Precedents(this, row, column, formula).Select(p => new SheetRange(p.Sheet, p.Range))
            .OrderBy(p => p.Sheet.Index).ThenBy(p => p.Range.Row).ThenBy(p => p.Range.Column).ToList();
    }

    public IReadOnlyList<SheetRange> Precedents(string cell) => CellRef.Parse(cell) is var place ? Precedents(place.Row, place.Column) : [];

    /// <summary>
    /// The cells whose formulas name a cell, alone or in a range, in the order of the sheets and their cells. The first
    /// call reads the formulas of the whole workbook; from then on the index follows what changes.
    /// </summary>
    public IReadOnlyList<SheetRange> Dependents(int row, int column)
    {
        Check(row, column);
        Load();
        var index = Workbook.Calculator.Index();
        var list = new List<SheetRange>();
        foreach (var (sheet, r, c) in index.Dependents(this, row, column))
        {
            // The index still names formulas that are gone or were changed since.
            ref readonly var cell = ref sheet.Cells.Find(r, c);
            if (!Unsafe.IsNullRef(in cell) && cell.Formula is { } formula && index.Precedents(sheet, r, c, formula).Exists(p => p.Sheet == this && p.Range.Contains(row, column)))
                list.Add(new SheetRange(sheet, new RangeRef(r, c, r, c)));
        }
        return list.Distinct().OrderBy(p => p.Sheet.Index).ThenBy(p => p.Range.Row).ThenBy(p => p.Range.Column).ToList();
    }

    public IReadOnlyList<SheetRange> Dependents(string cell) => CellRef.Parse(cell) is var place ? Dependents(place.Row, place.Column) : [];

    /// <summary>
    /// A cell of the sheet whose formula needs its own result, by way of other cells perhaps (Worksheet.CircularReference, what Excel's status bar names); null where there is none, or where the
    /// workbook lets formulas go round (<see cref="Workbook.Iterate"/>). What functions reach by themselves (OFFSET, INDIRECT) is not followed.
    /// </summary>
    public CellRef? CircularReference => Circle(null);

    /// <summary>
    /// The cell of a circle Excel names. Of a circle walked from the formula that closed it on, each formula followed by one it reads, it is the last but one; where that lies on another sheet, the next
    /// before it on this one (measured with circles of one to four cells and of two sheets: questions/vba/vbaexcel3/16-rest).
    /// </summary>
    /// <param name="closed">The cell whose formula was entered last; null to go through the formulas of the sheet in their order.</param>
    internal CellRef? Circle((Worksheet Sheet, CellRef Cell)? closed)
    {
        Load();
        if (Workbook.Iterate)
            return null;
        var index = Workbook.Calculator.Index();
        var seen = new HashSet<(Worksheet, CellRef)>();
        var (path, places) = (new List<((Worksheet Sheet, CellRef Cell) At, IEnumerator<(Worksheet, CellRef)> Reads)>(), new Dictionary<(Worksheet, CellRef), int>());
        return (closed is { } first ? Walk(first) : null) ?? Present([new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1)]).Where(c => HasFormula(c.Row, c.Column)).Select(c => Walk((this, c))).FirstOrDefault(c => c != null);

        IEnumerator<(Worksheet, CellRef)> Reads((Worksheet Sheet, CellRef Cell) at)
        {
            ref readonly var cell = ref at.Sheet.Cells.Find(at.Cell.Row, at.Cell.Column);
            return Unsafe.IsNullRef(in cell) || cell.Formula is not { } formula ? Enumerable.Empty<(Worksheet, CellRef)>().GetEnumerator()
                : index.Precedents(at.Sheet, at.Cell.Row, at.Cell.Column, formula).OrderBy(p => p.Sheet.Index).ThenBy(p => p.Range.Row).ThenBy(p => p.Range.Column)
                    .SelectMany(p => p.Sheet.Present([p.Range]).Where(c => p.Sheet.HasFormula(c.Row, c.Column)).Select(c => (p.Sheet, c))).GetEnumerator();
        }

        CellRef? Walk((Worksheet Sheet, CellRef Cell) start)
        {
            if (!seen.Add(start))
                return null;
            Enter(start);
            while (path.Count > 0)
            {
                var (at, reads) = path[^1];
                if (!reads.MoveNext())
                {
                    path.RemoveAt(path.Count - 1);
                    places.Remove(at);
                    continue;
                }
                var next = reads.Current;
                if (places.TryGetValue(next, out var from))
                {
                    var circle = path.Skip(from).Select(p => p.At).ToList();
                    // The last but one, those before it, and at the end the last.
                    foreach (var one in circle.SkipLast(1).Reverse().Append(circle[^1]))
                    {
                        if (one.Sheet == this)
                        {
                            path.Clear();
                            places.Clear();
                            return one.Cell;
                        }
                    }
                }
                else if (seen.Add(next))
                    Enter(next);
            }
            return null;
        }

        void Enter((Worksheet Sheet, CellRef Cell) at)
        {
            places[at] = path.Count;
            path.Add((at, Reads(at)));
        }
    }
}
