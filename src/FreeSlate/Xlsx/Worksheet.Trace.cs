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
}
