using FreeSlate.Xlsx.Cells;
using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>The sheet's pivot tables, in the order the sheet's relationships name them.</summary>
    public IReadOnlyList<PivotTable> PivotTables
    {
        get
        {
            if (Part == null)
                return Sheetless is { } own ? [own] : [];
            var package = Workbook.Package;
            return package.Relationships(Part).Where(r => r.Is("pivotTable") && !r.External && package.Exists(r.Target))
                .Select(r => Workbook.TableOf(this, r.Target)).ToList();
        }
    }

    /// <summary>The pivot table without a sheet whose cells the sheet shows, being none of the workbook's sheets; null for these.</summary>
    internal PivotTable? Sheetless { get; set; }

    /// <summary>A pivot table writes into the sheet: what is calculated of it is to be calculated anew, but nothing is of a table's without a sheet.</summary>
    void PivotEdited()
    {
        if (Sheetless == null)
            Edited();
        else
            Load();
    }

    /// <summary>The sheet's pivot table of a name (letters in either case); null where it has none.</summary>
    public PivotTable? PivotTable(string name) => PivotTables.FirstOrDefault(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>The pivot table a cell belongs to, its filters above it included; null for a cell of none.</summary>
    public PivotTable? PivotTableAt(int row, int column) => PivotTables.FirstOrDefault(t => t.TableRange.Contains(row, column));

    /// <summary>Empties the cells of a range a pivot table is laid out in anew: their values and their formats.</summary>
    internal void ClearPivotCells(RangeRef range)
    {
        PivotEdited();
        for (var row = range.Row; row <= range.LastRow; row++)
        {
            if (Cells.Row(row) is null)
                continue;
            for (var column = range.Column; column <= range.LastColumn; column++)
            {
                ref var cell = ref Cells.Edit(row, column);
                if (Unsafe.IsNullRef(in cell))
                    continue;
                Unlink(ref cell, row, column);
                Cells.Remove(row, column);
            }
            if (Cells.Row(row) is { IsBlank: true })
                Cells.Drop(row);
        }
    }

    /// <summary>Writes a cell of a pivot table: its value and its format, in place of what it held.</summary>
    internal void SetPivotCell(int row, int column, CellValue value, int style)
    {
        Check(row, column);
        PivotEdited();
        if (value.IsEmpty && style == 0)
        {
            ref var existing = ref Cells.Edit(row, column);
            if (!Unsafe.IsNullRef(in existing))
            {
                Unlink(ref existing, row, column);
                Cells.Remove(row, column);
            }
            return;
        }
        ref var cell = ref Cells.Ensure(row, column);
        Unlink(ref cell, row, column);
        if (value.IsEmpty)
            (cell.Kind, cell.Number, cell.Item) = (ValueKind.Empty, 0, null);
        else
            cell.SetValue(value);
        cell.Style = style;
    }

    /// <summary>The format of a cell of a pivot table; the default one for a cell the sheet does not have.</summary>
    internal int PivotCellStyle(int row, int column)
    {
        ref readonly var cell = ref Cells.Find(row, column);
        return Unsafe.IsNullRef(in cell) ? 0 : cell.Style;
    }

    /// <summary>Gives a cell of a pivot table another format; an empty cell of the default one is none.</summary>
    internal void SetPivotCellStyle(int row, int column, int style)
    {
        ref var existing = ref Cells.Edit(row, column);
        if (!Unsafe.IsNullRef(in existing) && (style != 0 || existing.Kind != ValueKind.Empty))
            existing.Style = style;
        else if (!Unsafe.IsNullRef(in existing))
            Cells.Remove(row, column);
        else if (style != 0)
            Cells.Ensure(row, column).Style = style;
    }
}
