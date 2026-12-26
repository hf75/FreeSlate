using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>PivotAxis: the rows or the columns of a pivot table's values.</summary>
sealed class PivotAxisObject(PivotTable table, bool isRows) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotAxisObject>("PivotAxis", t =>
    {
        t.Get("PivotLines As PivotLines", o => new PivotLinesObject(o.Table, o.IsRows));
        t.Inherits(Shared);
    });

    bool IsRows => isRows;

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(PivotAxisObject), isRows);
}

/// <summary>PivotLines: the lines of an axis, as they lie when one is asked for.</summary>
sealed class PivotLinesObject(PivotTable table, bool isRows) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotLinesObject>("PivotLines", t =>
    {
        t.Get("Count As Long", o => o.Lines.Count);
        t.Get("Item(Index) As PivotLine", (o, a) => o.At(a[0]));
        t.Get("_Default(Index) As PivotLine", (o, a) => o.At(a[0]));
        t.Default("_Default");
        t.Hide("_Default");
        t.Each(o => o.Lines.Select(l => (VbaValue)new PivotLineObject(o.Table, l.IsRow, l.Position)));
        t.Inherits(Shared);
    });

    IReadOnlyList<PivotLine> Lines => isRows ? Table.RowLines : Table.ColumnLines;

    PivotLineObject At(VbaValue index) => index.ToInt32() is >= 1 and var place && place <= Lines.Count ? new PivotLineObject(Table, isRows, place) : throw ExcelErrors.OutOfRange();

    public override VbaObject? Parent => new PivotAxisObject(Table, isRows);

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(PivotLinesObject), isRows);
}

/// <summary>PivotLine: a row or a column of the values.</summary>
sealed class PivotLineObject(PivotTable table, bool isRow, int position) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotLineObject>("PivotLine", t =>
    {
        t.Get("LineType As XlPivotLineType", o => (int)o.Line.Kind);
        t.Get("Position As Long", o => o.Line.Position);
        t.Get("PivotLineCells As PivotLineCells", o => new PivotLineCellsObject(o.Table, o, false));
        t.Get("PivotLineCellsFull As PivotLineCells", o => new PivotLineCellsObject(o.Table, o, true));
        t.Inherits(Shared);
    });

    public PivotLine Line => (isRow ? Table.RowLines : Table.ColumnLines).ElementAtOrDefault(position - 1) ?? throw ExcelErrors.Gone();

    // The lines' parent is their axis, not the collection (measured).
    public override VbaObject? Parent => new PivotAxisObject(Table, isRow);

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(PivotLineObject), isRow, position);
}

/// <summary>PivotLineCells: the cells of the labels of a line.</summary>
sealed class PivotLineCellsObject(PivotTable table, PivotLineObject line, bool isFull) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotLineCellsObject>("PivotLineCells", t =>
    {
        t.Get("Count As Long", o => o.Cells.Count);
        t.Get("Item(Index) As PivotCell", (o, a) => o.At(a[0]));
        t.Get("_Default(Index) As PivotCell", (o, a) => o.At(a[0]));
        t.Default("_Default");
        t.Hide("_Default");
        t.Each(o => o.Cells.Select(c => (VbaValue)new PivotCellObject(o.Table, c)));
        // False for both kinds (measured).
        t.Get("Full As Boolean", _ => false);
        t.Inherits(Shared);
    });

    new IReadOnlyList<CellRef> Cells => isFull ? line.Line.AllCells : line.Line.Cells;

    PivotCellObject At(VbaValue index) => index.ToInt32() is >= 1 and var place && place <= Cells.Count ? new PivotCellObject(Table, Cells[place - 1]) : throw ExcelErrors.OutOfRange();

    public override VbaObject? Parent => line;

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(PivotLineCellsObject), line.Identity, isFull);
}

/// <summary>PivotValueCell: a value of a pivot table by the places of its row and its column.</summary>
sealed class PivotValueCellObject(PivotTable table, int row, int column) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotValueCellObject>("PivotValueCell", t =>
    {
        t.Get("PivotCell As PivotCell", o => new PivotCellObject(o.Table, o.Place));
        t.Get("Value", o => o.Cells(new RangeRef(o.Place)).Call("Value"));
        // The records behind the value on a sheet of their own.
        t.Method("ShowDetail", async (o, _) =>
        {
            await o.Cells(new RangeRef(o.Place)).ShowInsideAsync(o.Table, true);
            return default;
        });
        t.Fails("ServerActions", () => ExcelErrors.Failed());
        t.Inherits(Shared);
    });

    CellRef Place => Table.DataRange is var data ? new CellRef(data.Row + row - 1, data.Column + column - 1) : default;

    /// <summary>The value two lines cross in, by their places or as objects; the last line of an axis where none is said (measured).</summary>
    /// <exception cref="VbaException">Error 9: the table has no such line.</exception>
    public static PivotValueCellObject Of(PivotTable table, VbaArguments a)
    {
        static int At(VbaArguments a, int index, int count)
        {
            if (!a.Has(index))
                return count;
            var place = a[index].AsObject is PivotLineObject line ? line.Line.Position : a[index].ToInt32();
            return place >= 1 && place <= count ? place : throw ExcelErrors.OutOfRange();
        }
        return new PivotValueCellObject(table, At(a, 0, table.RowLines.Count), At(a, 1, table.ColumnLines.Count));
    }

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(PivotValueCellObject), row, column);
}

/// <summary>PivotFormulas: the formulas of the calculated items of a table in the order they are solved in; those of calculated fields are not among them (measured).</summary>
sealed class PivotFormulasObject(PivotTable table) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotFormulasObject>("PivotFormulas", t =>
    {
        t.Get("Count As Long", o => o.Items.Count);
        t.Method("Item(Index) As PivotFormula", (o, a) => o.At(a[0]));
        t.Get("_Default(Index) As PivotFormula", (o, a) => o.At(a[0]));
        t.Default("_Default");
        t.Hide("_Default");
        t.Each(o => o.Items.Select(i => (VbaValue)new PivotFormulaObject(i)));
        // A formula for some cells of the table alone: Excel takes none for cells that are of records (measured).
        t.Fails("Add, _Add", () => ExcelErrors.Failed("This part of the PivotTable cannot be changed."));
        t.Inherits(Shared);
    });

    /// <summary>The calculated items of the table's fields, as they are solved.</summary>
    public IReadOnlyList<PivotItem> Items => [.. Table.Fields.SelectMany(f => f.Items).Where(i => i.IsCalculated).OrderBy(i => i.SolveOrder)];

    PivotFormulaObject At(VbaValue index) => index.ToInt32() is >= 1 and var place && place <= Items.Count ? new PivotFormulaObject(Items[place - 1]) : throw ExcelErrors.Failed();

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(PivotFormulasObject));
}

/// <summary>PivotFormula: the formula of a calculated item, told with the item's name before it: "Both = Aix+Bonn".</summary>
sealed class PivotFormulaObject(PivotItem item) : PivotPart(item.Field.Table)
{
    public static readonly VbaType Described = VbaType.Of<PivotFormulaObject>("PivotFormula", t =>
    {
        foreach (var name in new[] { "Formula", "Value", "StandardFormula", "_Default" })
            t.Property(name + " As String", o => o.Item.Name + " = " + new PivotItemObject(o.Item).Call("Formula").ToText().TrimStart('='), (o, value) => o.Change(name, value.ToText()));
        t.Default("_Default");
        t.Hide("_Default");
        t.Property("Index As Long", o => o.Item.SolveOrder, (o, value) => o.Set("Index", () => o.Item.SolveOrder = Math.Clamp(value.ToInt32(), 1, Math.Max(1, o.Table.Cache.CalculatedItems.Count()))));
        t.Method("Delete", o => o.Do("Delete", o.Item.Delete));
        t.Inherits(Shared);
    });

    PivotItem Item => Table.Fields[item.Field.Index].Items.FirstOrDefault(i => i.IsCalculated && i.Name == item.Name) ?? throw ExcelErrors.Gone();

    /// <summary>"City[Both] = Aix*3" or "Both = Aix*3": what stands before the sign names the item again.</summary>
    void Change(string property, string formula)
    {
        var sign = formula.IndexOf('=', StringComparison.Ordinal);
        Set(property, () => Item.Formula = sign < 0 ? formula : formula[(sign + 1)..]);
    }

    public override VbaType Type => Described;

    public override object Identity => (OriginTable, nameof(PivotFormulaObject), item.Field.Index, item.CacheIndex);
}
