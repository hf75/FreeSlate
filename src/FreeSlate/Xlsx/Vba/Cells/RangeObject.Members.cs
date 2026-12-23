using System.Globalization;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

static partial class ExcelLibrary
{
    static partial void AddCells(VbaLibrary l) => l.Add(RangeObject.Described);
}

// The members of ranges: a beginning, by which the application can be tried.
sealed partial class RangeObject
{
    static void Describe(VbaTypeBuilder<RangeObject> t)
    {
        t.Property("Value([RangeValueDataType])", (o, a) => o.Read(false), (o, a, value) => o.Write(value));
        t.Let("Value([RangeValueDataType])", async (o, a, value) => await o.Write(value));
        t.Property("Value2", (o, a) => o.Read(true), (o, a, value) => o.Write(value));
        t.Let("Value2", async (o, a, value) => await o.Write(value));
        t.Property("Formula", (o, a) => o.ReadFormula(), (o, a, value) => o.Write(value));
        t.Let("Formula", async (o, a, value) => await o.Write(value));
        t.Property("_Default([RowIndex], [ColumnIndex])", (o, a) => a.Has(0) ? o.Item(a) : o.Read(false), (o, a, value) => { });
        t.Let("_Default([RowIndex], [ColumnIndex])", async (o, a, value) => await (a.Has(0) ? o.Item(a) : o).Write(value));
        t.Default("_Default");
        t.Get("Item(RowIndex, [ColumnIndex])", (o, a) => o.Item(a));
        t.Get("Text", o =>
        {
            o.Excel.Settle(o.Sheet, o.Area);
            return o.Sheet.Text(o.Area.Row, o.Area.Column);
        });
        t.Get("Cells As Range", o => new RangeObject(o.Sheet, o.Areas));
        t.Get("Rows As Range", o => new RangeObject(o.Sheet, o.Areas, RangeKind.Rows));
        t.Get("Columns As Range", o => new RangeObject(o.Sheet, o.Areas, RangeKind.Columns));
        t.Get("Row As Long", o => o.Area.Row + 1);
        t.Get("Column As Long", o => o.Area.Column + 1);
        t.Get("Count As Long", o => checked((int)o.Counted));
        t.Get("CountLarge", o => VbaValue.LongLong(o.Counted));
        t.Get("Address([RowAbsolute], [ColumnAbsolute], [ReferenceStyle As XlReferenceStyle = xlA1], [External], [RelativeTo]) As String", (o, a) => o.Address(a.Flag(0, true), a.Flag(1, true)));
        t.Get("Offset([RowOffset], [ColumnOffset]) As Range", (o, a) => o.Move(a.Whole(0, 0), a.Whole(1, 0)));
        t.Get("Resize([RowSize], [ColumnSize]) As Range", (o, a) => o.Sized(a.Whole(0, o.Area.Rows), a.Whole(1, o.Area.Columns)));
        t.Get("Worksheet As Worksheet", o => o.Excel.ObjectOf(o.Sheet));
        t.Method("Select", async (o, _) => await o.SelectAsync());
        t.Method("Activate", async (o, _) => await o.SelectAsync(activates: true));
        t.Method("Clear", async (o, _) => await o.Alter(area => o.Sheet.ClearCells(area)));
        t.Method("ClearContents", async (o, _) => await o.Alter(area => o.Sheet.ClearCells(area, CellClear.Contents)));
        t.Method("ClearFormats", async (o, _) => await o.Alter(area => o.Sheet.ClearCells(area, CellClear.Formats)));
        t.Method("Insert([Shift], [CopyOrigin])", async (o, a) => await o.Alter(area =>
        {
            if (area.IsWholeRows)
                o.Sheet.InsertRows(area.Row, area.Rows);
            else if (area.IsWholeColumns)
                o.Sheet.InsertColumns(area.Column, area.Columns);
            else
                o.Sheet.InsertCells(area, a.Whole(0, -4121) == -4161 ? CellShift.Right : CellShift.Down);
        }));
        t.Method("Delete([Shift])", async (o, a) => await o.Alter(area =>
        {
            if (area.IsWholeRows)
                o.Sheet.DeleteRows(area.Row, area.Rows);
            else if (area.IsWholeColumns)
                o.Sheet.DeleteColumns(area.Column, area.Columns);
            else
                o.Sheet.DeleteCells(area, a.Whole(0, -4162) == -4159 ? CellShift.Left : CellShift.Up);
        }));
        t.Method("FillDown", async (o, _) => await o.Alter(area => o.Sheet.FillDown(area)));
        t.Method("Merge([Across])", async (o, _) => { o.Sheet.Merge(o.Area); await o.Excel.Affected(o.Book); });
        t.Method("UnMerge", async (o, _) => { o.Sheet.Unmerge(o.Area); await o.Excel.Affected(o.Book); });
        t.Method("Copy([Destination])", async (o, a) =>
        {
            var place = a.Range(0);
            o.Sheet.CopyCells(o.Area, place.Sheet, place.Area.First);
            await o.Arrive(place);
        });
        t.Method("Cut([Destination])", async (o, a) =>
        {
            var place = a.Range(0);
            o.Sheet.MoveCells(o.Area, place.Sheet, place.Area.First);
            await o.Arrive(place, o);
        });
        t.Method("Calculate", async (o, _) => await o.Excel.Affected(o.Book));
        t.Property("ColumnWidth", o => o.Sheet.ColumnWidth(o.Area.Column), (o, value) => o.Sheet.SetColumnWidth(o.Area.Column, o.Area.LastColumn, value.ToDouble()));
        t.Each(o => o.All());
        t.Inherits(Shared);
    }

    async ValueTask SelectAsync(bool activates = false)
    {
        if (Sheet != Excel.ActiveSheet)
            throw ExcelErrors.MethodFailed("Select", "Range");
        await Excel.SelectAsync(Sheet, activates && Sheet.Selection.Any(s => s.Contains(Area.First)) ? Sheet.Selection : Areas, Area.First);
    }

    async ValueTask Alter(Action<RangeRef> change)
    {
        foreach (var area in Areas)
            change(area);
        await Excel.Altered(Sheet, [.. Areas]);
    }

    /// <summary>Cells came to a place: Change, and they are selected.</summary>
    async ValueTask Arrive(RangeObject place, RangeObject? left = null)
    {
        var there = new RangeRef(place.Area.Row, place.Area.Column, place.Area.Row + Area.Rows - 1, place.Area.Column + Area.Columns - 1);
        await Excel.PlacedAsync(place.Book, async () =>
        {
            if (left != null)
                await Excel.ChangeAsync(left.Sheet, left.Area);
            await Excel.ChangeAsync(place.Sheet, there);
            if (!there.IsSingleCell)
                await Excel.RaiseAsync(place.Sheet, "SelectionChange", "SheetSelectionChange", new RangeObject(place.Sheet, there));
        });
    }

    /// <summary>How many cells, rows or columns it has.</summary>
    long Counted => Kind switch { RangeKind.Rows => Area.Rows, RangeKind.Columns => Area.Columns, _ => Areas.Sum(a => a.Count) };

    VbaValue Read(bool plain)
    {
        Excel.Settle(Sheet, Area);
        if (Area.IsSingleCell)
            return CellValues.Of(Sheet[Area.Row, Area.Column]);
        var values = new CellValue[Area.Rows, Area.Columns];
        for (var r = 0; r < Area.Rows; r++)
        {
            for (var c = 0; c < Area.Columns; c++)
                values[r, c] = Sheet[Area.Row + r, Area.Column + c];
        }
        return CellValues.Of(values);
    }

    VbaValue ReadFormula() => Sheet.Formula(Area.Row, Area.Column) is { } formula ? Sheet.FormulaToLocal(formula, Area.First, null, ReferenceStyle.A1, Culture.EnUS) : Read(true);

    /// <summary>Gives the cells a value, a formula, or the values of an array.</summary>
    ValueTask Write(VbaValue value)
    {
        foreach (var area in Areas)
        {
            for (var r = area.Row; r <= area.LastRow; r++)
            {
                for (var c = area.Column; c <= area.LastColumn; c++)
                    Put(r, c, value.AsArray is { } array ? array.Rank == 2 ? array[array.Lower() + r - area.Row, array.Lower(1) + c - area.Column] : array[array.Lower() + c - area.Column] : value);
            }
        }
        return Excel.Changed(Sheet, [.. Areas]);
    }

    void Put(int row, int column, VbaValue value)
    {
        if (value.IsText && value.ToText() is ['=', _, ..] formula)
            Sheet.SetFormula(row, column, formula);
        else
            Sheet[row, column] = CellValues.From(value);
    }

    RangeObject Item(VbaArguments a)
    {
        if (a[0].IsText && Kind != RangeKind.Cells)
        {
            var words = a[0].ToText().Split(':');
            if (Kind == RangeKind.Columns)
                return Checked(Area with { Column = Area.Column + CellRef.ColumnIndex(words[0]), LastColumn = Area.Column + CellRef.ColumnIndex(words[^1]) }, RangeKind.Columns);
            return Checked(Area with { Row = Area.Row + int.Parse(words[0], CultureInfo.InvariantCulture) - 1, LastRow = Area.Row + int.Parse(words[^1], CultureInfo.InvariantCulture) - 1 }, RangeKind.Rows);
        }
        var row = a[0].ToInt32();
        if (Kind == RangeKind.Rows && !a.Has(1))
            return Checked(Area with { Row = Area.Row + row - 1, LastRow = Area.Row + row - 1 }, RangeKind.Rows);
        if (Kind == RangeKind.Columns && !a.Has(1))
            return Checked(Area with { Column = Area.Column + row - 1, LastColumn = Area.Column + row - 1 }, RangeKind.Columns);
        var column = a.Has(1) ? a[1].IsText ? CellRef.ColumnIndex(a[1].ToText()) + 1 : a[1].ToInt32() : (row - 1) % Area.Columns + 1;
        if (!a.Has(1))
            row = (row - 1) / Area.Columns + 1;
        return Checked(new RangeRef(Area.Row + row - 1, Area.Column + column - 1, Area.Row + row - 1, Area.Column + column - 1), RangeKind.Cells);
    }

    RangeObject Move(int rows, int columns) => Checked(new RangeRef(Area.Row + rows, Area.Column + columns, Area.LastRow + rows, Area.LastColumn + columns), Kind);

    RangeObject Sized(int rows, int columns) => Checked(new RangeRef(Area.Row, Area.Column, Area.Row + rows - 1, Area.Column + columns - 1), Kind);

    RangeObject Checked(RangeRef area, RangeKind kind) =>
        area.Row >= 0 && area.Column >= 0 && area.LastRow < Grid.Rows && area.LastColumn < Grid.Columns && area.LastRow >= area.Row && area.LastColumn >= area.Column ? new RangeObject(Sheet, area, kind) : throw ExcelErrors.Failed();

    /// <summary>The address as macros write it: "$A$1:$B$3", several areas with commas between.</summary>
    public string Address(bool rowAbsolute = true, bool columnAbsolute = true)
    {
        return string.Join(',', Areas.Select(Text));

        string Text(RangeRef area)
        {
            if (area.IsWholeColumns && !area.IsWholeRows)
                return $"{Letters(area.Column)}:{Letters(area.LastColumn)}";
            if (area.IsWholeRows)
                return $"{Number(area.Row)}:{Number(area.LastRow)}";
            var first = Letters(area.Column) + Number(area.Row);
            return area.IsSingleCell ? first : $"{first}:{Letters(area.LastColumn)}{Number(area.LastRow)}";
        }

        string Letters(int column) => (columnAbsolute ? "$" : "") + CellRef.ColumnName(column);

        string Number(int row) => (rowAbsolute ? "$" : "") + (row + 1).ToString(CultureInfo.InvariantCulture);
    }

    IEnumerable<VbaValue> All()
    {
        foreach (var area in Areas)
        {
            if (Kind == RangeKind.Rows)
            {
                for (var r = area.Row; r <= area.LastRow; r++)
                    yield return new RangeObject(Sheet, area with { Row = r, LastRow = r }, RangeKind.Rows);
            }
            else if (Kind == RangeKind.Columns)
            {
                for (var c = area.Column; c <= area.LastColumn; c++)
                    yield return new RangeObject(Sheet, area with { Column = c, LastColumn = c }, RangeKind.Columns);
            }
            else
            {
                for (var r = area.Row; r <= area.LastRow; r++)
                {
                    for (var c = area.Column; c <= area.LastColumn; c++)
                        yield return new RangeObject(Sheet, new RangeRef(r, c, r, c));
                }
            }
        }
    }
}
