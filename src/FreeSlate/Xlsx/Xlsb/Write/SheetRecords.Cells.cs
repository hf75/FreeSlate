using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xlsb;

// The rows of a sheet and their cells.
sealed partial class SheetRecords
{
    /// <summary>The bit of a cell's format that says its text shows its phonetic runs.</summary>
    const uint PhoneticShown = 0x1000000;

    /// <summary>A formula cells share: the cell that holds it for all, and the rectangle around them.</summary>
    sealed class Group
    {
        /// <summary>The first cell that holds the formula, which the others name; row -1 until it is written.</summary>
        public int Row = -1, Column;

        public RangeRef Range;
        public int Count;

        /// <summary>Whether every cell writes the formula for itself, as the format has no shared one for it.</summary>
        public bool Apart;
    }

    readonly Dictionary<Formula, Group> groups = new(ReferenceEqualityComparer.Instance);

    /// <summary>The arrays, and those the cells of the row written now may belong to.</summary>
    List<(int Row, int Column, RangeRef Range)>? arrays;
    readonly List<(int Row, int Column, RangeRef Range)> covering = [];
    int nextArray;

    Fitting? fitting;

    /// <summary>Of a sheet shown in a named view, the rows it hides itself.</summary>
    Func<int, bool, bool>? ownRows;

    void Data()
    {
        records.Empty(Brt.BeginSheetData);
        var cells = sheet.Cells;
        ownRows = Sorting.NamedViewPart.OwnRows(sheet);
        Gather(cells);
        if (sheet.Arrays.Count > 0)
        {
            arrays = [];
            foreach (var (key, array) in sheet.Arrays)
                arrays.Add((Grid.Cell(key).Row, Grid.Cell(key).Column, array.Range));
            arrays.Sort((a, b) => a.Range.Row.CompareTo(b.Range.Row));
        }
        // The columns the rows of a block of sixteen use, in every 1,024 columns.
        Span<(int First, int Last)> spans = stackalloc (int, int)[Grid.Columns / 1024];
        var spanned = -1;
        for (var r = 0; r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            if (r >> 4 != spanned)
            {
                spanned = r >> 4;
                Spans(cells, spanned << 4, spans);
            }
            RowHeader(r, row, spans);
            if (arrays != null)
            {
                covering.RemoveAll(a => a.Range.LastRow < r);
                while (nextArray < arrays.Count && arrays[nextArray].Range.Row <= r)
                    covering.Add(arrays[nextArray++]);
            }
            for (var i = 0; i < row.Count; i++)
                Cell(r, in row.Cells[i]);
        }
        records.Empty(Brt.EndSheetData);
    }

    static void Spans(CellStore cells, int first, Span<(int First, int Last)> spans)
    {
        spans.Fill((-1, -1));
        for (var r = first; r < first + 16 && r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { Count: > 0 } row)
                continue;
            // Mostly the first cell and the last tell it.
            if (row.Cells[row.Count - 1].Column < 1024)
            {
                Widen(spans, row.Cells[0].Column);
                Widen(spans, row.Cells[row.Count - 1].Column);
                continue;
            }
            for (var i = 0; i < row.Count; i++)
                Widen(spans, row.Cells[i].Column);
        }

        static void Widen(Span<(int First, int Last)> spans, int column)
        {
            ref var span = ref spans[column >> 10];
            span = span.First < 0 ? (column, column) : (Math.Min(span.First, column), Math.Max(span.Last, column));
        }
    }

    void RowHeader(int r, Row row, ReadOnlySpan<(int First, int Last)> spans)
    {
        var flags = row.Flags;
        if (ownRows?.Invoke(r, (flags & RowFlags.Hidden) != 0) is { } hidden)
            flags = hidden ? flags | RowFlags.Hidden : flags & ~RowFlags.Hidden;
        if (!double.IsNaN(row.Descent))
        {
            Shape.Alternate(records, 0xE02);
            records.Begin(Brt.RwDescent).U16(Twips(row.Descent)).End();
            records.Empty(Brt.ACEnd);
        }
        // A row without a height is as high as its cells need, which Excel does not find out by itself from these files. A
        // hidden one has the sheet's height in Excel's files, as has one that holds nothing and was not fitted (measured).
        var fits = (flags & RowFlags.Hidden) == 0 && (row.Count > 0 || (flags & (RowFlags.CustomFormat | RowFlags.Fitted)) != 0);
        var height = !double.IsNaN(row.Height) ? row.Height : fits ? (fitting ??= new Fitting(sheet)).Row(r) * 0.75 : defaultHeight / 20.0;
        records.Begin(Brt.RowHdr).I32(r).I32((flags & RowFlags.CustomFormat) != 0 ? row.Style : 0).U16(Twips(height))
            .U8(((flags & RowFlags.ThickTop) != 0 ? 1 : 0) | ((flags & RowFlags.ThickBottom) != 0 ? 2 : 0))
            .U8(row.OutlineLevel & 7 | ((flags & RowFlags.Collapsed) != 0 ? 8 : 0) | ((flags & RowFlags.Hidden) != 0 ? 16 : 0)
                | ((flags & RowFlags.CustomHeight) != 0 ? 32 : 0) | ((flags & RowFlags.CustomFormat) != 0 ? 64 : 0))
            .U8((flags & RowFlags.Phonetic) != 0 ? 1 : 0);
        var count = 0;
        foreach (var span in spans)
            count += span.First >= 0 ? 1 : 0;
        records.I32(count);
        foreach (var span in spans)
        {
            if (span.First >= 0)
                records.I32(span.First).I32(span.Last);
        }
        records.End();
    }

    /// <summary>A height in the twentieths of a point the format counts in.</summary>
    static int Twips(double points) => (int)Math.Clamp(Math.Round(points * 20), 0, 8190);

    void Cell(int r, in Cell cell)
    {
        var c = (int)cell.Column;
        var extra = (cell.Flags & CellFlags.Extra) != 0 ? sheet.Extras.GetValueOrDefault(Grid.Key(r, c)) : null;
        var (cm, vm) = (extra?.CellMetadata ?? 0, extra?.ValueMetadata ?? 0);
        // As in markup: that a formula is a dynamic array, which rich value a cell holds and which of the newer errors a value is stands in the workbook's metadata.
        if (cm == 0 && (cell.Flags & CellFlags.ArrayAnchor) != 0 && sheet.Arrays.GetValueOrDefault(Grid.Key(r, c)) is { Dynamic: true })
            cm = sheet.Workbook.Metadata.DynamicArray();
        if (cell.Rich is { } rich)
            vm = sheet.Workbook.Metadata.NumberOf(rich);
        else if (vm == 0 && cell.Kind == ValueKind.Error)
            vm = sheet.Workbook.Metadata.ErrorValue((CellError)(byte)cell.Number);
        var table = (cell.Flags & CellFlags.TableAnchor) != 0 ? sheet.DataTables.GetValueOrDefault(Grid.Key(r, c)) : null;
        if (table != null)
            DataTable(table);
        var look = (uint)cell.Style & 0xFFFFFF | (extra is { Phonetic: true } ? PhoneticShown : 0);
        if (cell.Formula is { } formula)
        {
            var begun = records.Count;
            Metadata(cm, vm);
            if (FormulaCell(r, c, look, in cell, formula))
                return;
            // A formula the format has no tokens for: the cell keeps its value, as Excel leaves it when it repairs a file.
            records.Cut(begun);
            cm = 0;
        }
        Metadata(cm, vm);
        if ((cell.Flags & CellFlags.ArrayPart) != 0 && Covering(r, c) is { } array)
        {
            // What an array formula fills names the cell that holds it.
            Value(in cell, c, look);
            records.U16((cell.Flags & CellFlags.Always) != 0 || cell.Kind == ValueKind.Empty ? 2 : 0);
            Member(array.Row, array.Column);
            records.End();
            return;
        }
        switch (cell.Kind)
        {
            // The numbers a data table fills are written in full, whatever they are.
            case ValueKind.Number when !Tabled(r, c) && RkNumber.TryPack(cell.Number, out var rk):
                records.Begin(Brt.CellRk).I32(c).U32(look).U32(rk).End();
                break;
            case ValueKind.Number:
                records.Begin(Brt.CellReal).I32(c).U32(look).F64(cell.Number).End();
                break;
            // So are the texts, which stand in the cell as those of formulas do (measured).
            case ValueKind.Text when Tabled(r, c):
                records.Begin(Brt.CellSt).I32(c).U32(look).Text(cell.TextItem as string ?? cell.TextItem!.ToString()!).End();
                break;
            case ValueKind.Text:
                records.Begin(Brt.CellIsst).I32(c).U32(look).I32(writer.Texts.Place(cell.TextItem!, cell.Style)).End();
                break;
            case ValueKind.Logical:
                records.Begin(Brt.CellBool).I32(c).U32(look).U8(cell.Number != 0 ? 1 : 0).End();
                break;
            case ValueKind.Error:
                records.Begin(Brt.CellError).I32(c).U32(look).U8(Code((CellError)(byte)cell.Number)).End();
                break;
            default:
                records.Begin(Brt.CellBlank).I32(c).U32(look).End();
                break;
        }
    }

    void Metadata(uint cell, uint value)
    {
        if (cell != 0)
            records.Begin(Brt.CellMeta).U32(cell).End();
        if (value != 0)
            records.Begin(Brt.ValueMeta).U32(value).End();
    }

    /// <summary>Whether a data table fills a cell.</summary>
    bool Tabled(int r, int c)
    {
        if (sheet.DataTables.Count == 0)
            return false;
        foreach (var table in sheet.DataTables.Values)
        {
            if (table.Range.Contains(r, c))
                return true;
        }
        return false;
    }

    /// <summary>An error's number in files; one the format does not know is #VALUE!, as in markup.</summary>
    internal static int Code(CellError error) => error.Stored() == error.Text() ? (int)error : (int)CellError.Value;

    /// <summary>Begins the record of a calculated cell with its value.</summary>
    void Value(in Cell cell, int c, uint look)
    {
        switch (cell.Kind)
        {
            case ValueKind.Text:
                records.Begin(Brt.FmlaString).I32(c).U32(look).Text(cell.TextItem as string ?? cell.TextItem!.ToString()!);
                break;
            case ValueKind.Logical:
                records.Begin(Brt.FmlaBool).I32(c).U32(look).U8(cell.Number != 0 ? 1 : 0);
                break;
            case ValueKind.Error:
                records.Begin(Brt.FmlaError).I32(c).U32(look).U8(Code((CellError)(byte)cell.Number));
                break;
            case ValueKind.Number:
                records.Begin(Brt.FmlaNum).I32(c).U32(look).F64(cell.Number);
                break;
            default:
                // A formula without a value yet; the format has none for it but an empty text.
                records.Begin(Brt.FmlaString).I32(c).U32(look).Text("");
                break;
        }
    }

    /// <summary>The token of a cell that belongs to a group, whose first cell it names (PtgExp).</summary>
    void Member(int row, int column) => records.I32(5).U8(1).I32(row).I32(4).I32(column);

    (int Row, int Column)? Covering(int r, int c)
    {
        foreach (var array in covering)
        {
            if (array.Range.Contains(r, c))
                return (array.Row, array.Column);
        }
        return null;
    }

    /// <summary>Writes a calculated cell; false where its formula cannot be said in tokens.</summary>
    bool FormulaCell(int r, int c, uint look, in Cell cell, Formula formula)
    {
        // One without a result says so by being calculated always, and Excel works it out as it opens the file (measured).
        var always = (cell.Flags & CellFlags.Always) != 0 || cell.Kind == ValueKind.Empty ? 2 : 0;
        var tokens = context.Tokens!;
        if ((cell.Flags & CellFlags.ArrayAnchor) != 0 && sheet.Arrays.GetValueOrDefault(Grid.Key(r, c)) is { } array)
        {
            if (!Encode(formula, TokenPlace.Array, r, c))
            {
                covering.RemoveAll(a => a.Row == r && a.Column == c);
                return false;
            }
            Value(in cell, c, look);
            records.U16(always);
            Member(r, c);
            records.End();
            records.Begin(Brt.ArrFmla);
            Exchange.Put(records, array.Range);
            records.U8(array.Always ? 1 : 0);
            context.Put(records);
            records.End();
            return true;
        }
        if (groups.TryGetValue(formula, out var group) && !group.Apart)
        {
            var first = group.Row < 0;
            if (first)
            {
                group.Apart = !Encode(formula, TokenPlace.Shared, r, c) || !tokens.Shareable;
                (group.Row, group.Column) = (r, c);
            }
            if (!group.Apart)
            {
                Value(in cell, c, look);
                records.U16(always);
                Member(group.Row, group.Column);
                records.End();
                if (first)
                {
                    records.Begin(Brt.ShrFmla);
                    Exchange.Put(records, group.Range);
                    context.Put(records);
                    records.End();
                }
                return true;
            }
        }
        if (!Encode(formula, TokenPlace.Cell, r, c))
            return false;
        Value(in cell, c, look);
        records.U16(always);
        context.Put(records);
        records.End();
        return true;
    }

    /// <summary>Turns a cell's formula into tokens.</summary>
    bool Encode(Formula formula, TokenPlace place, int r, int c) =>
        FormulaText.Parts(formula) is { } parts && context.Tokens!.Write(parts, r, c, place) || context.Encode(formula.Text, place, r, c);

    void DataTable(DataTable table)
    {
        records.Begin(Brt.Table);
        Exchange.Put(records, table.Range);
        Input(table.Input1);
        Input(table.Input2);
        records.U8((table.RowInput ? 1 : 0) | (table.TwoDimensional ? 2 : 0) | (table.Deleted1 ? 4 : 0) | (table.Deleted2 ? 8 : 0) | (table.Always ? 16 : 0));
        records.End();

        void Input(string? cell)
        {
            var place = CellRef.TryParse(cell, out var parsed) ? parsed : default;
            records.I32(place.Row).I32(place.Column);
        }
    }

    /// <summary>Finds the formulas several cells hold.</summary>
    void Gather(CellStore cells)
    {
        for (var r = 0; r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            for (var i = 0; i < row.Count; i++)
            {
                ref readonly var cell = ref row.Cells[i];
                if ((cell.Flags & (CellFlags.Formula | CellFlags.ArrayAnchor)) != CellFlags.Formula || cell.Formula is not { } formula)
                    continue;
                // Most formulas stand in one cell only: they are asked for again when another cell holds one of theirs.
                if (formula.Row == r && formula.Column == cell.Column)
                    continue;
                if (!groups.TryGetValue(formula, out var group))
                    groups.Add(formula, group = new Group { Range = new RangeRef(r, cell.Column, r, cell.Column) });
                else
                    group.Range = group.Range.Union(new RangeRef(r, cell.Column, r, cell.Column));
                group.Count++;
            }
        }
        foreach (var (formula, group) in groups)
        {
            // The cell the formula was written for is one of them where it still holds it.
            ref readonly var home = ref cells.Find(formula.Row, formula.Column);
            if (!System.Runtime.CompilerServices.Unsafe.IsNullRef(in home) && (home.Flags & CellFlags.ArrayAnchor) == 0 && ReferenceEquals(home.Formula, formula))
            {
                group.Range = group.Range.Union(new RangeRef(formula.Row, formula.Column, formula.Row, formula.Column));
                group.Count++;
            }
            // Excel keeps no group of two cells.
            group.Apart = group.Count < 3;
        }
    }
}
