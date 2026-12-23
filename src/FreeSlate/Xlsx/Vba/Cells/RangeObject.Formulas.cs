using System.Runtime.CompilerServices;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Vba;

// Formulas of a range: in all the notations macros know, of arrays, what they read and what reads them, when they are calculated.
sealed partial class RangeObject
{
    static void DescribeFormulas(VbaTypeBuilder<RangeObject> t)
    {
        Notation("Formula", CellNotation.Formula);
        Notation("FormulaR1C1", CellNotation.FormulaR1C1);
        Notation("FormulaLocal", CellNotation.FormulaLocal);
        Notation("FormulaR1C1Local", CellNotation.FormulaR1C1Local);
        Notation("Formula2", CellNotation.Formula2);
        Notation("Formula2R1C1", CellNotation.Formula2R1C1);
        Notation("Formula2Local", CellNotation.Formula2Local);
        Notation("Formula2R1C1Local", CellNotation.Formula2R1C1Local);
        t.Get("FormulaArray", o => o.ReadArrayFormula());
        t.Let("FormulaArray", (o, _, value) => o.WriteArrayFormulaAsync(value));
        t.Get("HasFormula", o => o.Share(o.CountFormulas()));
        t.Get("HasArray", o => o.InArray());
        t.Get("HasSpill", o => o.Spills());
        t.Get("SavedAsArray", o => o.Sheet.IsDynamicArray(o.Area.Row, o.Area.Column));
        // Of a data table it is the results with the row and the column of its inputs (measured).
        t.Get("CurrentArray As Range", o => o.Tied(o.Area.Row, o.Area.Column) is not { } all ? throw ExcelErrors.Failed("No cells were found.")
            : o.sheet.Filling(o.Area.Row, o.Area.Column) is (_, _, { }) ? o.On(all with { Row = Math.Max(0, all.Row - 1), Column = Math.Max(0, all.Column - 1) }) : o.On(all));
        t.Get("SpillingToRange As Range", o =>
        {
            o.Excel.Settle(o.Book);
            return o.Sheet.IsDynamicArray(o.Area.Row, o.Area.Column) && o.Sheet.ArrayRange(o.Area.Row, o.Area.Column) is { IsSingleCell: false } all ? o.On(all) : null;
        });
        t.Get("SpillParent As Range", o =>
        {
            o.Excel.Settle(o.Book);
            return o.Sheet.ArrayRange(o.Area.Row, o.Area.Column) is { IsSingleCell: false } all && o.Sheet.IsDynamicArray(all.Row, all.Column) ? o.On(new RangeRef(all.First)) : null;
        });
        t.Property("FormulaLabel As XlFormulaLabel", _ => -4142, (_, value) =>
        {
            if (value.ToInt32() != -4142)
                throw ExcelErrors.CannotSet("FormulaLabel", "Range");
        });
        t.Get("Dependents As Range", o => o.Traced(true, true));
        t.Get("DirectDependents As Range", o => o.Traced(true, false));
        t.Get("Precedents As Range", o => o.Traced(false, true));
        t.Get("DirectPrecedents As Range", o => o.Traced(false, false));
        t.Method("Calculate", async (o, _) =>
        {
            await o.Excel.CalculateAsync(o);
            return (VbaValue)true;
        });
        t.Method("CalculateRowMajorOrder", async (o, _) =>
        {
            await o.Excel.CalculateAsync(o);
            return (VbaValue)true;
        });
        t.Method("Dirty", o => o.Excel.Dirty(o));

        void Notation(string name, CellNotation notation)
        {
            t.Get(name, o => o.ReadFormulas(notation));
            t.Let(name, (o, _, value) => o.WriteAsync(value, notation));
        }
    }

    // ---- Read

    /// <summary>The formula of a cell, or its constant as it would be typed; those of several cells as an array of texts.</summary>
    VbaValue ReadFormulas(CellNotation notation)
    {
        var area = Area;
        if (area.IsSingleCell)
            return FormulaAt(area.Row, area.Column, notation);
        var texts = Table(area);
        var last = Math.Min(area.LastRow, sheet.Cells.RowCount - 1);
        for (var r = area.Row; r <= area.LastRow; r++)
        {
            for (var c = area.Column; c <= area.LastColumn; c++)
                texts[r - area.Row + 1, c - area.Column + 1] = r <= last ? FormulaAt(r, c, notation) : "";
        }
        return texts;
    }

    string FormulaAt(int row, int column, CellNotation notation)
    {
        var given = GivenAs(notation, Book);
        // The function of a data table has its name in the user's language in every notation (measured).
        if (sheet.Filling(row, column) is (_, _, { } results))
            return "=" + results.In(given.Culture, given.Style).Replace(given.Culture.FunctionName("TABLE"), Book.Culture.FunctionName("TABLE"), StringComparison.Ordinal);
        if (sheet.Shown(row, column, given.Culture, false, given.Style, signs: given.Dynamic) is { } formula)
        {
            // What a protected sheet hides macros are not told either (measured).
            if (sheet.Style(row, column).Protection.Hidden && Editing.Refusals.Protection(sheet) != null)
                throw ExcelErrors.CannotGet(notation.ToString(), "Range");
            // Files mark functions nobody knows; macros see their bare names (measured).
            return formula.Contains(Unknown, StringComparison.Ordinal) ? formula.Replace(Unknown, "", StringComparison.Ordinal) : formula;
        }
        return sheet.ArrayRange(row, column) != null ? "" : ConstantOf(sheet[row, column], given.Culture);
    }

    /// <summary>What files put before the name of a function that is a user's.</summary>
    const string Unknown = "_xludf.";

    /// <summary>A cell's value as it would be typed: numbers with up to 15 digits, also dates.</summary>
    static string ConstantOf(in CellValue value, Culture culture) => value.Kind switch
    {
        ValueKind.Number => culture.General(value.Number, 21),
        ValueKind.Text => value.Text,
        ValueKind.Logical => culture.Logical(value.Logical),
        ValueKind.Error => culture.ErrorText(value.Error),
        _ => "",
    };

    // ---- Arrays

    /// <summary>The cells of the array formula or the data table a cell belongs to; null for one of its own, also where an array of today spills into it.</summary>
    RangeRef? Tied(int row, int column) =>
        sheet.Filling(row, column) is var (_, array, table) ? table?.Range ?? (array is { Dynamic: false } ? array.Range : null) : null;

    VbaValue ReadArrayFormula()
    {
        var area = Area;
        if (Tied(area.Row, area.Column) != null || area.IsSingleCell && !HasSeveral)
            return FormulaAt(area.Row, area.Column, CellNotation.Formula);
        string? common = null;
        foreach (var part in Areas)
        {
            for (var r = part.Row; r <= Math.Min(part.LastRow, Math.Max(part.Row, sheet.Cells.RowCount)); r++)
            {
                for (var c = part.Column; c <= part.LastColumn; c++)
                {
                    var text = FormulaAt(r, c, CellNotation.Formula);
                    if (common != null && common != text)
                        return VbaValue.Null;
                    common = text;
                }
            }
        }
        return common;
    }

    /// <summary>The longest formula FormulaArray takes (documented; measured: 253 characters work, 261 do not).</summary>
    const int LongestArrayFormula = 255;

    ValueTask WriteArrayFormulaAsync(VbaValue value)
    {
        if (HasSeveral)
            throw ExcelErrors.CannotSet("FormulaArray", "Range");
        if (value.AsObject is { } held)
            value = held.GetDefault();
        if (!value.IsText || !Worksheet.IsGivenFormula(value.ToText()))
            return WriteAsync(value, CellNotation.Formula);
        var text = value.ToText();
        if (text.Length > LongestArrayFormula)
            throw ExcelErrors.CannotSet("FormulaArray", "Range");
        try
        {
            // Read as strictly as a formula of one cell: nothing unfinished is put right.
            var formula = sheet.ReadGiven(text, first.Row, first.Column, GivenAs(CellNotation.Formula, Book));
            sheet.SetArrayFormula(first, "=" + FormulaText.At(formula, first.Row, first.Column));
            if (first.IsSingleCell)
                Editing.TableEditor.Grow(sheet, first, right: false);
        }
        catch (Exception e) when (e is FormatException or InvalidOperationException or ArgumentException)
        {
            throw ExcelErrors.CannotSet("FormulaArray", "Range");
        }
        return Excel.Altered(sheet, first);
    }

    /// <summary>True where the first cell belongs to an array formula or a data table, or no cell does (False); Null where only others do.</summary>
    VbaValue InArray()
    {
        if (Tied(Area.Row, Area.Column) != null)
            return true;
        foreach (var area in Areas)
        {
            foreach (var (_, array) in sheet.Arrays)
            {
                if (!array.Dynamic && array.Range.Intersects(area))
                    return VbaValue.Null;
            }
            foreach (var (_, table) in sheet.DataTables)
            {
                if (table.Range.Intersects(area))
                    return VbaValue.Null;
            }
        }
        return false;
    }

    /// <summary>Whether the cells belong to arrays that spill: all, none, or some (Null).</summary>
    VbaValue Spills()
    {
        Excel.Settle(Book);
        var count = 0L;
        foreach (var area in Areas)
        {
            foreach (var (_, array) in sheet.Arrays)
            {
                if (array.Dynamic && !array.Range.IsSingleCell && array.Range.Intersect(area) is { } part)
                    count += part.Count;
            }
        }
        return Share(count);
    }

    /// <summary>True for all of the range's cells, False for none, Null for some.</summary>
    VbaValue Share(long count) => count == 0 ? false : count == Areas.Sum(a => a.Count) ? (VbaValue)true : VbaValue.Null;

    /// <summary>How many of the cells have a formula, their own or that of an array.</summary>
    long CountFormulas()
    {
        var count = 0L;
        foreach (var area in Areas)
        {
            foreach (var (r, c) in Stored(area))
            {
                if (sheet.HasFormula(r, c))
                    count++;
            }
        }
        return count;
    }

    /// <summary>The cells of an area the sheet holds something for, a value or a format, row by row.</summary>
    IEnumerable<(int Row, int Column)> Stored(RangeRef area)
    {
        sheet.Load();
        for (var r = area.Row; r <= Math.Min(area.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { Count: > 0 } row)
                continue;
            var at = row.Find(area.Column);
            for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= area.LastColumn; i++)
                yield return (r, row.Cells[i].Column);
        }
    }

    // ---- What formulas read, and what reads cells

    /// <summary>The cells of the sheet the formulas of the range read, or whose formulas read it: at first hand, or with all those these read in turn.</summary>
    /// <exception cref="VbaException">Error 1004: there are none on this sheet.</exception>
    RangeObject Traced(bool dependents, bool all)
    {
        var found = new List<RangeRef>();
        var asked = new HashSet<long>();
        var open = new Queue<RangeRef>(Areas);
        while (open.TryDequeue(out var area))
        {
            foreach (var (r, c) in Asked(area))
            {
                if (!asked.Add(Grid.Key(r, c)))
                    continue;
                foreach (var (there, range) in dependents ? sheet.Dependents(r, c) : sheet.Precedents(r, c))
                {
                    if (there != sheet)
                        continue;
                    if (!found.Contains(range))
                        found.Add(range);
                    if (all)
                        open.Enqueue(range);
                }
            }
        }
        if (found.Count == 0)
            throw ExcelErrors.Failed("No cells were found.");
        return new RangeObject(sheet, AreaTiles.Of(found));

        // An empty cell too may be read by formulas: of large areas those that hold something have to do.
        IEnumerable<(int, int)> Asked(RangeRef area)
        {
            if (!dependents || area.Count > 1 << 16)
                return Stored(area);
            return from r in Enumerable.Range(area.Row, area.Rows) from c in Enumerable.Range(area.Column, area.Columns) select (r, c);
        }
    }
}
