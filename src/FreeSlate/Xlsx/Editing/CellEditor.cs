using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Carries an edit that moves cells through the whole workbook, as Excel does: the cells of the sheet move, and
/// everything that names cells follows them: the formulas of every sheet, the defined names, merged cells, conditional
/// formats, validations, hyperlinks, the filter, page breaks, tables, drawings and charts, notes, the sources of pivot
/// caches. What Excel refuses to do the engine refuses before it changes anything.
/// </summary>
static class CellEditor
{
    /// <summary>Puts in or takes out rows or columns, or shifts cells of a band.</summary>
    public static void Apply(LineEdit edit)
    {
        var sheet = edit.Sheet;
        var book = sheet.Workbook;
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        foreach (var each in book.Sheets)
            each.Load();
        Refusals.Check(edit);
        book.Sharing(edit);
        book.QueryTableParts.Edited(edit);

        Objects.LinkedTexts.Keep(book);
        var drawings = DrawingEdits.Before(edit);
        var rewriter = new ReferenceRewriter(book, edit) { Tables = TableEdits.Lost(edit) };
        foreach (var each in book.Sheets)
        {
            if (each.HasCells && Formulas(each, edit, rewriter))
                each.Touch();
        }
        MoveCells(edit);
        Formats(edit);
        Names(book, rewriter);
        foreach (var each in book.Sheets)
        {
            if (each.HasCells && SheetMarkup.Rewrite(each, edit, rewriter))
                each.Touch();
        }
        // The tables come after the drawings: a slicer goes with its column, a filter that is gone shows rows again.
        drawings.After();
        TableEdits.Rewrite(edit, rewriter);
        CommentEdits.Rewrite(edit);
        ChartEdits.Rewrite(book, rewriter);
        PivotEdits.Rewrite(edit);
        XmlData.XmlBindings.Rewrite(edit);
        Sorting.NamedViewPart.Rewrite(edit);
        sheet.MarkupChanged();
        sheet.Touch();
        book.Moved(edit);
        book.FormulasChanged = true;
        book.Touched();
    }

    /// <summary>
    /// Carries an edit that moves no cell through everything that names cells: the formulas of all sheets, defined names,
    /// formats by condition, validations, sparklines, the formulas of tables, charts.
    /// </summary>
    public static void Follow(Workbook book, ReferenceRewriter rewriter, CellEdit edit)
    {
        foreach (var each in book.Sheets)
        {
            each.Load();
            if (each.HasCells && Formulas(each, edit, rewriter))
                each.Touch();
        }
        Names(book, rewriter);
        foreach (var each in book.Sheets)
        {
            if (!each.HasCells || !SheetMarkup.Rewrite(each, edit, rewriter))
                continue;
            each.MarkupChanged();
            each.Touch();
        }
        TableEdits.Formulas(book, rewriter);
        ChartEdits.Rewrite(book, rewriter);
        book.FormulasChanged = true;
        book.Touched();
    }

    /// <summary>
    /// Gives each formula of a sheet's cells what it reads after the edit, at the place its cell has after it; cells
    /// that held one formula hold one still where it reads alike from each of them. False where nothing changed.
    /// </summary>
    internal static bool Formulas(Worksheet sheet, CellEdit edit, ReferenceRewriter rewriter)
    {
        var cells = sheet.Cells;
        var edited = edit.Touches(sheet);
        Dictionary<(Formula, string), Formula>? made = null;
        var changed = false;
        for (var r = 0; r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            for (var i = 0; i < row.Count; i++)
            {
                ref readonly var cell = ref row.Cells[i];
                if (cell.Formula is not { } formula)
                    continue;
                var (to, newRow, newColumn) = (sheet, r, (int)cell.Column);
                if (edited && !edit.Place(ref to, ref newRow, ref newColumn))
                    continue;
                if (FormulaText.Parts(formula) is not { } parts)
                {
                    // A formula the engine cannot read moves with its cell as it is written.
                    if (newRow != r || newColumn != cell.Column)
                    {
                        cells.Edit(r)!.Cells[i].SetFormula(new Formula(formula.Text, newRow, newColumn));
                        changed = true;
                    }
                    continue;
                }
                // A formula that reads alike still is written anew where its cell moves: written for its old place, it
                // would be kept as a shared formula of one cell, which Excel does not open where it names a sheet.
                var rewritten = rewriter.Cell(parts, sheet, r, cell.Column, to, newRow, newColumn);
                if (rewritten == null && newRow == r && newColumn == cell.Column)
                    continue;
                var tree = rewritten ?? parts;
                var key = rewritten != null ? FormulaWriter.Write(rewritten, 0, 0) : "";
                made ??= [];
                if (!made.TryGetValue((formula, key), out var replacement))
                    made[(formula, key)] = replacement = new Formula(FormulaWriter.Write(tree, newRow, newColumn), newRow, newColumn) { Parsed = tree };
                cells.Edit(r)!.Cells[i].SetFormula(replacement);
                changed = true;
            }
        }
        return changed;
    }

    /// <summary>Moves the cells of the edited sheet, with the array formulas, data tables and what few cells have.</summary>
    static void MoveCells(LineEdit edit)
    {
        var sheet = edit.Sheet;
        var cells = sheet.Cells;
        if (edit.Rows && edit.Whole)
        {
            if (edit.Insert)
                cells.InsertRows(edit.At, edit.Count);
            else
                cells.DeleteRows(edit.At, edit.Count);
        }
        else if (edit.Rows)
            cells.ShiftBand(edit.At, edit.Count, edit.Insert, edit.BandFirst, edit.BandLast);
        else
            cells.ShiftColumns(edit.At, edit.Count, edit.Insert, edit.BandFirst, edit.BandLast);
        sheet.Origin = sheet.Origin?.After(edit);
        Rekey(sheet, edit);
    }

    /// <summary>The array formulas, data tables and extras of the edited sheet by the places of their cells after the edit.</summary>
    internal static void Rekey(Worksheet sheet, CellEdit edit)
    {
        if (sheet.Arrays.Count > 0)
        {
            var arrays = sheet.Arrays.ToList();
            sheet.Arrays.Clear();
            foreach (var (key, array) in arrays)
            {
                if (Moved(key) is not { } anchor)
                    continue;
                var (named, range) = (sheet, array.Range);
                switch (edit.Map(ref named, ref range, array.Range.IsSingleCell))
                {
                    case Fate.Moved when ReferenceEquals(named, sheet):
                        break;
                    case Fate.Lost:
                        range = new RangeRef(anchor);
                        break;
                    default:
                        range = array.Range;
                        break;
                }
                sheet.Arrays[Grid.Key(anchor.Row, anchor.Column)] = array with { Range = range };
            }
        }
        if (sheet.DataTables.Count > 0)
        {
            var tables = sheet.DataTables.ToList();
            sheet.DataTables.Clear();
            foreach (var (key, table) in tables)
            {
                if (Moved(key) is not { } anchor)
                    continue;
                var (named, range) = (sheet, table.Range);
                if (edit.Map(ref named, ref range, false) != Fate.Moved || !ReferenceEquals(named, sheet))
                    range = table.Range;
                var ((one, lost1), (two, lost2)) = (Input(table.Input1, table.Deleted1), Input(table.Input2, table.Deleted2));
                sheet.DataTables[Grid.Key(anchor.Row, anchor.Column)] = table with { Range = range, Input1 = one, Deleted1 = lost1, Input2 = two, Deleted2 = lost2 };
            }
        }
        if (sheet.Extras.Count > 0)
        {
            var extras = sheet.Extras.ToList();
            sheet.Extras.Clear();
            foreach (var (key, extra) in extras)
            {
                if (Moved(key) is { } place)
                    sheet.Extras[Grid.Key(place.Row, place.Column)] = extra;
            }
        }

        CellRef? Moved(long key)
        {
            var cell = Grid.Cell(key);
            var (to, row, column) = (sheet, cell.Row, cell.Column);
            return edit.Place(ref to, ref row, ref column) && ReferenceEquals(to, sheet) ? new CellRef(row, column) : null;
        }

        // A data table's input cell, where it is after the edit. One taken out is #REF! to the table (measured:
        // TABLE(#REF!,B1) once B2 is gone), and the markup says so with del1 or del2 beside the place it had.
        (string? Input, bool Deleted) Input(string? input, bool deleted)
        {
            if (input == null || deleted || !CellRef.TryParse(input, out var cell))
                return (input, deleted);
            var (named, range) = (sheet, new RangeRef(cell));
            var fate = edit.Map(ref named, ref range, true);
            return (fate == Fate.Moved ? range.First.ToString() : input, fate == Fate.Lost);
        }
    }

    /// <summary>
    /// Lines put in take the formats of the line before them, as Excel's Insert gives them by default (from the left or
    /// above), or of the one behind them where that is asked for: the formats of its cells, and of a row its format and
    /// height, of a column its width and format. They are in the outline where that line is, but never hidden (measured
    /// with groups that show and folded ones, with both ways to put lines in). Cells that become check boxes this way hold FALSE, as those Excel makes
    /// by its command (measured, also for the rows and columns of a table).
    /// </summary>
    internal static void Formats(LineEdit edit)
    {
        var like = edit.Behind ? edit.At + edit.Count : edit.Plain ? -1 : edit.At - 1;
        if (!edit.Insert || like < 0 || like > edit.Max)
            return;
        var cells = edit.Sheet.Cells;
        var styles = edit.Sheet.Workbook.Styles;
        if (edit.Rows)
        {
            if (cells.Row(like) is not { } source)
                return;
            for (var r = edit.At; r < Math.Min(Grid.Rows, edit.At + edit.Count); r++)
            {
                if (edit.Whole && source.HasProperties)
                {
                    var row = cells.EnsureRow(r);
                    (row.Style, row.Height, row.Descent, row.OutlineLevel) = (source.Style, source.Height, source.Descent, source.OutlineLevel);
                    row.Flags = source.Flags & (RowFlags.CustomFormat | RowFlags.CustomHeight);
                }
                for (var i = 0; i < source.Count; i++)
                {
                    var cell = source.Cells[i];
                    if (cell.Style != 0 && cell.Column >= edit.BandFirst && cell.Column <= edit.BandLast)
                        Take(ref cells.Ensure(r, cell.Column), cell.Style, styles);
                }
            }
        }
        else
        {
            for (var r = edit.BandFirst; r <= Math.Min(edit.BandLast, cells.RowCount - 1); r++)
            {
                ref readonly var cell = ref cells.Find(r, like);
                if (Unsafe.IsNullRef(in cell) || cell.Style == 0)
                    continue;
                var (row, style) = (cells.Edit(r)!, cell.Style);
                for (var c = edit.At; c < Math.Min(Grid.Columns, edit.At + edit.Count); c++)
                    Take(ref row.Ensure(c), style, styles);
            }
        }
    }

    /// <summary>
    /// The row put in above the first data of a table has in each column the format all of the data's cells there have, and none
    /// where they differ (measured: two bold cells make it bold, one of two does not; Excel keeps that format with the column).
    /// </summary>
    internal static void SharedFormats(Worksheet sheet, int row, RangeRef data)
    {
        for (var c = data.Column; c <= data.LastColumn; c++)
        {
            var style = sheet.FormatIndex(data.Row, c);
            for (var r = data.Row + 1; style != 0 && r <= data.LastRow; r++)
            {
                if (sheet.FormatIndex(r, c) != style)
                    style = 0;
            }
            if (style != 0)
                Take(ref sheet.Cells.Ensure(row, c), style, sheet.Workbook.Styles);
        }
    }

    static void Take(ref Cell cell, int style, Stylesheet styles)
    {
        cell.Style = style;
        if (styles.HasCheckBoxes && styles.CellFormat(style).Control == CellControl.CheckBox)
            cell.SetValue(CellValue.From(false));
    }

    /// <summary>Adjusts the defined names: their absolute coordinates follow the cells.</summary>
    internal static void Names(Workbook book, ReferenceRewriter rewriter)
    {
        var changed = false;
        foreach (var name in book.Names)
        {
            if (name.Parts is not { } parts || rewriter.Name(parts) is not { } rewritten)
                continue;
            name.Text = FormulaWriter.Write(rewritten, 0, 0);
            name.Reset();
            changed = true;
        }
        if (changed)
            book.NamesChanged();
        book.QueryTableParts.Parameters(rewriter.Name);
    }
}
