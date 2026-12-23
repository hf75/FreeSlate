using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Checking;

/// <summary>
/// Excel's error checks of a sheet's cells, as measured on small sheets (tests/corpus/xlsx/questions/errorchecks, asked
/// by Range.Errors). A cell is looked at when somebody asks about it, with the cells beside it and those its formula
/// names, so that a window asks for its own cells alone; what was read for one is kept for the next. It holds until
/// something changes (see Worksheet.Checks).
/// </summary>
sealed partial class CellChecks(Worksheet sheet)
{
    /// <summary>How many cells' answers are kept: those of a window many times over, not those of a whole sheet that is gone through.</summary>
    const int Most = 1 << 16;

    readonly Workbook book = sheet.Workbook;
    readonly Dictionary<long, ErrorCheck> marks = [];
    readonly Dictionary<long, string?> shapes = [];
    readonly Dictionary<Formula, CheckedFormula?> formulas = [];
    ErrorCheck on;

    /// <summary>The checks somebody ignores for a cell.</summary>
    public ErrorCheck Ignored(int row, int column) => IgnoredErrors.At(sheet.Ignoring, row, column);

    /// <summary>What a cell's green corner stands for: the checks it fails of those that are on and not ignored for it.</summary>
    public ErrorCheck Marks(int row, int column)
    {
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        // What most cells of large sheets hold, numbers, fails nothing outside of a table.
        if (Unsafe.IsNullRef(in cell) || !cell.HasFormula && cell.Kind != ValueKind.Text && (cell.Flags & CellFlags.ArrayPart) == 0 && Holder(row, column) == null)
            return ErrorCheck.None;
        if (on != book.ErrorChecks || marks.Count > Most)
        {
            marks.Clear();
            on = book.ErrorChecks;
        }
        var key = Grid.Key(row, column);
        if (!marks.TryGetValue(key, out var failing))
        {
            failing = Failing(row, column, on);
            if (failing != ErrorCheck.None)
                failing &= ~Ignored(row, column);
            marks[key] = failing;
        }
        return failing;
    }

    /// <summary>The checks a cell fails, of those asked for.</summary>
    public ErrorCheck Failing(int row, int column, ErrorCheck among)
    {
        ref readonly var found = ref sheet.Cells.Find(row, column);
        if (Unsafe.IsNullRef(in found))
            return ErrorCheck.None;
        var cell = found;
        var failing = ErrorCheck.None;
        // Of an array formula's range each cell has the formula, of what a dynamic one spilled only the first.
        if (cell.HasFormula || (cell.Flags & CellFlags.ArrayPart) != 0 && sheet.HasFormula(row, column))
        {
            var formula = cell.Formula ?? (sheet.Filling(row, column) is ({ } first, _, _) ? sheet.Cells.Find(first.Row, first.Column).Formula : null);
            var parts = formula == null ? null : Read(formula);
            Test(ErrorCheck.EvaluatesToError, cell.Kind == ValueKind.Error && !(cell.Value.Error == CellError.NotAvailable && parts is { CallsNA: true }));
            // Of an array formula's range the first cell alone has the formula to the other checks.
            if (cell.HasFormula)
            {
                Test(ErrorCheck.UnlockedFormula, !book.Styles.CellFormat(cell.Style).Protection.Locked);
                if (Wanted(ErrorCheck.InconsistentFormula))
                    Test(ErrorCheck.InconsistentFormula, Unlike(row, column));
                if (parts != null)
                {
                    if (Wanted(ErrorCheck.TextDate) && parts.Texts.Count > 0)
                        Test(ErrorCheck.TextDate, parts.Texts.Exists(IsTextDate));
                    if (Wanted(ErrorCheck.OmittedCells))
                        Test(ErrorCheck.OmittedCells, LeavesOut(parts, row, column));
                    if (Wanted(ErrorCheck.EmptyReference))
                        Test(ErrorCheck.EmptyReference, NamesEmpty(parts, row, column));
                    if (Wanted(ErrorCheck.MisleadingFormat) && parts.Alone is { } alone)
                        Test(ErrorCheck.MisleadingFormat, Misleads(alone, row, column, cell.Style));
                }
            }
        }
        else if (cell.Kind == ValueKind.Text && cell.Value.Text is { Length: > 0 } text)
        {
            var number = book.Culture.IsNumberText(text);
            Test(ErrorCheck.NumberAsText, number);
            if (!number && Wanted(ErrorCheck.TextDate))
                Test(ErrorCheck.TextDate, IsTextDate(text));
        }
        if (Holder(row, column) is { } holder)
        {
            if (Wanted(ErrorCheck.InconsistentColumnFormula))
                Test(ErrorCheck.InconsistentColumnFormula, UnlikeColumn(holder, row, column, cell));
            if (Wanted(ErrorCheck.InvalidData) && cell.Kind != ValueKind.Empty)
                Test(ErrorCheck.InvalidData, !sheet.Passes(row, column, cell.Value, Rules));
        }
        return failing;

        bool Wanted(ErrorCheck check) => (among & check) != 0;

        void Test(ErrorCheck check, bool fails)
        {
            if (fails)
                failing |= check & among;
        }
    }

    /// <summary>A formula read for the checks, null for one the engine cannot read.</summary>
    CheckedFormula? Read(Formula formula)
    {
        if (!formulas.TryGetValue(formula, out var read))
        {
            if (formulas.Count > Most)
                formulas.Clear();
            formulas[formula] = read = FormulaText.Parts(formula) is { } parts ? new CheckedFormula(parts) : null;
        }
        return read;
    }

    /// <summary>Whether a text is a date with a year of two digits, and no number (which the check for numbers as texts names).</summary>
    bool IsTextDate(string text) =>
        text.Length < 256 && text.AsSpan().IndexOfAnyInRange('0', '9') >= 0 && !book.Culture.IsNumberText(text) && book.Culture.IsShortYearDate(text, (book.Clock?.Invoke() ?? DateTime.Now).Year);

    // ---------------------------------------------------------------- formulas unlike those beside them

    /// <summary>
    /// Whether a formula is unlike the ones on both sides of it, left and right or above and below, which are alike:
    /// alike are formulas that read the same with their cells named by numbers. Blank cells, numbers and texts beside
    /// it are no neighbours, and nothing further away is looked at (measured on 392 rows and columns of all kinds).
    /// </summary>
    bool Unlike(int row, int column)
    {
        if (sheet.MergedRanges.Count > 0 && sheet.MergedRange(row, column) != null)
            return false;
        var own = Shape(row, column);
        return own != null && (Between(Shape(row, column - 1), Shape(row, column + 1)) || Between(Shape(row - 1, column), Shape(row + 1, column)));

        bool Between(string? before, string? after) => before != null && before == after && before != own;
    }

    /// <summary>A cell's formula with its cells named by numbers; null for a cell without one.</summary>
    string? Shape(int row, int column)
    {
        if (row < 0 || column < 0 || row >= Grid.Rows || column >= Grid.Columns)
            return null;
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell) || cell.Formula is not { } formula)
            return null;
        var key = Grid.Key(row, column);
        if (!shapes.TryGetValue(key, out var shape))
        {
            if (shapes.Count > Most)
                shapes.Clear();
            shapes[key] = shape = FormulaText.At(formula, row, column, ReferenceStyle.R1C1);
        }
        return shape;
    }

    // ---------------------------------------------------------------- cells beside a range

    /// <summary>
    /// Whether a formula names a part of a column or a row and leaves out a number beside its first or last cell:
    /// =SUM(C2:C8) with a number typed into C9 or C1. Dates are numbers; formulas, texts, logical values and errors
    /// beside it are none. A range whose rows are both absolute is meant as it is (C$2:C$8), so is one beside a cell the
    /// formula names elsewhere, and one that ends in a cell without a number.
    /// </summary>
    bool LeavesOut(CheckedFormula formula, int row, int column)
    {
        foreach (var (node, asked) in formula.References)
        {
            if (!asked || node.Kind != RefKind.Area)
                continue;
            var range = node.Resolve(row, column);
            var down = range.Columns == 1;
            if (range.IsSingleCell || !down && range.Rows > 1 || (down ? node.RowAbsolute1 && node.RowAbsolute2 : node.ColumnAbsolute1 && node.ColumnAbsolute2) || Target(node) is not { } target)
                continue;
            var (first, last) = ((range.Row, range.Column), (range.LastRow, range.LastColumn));
            var (before, after) = down ? ((range.Row - 1, range.Column), (range.LastRow + 1, range.Column)) : ((range.Row, range.Column - 1), (range.Row, range.LastColumn + 1));
            if (Left(target, before, first) || Left(target, after, last))
                return true;
        }
        return false;

        bool Left(Worksheet target, (int Row, int Column) beside, (int Row, int Column) end)
        {
            if (beside.Row < 0 || beside.Column < 0 || beside.Row >= Grid.Rows || beside.Column >= Grid.Columns)
                return false;
            ref readonly var cell = ref target.Cells.Find(beside.Row, beside.Column);
            if (Unsafe.IsNullRef(in cell) || cell.Kind != ValueKind.Number || cell.HasFormula || (cell.Flags & CellFlags.ArrayPart) != 0)
                return false;
            ref readonly var held = ref target.Cells.Find(end.Row, end.Column);
            if (!Unsafe.IsNullRef(in held) && (held.HasFormula || held.Kind is not (ValueKind.Number or ValueKind.Empty)))
                return false;
            foreach (var (other, _) in formula.References)
            {
                if (ReferenceEquals(Target(other), target) && other.Resolve(row, column).Contains(beside.Row, beside.Column))
                    return false;
            }
            return true;
        }
    }

    /// <summary>The sheet a reference names cells of; null for several sheets, one that is gone, and another workbook's.</summary>
    Worksheet? Target(RefNode node)
    {
        if (node.Sheet == null)
            return sheet;
        if (node.Sheet.Book != null || !book.Calculator.Sheets(node.Sheet, out var first, out var last) || last != null)
            return null;
        first.Load();
        return first;
    }

    // ---------------------------------------------------------------- empty cells

    /// <summary>Whether a formula names an empty cell, wherever it does: also in a branch that is not taken, and through a name.</summary>
    bool NamesEmpty(CheckedFormula formula, int row, int column)
    {
        foreach (var (node, _) in formula.References)
        {
            if (Target(node) is { } target && HasEmpty(target, node.Resolve(row, column)))
                return true;
        }
        foreach (var name in formula.Names)
        {
            if (book.Calculator.Refer(new ParsedFormula(name, ""), sheet, row, column) is { } cells && HasEmpty(cells.Sheet, cells.Range))
                return true;
        }
        return false;
    }

    static bool HasEmpty(Worksheet target, RangeRef range)
    {
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            if (target.Cells.Row(r) is not { } row)
                return true;
            var at = row.Find(range.Column);
            for (var c = range.Column; c <= range.LastColumn; c++, at++)
            {
                if (at < 0 || at >= row.Count || row.Cells[at].Column != c || row.Cells[at].Kind == ValueKind.Empty && !row.Cells[at].HasFormula)
                    return true;
            }
        }
        return false;
    }

    // ---------------------------------------------------------------- tables

    List<(Table Table, RangeRef Data)>? holders;
    readonly Dictionary<TableColumn, Formula?> columns = [];
    Worksheet.RuleSet? rules;

    /// <summary>The validations of the sheet, read once.</summary>
    Worksheet.RuleSet Rules => rules ??= sheet.ReadRules();

    /// <summary>The table whose data a cell is one of.</summary>
    Table? Holder(int row, int column)
    {
        holders ??= [.. sheet.Tables.Where(t => !t.IsEmpty).Select(t => (t, t.DataRange))];
        foreach (var (table, data) in holders)
        {
            if (data.Contains(row, column))
                return table;
        }
        return null;
    }

    /// <summary>Whether a cell of a calculated column holds something else than the column's formula.</summary>
    bool UnlikeColumn(Table table, int row, int column, in Cell cell)
    {
        var data = table.DataRange;
        var of = table.Columns[column - data.Column];
        if (!columns.TryGetValue(of, out var formula))
            columns[of] = formula = of.Formula is { } text ? new Formula(text, data.Row, column) : null;
        if (formula == null || cell.Kind == ValueKind.Empty && !cell.HasFormula)
            return false;
        return cell.Formula is not { } own || FormulaText.At(own, row, column) != FormulaText.At(formula, row, column);
    }

    // ---------------------------------------------------------------- formats

    /// <summary>
    /// Whether a formula that is nothing but one cell shows its value as something else than that cell does: a date as a
    /// number or a number as a date.
    /// </summary>
    bool Misleads(RefNode node, int row, int column, int style)
    {
        var cell = node.Resolve(row, column);
        if (node.Kind != RefKind.Cell || Target(node) is not { } target)
            return false;
        var (own, other) = (book.Styles.CellFormat(style).NumberFormat(book.Culture), target.Style(cell.Row, cell.Column).NumberFormat(book.Culture));
        return own.IsDateTime != other.IsDateTime && !own.IsText && !other.IsText;
    }
}
