using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>
    /// Gives a cell a formula the way today's Excel takes one typed into a cell: nothing in it is cut to one value,
    /// and a result of several values fills the cells below and beside (it spills). <see cref="SetFormula(int, int, string)"/>
    /// gives a formula of the older kind, where a range standing for one value means the cell in the formula's own
    /// row or column.
    /// </summary>
    public void SetDynamicFormula(int row, int column, string formula)
    {
        PutDynamicFormula(row, column, formula);
        TableEditor.Written(this, row, column);
    }

    /// <summary>Gives a cell a dynamic array formula and leaves the tables alone.</summary>
    internal void PutDynamicFormula(int row, int column, string formula)
    {
        PutFormula(row, column, formula);
        ref var cell = ref Cells.Edit(row, column);
        cell.Flags |= CellFlags.ArrayAnchor;
        Arrays[Grid.Key(row, column)] = new ArrayFormula { Range = new RangeRef(row, column, row, column), Dynamic = true };
    }

    public void SetDynamicFormula(string cell, string formula)
    {
        var place = CellRef.Parse(cell);
        SetDynamicFormula(place.Row, place.Column, formula);
    }

    /// <summary>
    /// Enters an array formula for a range (what Ctrl+Shift+Enter does): the formula is calculated on whole ranges and
    /// arrays, and its result is laid over the range: one value fills it, a single row or column repeats, cells the
    /// result does not reach show #N/A.
    /// </summary>
    public void SetArrayFormula(RangeRef range, string formula)
    {
        ArgumentNullException.ThrowIfNull(formula);
        Check(range.Row, range.Column);
        Check(range.LastRow, range.LastColumn);
        if (range.Count > 1 << 22)
            throw new ArgumentException("The range of an array formula is too large.", nameof(range));
        CheckTied(range);
        // What the cells held makes way.
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                ref var held = ref Cells.Ensure(r, c);
                Unlink(ref held, r, c);
                (held.Kind, held.Number, held.Item) = (ValueKind.Empty, 0, null);
                held.Flags |= CellFlags.ArrayPart;
            }
        }
        PutFormula(range.Row, range.Column, formula);
        ref var cell = ref Cells.Edit(range.Row, range.Column);
        cell.Flags |= CellFlags.ArrayAnchor;
        Arrays[Grid.Key(range.Row, range.Column)] = new ArrayFormula { Range = range };
        TableEditor.Written(this, range.Row, range.Column);
    }

    public void SetArrayFormula(string range, string formula) => SetArrayFormula(RangeRef.Parse(range), formula);

    /// <summary>
    /// Gives a cell a formula the way Excel takes one that a user of the workbook's language types into the cell, with
    /// or without the equals sign in front: in German "=SUMME(A1:A3;1,5)", functions by their names there, the
    /// culture's separators, decimal sign, logical values, error values and words for a table's parts; an at sign
    /// where one value is wanted of several, a hash after a cell whose spilled range is meant; parentheses left open
    /// at the end closed. Excel keeps a formula of the older kind where that takes one value of several at exactly the
    /// places the user put an at sign, and a dynamic array formula otherwise (see <see cref="SetDynamicFormula(int, int, string)"/>);
    /// <see cref="FormulaLocal(int, int)"/> shows it as it was typed. The file holds it in its own notation, the newer
    /// functions with the prefixes files give them.
    /// </summary>
    /// <exception cref="FormatException">The text is no formula.</exception>
    public void SetFormulaLocal(int row, int column, string formula)
    {
        ArgumentNullException.ThrowIfNull(formula);
        Check(row, column);
        var plain = Plain(formula, row, column, null, true, out var dynamic, out var typed);
        // The older kind where Excel shows it as it was typed (the at signs it shows where one value is taken are
        // the user's) and where it works on no several values: SUMPRODUCT(A1:A3*2) is a dynamic array formula too.
        if (Older(plain, row, column, typed, out var several) && !several)
            SetFormula(row, column, plain);
        else
            SetDynamicFormula(row, column, dynamic);
    }

    /// <summary>
    /// A typed formula as one of the older kind writes it, an at sign left out where the formula takes one value there
    /// anyway ("=@A1:A3" is A1:A3, "=@A1" keeps it); with every at sign, the dynamic array formula, and the formula
    /// as Excel shows it.
    /// </summary>
    string Plain(string formula, int row, int column, Culture? language, bool close, out string dynamic, out string typed)
    {
        dynamic = Typed(formula, row, column, _ => true, out var signs, language, close);
        typed = FormulaWriter.Show(FormulaParser.Parse(dynamic, row, column), row, column, Culture.EnUS);
        var needed = new bool[signs];
        for (var i = 0; i < signs; i++)
            needed[i] = !Older(Typed(formula, row, column, j => j != i, out _, language, close), row, column, typed, out _);
        return Typed(formula, row, column, j => needed[j], out _, language, close);
    }

    /// <summary>Whether a formula of the older kind shows as the typed one, and whether it works on several values.</summary>
    bool Older(string text, int row, int column, string typed, out bool several)
    {
        var parts = FormulaParser.Parse(text, row, column);
        return FormulaWriter.Show(parts, row, column, Culture.EnUS, Workbook.Calculator.Cuts(parts, this, row, column, out several)) == typed;
    }

    /// <exception cref="FormatException">The text is no formula.</exception>
    public void SetFormulaLocal(string cell, string formula)
    {
        var place = CellRef.Parse(cell);
        SetFormulaLocal(place.Row, place.Column, formula);
    }

    /// <summary>
    /// Enters an array formula for a range, typed in the workbook's language as <see cref="SetFormulaLocal(int, int, string)"/>
    /// takes it: what Ctrl+Shift+Enter does with a typed formula.
    /// </summary>
    /// <exception cref="FormatException">The text is no formula.</exception>
    public void SetArrayFormulaLocal(RangeRef range, string formula)
    {
        ArgumentNullException.ThrowIfNull(formula);
        Check(range.Row, range.Column);
        SetArrayFormula(range, Typed(formula, range.Row, range.Column, _ => true, out _));
    }

    /// <exception cref="FormatException">The text is no formula.</exception>
    public void SetArrayFormulaLocal(string range, string formula) => SetArrayFormulaLocal(RangeRef.Parse(range), formula);

    /// <summary>
    /// Makes a data table of a range, as Excel's what-if analysis does (Data Table…, the Table method of a range): the
    /// range's first row and first column hold the values to try and the formulas, the rest of it takes the results.
    /// With a row input cell alone the values stand in the first row and the formulas in the first column; with a
    /// column input cell alone the other way round; with both, the formula stands in the range's first cell, the first
    /// row holds the values for the row input cell and the first column those for the column input cell. Each result
    /// is the formula's value with the input cells holding the values at the head of its column and row; the workbook
    /// calculates them with its formulas (<see cref="Workbook.Calculate"/>). What the results' cells held makes way.
    /// </summary>
    /// <param name="range">The whole table: values, formulas and results.</param>
    /// <param name="rowInput">The cell of the sheet the values of the first row go into ("B1"), or null.</param>
    /// <param name="columnInput">The cell of the sheet the values of the first column go into, or null.</param>
    public void SetDataTable(RangeRef range, string? rowInput, string? columnInput)
    {
        Check(range.Row, range.Column);
        Check(range.LastRow, range.LastColumn);
        if (range.Rows < 2 || range.Columns < 2)
            throw new ArgumentException("A data table's range holds a row and a column of values and formulas, and the cells of its results.", nameof(range));
        if (rowInput == null && columnInput == null)
            throw new ArgumentException("A data table needs a row input cell, a column input cell or both.");
        var row = Input(rowInput, nameof(rowInput));
        var column = Input(columnInput, nameof(columnInput));
        var results = new RangeRef(range.Row + 1, range.Column + 1, range.LastRow, range.LastColumn);
        if (results.Count > 1 << 22)
            throw new ArgumentException("The range of a data table is too large.", nameof(range));
        CheckTied(results);
        Editing.Refusals.Unshared(Workbook);
        Edited();
        // What the cells held makes way, arrays and tables they began with all their cells; then the table takes them.
        for (var r = results.Row; r <= results.LastRow; r++)
        {
            for (var c = results.Column; c <= results.LastColumn; c++)
            {
                ref var held = ref Cells.Ensure(r, c);
                Unlink(ref held, r, c);
            }
        }
        for (var r = results.Row; r <= results.LastRow; r++)
        {
            for (var c = results.Column; c <= results.LastColumn; c++)
            {
                ref var held = ref Cells.Ensure(r, c);
                // Zeros until it is calculated, as in Excel.
                (held.Kind, held.Number, held.Item) = (ValueKind.Number, 0, null);
                held.Flags = (held.Flags & ~(CellFlags.ArrayPart | CellFlags.TableAnchor)) | (r == results.Row && c == results.Column ? CellFlags.TableAnchor : CellFlags.ArrayPart);
            }
        }
        DataTables[Grid.Key(results.Row, results.Column)] = new DataTable
        {
            Range = results,
            TwoDimensional = row != null && column != null,
            // As Excel writes it: "a row" for a table of a row input cell, with or without a column input cell.
            RowInput = row != null,
            Input1 = (row ?? column)!.Value.ToString(),
            Input2 = row != null && column != null ? column.Value.ToString() : null,
        };
        Workbook.FormulasChanged = true;
    }

    /// <inheritdoc cref="SetDataTable(RangeRef, string?, string?)"/>
    public void SetDataTable(string range, string? rowInput, string? columnInput) => SetDataTable(RangeRef.Parse(range), rowInput, columnInput);

    /// <summary>The cells of a data table's results a cell lies in; null where it lies in none.</summary>
    public RangeRef? DataTableRange(int row, int column) => Filling(row, column) is var (_, _, table) ? table?.Range : null;

    static CellRef? Input(string? text, string parameter) =>
        text == null ? null : CellRef.TryParse(text, out var cell) ? cell : throw new ArgumentException($"'{text}' is no cell.", parameter);

    /// <summary>The place of a sheet of the workbook among its sheets; -1 for a name no sheet has.</summary>
    int Place(string name)
    {
        var found = Workbook.Sheet(name);
        var sheets = Workbook.Sheets;
        for (var i = 0; i < sheets.Count; i++)
        {
            if (sheets[i] == found)
                return i;
        }
        return -1;
    }

    /// <summary>
    /// A formula typed in English as a file writes it, with every at sign typed: the newer functions with their
    /// prefixes, the names LET and LAMBDA give and the functions named alone marked as files mark them, sheets in the
    /// workbook's order. For checks that give the engine the English formulas Excel was given.
    /// </summary>
    /// <exception cref="FormatException">The text is no formula.</exception>
    internal string ForFile(string formula, int row, int column) => "=" + Typed(formula, row, column, _ => true, out _, Culture.EnUS);

    /// <summary>A formula typed in the workbook's language, without its equals sign, as a file writes it; its at signs stay.</summary>
    /// <exception cref="FormatException">The text is no formula.</exception>
    internal string AsTyped(string formula, int row, int column) => "=" + Typed("=" + formula, row, column, _ => true, out _);

    /// <summary>A typed formula in the file's notation, with the at signs a choice keeps (by their order in the text); how many there are.</summary>
    string Typed(string formula, int row, int column, Func<int, bool> kept, out int signs, Culture? language = null, bool close = true)
    {
        try
        {
            var culture = language ?? Workbook.Culture;
            var parts = TypedFormula.ForFile(TypedFormula.Read(formula, row, column, culture, close), culture, kept,
                name => Workbook.Names.Find(name, this) != null || Workbook.Tables[name] != null, out signs, name => Workbook.Sheet(name)?.Name,
                Workbook.Spelling, Place, name => Workbook.Names.Find(name, this) == null ? Workbook.Tables[name] : null, () => Workbook.Tables.At(this, row, column));
            return FormulaWriter.Write(parts, row, column);
        }
        catch (FormulaException e)
        {
            throw new FormatException(e.Message, e);
        }
    }

    /// <summary>Empties the cells an array formula filled, when its formula goes.</summary>
    void ClearFilled(RangeRef range, int row, int column)
    {
        for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1); r++)
        {
            if (Cells.Edit(r) is not { } cells)
                continue;
            var at = cells.Find(range.Column);
            for (var i = at < 0 ? ~at : at; i < cells.Count && cells.Cells[i].Column <= range.LastColumn; i++)
            {
                ref var filled = ref cells.Cells[i];
                if ((filled.Flags & CellFlags.ArrayPart) == 0 || r == row && filled.Column == column)
                    continue;
                filled.Flags &= ~CellFlags.ArrayPart;
                (filled.Kind, filled.Number, filled.Item) = (ValueKind.Empty, 0, null);
            }
        }
    }
}
