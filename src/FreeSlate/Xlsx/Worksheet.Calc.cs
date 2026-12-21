using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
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
        SetFormula(row, column, formula);
        ref var cell = ref Cells.Find(row, column);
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
        SetFormula(range.Row, range.Column, formula);
        ref var cell = ref Cells.Find(range.Row, range.Column);
        cell.Flags |= CellFlags.ArrayAnchor;
        Arrays[Grid.Key(range.Row, range.Column)] = new ArrayFormula { Range = range };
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
        // With every at sign: the dynamic array formula, and the formula as Excel shows it.
        var dynamic = Typed(formula, row, column, _ => true, out var signs);
        var typed = FormulaWriter.Show(FormulaParser.Parse(dynamic, row, column), row, column, Culture.EnUS);
        // Of the older kind, an at sign is left out where the formula takes one value there anyway.
        var needed = new bool[signs];
        for (var i = 0; i < signs; i++)
            needed[i] = !Older(Typed(formula, row, column, j => j != i, out _), out _);
        var plain = Typed(formula, row, column, j => needed[j], out _);
        // The older kind where Excel shows it as it was typed (the at signs it shows where one value is taken are
        // the user's) and where it works on no several values: SUMPRODUCT(A1:A3*2) is a dynamic array formula too.
        if (Older(plain, out var several) && !several)
            SetFormula(row, column, plain);
        else
            SetDynamicFormula(row, column, dynamic);

        bool Older(string text, out bool several)
        {
            var parts = FormulaParser.Parse(text, row, column);
            return FormulaWriter.Show(parts, row, column, Culture.EnUS, Workbook.Calculator.Cuts(parts, this, row, column, out several)) == typed;
        }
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

    /// <summary>A typed formula in the file's notation, with the at signs a choice keeps (by their order in the text); how many there are.</summary>
    string Typed(string formula, int row, int column, Func<int, bool> kept, out int signs, Culture? language = null)
    {
        try
        {
            var culture = language ?? Workbook.Culture;
            var parts = TypedFormula.ForFile(TypedFormula.Read(formula, row, column, culture), culture, kept,
                name => Workbook.Names.Find(name, this) != null || Workbook.Tables[name] != null, out signs, name => Workbook.Sheet(name)?.Name,
                Workbook.Spelling, Place);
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
            if (Cells.Row(r) is not { } cells)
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
