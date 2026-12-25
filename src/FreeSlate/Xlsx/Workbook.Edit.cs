using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>
    /// The parts of tables changed: the tables are read anew when asked for, what fills them from outside goes along, and the
    /// slicers of those that are gone go.
    /// </summary>
    internal void TablesChanged()
    {
        ForgetTables();
        QueryTableParts.Follow();
        Xlsx.Slicers.SlicerEdits.Settle(this);
    }

    /// <summary>
    /// A formula given in the grammar of files with what files add to it and a program leaves out: the prefixes of the newer
    /// functions, of LET's names and of functions named alone (<see cref="TypedFormula.Prefixed"/>), the numbers of other
    /// workbooks, the brackets of a table named alone (SUM(Sales) is SUM(Sales[])).
    /// </summary>
    /// <param name="sheet">The sheet whose names the formula may use beside the workbook's.</param>
    /// <param name="own">The table of the formula's cell where that is not where the cell lies.</param>
    /// <param name="alone">For a formula that is calculated once: other workbooks get no number, and a function named alone is one wherever it stands.</param>
    internal string Completed(string formula, Worksheet? sheet, int row, int column, Table? own = null, bool alone = false)
    {
        var text = Prefixed(formula, sheet, row, column, alone);
        if (!alone)
            text = Numbered(text, row, column);
        return Tables.Count > 0 ? Tables.Named(text, sheet, row, column, own) : text;
    }

    /// <summary>A formula given in the grammar of files with the prefixes files give, by the names the workbook has.</summary>
    internal string Prefixed(string formula, Worksheet? sheet, int row, int column, bool alone = false) =>
        TypedFormula.Prefixed(formula, row, column, name => Names.Find(name, sheet) != null || Tables[name] != null, alone);

    /// <summary>The parts of a formula that stands in no cell, as a macro or a control gives it (<see cref="Completed"/>); null for a text that is none.</summary>
    internal ParsedFormula? Outside(string formula, Worksheet sheet)
    {
        try
        {
            return FormulaParser.TryParse(Completed(formula, sheet, 0, 0, alone: true), 0, 0);
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>The tables are read anew when asked for.</summary>
    void ForgetTables()
    {
        tables = null;
        Calculator.Stale = true;
    }
}
