using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

/// <summary>Whoever gives formulas functions beside Excel's own and those a program registered: the macros of the workbooks that are open together.</summary>
interface IFormulaFunctions
{
    /// <summary>The function a formula of the workbook means by a name that is neither Excel's nor a defined name; null where nobody has it.</summary>
    Call? Find(string name);

    /// <summary>
    /// Whether nobody else can have a function <see cref="Find"/> does not know, as the workbook's macros may run: it is #NAME? then. Where they may not, a formula with an unknown function keeps
    /// the value its file gives it.
    /// </summary>
    bool KnowsAll { get; }

    /// <summary>How a function's module writes its name, with what stands before it; null for one nobody has.</summary>
    string? Spelled(string name);

    /// <summary>The file of the add-in that has a function formulas name alone; null where it is the workbook's own or nobody's.</summary>
    string? AddInWith(string name);

    /// <summary>Whether a file is an add-in that is open: its functions are shown without its name.</summary>
    bool IsAddIn(string path);

    /// <summary>A calculation begins: whoever changed the text of a module changed what its functions give.</summary>
    void Look();
}

// The functions of macros in formulas.
sealed partial class Calculator
{
    /// <summary>Who gives formulas the functions of macros; null for a workbook that is open by itself.</summary>
    public IFormulaFunctions? Macros;

    /// <summary>The cells whose function said, the last time it was calculated, that it is to be calculated every time (Application.Volatile).</summary>
    public readonly HashSet<(Worksheet Sheet, long Key)> Restless = [];

    /// <summary>Whether a cell of the workbook is being calculated.</summary>
    public bool IsWorking => depth > 0;

    /// <summary>
    /// Whether a name a formula calls is a macro's function: it is calculated when its arguments change, as Excel's are, and not every time as other functions nobody knows anything of.
    /// </summary>
    public bool IsMacro(string name) =>
        Macros is { } macros && Host(Evaluator.Hosted(name)) == null && !Book.Names.Any(n => !n.IsMacro && !n.IsMacroFunction && n.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) && macros.Find(Evaluator.Hosted(name)) != null;

    /// <summary>Looks whether a formula among some cells names a macro's function: whoever gives those notes it then.</summary>
    public void LookFor(Worksheet sheet, RangeRef range)
    {
        // The first cells tell what the others hold: whoever enters formulas for so many enters the same ones.
        const int Most = 1000;
        var left = Most;
        for (var r = range.Row; r <= range.LastRow && r < sheet.Cells.RowCount && left > 0; r++)
        {
            if (sheet.Cells.Row(r) is not { Count: > 0 } row)
                continue;
            var at = row.Find(range.Column);
            for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn && left-- > 0; i++)
            {
                if (row.Cells[i].HasFormula && FormulaText.Parts(row.Cells[i].Formula!) is { } parts)
                    Callees.Look(parts, this);
            }
        }
    }

    /// <summary>The functions a formula calls that are none of Excel's.</summary>
    sealed class Callees(Calculator calculator) : NodeRewriter
    {
        public static void Look(ParsedFormula formula, Calculator calculator) => new Callees(calculator).Visit(formula.Root);

        protected override Node Reference(RefNode node) => node;

        protected override Node Called(FunctionNode function)
        {
            if (Functions.Find(function.Name) == null)
                calculator.IsMacro(function.Name);
            return function;
        }
    }

    /// <summary>
    /// A function reads cells of the workbook while one of its formulas is calculated: those that are still to be calculated are calculated first, as those a formula names are.
    /// </summary>
    public void Bring(Worksheet sheet, RangeRef range)
    {
        if (!sheet.IsLoaded)
            Load(sheet);
        for (var r = range.Row; r <= range.LastRow && r < sheet.Cells.RowCount; r++)
        {
            // A row's cells may move while it is gone through (a formula that spills): by index, checked anew.
            var from = sheet.Cells.Row(r)?.Find(range.Column) ?? 0;
            for (var i = from < 0 ? ~from : from; sheet.Cells.Row(r) is { } row && i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
            {
                if ((row.Cells[i].Flags & (CellFlags.Dirty | CellFlags.Busy)) != 0)
                    Demand(sheet, r, row.Cells[i].Column);
            }
        }
    }

    /// <summary>
    /// Something was entered into cells: what reads them is calculated once more even where they hold what they held before (measured: a function that counts its calls counts them).
    /// </summary>
    public void Touch(Worksheet sheet, RangeRef range)
    {
        if (Stale || !settled || !marked || !Follows || dependencies == null)
            return;
        run++;
        work = 0;
        queue.Clear();
        queue.Add((dependencies.Of(sheet), range));
        settled = Spread();
        if (!settled)
            Stale = true;
    }

    /// <summary>
    /// The macros give formulas other functions than before, or may run now and could not before. What formulas read is looked at anew, and those that wait for a function nobody had (#NAME?) are
    /// calculated next; all formulas are where a function there was gives something else now.
    /// </summary>
    public void Renew(bool changed)
    {
        dependencies = null;
        if (changed)
            Stale = true;
        if (Stale || !settled || !marked || !Follows)
            return;
        var index = dependencies = new Dependencies(this);
        run++;
        work = 0;
        queue.Clear();
        foreach (var sheet in Book.Sheets)
        {
            if (!sheet.HasCells || !sheet.IsLoaded)
                continue;
            for (var r = 0; r < sheet.Cells.RowCount; r++)
            {
                if (sheet.Cells.Row(r) is not { } row)
                    continue;
                for (var i = 0; i < row.Count; i++)
                {
                    if (row.Cells[i].HasFormula && (row.Cells[i].Kind == ValueKind.Empty || row.Cells[i].Kind == ValueKind.Error && row.Cells[i].Number == (double)CellError.Name))
                        MarkFormula(index.Of(sheet), r, row.Cells[i].Column);
                }
            }
        }
        settled = Spread();
        if (!settled)
            Stale = true;
    }

    /// <summary>Leaves a value in a cell of a macro sheet, as a macro does that runs: its formula stays, and what depends on the cell is calculated anew.</summary>
    public void Leave(Worksheet sheet, int row, int column, in CellValue value)
    {
        ref var cell = ref sheet.Cells.Result(row, column);
        if (Unsafe.IsNullRef(in cell))
        {
            if (value.IsEmpty)
                return;
            cell = ref sheet.Cells.Ensure(row, column);
        }
        cell.SetValue(value);
        sheet.Touch();
    }
}
