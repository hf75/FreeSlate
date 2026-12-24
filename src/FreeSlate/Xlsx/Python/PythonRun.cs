using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx;

/// <summary>
/// Runs the Python of a workbook's cells: a program's bridge to an interpreter of its own (<see cref="WorkbookPython.Runner"/>). The
/// engine has none, and asks nobody else.
/// </summary>
/// <remarks>
/// The code comes with the workbook, from whoever made it, and may do whatever the interpreter lets it do: a runner should keep it
/// away from files, the network and other programs, as Excel does, whose code runs in a container on Microsoft's servers.
/// </remarks>
public interface IPythonRunner
{
    /// <summary>
    /// Runs the code of one cell. All cells of a workbook share one memory: what an earlier one defined, later ones find there, until
    /// <see cref="PythonRun.IsFirst"/> says that everything begins anew. The result is the value of the code's last expression.
    /// </summary>
    /// <exception cref="Exception">What goes wrong makes the cell #PYTHON!, and the message is kept (<see cref="PythonCell.Failure"/>).</exception>
    ValueTask<PythonAnswer> Run(PythonRun run, CancellationToken cancel);
}

/// <summary>What is to be run: the code of a cell and what it reads of the workbook.</summary>
public sealed class PythonRun
{
    readonly Dictionary<string, FunctionArgument> read;

    internal PythonRun(Worksheet sheet, CellRef cell, string code, bool asObject, bool isFirst, string? initialization, Dictionary<string, FunctionArgument> read) =>
        (Sheet, Cell, Code, AsObject, IsFirst, Initialization, this.read) = (sheet, cell, code, asObject, isFirst, initialization, read);

    public Worksheet Sheet { get; }

    public CellRef Cell { get; }

    /// <summary>The code as the cell shows it, with calls of the function xl for what it reads of the workbook: xl("A1:C20", headers=True).</summary>
    public string Code { get; }

    /// <summary>Whether the cell keeps the object the code gives, and shows what kind it is; otherwise it wants the values of it.</summary>
    public bool AsObject { get; }

    /// <summary>Whether this is the first cell of a new run through all of them: nothing of an earlier one is to be left, and <see cref="Initialization"/> comes first.</summary>
    public bool IsFirst { get; }

    /// <summary>The code that runs before that of all cells (<see cref="WorkbookPython.Initialization"/>), with the first of them; null for the others, and where there is none.</summary>
    public string? Initialization { get; }

    /// <summary>What xl(…) is asked for in the code, as the code writes it ("A1:C20", "Sales[#All]").</summary>
    public IReadOnlyCollection<string> Names => read.Keys;

    /// <summary>The values xl(…) gives for one of <see cref="Names"/>; a missing one for others.</summary>
    public FunctionArgument this[string name] => read.GetValueOrDefault(name);
}

/// <summary>What the code of a cell gave: values, an object, or an error.</summary>
public sealed class PythonAnswer
{
    PythonAnswer() { }

    internal FunctionResult Values { get; private init; }
    internal RichValue? Kept { get; private init; }
    internal string? Failure { get; private init; }

    /// <summary>A value, or values in rows and columns, which fill the cells below and beside: a table with its headings in the first row.</summary>
    public static PythonAnswer Of(FunctionResult values) => new() { Values = values };

    /// <summary>
    /// An object the cell keeps (<see cref="PythonRun.AsObject"/>): the cell shows the name of its class, and later cells find the object itself in
    /// the interpreter's memory.
    /// </summary>
    /// <param name="text">What str() gives for it.</param>
    /// <param name="type">What type() gives for it.</param>
    /// <param name="typeName">The name of its class: "DataFrame".</param>
    /// <param name="value">What formulas calculate with, for a number, a text or a logical value.</param>
    public static PythonAnswer Object(string text, string type, string typeName, CellValue? value = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(type);
        ArgumentNullException.ThrowIfNull(typeName);
        return new() { Kept = RichMaker.Python(text, type, typeName, value) };
    }

    /// <summary>The code failed: the cell shows #PYTHON!, and the message is kept (<see cref="PythonCell.Failure"/>).</summary>
    public static PythonAnswer Failed(string message) => new() { Failure = message ?? "" };

    internal Value ToValue(Workbook book) => Failure != null ? Value.Of(RichMaker.PythonError) : Kept != null ? Value.Of(Kept) : Values.ToValue(book);
}

/// <summary>A cell whose value comes from Python code.</summary>
/// <param name="Sheet">The sheet of the cell.</param>
/// <param name="Cell">The cell.</param>
/// <param name="Code">The code, as the cell shows it.</param>
/// <param name="AsObject">Whether the cell keeps the object the code gives; otherwise its values.</param>
/// <param name="Failure">What went wrong when the code ran last; null where nothing did.</param>
public sealed record PythonCell(Worksheet Sheet, CellRef Cell, string Code, bool AsObject, string? Failure);
