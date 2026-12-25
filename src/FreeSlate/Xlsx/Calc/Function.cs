using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

/// <summary>What is special about a worksheet function, measured from how Excel treats it in formulas of the older kind.</summary>
[Flags]
enum FunctionFlags : ushort
{
    None = 0,

    /// <summary>
    /// The result may be a reference (INDEX, OFFSET, INDIRECT, IF, CHOOSE): where one value is asked for, it is cut
    /// to one the way a range is.
    /// </summary>
    Reference = 1,

    /// <summary>The result may be several values (MMULT, TRANSPOSE, FILTER): where one value is asked for, it is cut to one the way an array constant is.</summary>
    Array = 2,

    /// <summary>The result is cut to one value even where a function takes ranges (ROW, COLUMN, IFERROR): Excel writes SUM(@ROW(A1:A3)).</summary>
    Single = 4,

    /// <summary>
    /// Standing where a reference is taken, the function is calculated the way the function around it is: its own
    /// arguments are cut to one value or not as that one's would be (OFFSET, INDIRECT, IF, CHOOSE, INDEX, XLOOKUP).
    /// </summary>
    Transparent = 8,

    /// <summary>The result may differ with every calculation (NOW, RAND, OFFSET).</summary>
    Volatile = 16,

    /// <summary>The function takes error values as arguments (ISERROR, TYPE); every other function answers an error among its single values with that error.</summary>
    TakesErrors = 32,

    /// <summary>Given several values at once, the function's results stay the references they are (OFFSET, INDIRECT).</summary>
    KeepsReferences = 64,

    /// <summary>The function is one of this engine's own making or the host's, not one Excel has.</summary>
    Foreign = 128,

    /// <summary>
    /// The function gives cells (INDEX, XLOOKUP, TAKE, DROP): where it stands for a reference in an array formula, an
    /// argument that is one value by its nature is taken by the cell's place and not worked on item by item.
    /// </summary>
    Placing = 256,

    /// <summary>
    /// One of the functions that came as an add-in once (the Analysis ToolPak: EDATE, QUOTIENT, the engineering and
    /// bond functions), which are strict with what they are given: an argument they need left empty is #N/A, a logical
    /// value is #VALUE!, and so is a range of several cells.
    /// </summary>
    AddIn = 512,

    /// <summary>A cell given for an argument stays the cell, though the function takes values there too (GETPIVOTDATA, whose cell says which pivot table is meant).</summary>
    TakesCells = 1024,

    /// <summary>The function asks a cube: the result is another when the cube's tables or measures change (CUBEVALUE).</summary>
    Cube = 4096,

    /// <summary>
    /// The function looks at rich values or passes them on (TYPE, INDEX, SORT, FIELDVALUE); to every other an entity,
    /// a picture or a link is #VALUE!, given alone, in a range or in an array.
    /// </summary>
    TakesRich = 2048,

    /// <summary>
    /// The function says itself what nothing given for an array means to it, an argument left empty or an empty value:
    /// one empty item to SORT, what is done where it is left out to GROUPBY; to every other it is no array, #VALUE!.
    /// </summary>
    TakesNothing = 8192,
}

/// <summary>A worksheet function calculated from its arguments' values.</summary>
delegate Value Call(ref Args arguments);

/// <summary>
/// A worksheet function that decides itself which of its arguments are calculated and how (IF calculates one of two):
/// it is given the arguments as they are written, the state the formula is calculated in at this place, and whether
/// its result will be cut to one value.
/// </summary>
delegate Value Form(Evaluator evaluator, FunctionNode node, State state, bool single);

/// <summary>
/// A worksheet function: its name, how many arguments it takes and how each is treated, and the code that calculates
/// it (none for a function the engine knows of and cannot calculate yet: a cell with such a formula keeps the value
/// the file gives it).
/// </summary>
sealed class Function
{
    public Function(string name, int least, int most, string classes, FunctionFlags flags)
    {
        Name = name;
        Least = least;
        Most = most;
        Flags = flags;
        var plus = classes.IndexOf('+');
        (head, tail) = plus < 0 ? (classes, "") : (classes[..plus], classes[(plus + 1)..]);
    }

    public readonly string Name;
    public readonly int Least, Most;
    public FunctionFlags Flags;
    readonly string head, tail;

    public Call? Call;
    public Form? Form;

    /// <summary>The arguments' classes as they were measured: one letter for each, after a plus sign those that repeat.</summary>
    public string Classes => tail.Length > 0 ? head + "+" + tail : head;

    /// <summary>Whether the engine can calculate the function.</summary>
    public bool IsAvailable => Call != null || Form != null;

    public bool Is(FunctionFlags flag) => (Flags & flag) != 0;

    /// <summary>
    /// How an argument is treated, by its place counted from zero. What a class does with a range or an array
    /// constant written in its place depends on the state the formula is calculated in there (see <see cref="State"/>):
    /// <list type="bullet">
    /// <item>v: one value. A range is cut to the cell in the formula's row or column, or, where arrays are worked on, the function is calculated for each of its values.</item>
    /// <item>x: one value, but a range comes as the reference it is and the function says what it makes of it (the functions of the former Analysis ToolPak).</item>
    /// <item>R: anything as it is: a range, an array, a value.</item>
    /// <item>A: anything as it is, and what is written there is calculated as arrays are.</item>
    /// <item>a: like A, but a function that gives a reference is calculated the way the function around it is (what INDEX looks into).</item>
    /// <item>V: one value, cut to one wherever the function stands (the row number of INDEX); in an array formula for several cells worked on item by item, see <see cref="FunctionFlags.Placing"/>.</item>
    /// <item>T: a range is cut to one cell wherever the function stands, an array stays whole (the condition of IF).</item>
    /// <item>t: like T, but a range stays whole where arrays are worked on.</item>
    /// <item>w: like V, but whole where arrays are worked on: the function takes the array itself (the column numbers of VLOOKUP).</item>
    /// <item>B: a range as it is, an array constant cut to its first value.</item>
    /// <item>F, G: a reference.</item>
    /// </list>
    /// </summary>
    public char Class(int index) =>
        index < head.Length ? head[index] : tail.Length > 0 ? tail[(index - head.Length) % tail.Length] : head.Length > 0 ? head[^1] : 'v';

    public override string ToString() => Name;
}

/// <summary>The worksheet functions by name.</summary>
static partial class Functions
{
    static readonly Dictionary<string, Function> all;

    // After the fields of every file of the class have their values: the table of measured signatures is one of them.
    static Functions() => all = Build();

    static Dictionary<string, Function> Build()
    {
        var functions = new Dictionary<string, Function>(Measured.Length + 16, StringComparer.OrdinalIgnoreCase);
        foreach (var (name, least, most, classes, flags) in Measured)
            functions[name] = new Function(name, least, most, classes, flags);
        foreach (var (name, least, most, classes) in cubeFunctions.Concat(liveFunctions))
            functions[name] = new Function(name, least, most, classes, FunctionFlags.None);
        // Measured apart from the signatures, in array formulas for several cells.
        foreach (var name in (ReadOnlySpan<string>)["INDEX", "XLOOKUP", "TAKE", "DROP"])
            functions[name].Flags |= FunctionFlags.Placing;
        // Measured apart too: what INDEX looks into is an array to it, but not where a function gives it as a reference;
        // the same holds for what ROWS and COLUMNS count, where LOOKUP and XLOOKUP look and what SHEETS is given.
        // So it does for where XMATCH looks and what TAKE, DROP, CHOOSEROWS, CHOOSECOLS, VSTACK, HSTACK, TOCOL, TOROW,
        // TRIMRANGE and FILTER work on: Excel writes @VSTACK(OFFSET(E1,@{0;3},0,3,1)), but @SORT(OFFSET(E1,{0;3},0,3,1)).
        // The arguments GROUPBY and PIVOTBY gained after the signatures were measured take one value each where the
        // ones before them do (measured: PIVOTBY(…,{0,1}) for relative to gives two results).
        // How many arguments some functions take, measured apart (classes/counts01, the grouping questions, typed
        // formulas Excel takes): the signatures were measured before GROUPBY and PIVOTBY had all of theirs, FILTER
        // takes two or three, MAP an array and a function, SHEET and SHEETS nothing as well.
        foreach (var (name, least, most) in (ReadOnlySpan<(string, int, int)>)[("FILTER", 2, 3), ("GROUPBY", 3, 8), ("PIVOTBY", 4, 11), ("MAP", 2, 253),
                     ("SHEET", 0, 1), ("SHEETS", 0, 1)])
        {
            var measured = functions[name];
            functions[name] = new Function(measured.Name, least, most, measured.Classes, measured.Flags);
        }
        foreach (var (name, classes) in (ReadOnlySpan<(string, string)>)[("INDEX", "aVVV"), ("ROWS", "a"), ("COLUMNS", "a"), ("SHEETS", "a"), ("LOOKUP", "vaa"), ("XLOOKUP", "VaaRVV"),
                     ("XMATCH", "vavv"), ("TAKE", "aVV"), ("DROP", "aVV"), ("CHOOSEROWS", "a+T"), ("CHOOSECOLS", "a+T"), ("VSTACK", "+a"), ("HSTACK", "+a"),
                     ("TOCOL", "aVV"), ("TOROW", "aVV"), ("TRIMRANGE", "avv"), ("FILTER", "aAT+T"), ("GROUPBY", "AAAVVAAV"), ("PIVOTBY", "AAAAVVAVAAV")])
        {
            var measured = functions[name];
            functions[name] = new Function(measured.Name, measured.Least, measured.Most, classes, measured.Flags);
        }
        // The former add-in functions show in their arguments' class; a few others take ranges the same way and are none.
        foreach (var function in functions.Values)
        {
            var classes = function.Classes;
            if (classes.Contains('x') && classes[0] != 'F' && function.Name is not ("N" or "T" or "MATCH" or "AGGREGATE" or "GETPIVOTDATA"))
                function.Flags |= FunctionFlags.AddIn;
        }
        return functions;
    }

    static bool registered;
    static readonly object gate = new();

    /// <summary>
    /// Gives the functions their code, family by family, when the first is asked for: each family's file names its
    /// functions here by hand, so nothing is found by looking through the assembly (the engine is also built ahead of time).
    /// </summary>
    static void Register()
    {
        lock (gate)
        {
            if (registered)
                return;
            RegisterLogical();
            RegisterMath();
            RegisterLookup();
            RegisterText();
            RegisterTextFormats();
            RegisterInformation();
            RegisterDates();
            RegisterStatistics();
            RegisterArrays();
            RegisterFinancial();
            RegisterEngineering();
            RegisterDatabase();
            RegisterTrigonometry();
            RegisterRounding();
            RegisterCombinatorics();
            RegisterNumerals();
            RegisterMatrices();
            RegisterRandoms();
            RegisterDescriptive();
            RegisterRanks();
            RegisterRegression();
            RegisterSubtotals();
            RegisterDistributions();
            RegisterHypothesis();
            RegisterSpecial();
            RegisterDepreciation();
            RegisterSecurities();
            RegisterCalendar();
            RegisterTextParts();
            RegisterTextBytes();
            RegisterPatterns();
            RegisterWeb();
            RegisterMatching();
            RegisterSorting();
            RegisterReshaping();
            RegisterGrouping();
            RegisterComplex();
            RegisterBessel();
            RegisterUnits();
            RegisterFields();
            RegisterImages();
            RegisterSmoothing();
            RegisterClosed();
            RegisterLotus();
            RegisterCube();
            RegisterLive();
            registered = true;
        }
    }

    /// <summary>The function of a name as a formula writes it, with or without the prefixes files give newer functions; null for a name that is no function of Excel's.</summary>
    public static Function? Find(string name)
    {
        if (!registered)
            Register();
        if (all.TryGetValue(name, out var function))
            return function;
        var plain = Plain(name);
        return !ReferenceEquals(plain, name) && all.TryGetValue(plain, out function) ? function : null;
    }

    /// <summary>A function's name without the prefixes files write before the names of newer functions (_xlfn., _xlws.).</summary>
    public static string Plain(string name)
    {
        while (true)
        {
            if (name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) || name.StartsWith("_xlws.", StringComparison.OrdinalIgnoreCase))
                name = name[6..];
            else
                return name;
        }
    }

    /// <summary>All functions the engine knows of.</summary>
    public static IEnumerable<Function> All
    {
        get
        {
            if (!registered)
                Register();
            return all.Values;
        }
    }

    static Function Known(string name) =>
        all.TryGetValue(name, out var function) ? function : throw new InvalidOperationException($"{name} has no measured signature.");

    /// <summary>Gives a function the code that calculates it from its arguments' values.</summary>
    static void Set(string name, Call call, FunctionFlags flags = FunctionFlags.None)
    {
        var function = Known(name);
        function.Call = call;
        function.Flags |= flags;
    }

    /// <summary>Gives a function the code that calculates it from its arguments as they are written.</summary>
    static void SetForm(string name, Form form, FunctionFlags flags = FunctionFlags.None)
    {
        var function = Known(name);
        function.Form = form;
        function.Flags |= flags;
    }

    /// <summary>Gives a function another name (the older and the newer name of the same calculation).</summary>
    static void Alias(string name, string of)
    {
        var (function, source) = (Known(name), Known(of));
        (function.Call, function.Form) = (source.Call, source.Form);
        function.Flags |= source.Flags & (FunctionFlags.TakesErrors | FunctionFlags.TakesRich | FunctionFlags.KeepsReferences);
    }
}

/// <summary>
/// The arguments of a function being calculated. Where an argument is one value, the function asks for it as what it
/// needs (a number, a text, a logical value) and the value is read as that the way Excel reads it ("5" is a number,
/// TRUE is 1); a value that cannot be read so makes the whole result that error, without the function having to look:
/// it goes on with a zero or an empty text and its result is thrown away.
/// </summary>
ref struct Args
{
    public Args(Evaluator evaluator, ReadOnlySpan<Value> values, Function? strict = null)
    {
        E = evaluator;
        this.values = values;
        this.strict = strict;
    }

    /// <summary>
    /// The function, where it was an add-in once: it refuses arguments the others take (<see cref="Evaluator.NotTaken"/>),
    /// and of several bad ones the one it reads first decides, not the one written first (measured: BIN2HEX(1/0,"a")
    /// is #VALUE!, EDATE(1/0,"a") #DIV/0!; tests/corpus/xlsx/questions/engineering/20-argument-order.txt).
    /// </summary>
    readonly Function? strict;

    /// <summary>The arguments read so far, a bit for each of the first 64.</summary>
    ulong read;

    /// <summary>Whether the function has looked at an argument.</summary>
    public readonly bool WasRead(int index) => index < 64 && (read >> index & 1) != 0;

    /// <summary>Notes that an argument is read; true where the function does not take it as it is.</summary>
    bool Refused(int index)
    {
        if (strict == null)
            return false;
        read |= 1UL << index;
        if (strict.Class(index) != 'x' || !E.NotTaken(values[index], index < strict.Least, out var failure))
            return false;
        Fail(failure, index);
        return true;
    }

    /// <summary>The calculation the function is part of: the cell it is calculated for, the workbook, the culture.</summary>
    public readonly Evaluator E;

    readonly ReadOnlySpan<Value> values;

    /// <summary>An argument could not be read as what the function asked for: the result is <see cref="Failure"/>.</summary>
    public bool Failed;

    /// <summary>The failure of the argument that comes first: Excel reads the arguments in their order, and the first that is no good decides.</summary>
    public Value Failure;

    /// <summary>The place of the argument that failed; beyond all arguments for a failure of the calculation itself.</summary>
    public int FailedAt;

    /// <summary>The number of arguments written, those left empty between two commas too.</summary>
    public readonly int Count => values.Length;

    /// <summary>An argument as it is: one value, or a reference or array where the function takes those.</summary>
    public ref readonly Value this[int index]
    {
        get
        {
            read |= 1UL << index;
            return ref values[index];
        }
    }

    /// <summary>
    /// An argument as the array of its items (see <see cref="Evaluator.ToItems"/>); false, and the arguments failed at
    /// its place, where it is none.
    /// </summary>
    public bool Items(int index, out ArrayValue array)
    {
        if (E.ToItems(this[index], out array, out var failure))
            return true;
        Fail(failure, index);
        return false;
    }

    /// <summary>Whether an argument was written and not left empty.</summary>
    public readonly bool Has(int index) => index < values.Length && values[index].Kind != Kind.Missing;

    /// <summary>Whether the argument is one of the last that may be left out and was: its default applies.</summary>
    public readonly bool Absent(int index) => index >= values.Length;

    /// <summary>Makes the result an error; the first failure stays.</summary>
    public Value Fail(CellError error) => Fail(Value.Fail(error));

    public Value Fail(in Value failure)
    {
        if (!Failed)
            (Failed, Failure, FailedAt) = (true, failure, int.MaxValue);
        return Failure;
    }

    /// <summary>Notes that an argument could not be read: of several the one written first counts, and any of them before what the calculation finds wrong.</summary>
    public void Fail(in Value failure, int index)
    {
        if (!Failed || strict == null && index < FailedAt)
            (Failed, Failure, FailedAt) = (true, failure, index);
    }

    /// <summary>An argument as a number; an argument left empty between commas is 0.</summary>
    public double Number(int index)
    {
        if (index >= values.Length || Refused(index))
            return 0;
        if (E.ToNumber(values[index], out var number, out var failure))
            return number;
        Fail(failure, index);
        return 0;
    }

    /// <summary>An argument as a number, with the number it is where it was left out at the end.</summary>
    public double Number(int index, double otherwise) => index < values.Length ? Number(index) : otherwise;

    /// <summary>An argument as a whole number: what is behind the decimal point is cut off.</summary>
    public int Int(int index) => Evaluator.Whole(Number(index));

    public int Int(int index, int otherwise) => index < values.Length ? Int(index) : otherwise;

    /// <summary>
    /// An argument as a whole number the way Excel's older functions read one: the next lower whole number, a number
    /// just below a whole one being that one (<see cref="Arithmetic.Near"/>).
    /// </summary>
    public int Near(int index) => Evaluator.Whole(Arithmetic.Near(Number(index)));

    public int Near(int index, int otherwise) => index < values.Length ? Near(index) : otherwise;

    /// <summary>An argument as a text; an argument left empty between commas is the empty text.</summary>
    public string Text(int index)
    {
        if (index >= values.Length || Refused(index))
            return "";
        if (E.ToText(values[index], out var text, out var failure))
            return text;
        Fail(failure, index);
        return "";
    }

    public string Text(int index, string otherwise) => index < values.Length ? Text(index) : otherwise;

    /// <summary>An argument as a logical value; an argument left empty between commas is FALSE.</summary>
    public bool Bool(int index)
    {
        if (index >= values.Length)
            return false;
        if (E.ToLogical(values[index], out var logical, out var failure))
            return logical;
        Fail(failure, index);
        return false;
    }

    public bool Bool(int index, bool otherwise) => index < values.Length ? Bool(index) : otherwise;

    /// <summary>The arguments from one on, as they are.</summary>
    public readonly ReadOnlySpan<Value> From(int index) => index < values.Length ? values[index..] : default;
}
