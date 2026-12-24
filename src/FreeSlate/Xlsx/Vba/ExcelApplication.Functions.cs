using FreeSlate.Vba;
using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Syntax;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// Functions of modules in formulas: =Tax(A1, 0.19), once the macros of their workbook may run. All that is said here of what they are given and what becomes of their results was measured (questions
// vbaexcel1/11, 15, 16 and 17).
public sealed partial class ExcelApplication
{
    /// <summary>What is left in Err when a function a formula called ended with an error nobody handled.</summary>
    const int FunctionFailed = 40040;

    /// <summary>The functions the formulas of one workbook can call.</summary>
    sealed class FormulaFunctions(ExcelApplication excel, Opened known) : IFormulaFunctions
    {
        readonly Dictionary<string, (Call? Call, FormulaFunction? Function)> found = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Whether a formula has named one: each change of cells is calculated at once from then on, for the functions may tell when they are called.</summary>
        public bool AreCalled { get; private set; }

        public bool KnowsAll => known.AllowsMacros && known.Book.Macros != null;

        public Call? Find(string name)
        {
            var call = Known(name).Call;
            AreCalled |= call != null;
            return call;
        }

        (Call? Call, FormulaFunction? Function) Known(string name)
        {
            if (found.TryGetValue(name, out var there))
                return there;
            var function = excel.FunctionOf(known, name) ?? SheetFunctionOf(excel, known, name);
            // A function whose name reads as a cell's (AB12) is not called: the formula means what stands there, and gives #REF! (measured).
            return found[name] = (function == null ? null : CellRef.TryParse(name, out _) ? static (ref _) => Value.Fail(CellError.Reference) : function.Call, function);
        }

        public string? Spelled(string name)
        {
            if (Known(name).Function is not { } function)
                return null;
            var own = name[(name.LastIndexOf('!') + 1)..];
            // A macro of a macro sheet belongs to the workbook, whatever sheet stands before it (measured: Mac!Twice(6) is Book!Twice(6)).
            if (function is { Start: not null, Named: { } named } && own.Length < name.Length && !name.Contains('['))
                return known.Book.Names.Find(named, null) == null ? null : "[0]!" + named;
            return name[..^own.Length] + (own.Contains('.') && !function.IsOfSheet ? function.Module + "." : "") + function.Name;
        }

        public string? AddInWith(string name) =>
            excel.opened.Exists(static o => o.IsAddIn) && !name.Contains('!') && Functions.Find(name) == null && Known(name).Function is { } function && function.Owner is { IsAddIn: true } owner && owner != known ? PathOf(owner) : null;

        public bool IsAddIn(string path) => excel.OpenedAs(path, known.Book) is { IsAddIn: true };

        string PathOf(Opened owner) => owner.Book.FileName ?? excel.NameOf(owner.Book);

        public void Forget()
        {
            found.Clear();
            AreCalled = false;
        }

        public void Look() => excel.LookAtCode();
    }

    /// <summary>The functions formulas know are others: macros may run now or no longer, a workbook was opened or closed, code changed.</summary>
    void FunctionsChanged(bool code = false)
    {
        foreach (var known in opened)
        {
            var called = known.Functions!.AreCalled;
            known.Functions.Forget();
            known.Book.Calculator.Renew(code && called);
        }
    }

    /// <summary>Where the text of a module changed since the functions were looked up, they are looked up again, and what calls any is calculated anew.</summary>
    void LookAtCode()
    {
        var changed = false;
        foreach (var known in opened)
        {
            if (known is not { AllowsMacros: true, Machine: { IsRunning: false, IsCurrent: false } })
                continue;
            MachineOf(known);
            changed = true;
        }
        if (changed)
            FunctionsChanged(code: true);
    }

    /// <summary>
    /// The function a formula means. By its name alone: a function of the workbook's own standard modules, a private one too, and a Sub, which gives 0; one two modules have in public is none, and needs
    /// its module's name before it (Module2.Rate). Functions of sheets and of the workbook need that always, and give 0. Then the public functions of add-ins. Those of other workbooks stand behind
    /// their file's name: 'Tools.xlsm'!Rate.
    /// </summary>
    FormulaFunction? FunctionOf(Opened from, string name)
    {
        var mark = name.LastIndexOf('!');
        if (mark >= 0)
            return OwnerOf(from, name[..mark]) is { } owner ? FunctionOf(owner, name[(mark + 1)..], isOwn: owner == from) : null;
        if (FunctionOf(from, name, isOwn: true) is { } own)
            return own;
        foreach (var other in opened)
        {
            if (other != from && other.IsAddIn && FunctionOf(other, name, isOwn: false) is { } added)
                return added;
        }
        return null;
    }

    /// <summary>The workbook that stands before a function: by its number among the links ([0] is the own), or by its name.</summary>
    Opened? OwnerOf(Opened from, string holder)
    {
        if (holder is "[0]")
            return from;
        if (holder is ['[', .. var number, ']'])
            return from.Book.Links.Book(number) is { } link ? OpenedAs(from.Book.PathOf(link), from.Book) : null;
        var name = holder.Trim('\'').Replace("''", "'", StringComparison.Ordinal);
        return opened.Find(o => string.Equals(NameOf(o.Book), name, StringComparison.OrdinalIgnoreCase));
    }

    FormulaFunction? FunctionOf(Opened known, string name, bool isOwn)
    {
        if (!known.AllowsMacros || MachineOf(known) is not { } machine)
            return null;
        var dot = name.IndexOf('.');
        var (module, wanted) = dot < 0 ? (null, name) : (name[..dot], name[(dot + 1)..]);
        Procedure? shown = null, hidden = null;
        var (several, many) = (false, false);
        foreach (var owner in machine.Program.Modules)
        {
            if (module == null ? !owner.IsStandard : owner.IsClass || !owner.Name.Equals(module, StringComparison.OrdinalIgnoreCase))
                continue;
            if (owner.Names.GetValueOrDefault(wanted) is not ProcedureGroup { Call: { } procedure })
                continue;
            if (procedure.Access != Access.Private)
                (shown, several) = (procedure, shown != null);
            else
                (hidden, many) = (procedure, hidden != null);
        }
        var found = shown != null ? several ? null : shown : isOwn && !many ? hidden : null;
        return found == null ? null : new FormulaFunction(this, known, machine, found);
    }

    // ---- Calls

    /// <summary>A call of a function by a formula, while it runs.</summary>
    sealed class FormulaCall(Worksheet sheet, RangeRef cells)
    {
        /// <summary>The sheet of the formula.</summary>
        public Worksheet Sheet => sheet;

        /// <summary>Its cell; all of them for an array formula.</summary>
        public RangeRef Cells => cells;

        /// <summary>Whether the function wants to be calculated every time.</summary>
        public bool IsVolatile { get; set; }
    }

    /// <summary>The call that runs, the innermost; null where no formula has called a function.</summary>
    FormulaCall? calling;

    /// <summary>Whether a formula is calculated that stands in no cell (Application.Evaluate): functions take the active cell for theirs.</summary>
    bool evaluating;

    /// <summary>How many calls ended with an error nobody handled.</summary>
    int failures;

    /// <summary>Application.Volatile: the function that runs is calculated every time, or no longer. Without effect in a macro no formula called.</summary>
    internal void SetVolatile(bool isVolatile) => calling?.IsVolatile = isVolatile;

    /// <summary>What Application.Caller is worth now.</summary>
    internal VbaValue CallerNow => calling is { } call ? new RangeObject(call.Sheet, call.Cells) : Caller;

    /// <summary>Application.ThisCell: the first cell of the formula that called the function.</summary>
    internal RangeObject ThisCell => calling is { } call ? new RangeObject(call.Sheet, new RangeRef(call.Cells.First)) : throw ExcelErrors.ObjectFailed("ThisCell", "Application");

    /// <summary>A function of a module as formulas call it.</summary>
    sealed partial class FormulaFunction(ExcelApplication excel, Opened owner, VbaMachine machine, Procedure procedure)
    {
        /// <summary>The workbook whose function it is.</summary>
        public Opened Owner => owner;

        /// <summary>The name its module gives it.</summary>
        public string Name => Asked ?? Named ?? procedure.Name;

        /// <summary>The name of its module.</summary>
        public string Module => Start?.Sheet.Name ?? (Asked != null ? "" : procedure.Module.Name);

        public Value Call(ref Args args)
        {
            if (Start != null || Asked != null)
                return CallSheet(ref args);
            var parameters = procedure.Parameters;
            if (args.Count > parameters.Length && !procedure.HasParamArray)
                return Value.BadValue;
            VbaValue[] given = parameters.Length == 0 ? [] : new VbaValue[parameters.Length];
            for (var i = 0; i < given.Length; i++)
            {
                var parameter = parameters[i];
                if (parameter.IsParamArray)
                {
                    var more = new VbaValue[Math.Max(0, args.Count - i)];
                    for (var j = 0; j < more.Length; j++)
                        more[j] = Given(args[i + j], args.E);
                    given[i] = VbaValue.Array(VbaArray.Of(more));
                }
                else if (args.Has(i))
                {
                    if (Fit(args[i], parameter.Type, args.E, out given[i]) is { } failure)
                        return Value.Fail(failure);
                }
                else if (parameter.IsOptional)
                    given[i] = parameter.Omitted;
                else if (i < args.Count && parameter.Type.IsVariant)
                    given[i] = VbaValue.Missing;
                else
                    return Value.BadValue;
            }
            return Run(args.E, given);
        }

        /// <summary>
        /// Runs the function. An error nobody handled gives #VALUE! and is told by nobody: what is left of it is the number 40040 in Err. One of a member that is not done here says nothing about what Excel's
        /// function gives: the cell keeps the value its file has for it, as with a function the engine cannot calculate.
        /// </summary>
        Value Run(Evaluator e, VbaValue[] given)
        {
            var (before, guard) = (excel.calling, machine.Guard);
            var call = excel.evaluating && !e.Calc.IsWorking && excel.ActiveSheet is { HasCells: true } front ? new FormulaCall(front, new RangeRef(front.ActiveCell)) : new FormulaCall(e.Sheet, e.Range);
            (excel.calling, machine.Guard) = (call, FormulaGuard.Instance);
            try
            {
                var result = machine.Call(procedure, given);
                // What a sheet's or the workbook's own function gives does not reach the formula, nor does a Sub give anything.
                return procedure.IsFunction && !procedure.Module.IsDocument ? Of(result, e, 0) : Value.Zero;
            }
            catch (VbaException error)
            {
                Failed();
                return error.Number == VbaErrors.NoSuchAction ? Unknown(e, Value.BadValue) : Value.BadValue;
            }
            catch (VbaCompileException)
            {
                Failed();
                return Unknown(e, Value.BadName);
            }
            catch (Exception e2) when (e2 is ProgramEnded or RunFailed or InvalidOperationException)
            {
                // It said End, or a macro it ran by Application.Run failed, or it asks for what the host answers later: no formula can wait.
                Failed();
                return Value.BadValue;
            }
            finally
            {
                (excel.calling, machine.Guard) = (before, guard);
                Mark(e, call.IsVolatile);
            }
        }

        void Failed()
        {
            excel.failures++;
            machine.Error.Take(new VbaException(FunctionFailed), machine.Project.Name);
        }

        /// <summary>The function cannot be calculated here: the cell keeps its value, and has another where there is none.</summary>
        static Value Unknown(Evaluator e, Value instead) =>
            e.Sheet.Cells.TryGet(e.Row, e.Column, out var cell) && cell.Kind != ValueKind.Empty ? e.NotAvailable("a macro's function") : instead;

        /// <summary>Whether the cell is calculated every time is decided by its last calculation, by any of the functions its formula called.</summary>
        static void Mark(Evaluator e, bool isVolatile)
        {
            var restless = e.Calc.Restless;
            var cell = (e.Sheet, Grid.Key(e.Row, e.Column));
            if (!e.CallsMacro && restless.Count > 0 && !isVolatile)
                restless.Remove(cell);
            e.CallsMacro = true;
            if (isVolatile)
                restless.Add(cell);
        }

        // ---- What it is given

        /// <summary>An argument as a Variant: cells as a Range, several values as an array that counts from 1, of one row with one dimension.</summary>
        static VbaValue Given(in Value value, Evaluator e)
        {
            switch (value.Kind)
            {
                case Kind.Missing:
                    return VbaValue.Missing;
                case Kind.Reference:
                    return CellsOf(value.Reference) is { } cells ? cells : VbaValue.Error(2015);
                case Kind.Array:
                    var array = e.Read(value.Array);
                    if (array.Count > VbaLargest)
                        return VbaValue.Error(2036);
                    if (array.Rows == 1)
                    {
                        var row = new VbaArray(VbaKind.Variant, (1, array.Columns));
                        for (var c = 0; c < array.Columns; c++)
                            row[c + 1] = CellValues.Of(array[0, c].ToCell());
                        return row;
                    }
                    var values = new VbaArray(VbaKind.Variant, (1, array.Rows), (1, array.Columns));
                    for (var r = 0; r < array.Rows; r++)
                    {
                        for (var c = 0; c < array.Columns; c++)
                            values[r + 1, c + 1] = CellValues.Of(array[r, c].ToCell());
                    }
                    return values;
                case Kind.Lambda:
                    return VbaValue.Error(2015);
                default:
                    return CellValues.Of(value.ToCell());
            }
        }

        /// <summary>How many values an array may have that is handed over: whole columns of several sheets do not fit into memory.</summary>
        const long VbaLargest = 1L << 24;

        /// <summary>
        /// An argument for a parameter with a type: a cell gives its value where one value is wanted, and nothing but cells is a Range or an object. What does not fit is #VALUE!, a number beyond the
        /// type's #NUM!. A logical value and a text become each other in English, whatever the language is.
        /// </summary>
        /// <returns>The error the formula gives; null where it fits.</returns>
        CellError? Fit(Value value, DataType type, Evaluator e, out VbaValue given)
        {
            given = default;
            if (type.IsVariant)
            {
                given = Given(value, e);
                return null;
            }
            if (type.IsArray)
            {
                if (!value.IsArray || type.Element is not { IsVariant: true })
                    return CellError.Value;
                given = Given(value, e);
                return null;
            }
            if (type.IsObject)
            {
                if (!value.IsReference || CellsOf(value.Reference) is not { } cells || !VbaType.Fits(cells, type))
                    return CellError.Value;
                given = cells;
                return null;
            }
            if (value.IsReference)
            {
                if (!value.Reference.IsSingleCell)
                    return CellError.Value;
                value = e.Calc.Read(value.Reference.Sheet, value.Reference.Range.Row, value.Reference.Range.Column);
            }
            if (value.Kind > Kind.Logical || type.IsRecord)
                return CellError.Value;
            if (value.IsNumber && type.Kind == VbaKind.Double)
            {
                given = value.Number;
                return null;
            }
            if (value.IsLogical && type.Kind == VbaKind.String)
            {
                given = value.Logical ? "True" : "False";
                return null;
            }
            if (value.IsText && type.Kind == VbaKind.Boolean)
            {
                if (!bool.TryParse(value.Text, out var flag))
                    return CellError.Value;
                given = flag;
                return null;
            }
            try
            {
                given = machine.Region.Convert(CellValues.Of(value.ToCell()), type.Kind);
                return null;
            }
            catch (VbaException error)
            {
                // A number beyond the last day is too large as well (measured: 3000000 for a Date).
                return error.Number == VbaErrors.Overflow || type.Kind == VbaKind.Date && value.IsNumber ? CellError.Number : CellError.Value;
            }
        }

        // ---- What it gives

        /// <summary>
        /// The result as the formula goes on with it: cells as a reference to them, an array as values, a list of one dimension as a row, other objects as what they are worth. Nothing at all is 0.
        /// </summary>
        Value Of(VbaValue value, Evaluator e, int depth)
        {
            switch (value.Kind)
            {
                case VbaKind.Empty or VbaKind.Null:
                    return Value.Zero;
                case VbaKind.String:
                    var text = value.ToText();
                    return text.Length <= Operators.LongestText ? Value.Of(text) : Value.BadValue;
                case VbaKind.Boolean:
                    return Value.Of(value.ToBoolean());
                case VbaKind.Error:
                    return Value.Fail(CellValues.ErrorOf(value.ErrorNumber));
                case VbaKind.Array:
                    return Many(value.AsArray!, e);
                case VbaKind.Record:
                    return Value.BadValue;
                case VbaKind.Object:
                    if (value.AsObject is RangeObject cells)
                        return Cells(cells, e);
                    if (value.AsObject is not { } held || held.Type.Default == null || depth > 8)
                        return Value.BadValue;
                    VbaValue worth;
                    try
                    {
                        worth = held.GetDefault();
                    }
                    catch (VbaException)
                    {
                        // It is worth something only with an argument: a Collection. Nobody is told (measured).
                        return Value.BadValue;
                    }
                    return Of(worth, e, depth + 1);
                default:
                    var number = value.ToDouble();
                    // Numbers too small for the usual form are 0 in cells.
                    return double.IsSubnormal(number) ? Value.Zero : Value.Of(number);
            }
        }

        /// <summary>Cells of the formula's workbook as they are, those of another as their values.</summary>
        Value Cells(RangeObject cells, Evaluator e)
        {
            if (cells.Book == e.Book)
            {
                Reference? next = null;
                for (var i = cells.Areas.Count - 1; i >= 0; i--)
                    next = new Reference(cells.Sheet, cells.Areas[i], null, next);
                return Value.Of(next!);
            }
            if (cells.Areas.Count > 1)
                return Value.BadValue;
            excel.Settle(cells.Sheet, cells.Area);
            if (cells.Area.IsSingleCell)
                return Value.From(cells.Sheet[cells.Area.Row, cells.Area.Column]);
            var used = cells.Sheet.UsedRange is { } all && all.Intersect(cells.Area) is { } held ? held : (RangeRef?)null;
            var (rows, columns) = used is { } some ? (some.LastRow - cells.Area.Row + 1, some.LastColumn - cells.Area.Column + 1) : (0, 0);
            if ((long)rows * columns > ArrayValue.Largest)
                return Value.BadNumber;
            var array = new ArrayValue(cells.Area.Rows, cells.Area.Columns, rows, columns, default);
            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < columns; c++)
                    array[r, c] = Value.From(cells.Sheet[cells.Area.Row + r, cells.Area.Column + c]);
            }
            return Value.Of(array);
        }

        /// <summary>An array: one that was never given a size, one with Null among its values and one of three dimensions are #VALUE! as a whole. Lists in a list are its rows.</summary>
        Value Many(VbaArray values, Evaluator e)
        {
            if (values.Rank is 0 or > 2 || values.Length == 0 || values.Length > ArrayValue.Largest)
                return Value.BadValue;
            ArrayValue array;
            if (values.Rank == 2)
            {
                array = new ArrayValue(values.Upper() - values.Lower() + 1, values.Upper(1) - values.Lower(1) + 1);
                for (var r = 0; r < array.Rows; r++)
                {
                    for (var c = 0; c < array.Columns; c++)
                    {
                        if (!One(values[values.Lower() + r, values.Lower(1) + c], e, out array.Held[r * array.Columns + c]))
                            return Value.BadValue;
                    }
                }
                return Value.Of(array);
            }
            if (values.ElementAt(0).AsArray is { Rank: 1 } first)
            {
                array = new ArrayValue(values.Length, Math.Max(1, first.Length));
                for (var r = 0; r < array.Rows; r++)
                {
                    if (values.ElementAt(r).AsArray is not { Rank: 1 } line || line.Length != first.Length)
                        return Value.BadValue;
                    for (var c = 0; c < array.Columns; c++)
                    {
                        if (!One(line.ElementAt(c), e, out array.Held[r * array.Columns + c]))
                            return Value.BadValue;
                    }
                }
                return Value.Of(array);
            }
            array = new ArrayValue(1, values.Length);
            for (var c = 0; c < values.Length; c++)
            {
                if (!One(values.ElementAt(c), e, out array.Held[c]))
                    return Value.BadValue;
            }
            return Value.Of(array);
        }

        /// <summary>A value among others; false for Null, which spoils them all.</summary>
        bool One(VbaValue value, Evaluator e, out Value item)
        {
            item = value.Kind is VbaKind.Array ? Value.BadValue : Of(value, e, 0);
            if (item.IsReference)
                item = item.Reference.IsSingleCell ? e.Calc.Read(item.Reference.Sheet, item.Reference.Range.Row, item.Reference.Range.Column) : Value.BadValue;
            else if (item.IsArray)
                item = item.Array.First;
            return value.Kind != VbaKind.Null;
        }
    }
}
