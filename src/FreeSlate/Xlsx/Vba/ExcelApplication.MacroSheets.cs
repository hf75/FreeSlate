using FreeSlate.Vba;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// Macros of Excel 4: they stand on macro sheets, a name of the workbook says where one begins, and who runs a macro by its name runs them as well. What a macro says and does is in Excel4/MacroSheetRun.
public sealed partial class ExcelApplication
{
    /// <summary>
    /// Whether macros of macro sheets (Excel 4) may run where the macros of their workbook may. Files of strangers have been using them until today, and few others: a program that knows its workbooks to have none turns them off.
    /// </summary>
    public bool RunsMacroSheets
    {
        get => runsMacroSheets;
        set
        {
            if (runsMacroSheets == value)
                return;
            runsMacroSheets = value;
            FunctionsChanged();
        }
    }

    bool runsMacroSheets = true;

    /// <summary>The cells SCENARIO.CELLS named for the scenarios of a sheet, and the scenario a command showed last.</summary>
    internal Dictionary<Worksheet, RangeRef> ScenarioCells { get; } = [];

    internal Dictionary<Worksheet, string> ShownScenarios { get; } = [];

    /// <summary>How many cells a run of macro sheets may work out, after which it ends with an <see cref="OperationCanceledException"/>; 0 for as many as it wants. At first ten million.</summary>
    public long MacroSheetStepLimit { get; set; } = 10_000_000;

    /// <summary>The macros of macro sheets that run.</summary>
    MacroSheetRun? sheetRun;

    /// <summary>What stops the macros that run, as whoever ran the first gave it.</summary>
    CancellationToken stops;

    /// <summary>Whether a formula calls a function: what it runs changes nothing.</summary>
    internal bool IsCalculatingMacro => calling != null;

    /// <summary>
    /// Where a macro of a macro sheet begins: its name in the workbook ("Report"), one of a macro sheet ("Macro1!Report"), or its cell ("Macro1!R1C1", "Macro1!$A$1"). Null where nothing of the kind is on a macro sheet.
    /// </summary>
    internal (Worksheet Sheet, CellRef Cell)? MacroSheetCell(Workbook book, Worksheet? from, string name)
    {
        if (!book.Sheets.Any(static s => s.Kind == SheetKind.Macro))
            return null;
        var sheet = from is { Kind: SheetKind.Macro } && from.Workbook == book ? from : null;
        var own = name;
        if (name.LastIndexOf('!') is > 0 and var mark)
        {
            var holder = name[..mark].Trim('\'').Replace("''", "'", StringComparison.Ordinal);
            holder = holder[(holder.LastIndexOf(']') + 1)..];
            own = name[(mark + 1)..];
            // The workbook alone: [0]!Report.
            if (holder.Length > 0)
            {
                if (book.Sheets.FirstOrDefault(s => s.Name.Equals(holder, StringComparison.OrdinalIgnoreCase)) is not { Kind: SheetKind.Macro } named)
                    return null;
                sheet = named;
            }
        }
        var place = sheet ?? book.Sheets.First(static s => s.Kind == SheetKind.Macro);
        if (book.Names.Find(own, place) is { } defined)
            return Calculated(place, NameObject.RefersTo(defined)) is { IsReference: true, Reference: { Sheet.Kind: SheetKind.Macro } cells } ? (cells.Sheet, cells.Range.First) : null;
        if (sheet == null)
            return null;
        if (CellRef.TryParse(own.Replace("$", "", StringComparison.Ordinal), out var cell))
            return (sheet, cell);
        try
        {
            // By numbers in the letters of the user's language (measured: a German Excel knows no "Macro1!R1C1").
            return FormulaParser.TryParse(sheet.AsTyped(own, 0, 0, ReferenceStyle.R1C1, Culture)[1..], 0, 0) is { Root: RefNode there } ? (sheet, there.Resolve(0, 0).First) : null;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>What TEXT.TO.COLUMNS split at the last time: whether marks beside each other are one, tabs, semicolons, commas, blanks, another character.</summary>
    internal bool[] SplitMarks { get; } = [false, true, false, false, false, false];

    /// <summary>The polygon CREATE.OBJECT has just made, which EXTEND.POLYGON goes on with.</summary>
    internal SheetDrawing? StartedPolygon { get; set; }

    /// <summary>Cells a macro of Excel 4 names in a text: "R1C1", "R[1]C:R[3]C[2]" from a cell on, "Sheet1!R1C1", "!R1C1", a name; null for others.</summary>
    /// <param name="text">The text.</param>
    /// <param name="from">The cell others are counted from; the active one where none is given.</param>
    /// <param name="letters">The language of the letters; the user's where none is given.</param>
    internal RangeObject? MacroSheetCells(string text, RangeObject? from = null, Culture? letters = null)
    {
        var sheet = from?.Sheet ?? ActiveSheet;
        if (sheet is not { HasCells: true } && !text.Contains('!'))
            return null;
        var own = text.TrimStart('=').TrimStart('!');
        sheet ??= active?.Sheets.FirstOrDefault(s => s.HasCells);
        if (sheet == null)
            return null;
        var at = from?.Area.First ?? sheet.ActiveCell;
        try
        {
            // The letters are those of the user's language, and no others (measured: a German Excel knows no "R1C6").
            return FormulaParser.TryParse(sheet.AsTyped(own, at.Row, at.Column, ReferenceStyle.R1C1, letters ?? Culture)[1..], at.Row, at.Column) is { Root: RefNode or NameNode or ParenNode or BinaryNode { Op: BinaryOp.Union or BinaryOp.Intersect } } parsed
                && Refer(parsed, at, sheet) is { IsReference: true } value ? CellsOf(value.Reference) : null;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>What a formula gives in a cell, cells as a reference to them, with all calculated that waited for it.</summary>
    internal Value? Refer(ParsedFormula formula, CellRef at, Worksheet sheet)
    {
        if (calling == null)
            Settle(sheet.Workbook);
        return sheet.Workbook.Calculator.Refer(formula, at, sheet);
    }

    /// <summary>Whether a workbook has macros of Excel 4: sheets of them, or names that ask with their functions (GET.CELL).</summary>
    static bool HasMacroSheets(Workbook book) => book.Sheets.Any(static s => s.Kind == SheetKind.Macro) || book.Names.Any(static n => MacroSheetRun.AsksIn(n.Formula));

    /// <summary>What a macro's name means that stands on a macro sheet; null for one of a module.</summary>
    (Workbook Book, (Worksheet Sheet, CellRef Cell) Start)? MacroSheetOf(string macro, Workbook? from)
    {
        if (!RunsMacroSheets)
            return null;
        var name = macro.Trim().TrimStart('=');
        var book = from ?? active;
        var mark = name.LastIndexOf('!');
        if (mark > 0)
        {
            var holder = name[..mark].Trim('\'').Replace("''", "'", StringComparison.Ordinal);
            if (holder == "[0]" || opened.Exists(o => string.Equals(NameOf(o.Book), holder, StringComparison.OrdinalIgnoreCase)))
                (book, name) = (holder == "[0]" ? book : opened.Find(o => string.Equals(NameOf(o.Book), holder, StringComparison.OrdinalIgnoreCase))!.Book, name[(mark + 1)..]);
            else if (holder.IndexOf(']') is > 0 and var end && holder[0] == '[' && opened.Find(o => string.Equals(NameOf(o.Book), holder[1..end], StringComparison.OrdinalIgnoreCase)) is { } other)
                book = other.Book;
        }
        return book != null && MacroSheetCell(book, null, name) is { } start ? (book, start) : null;
    }

    /// <summary>Runs a macro a macro sheet names: one of a macro sheet, or a procedure of a module.</summary>
    internal async ValueTask<VbaValue> RunFromSheetAsync(Workbook book, string name, VbaValue[] arguments, CancellationToken token)
    {
        if (MacroSheetOf(name, book) is { } own)
            return await RunSheetAsync(own.Book, own.Start, name, arguments, token);
        var (owner, procedure) = MacroOf(name, book);
        return await RunAsync(owner, procedure, arguments, token);
    }

    /// <summary>Runs the macros of macro sheets that begin where names say that begin with Auto_Open (or Auto_Close): "Auto_Open", "Auto_Open_Second".</summary>
    async ValueTask RunSheetsAutoAsync(Workbook book, string name)
    {
        if (!RunsMacroSheets || !book.Sheets.Any(static s => s.Kind == SheetKind.Macro))
            return;
        foreach (var known in book.Names.Where(n => (n.IsBuiltIn ? n.Name[6..] : n.Name).StartsWith(name, StringComparison.OrdinalIgnoreCase)).ToList())
        {
            if (opened.Exists(o => o.Book == book) && MacroSheetCell(book, known.Sheet, known.Name) is { } start)
                await RunSheetAsync(book, start, known.Name, [], default);
        }
    }

    /// <summary>Runs a macro of a macro sheet, within the one that runs already if there is one: then what its names mean is known to both, and HALT ends both.</summary>
    async ValueTask<VbaValue> RunSheetAsync(Workbook book, (Worksheet Sheet, CellRef Cell) start, string name, VbaValue[] arguments, CancellationToken token, bool enables = false)
    {
        var known = Find(book);
        if (!RunsMacroSheets || !enables && !known.AllowsMacros)
            throw NoMacro(name);
        Allow(known, true);
        if (token.CanBeCanceled)
            stops = token;
        var outer = sheetRun;
        var run = outer ?? new MacroSheetRun(this, stops);
        Begin(name);
        sheetRun = run;
        try
        {
            // Macro sheets have one kind of number (measured: an Integer comes back as a Double).
            var result = await run.CallAsync(start.Sheet, start.Cell, [.. arguments.Select(static a => a.IsNumber && a.Kind != VbaKind.Double ? VbaValue.Double(a.ToDouble()) : a)]);
            // HALT ends the macros of modules as well that have called this one (measured: whoever ran the first gets the error).
            if (run.IsHalted && running > 1 && !IsQuitting)
                throw new RunFailed(new VbaException(FunctionFailed));
            return result;
        }
        catch (RunFailed failed) when (running == 1)
        {
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Throw(failed.InnerException!);
            throw;
        }
        finally
        {
            sheetRun = outer;
            if (outer == null && calling == null)
                run.Finish();
            Ended();
            if (IsQuitting && running == 0)
                await LeaveAsync();
        }
    }

    /// <summary>The path of a file as a macro says it, from the folder of the files on where it is not whole.</summary>
    internal string WholePath(string path) => FilePaths.Whole(path, _ => FilesNeeded().Start) ?? throw ExcelErrors.Failed($"{path} is no path.");

    /// <summary>The names of the files a pattern means ("C:\Data\*.xls"), in the order of their names.</summary>
    internal string[] FilesLike(string pattern)
    {
        var whole = WholePath(pattern);
        var end = whole.LastIndexOf('\\');
        var (folder, name) = (whole[..Math.Max(end, 0)], whole[(end + 1)..]);
        if (folder.Length == 2)
            folder += "\\";
        return [.. FilesNeeded().List(folder).Where(f => !f.IsFolder && System.IO.Enumeration.FileSystemName.MatchesSimpleExpression(name == "*.*" ? "*" : name, f.Name)).Select(f => f.Name).Order(StringComparer.OrdinalIgnoreCase).Take(256)];
    }

    /// <summary>The folders in a folder and the drives, as lists of old dialogs write them: "[..]", "[Data]", "[-c-]".</summary>
    internal string[] FoldersIn(string folder)
    {
        var files = FilesNeeded();
        var isRoot = folder.Length <= 3;
        return [.. isRoot ? [] : new[] { "[..]" }, .. files.List(isRoot ? folder[..2] + "\\" : folder).Where(f => f.IsFolder).Select(f => $"[{f.Name}]").Order(StringComparer.OrdinalIgnoreCase),
            .. files.Drives.Select(d => $"[-{char.ToLowerInvariant(d[0])}-]")];
    }

    /// <summary>The machine that shows the dialogs of a workbook's macro sheets: that of its project, or one without a program.</summary>
    internal VbaMachine DialogMachine(Workbook book) => Machine(book) ?? (dialogMachine ??= new VbaMachine(new VbaProject(), machineHost, book.Culture) { Fonts = book.Fonts });

    VbaMachine? dialogMachine;

    /// <summary>SAVE.AS with a format: the workbook under a name, of the kind the number says and not the ending.</summary>
    internal ValueTask<bool> SaveWithAsync(Workbook book, string path, int format, string? password) => SaveAsAsync(Find(book), path, format, password, null, Culture);

    internal void DeleteFile(string path) => FilesNeeded().Delete(path);

    /// <summary>WORKBOOK.INSERT: a sheet of a kind before the one in front.</summary>
    internal async ValueTask<Worksheet> InsertSheetAsync(Workbook book, SheetKind kind)
    {
        var front = book.ActiveSheet;
        var made = Make(book, kind, front, null);
        book.SelectSheets([made], made);
        await AddedAsync(made, front);
        return made;
    }

    // ---- Functions of macro sheets in cells

    /// <summary>The function a formula means that a macro sheet has: a name of the workbook, or of the sheet that stands before it, for a cell of a macro sheet.</summary>
    static FormulaFunction? SheetFunctionOf(ExcelApplication excel, Opened known, string name)
    {
        if (!known.AllowsMacros || !excel.RunsMacroSheets)
            return null;
        if (MacroSheetRun.Asks(name))
            return new FormulaFunction(excel, known, null!, null!) { Asked = name.ToUpperInvariant() };
        return excel.MacroSheetCell(known.Book, null, name) is { } start ? new FormulaFunction(excel, known, null!, null!) { Start = start, Named = name[(name.LastIndexOf('!') + 1)..] } : null;
    }

    sealed partial class FormulaFunction
    {
        /// <summary>The cell a function of a macro sheet begins with; null for one of a module.</summary>
        public (Worksheet Sheet, CellRef Cell)? Start { get; init; }

        /// <summary>The name of a function of macro sheets that asks for something (GET.CELL), which names of a workbook may use; null for others.</summary>
        public string? Asked { get; init; }

        /// <summary>The name formulas call it by.</summary>
        public string? Named { get; init; }

        /// <summary>Whether it is none of a module's.</summary>
        public bool IsOfSheet => Start != null || Asked != null;

        /// <summary>Runs the function of a macro sheet for a cell. It may ask for what it likes and change nothing; an error of it is #VALUE!.</summary>
        Value CallSheet(ref Args args)
        {
            if (args.Count > 255)
                return Value.BadValue;
            var e = args.E;
            // Entered on a macro sheet, a call of a macro waits for the macro it stands in (measured).
            if (Start != null && e.Sheet.Kind == SheetKind.Macro)
            {
                e.Unknown = true;
                return e.NotAvailable(Named!);
            }
            var given = new VbaValue[args.Count];
            for (var i = 0; i < given.Length; i++)
                given[i] = Given(args[i], e);
            var (before, run) = (excel.calling, excel.sheetRun);
            var call = excel.evaluating && !e.Calc.IsWorking && excel.ActiveSheet is { HasCells: true } front ? new FormulaCall(front, new RangeRef(front.ActiveCell)) : new FormulaCall(e.Sheet, e.Range);
            excel.calling = call;
            try
            {
                var own = excel.sheetRun = new MacroSheetRun(excel, default);
                var task = Start is { } start ? own.CallAsync(start.Sheet, start.Cell, given) : own.AskAsync(e.Sheet, e.Row, e.Column, Asked!, given);
                // No formula can wait for what the host answers later.
                return task.IsCompleted ? Of(task.GetAwaiter().GetResult(), e, 0) : Value.BadValue;
            }
            catch (VbaException error)
            {
                excel.failures++;
                return error.Number == VbaErrors.NoSuchAction ? Unknown(e, Value.BadValue) : Value.BadValue;
            }
            catch (Exception e2) when (e2 is ProgramEnded or RunFailed or InvalidOperationException or OperationCanceledException)
            {
                excel.failures++;
                return Value.BadValue;
            }
            finally
            {
                (excel.calling, excel.sheetRun) = (before, run);
                Mark(e, call.IsVolatile);
            }
        }
    }
}
