using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

// The functions of macro sheets: those a macro goes on with, those that ask for something, those that give names and cells. The commands are beside them.
sealed partial class MacroSheetRun
{
    /// <summary>The arguments of a function: each is worked out once, when somebody asks for it.</summary>
    sealed class Arguments(MacroSheetRun run, Node[] nodes, VbaValue[]? known = null)
    {
        readonly VbaValue?[] values = new VbaValue?[nodes.Length];

        public int Count { get; } = known?.Length ?? Given(nodes);

        public bool Has(int index) => index < Count && (known != null ? !known[index].IsMissing : nodes[index] is not MissingNode);

        /// <summary>What an argument is, cells as cells; Missing for one left out.</summary>
        public async ValueTask<VbaValue> At(int index) => !Has(index) ? VbaValue.Missing : known != null ? known[index] : values[index] ??= await run.ValueAsync(nodes[index]);

        /// <summary>An argument as a value.</summary>
        public async ValueTask<VbaValue> Value(int index) => Has(index) ? Plain(await At(index)) : throw ExcelErrors.Invalid();

        public async ValueTask<string> Text(int index, string otherwise = "") => Has(index) ? (await Value(index)).ToText() : otherwise;

        public async ValueTask<double> Number(int index, double otherwise = 0) => Has(index) ? (await Value(index)).ToDouble() : otherwise;

        public async ValueTask<int> Whole(int index, int otherwise = 0) => Has(index) ? (await Value(index)).ToInt32() : otherwise;

        public async ValueTask<bool> Flag(int index, bool otherwise = false) => Has(index) ? (await Value(index)).ToBoolean() : otherwise;

        public async ValueTask<RangeObject> Cells(int index) => run.Cells(await At(index));

        /// <summary>The cells an argument names; those selected where it is left out.</summary>
        public async ValueTask<RangeObject> CellsOrSelection(int index) => Has(index) ? await Cells(index) : run.Selection();
    }

    static RangeObject First(RangeObject cells) => new(cells.Sheet, new RangeRef(cells.Area.First));

    RangeObject ActiveCell() => excel.ActiveSheet is { HasCells: true } sheet ? new RangeObject(sheet, new RangeRef(sheet.ActiveCell)) : throw ExcelErrors.Failed("There is no active cell.");

    /// <summary>The functions a name of a workbook may use as well: they ask for something and change nothing.</summary>
    static readonly HashSet<string> questions = new(("GET.CELL GET.DOCUMENT GET.WORKBOOK GET.WORKSPACE GET.WINDOW GET.NOTE GET.FORMULA GET.NAME GET.DEF NAMES DOCUMENTS WINDOWS FILES FILE.EXISTS DIRECTORY EVALUATE ACTIVE.CELL SELECTION CALLER REFTEXT TEXTREF DEREF ABSREF RELREF "
        + "GET.CHART.ITEM GET.PIVOT.TABLE GET.PIVOT.FIELD GET.PIVOT.ITEM GET.OBJECT GET.BAR GET.TOOL GET.TOOLBAR GET.LINK.INFO LINKS VIEW.GET SCENARIO.GET OPTIONS.LISTS.GET").Split(' '),
        StringComparer.OrdinalIgnoreCase);

    /// <summary>Whether a name is that of a function which names of a workbook may use: =GET.CELL(38, Sheet1!A1).</summary>
    public static bool Asks(string name) => questions.Contains(name);

    /// <summary>Whether a formula has one of these functions.</summary>
    public static bool AsksIn(string formula) => formula.Contains('(') && questions.Any(q => formula.IndexOf(q + "(", StringComparison.OrdinalIgnoreCase) is >= 0 and var at && (at == 0 || !char.IsLetterOrDigit(formula[at - 1]) && formula[at - 1] is not ('.' or '_')));

    /// <summary>What such a function gives in a cell whose formula has it by a name.</summary>
    public async ValueTask<VbaValue> AskAsync(Worksheet sheet, int row, int column, string name, VbaValue[] given)
    {
        frames.Push(new Frame(sheet, new CellRef(row, column), []));
        try
        {
            return await FunctionAsync(name, new Arguments(this, [], given), null);
        }
        finally
        {
            frames.Pop();
        }
    }

    ValueTask<VbaValue> FunctionAsync(FunctionNode function) => FunctionAsync(Calc.Functions.Plain(function.Name).ToUpperInvariant(), new Arguments(this, function.Arguments), function);

    /// <summary>What a function of macro sheets gives, or a macro it names.</summary>
    async ValueTask<VbaValue> FunctionAsync(string name, Arguments a, FunctionNode? function)
    {
        Count();
        if (name is not ("CREATE.OBJECT" or "EXTEND.POLYGON"))
            excel.StartedPolygon = null;
        var frame = Now;
        switch (name)
        {
            // ---- How the macro goes on
            case "RETURN":
                frame.Result = a.Has(0) ? await a.At(0) : VbaValue.Error(2042);
                frame.IsOver = true;
                return true;
            case "HALT":
                IsHalted = true;
                return true;
            case "GOTO":
                {
                    var to = await a.Cells(0);
                    if (to.Sheet.Kind != SheetKind.Macro)
                        throw ExcelErrors.Failed("GOTO names no cell of a macro sheet.");
                    if (to.Sheet != frame.Sheet || to.Area.Column != frame.Column)
                        frame.Loops.Clear();
                    (frame.Sheet, frame.Row, frame.Column) = (to.Sheet, to.Area.Row, to.Area.Column);
                    // The value of the cell with GOTO goes to where that stands.
                    return true;
                }
            case "ARGUMENT":
                await ArgumentAsync(frame, a);
                return true;
            case "RESULT":
                frame.ResultType = await a.Whole(0, 7);
                return true;
            case "ERROR":
                {
                    var tellsNow = await a.Flag(0, true);
                    onError = a.Has(1) ? await a.Cells(1) is { } handler ? (handler.Sheet, handler.Area.First) : null : null;
                    tells = tellsNow;
                    return true;
                }
            case "CANCEL.KEY" or "STEP" or "ENTER.DATA" or "DISABLE.INPUT":
                return true;
            case "VOLATILE":
                excel.SetVolatile(await a.Flag(0, true));
                return true;
            case "RUN":
                {
                    if (!a.Has(0))
                        return true;
                    var what = await a.At(0);
                    if (what.AsObject is RangeObject begin)
                        return await CallAsync(begin.Sheet, begin.Area.First, []);
                    return await excel.RunFromSheetAsync(Now.Sheet.Workbook, what.ToText(), [], token);
                }
            case "WAIT":
                return true;

            // ---- Names and values of the macro sheet
            case "SET.NAME":
                {
                    var called = await a.Text(0);
                    if (a.Has(1))
                        SetName(frame.Sheet, called, await a.At(1));
                    else
                        ForgetName(frame.Sheet, called);
                    return true;
                }
            case "SET.VALUE":
                await SetValueAsync(await a.Cells(0), await a.At(1));
                return true;
            case "GET.NAME":
                {
                    var asked = (await a.Text(0)).TrimStart('!');
                    var at = names.TryGetValue((frame.Sheet, asked), out var set) ? TextOf(set) : (frame.Sheet.Workbook.Names.Find(asked, frame.Sheet) ?? excel.ActiveWorkbook?.Names.Find(asked, excel.ActiveSheet))?.Formula.TrimStart('=');
                    return at == null ? VbaValue.Error(2029) : "=" + ByNumbers(frame.Sheet, at);
                }
            case "GET.DEF":
                {
                    var sheet = await SheetAsync(a, 1);
                    var wanted = (await a.Text(0)).TrimStart('=');
                    foreach (var known in sheet.Workbook.Names)
                    {
                        if (!known.IsBuiltIn && ByNumbers(sheet, known.Formula.TrimStart('=')).Equals(wanted, StringComparison.OrdinalIgnoreCase))
                            return known.Name;
                    }
                    return VbaValue.Error(2029);
                }
            case "NAMES":
                return Across([.. (await SheetAsync(a, 0)).Workbook.Names.Where(n => !n.Hidden && !n.IsBuiltIn).Select(n => (VbaValue)n.Name)]);
            case "DOCUMENTS":
                return Across([.. excel.Workbooks.Select(b => (VbaValue)excel.NameOf(b)).OrderBy(n => n.ToText(), StringComparer.OrdinalIgnoreCase)]);
            case "WINDOWS":
                return Across([.. excel.Workbooks.Reverse().Select(b => (VbaValue)excel.NameOf(b))]);
            case "GET.FORMULA":
                {
                    var cell = First(await a.Cells(0));
                    return cell.Call("Formula2R1C1Local").ToText();
                }
            case "GET.NOTE":
                {
                    var text = First(a.Has(0) ? await a.Cells(0) : ActiveCell()).Call("NoteText").ToText();
                    var from = Math.Clamp(await a.Whole(1, 1) - 1, 0, text.Length);
                    return text.Substring(from, Math.Clamp(await a.Whole(2, 255), 0, text.Length - from));
                }

            // ---- Cells
            case "ACTIVE.CELL":
                return OpenChart is { IsSheet: true } ? VbaValue.Double(0) : ActiveCell();
            case "SELECTION":
                if (OpenChart != null)
                    return Called(ChosenPiece);
                // Objects by their names in the user's language; more than one with commas between them (measured).
                if (excel.SelectedObject is IDrawn { Drawings: { Count: > 0 } chosen })
                    return string.Join(',', chosen.Select(d => d.Name));
                return excel.ActiveSheet is { HasCells: true } ? Selection() : VbaValue.Error(2042);
            case "CALLER":
                return frame.Sheet == null ? VbaValue.Error(2023) : excel.CallerNow;
            case "DEREF":
                {
                    var cells = await a.Cells(0);
                    return cells.Area.IsSingleCell ? cells.GetDefault() is { IsEmpty: false } held ? held : VbaValue.Double(0) : cells.Call("Value");
                }
            case "REFTEXT":
                {
                    var cells = await a.Cells(0);
                    var byLetters = await a.Flag(1);
                    // The cells of the macro sheet itself have no name before them (measured).
                    var holder = cells.Sheet == frame.Sheet ? "" : $"[{excel.NameOf(cells.Book)}]{cells.Sheet.Name}!";
                    return string.Join(',', cells.Areas.Select(area => $"{holder}{cells.Sheet.Address(area, style: byLetters ? ReferenceStyle.A1 : ReferenceStyle.R1C1, culture: Letters)}"));
                }
            case "TEXTREF":
                {
                    var text = await a.Text(0);
                    return (await a.Flag(1) ? excel.CellsOf(excel.ActiveSheet ?? frame.Sheet, text) : CellsIn(text)) is { } found ? found : VbaValue.Error(2023);
                }
            case "ABSREF":
                {
                    var from = await a.Cells(1);
                    return CellsIn(await a.Text(0), First(from)) is { } found ? found : VbaValue.Error(2023);
                }
            case "RELREF":
                {
                    var (cells, from) = (await a.Cells(0), (await a.Cells(1)).Area.First);
                    return cells.Sheet.Address(cells.Area, false, false, ReferenceStyle.R1C1, relativeTo: from, culture: Letters);
                }
            case "EVALUATE":
                {
                    // Cells are named as the workbook shows them, by letters or by numbers (measured: "Mac!C2*2" is worth something, "Mac!R2C3*2" is #VALUE!).
                    var text = (await a.Text(0)).TrimStart('=');
                    var at = frame.Sheet is { HasCells: true } own ? own : excel.ActiveSheet ?? throw ExcelErrors.Failed();
                    try
                    {
                        return excel.Evaluate(at, at.AsTyped(text, frame.At, frame.Column, excel.ReferenceStyle)) is { IsEmpty: false } worth ? worth : VbaValue.Double(0);
                    }
                    catch (FormatException)
                    {
                        return VbaValue.Error(2015);
                    }
                }
            case "LAST.ERROR":
                return VbaValue.Error(2042);

            // ---- What there is to know
            case "GET.CELL":
                return !a.Has(1) && OpenChart is { IsSheet: true } ? VbaValue.Error(2042) : Cell(await a.Whole(0), First(a.Has(1) ? await a.Cells(1) : ActiveCell()));
            case "SCENARIO.GET":
                return await ScenarioFactAsync(a);
            case "LINKS" or "GET.LINK.INFO" or "VIEW.GET" or "OPTIONS.LISTS.GET":
                return await ProgramFactAsync(name, a);
            case "GET.OBJECT":
                return await ObjectFactAsync(a);
            case "GET.BAR" or "GET.TOOL" or "GET.TOOLBAR":
                return await BarFactAsync(name, a);
            case "GET.PIVOT.TABLE" or "GET.PIVOT.FIELD" or "GET.PIVOT.ITEM":
                return await PivotFactAsync(name, a);
            case "GET.WORKSPACE" or "GET.DOCUMENT" or "GET.WORKBOOK" or "GET.WINDOW":
                {
                    var kind = await a.Whole(0);
                    return About(name, kind, a.Has(1) ? await a.Text(1) : null);
                }
        }
        if (name.EndsWith('?'))
            return await AskedAsync(name, a);
        if (await CommandAsync(name, a) is { } done)
            return done;
        if (function == null)
            return VbaValue.Error(2029);
        if (excel.MacroSheetCell(frame.Sheet.Workbook, frame.Sheet, function.Name) is { } macro)
            return await CalledAsync(new RangeObject(macro.Sheet, new RangeRef(macro.Cell)), function.Arguments);
        // A procedure of a module.
        var given = new VbaValue[a.Count];
        for (var i = 0; i < given.Length; i++)
            given[i] = await a.At(i);
        return await excel.RunFromSheetAsync(frame.Sheet.Workbook, function.Name, given, token);
    }

    /// <summary>A formula as macros of Excel 4 say it, by numbers and in the user's language, cells of the sheet itself without its name (measured): "R1C1", "Data!R1C1".</summary>
    string ByNumbers(Worksheet sheet, string formula)
    {
        var text = sheet.FormulaToLocal("=" + formula, default, null, ReferenceStyle.R1C1, Letters)[1..];
        var own = sheet.Workbook.Culture.SheetName(sheet.Name) + "!";
        return text.StartsWith(own, StringComparison.OrdinalIgnoreCase) ? text[own.Length..] : text;
    }

    /// <summary>Values beside each other, as functions give lists; #N/A for none.</summary>
    internal static VbaValue Across(VbaValue[] values)
    {
        if (values.Length == 0)
            return VbaValue.Error(2042);
        var array = new VbaArray(VbaKind.Variant, (1, 1), (1, values.Length));
        for (var i = 0; i < values.Length; i++)
            array[1, i + 1] = values[i];
        return array;
    }

    /// <summary>A sheet by the name an argument gives ("[Book1]Sheet1", "Sheet1", "Book1"); the one in front where it is left out.</summary>
    async ValueTask<Worksheet> SheetAsync(Arguments a, int index) => a.Has(index) ? Sheet(await a.Text(index)) : excel.ActiveSheet ?? Now.Sheet;

    Worksheet Sheet(string text) => SheetOrNull(text) ?? throw ExcelErrors.Failed($"There is no sheet {text}.");

    Worksheet? SheetOrNull(string text)
    {
        var book = excel.ActiveWorkbook ?? Now.Sheet.Workbook;
        var name = text;
        if (text.StartsWith('[') && text.IndexOf(']') is > 0 and var end)
        {
            book = Book(text[1..end]);
            name = text[(end + 1)..];
        }
        return book.Sheets.FirstOrDefault(s => s.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) ?? excel.Workbooks.FirstOrDefault(b => string.Equals(excel.NameOf(b), text, StringComparison.OrdinalIgnoreCase))?.ActiveSheet;
    }

    Workbook Book(string name) => excel.Workbooks.FirstOrDefault(b => string.Equals(excel.NameOf(b), name, StringComparison.OrdinalIgnoreCase)) ?? throw ExcelErrors.Failed($"No workbook {name} is open.");

    /// <summary>ARGUMENT: the next value the macro was given goes to a name, or to cells of the macro sheet.</summary>
    async ValueTask ArgumentAsync(Frame frame, Arguments a)
    {
        var value = frame.Taken < frame.Arguments.Length ? frame.Arguments[frame.Taken] : VbaValue.Error(2042);
        frame.Taken++;
        value = Typed(value, await a.Whole(1, 7));
        if (a.Has(2))
            await SetValueAsync(await a.Cells(2), value);
        if (a.Has(0))
            SetName(frame.Sheet, await a.Text(0), value);
        // What does not fit ends the function with the error (measured: #VALUE! for a text where a number is wanted).
        if (value.Kind == VbaKind.Error && value.ErrorNumber == 2015)
            (frame.Result, frame.IsOver) = (value, true);
    }

    /// <summary>SET.VALUE: cells of a macro sheet are worth something else, and their formulas stay.</summary>
    ValueTask SetValueAsync(RangeObject cells, VbaValue value)
    {
        if (cells.Sheet.Kind != SheetKind.Macro)
            throw ExcelErrors.Failed("SET.VALUE changes cells of macro sheets alone.");
        var array = value.AsObject is RangeObject { Area.IsSingleCell: false } several ? several.Call("Value").AsArray : value.AsArray;
        var area = cells.Area;
        if ((long)area.Rows * area.Columns > 1 << 20)
            throw ExcelErrors.Failed("These are too many cells.");
        for (var r = 0; r < area.Rows; r++)
        {
            for (var c = 0; c < area.Columns; c++)
            {
                var one = array switch
                {
                    null => Plain(value),
                    { Rank: 1 } => c < array.Length ? array.ElementAt(c) : VbaValue.Error(2042),
                    _ => r <= array.Upper(0) - array.Lower(0) && c <= array.Upper(1) - array.Lower(1) ? array[array.Lower(0) + r, array.Lower(1) + c] : VbaValue.Error(2042),
                };
                Store(cells.Sheet, area.Row + r, area.Column + c, one);
            }
        }
        return default;
    }

    // ---- GET.CELL, GET.DOCUMENT and the others

    /// <summary>What GET.CELL says of a cell; #N/A for what is not known here.</summary>
    VbaValue Cell(int kind, RangeObject cell)
    {
        var (sheet, at) = (cell.Sheet, cell.Area);
        VbaValue Look(string part, string member) => cell.Call(part).AsObject!.Call(member);
        VbaObject? Border(int side) => cell.Call("Borders").AsObject?.Call("Item", side).AsObject;
        VbaValue Edge(int side) => VbaValue.Double(Border(side) is { } border && border.Call("LineStyle") is { IsNull: false } style ? (style.ToInt32(), border.Call("Weight").ToInt32()) switch
        {
            (-4142, _) => 0, (-4115, 2) => 3, (-4118, _) => 4, (_, 4) => 5, (-4119, _) => 6, (_, 1) => 7, (_, -4138) => 2, _ => 1,
        } : 0);
        static VbaValue Index(VbaValue color) => VbaValue.Double(color.IsNull || color.ToInt32() < 0 ? 0 : color.ToInt32());
        VbaValue EdgeColor(int side) => Edge(side).ToInt32() == 0 ? VbaValue.Double(0) : Index(Border(side)!.Call("ColorIndex"));
        switch (kind)
        {
            case 4:
                {
                    var value = cell.GetDefault();
                    return VbaValue.Double(value.Kind switch { VbaKind.String => 2, VbaKind.Boolean => 4, VbaKind.Error => 16, _ => 1 });
                }
            case 5:
                return cell.GetDefault() is { IsEmpty: false } held ? held : VbaValue.Double(0);
            case 6 or 41:
                return cell.Call("Formula2R1C1Local").ToText();
            case 24:
                // The color of the user's settings is the first (measured).
                return VbaValue.Double(Math.Max(1, Index(Look("Font", "ColorIndex")).ToInt32()));
            case 7:
                return cell.Call("NumberFormatLocal");
            case 8:
                return VbaValue.Double(cell.Call("HorizontalAlignment").ToInt32() switch { -4131 => 2, -4108 => 3, -4152 => 4, 5 => 5, -4130 => 6, 7 => 7, -4117 => 8, _ => 1 });
            case >= 9 and <= 12:
                return Edge(kind switch { 9 => 7, 10 => 10, 11 => 8, _ => 9 });
            case 13:
                return VbaValue.Double(Look("Interior", "Pattern").ToInt32() switch
                {
                    -4142 => 0, 1 => 1, 9 => 2, -4126 => 3, -4125 => 3, -4124 => 4, -4128 => 5, -4166 => 6, -4121 => 7, -4162 => 8, 10 => 10, 11 => 11, 12 => 12, 13 => 13, 14 => 14, 15 => 15, 16 => 16, 17 => 17, 18 => 18, _ => 0,
                });
            case 16:
                return cell.Call("ColumnWidth");
            case 25 or 26 or 31 or 46 or 47:
                return kind switch { 25 => Look("Font", "OutlineFont"), 26 => Look("Font", "Shadow"), 46 => cell.Call("NoteText").ToText().Length > 0, _ => false };
            case 27:
                return VbaValue.Double(0);
            case 28 or 29:
                return cell.Call(kind == 28 ? "EntireRow" : "EntireColumn").AsObject!.Call("OutlineLevel") is var level ? VbaValue.Double(level.ToInt32()) : default;
            case 30:
                return cell.Call("EntireRow").AsObject!.Call("Summary");
            case 32 or 62:
                return $"[{excel.NameOf(sheet.Workbook)}]{sheet.Name}";
            case 33:
                return cell.Call("WrapText");
            case >= 34 and <= 37:
                return EdgeColor(kind switch { 34 => 7, 35 => 10, 36 => 8, _ => 9 });
            case 38 or 39 or 63 or 64:
                return kind is 38 or 63 ? Index(Look("Interior", "ColorIndex")) : Index(Look("Interior", "PatternColorIndex"));
            case 40:
                return cell.Call("Style").AsObject is { } style ? style.Call("NameLocal") : VbaValue.Error(2042);
            case 42 or 43 or 44 or 45:
                {
                    // From the edge of the window on, with the numbers of the rows and the letters of the columns before the cells (measured).
                    var (across, down) = sheet.View.Headings ? (20.5, 16.0) : (0, 0);
                    return VbaValue.Double(kind switch
                    {
                        42 => cell.Call("Left").ToDouble() + across, 43 => cell.Call("Top").ToDouble() + down, 44 => cell.Call("Left").ToDouble() + cell.Call("Width").ToDouble() + across, _ => cell.Call("Top").ToDouble() + cell.Call("Height").ToDouble() + down,
                    });
                }
            case 49:
                return cell.Call("HasArray");
            case 50:
                return VbaValue.Double(cell.Call("VerticalAlignment").ToInt32() switch { -4160 => 1, -4108 => 2, -4130 => 4, -4117 => 5, _ => 3 });
            case 51:
                return VbaValue.Double(cell.Call("Orientation").ToInt32() switch { -4166 => 1, 90 or -4171 => 2, -90 or -4170 => 3, _ => 0 });
            case 52:
                return cell.Call("PrefixCharacter").ToText();
            case 57 or 60:
                return Look("Font", kind == 57 ? "Superscript" : "Subscript");
            case 58:
                return Look("Font", "FontStyle");
            case 59:
                return VbaValue.Double(Look("Font", "Underline").ToInt32() switch { 2 => 2, -4119 => 3, 4 => 4, 5 => 5, _ => 1 });
            case 65:
                return cell.Call("AddIndent");
            default:
                return excel.CellFact(kind, cell);
        }
    }

    /// <summary>What the functions say that ask for the application, a sheet, a workbook or a window.</summary>
    VbaValue About(string name, int kind, string? of)
    {
        VbaObject application = excel.Object;
        static VbaValue Whole(int value) => VbaValue.Double(value);
        switch (name)
        {
            case "GET.WORKBOOK":
                {
                    var book = of == null ? excel.ActiveWorkbook ?? throw ExcelErrors.Failed("No workbook is open.") : Book(of);
                    string Full(Worksheet sheet) => $"[{excel.NameOf(book)}]{sheet.Name}";
                    return kind switch
                    {
                        1 => Across([.. book.Sheets.Select(s => (VbaValue)Full(s))]), 3 => Across([.. book.SelectedSheets.Select(s => (VbaValue)Full(s))]), 4 => Whole(book.Sheets.Count), 16 => excel.NameOf(book),
                        5 => false, 14 => book.IsProtected, 15 or 17 => false, 20 => VbaValue.Double(new WorkbookObject(book).Call("FileFormat").ToInt32()), 21 => false, 24 => !book.Saved, 38 => book.ActiveSheet.Name,
                        32 or 33 or 35 or 36 => Property(book, kind switch { 32 => "Title", 33 => "Subject", 35 => "Keywords", _ => "Comments" }), 37 => "", _ => VbaValue.Error(2042),
                    };
                }
            case "GET.WINDOW":
                {
                    if (excel.ActiveWorkbook is not { } book)
                        return VbaValue.Error(2042);
                    var window = new WindowObject(book);
                    return kind switch
                    {
                        1 => $"[{excel.NameOf(book)}]{book.ActiveSheet.Name}", 2 => Whole(1), 3 => window.Call("Left"), 4 => window.Call("Top"), 5 => window.Call("Width"), 6 => window.Call("Height"), 7 => !window.Call("Visible").ToBoolean(),
                        8 => window.Call("DisplayFormulas"), 9 => window.Call("DisplayGridlines"), 10 => window.Call("DisplayHeadings"), 11 => window.Call("DisplayZeros"), 13 => Whole(window.Call("ScrollColumn").ToInt32()),
                        14 => Whole(window.Call("ScrollRow").ToInt32()), 12 or 15 or 16 => Whole(0), 17 => Whole(1), 18 => window.Call("SplitColumn").ToDouble() > 0, 19 => window.Call("SplitRow").ToDouble() > 0, 20 => window.Call("WindowState").ToInt32() == -4137, 21 => false,
                        22 => window.Call("DisplayOutline"), 26 => window.Call("DisplayHorizontalScrollBar"), 27 => window.Call("DisplayVerticalScrollBar"), 28 => window.Call("TabRatio"), 29 => window.Call("DisplayWorkbookTabs"),
                        30 => $"[{excel.NameOf(book)}]{book.ActiveSheet.Name}", 31 => excel.NameOf(book), 23 => Whole(window.Call("WindowState").ToInt32() switch { -4143 => 1, -4140 => 2, _ => 3 }), 24 => window.Call("FreezePanes"),
                        25 => window.Call("Zoom"), _ => VbaValue.Error(2042),
                    };
                }
            case "GET.DOCUMENT":
                return of == null ? excel.Document(kind) : excel.Document(kind, Sheet(of));
            default:
                return kind switch
                {
                    1 => ApplicationObject.SystemName, 2 => ApplicationObject.VersionName, 4 => excel.ReferenceStyle == ReferenceStyle.R1C1, 5 => application.Call("DisplayScrollBars"), 6 => application.Call("DisplayFormulaBar"),
                    7 => application.Call("DisplayStatusBar"), 8 or 25 or 29 or 31 or 45 or 50 or 51 or 52 => false, 9 => "/", 28 => Whole(1), 38 => Whole(0), 47 => VbaValue.Error(2015), 54 => true,
                    10 => Whole(application.Call("CutCopyMode").ToInt32() switch { 1 => 2, 2 => 3, _ => 0 }), 36 => application.Call("CellDragAndDrop"), 37 => International(), 26 => excel.UserName, 40 => excel.ScreenUpdating, 46 => application.Call("MoveAfterReturn"), 48 => application.Call("LibraryPath"), 56 => excel.DisplayAlerts,
                    23 => application.Call("StartupPath"), 42 or 43 => true, _ => VbaValue.Error(2042),
                };
        }

        static VbaValue Property(Workbook book, string member) => new WorkbookObject(book).Call(member);

        // The settings of the region, in the order of Application.International.
        VbaValue International()
        {
            var all = new VbaValue[45];
            for (var i = 0; i < all.Length; i++)
            {
                try
                {
                    all[i] = application.Call("International", i + 1);
                }
                catch (VbaException)
                {
                    all[i] = VbaValue.Error(2042);
                }
            }
            return Across(all);
        }
    }
}
