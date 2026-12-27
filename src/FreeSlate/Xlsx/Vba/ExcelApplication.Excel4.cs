using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// Application.ExecuteExcel4Macro: functions of the macro sheets of Excel 4, which macros call until today for a cell of a workbook that is not open, or for what the objects have not. Of the many functions there are those that ask
// for something, and the plain ones; all others are unknown, as a wrong name is. Cells are named by numbers and with their sheet: "Sheet1!R1C1". Measured.
public sealed partial class ExcelApplication
{
    internal async ValueTask<VbaValue> Excel4Async(string text)
    {
        // Nothing gives the sign formulas begin with, and with that sign it is none (both measured).
        if (text.Length == 0)
            return "=";
        return text.StartsWith('=') ? throw Excel4Failed() : await Excel4ValueAsync(text.Trim());
    }

    /// <summary>Runs a text as a cell of a macro sheet would: "COLUMN.WIDTH(20)", "Macro1!Twice(4)". It is in English, with its cells named by numbers.</summary>
    async ValueTask<VbaValue> ExecuteAsync(string text)
    {
        var sheet = ActiveSheet is { HasCells: true } front ? front : active?.Sheets.FirstOrDefault(s => s.HasCells) ?? throw Excel4Failed();
        FreeSlate.Xlsx.Formulas.ParsedFormula formula;
        try
        {
            formula = FreeSlate.Xlsx.Formulas.FormulaParser.Parse(sheet.AsTyped(text, 0, 0, ReferenceStyle.R1C1, Culture.EnUS, true)[1..], 0, 0);
        }
        catch (FormatException)
        {
            throw Excel4Failed();
        }
        var outer = sheetRun;
        var run = outer ?? new MacroSheetRun(this, stops);
        sheetRun = run;
        try
        {
            return await run.ExecuteAsync(sheet, formula);
        }
        finally
        {
            sheetRun = outer;
            if (outer == null && calling == null)
                run.Finish();
        }
    }

    static VbaException Excel4Failed() => ExcelErrors.MethodFailed("ExecuteExcel4Macro", "Application");

    /// <summary>What a call, a reference or another formula is worth.</summary>
    async ValueTask<VbaValue> Excel4ValueAsync(string text)
    {
        if (CallIn(text) is var (name, parts))
        {
            if (await Excel4CallAsync(name, parts) is { } result)
                return result;
            if (RunsMacroSheets && active != null && (name == "RUN" || MacroSheetRun.Knows(name) || MacroSheetRun.Asks(name)))
                return await ExecuteAsync(text);
            // A function of a module is unknown without its workbook (measured).
            if (opened.Exists(o => o.Functions?.Spelled(name) != null))
                return VbaValue.Error(2029);
        }
        // A macro of a macro sheet, behind its sheet's name.
        if (active != null && text.IndexOf('(') is > 0 and var called && text[^1] == ')' && text[..called].Contains('!') && MacroSheetOf(text[..called], active) != null)
            return await ExecuteAsync(text);
        if (Excel4Cells(text) is { } cells)
        {
            // Several cells are none that fit (measured).
            return cells.Area.IsSingleCell ? cells.GetDefault() : throw Excel4Failed();
        }
        var sheet = active?.Sheets.FirstOrDefault(s => s.HasCells) ?? throw Excel4Failed();
        // Cells without their sheet, or named by letters, are no formula here (measured).
        if (NamesCells(text) || CellRef.TryParse(text.AsSpan(text.LastIndexOf('!') + 1), out _))
            throw Excel4Failed();
        string formula;
        try
        {
            formula = sheet.ConvertFormula(text, ReferenceStyle.R1C1, ReferenceStyle.A1);
        }
        catch (FormatException)
        {
            throw Excel4Failed();
        }
        var value = Evaluate(sheet, formula);
        // Of several values the first.
        return value.AsArray is { Length: > 0 } values ? values.ElementAt(0) : value;
    }

    /// <summary>The name and the arguments of a text that is one call of a function: "GET.CELL(7,Sheet1!R1C1)"; null for others.</summary>
    static (string Name, string[] Arguments)? CallIn(string text)
    {
        var open = text.IndexOf('(');
        if (open <= 0 || !text.EndsWith(')') || !text.AsSpan(0, open).TrimEnd().ToString().All(c => char.IsAsciiLetterOrDigit(c) || c is '.' or '?'))
            return null;
        var arguments = new List<string>();
        var (depth, begin, quote) = (0, open + 1, '\0');
        for (var i = open; i < text.Length; i++)
        {
            var c = text[i];
            if (quote != '\0')
                quote = c == quote ? '\0' : quote;
            else if (c is '"' or '\'')
                quote = c;
            else if (c is '(' or '{' or '[')
                depth++;
            else if (c is ')' or '}' or ']')
            {
                // Behind the call's own parenthesis nothing follows.
                if (--depth == 0 && i < text.Length - 1)
                    return null;
            }
            else if (c == ',' && depth == 1)
            {
                arguments.Add(text[begin..i].Trim());
                begin = i + 1;
            }
        }
        if (depth != 0)
            return null;
        var last = text[begin..^1].Trim();
        if (last.Length > 0 || arguments.Count > 0)
            arguments.Add(last);
        return (text[..open].Trim().ToUpperInvariant(), [.. arguments]);
    }

    /// <summary>Whether a formula has a name of cells by numbers without a sheet before it: "SUM(R1C1:R2C1)".</summary>
    static bool NamesCells(string text)
    {
        var quoted = false;
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] == '"')
                quoted = !quoted;
            if (quoted || text[i] is not ('R' or 'r') || i > 0 && (char.IsLetterOrDigit(text[i - 1]) || text[i - 1] is '!' or '_' or '.' or ':' or '\''))
                continue;
            if (RangeReader.Reads(text, i))
                return true;
        }
        return false;
    }

    /// <summary>Reads names of cells by numbers.</summary>
    static class RangeReader
    {
        /// <summary>Whether "R1C1" begins at a place, and no longer word.</summary>
        public static bool Reads(string text, int at) => Cell(text, ref at) is not null && (at == text.Length || !char.IsLetterOrDigit(text[at]) && text[at] is not ('_' or '.'));

        /// <summary>"R1C1" or "R1C1:R5C2"; null for others.</summary>
        public static RangeRef? Of(string text)
        {
            var at = 0;
            if (Cell(text, ref at) is not { } first)
                return null;
            if (at == text.Length)
                return new RangeRef(first);
            if (text[at++] != ':' || Cell(text, ref at) is not { } last || at != text.Length)
                return null;
            return new RangeRef(Math.Min(first.Row, last.Row), Math.Min(first.Column, last.Column), Math.Max(first.Row, last.Row), Math.Max(first.Column, last.Column));
        }

        static CellRef? Cell(string text, ref int at) => Number(text, ref at, 'R', Grid.Rows) is { } row && Number(text, ref at, 'C', Grid.Columns) is { } column ? new CellRef(row - 1, column - 1) : null;

        static int? Number(string text, ref int at, char letter, int most)
        {
            if (at >= text.Length || char.ToUpperInvariant(text[at]) != letter)
                return null;
            var from = ++at;
            while (at < text.Length && char.IsAsciiDigit(text[at]) && at - from < 8)
                at++;
            return int.TryParse(text.AsSpan(from, at - from), NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number >= 1 && number <= most ? number : null;
        }
    }

    /// <summary>The cells "Sheet1!R1C1" or "'C:\Files\[Book.xlsx]Sheet1'!R1C1:R5C2" means: of the workbook in front, of another open one, or of a file of the host, which is read for it. Null for what is no such name.</summary>
    RangeObject? Excel4Cells(string text)
    {
        var mark = text.LastIndexOf('!');
        if (mark <= 0 || RangeReader.Of(text[(mark + 1)..]) is not { } range)
            return null;
        var place = text[..mark];
        if (place is ['\'', .., '\''] && place.Length > 2)
            place = place[1..^1].Replace("''", "'", StringComparison.Ordinal);
        var book = active;
        if (place.IndexOf(']') is > 0 and var end && place.IndexOf('[') is >= 0 and var begin && begin < end)
        {
            var path = place[..begin] + place[(begin + 1)..end];
            place = place[(end + 1)..];
            book = opened.Find(o => string.Equals(o.Book.FileName, path, StringComparison.OrdinalIgnoreCase) || begin == 0 && string.Equals(NameOf(o.Book), path, StringComparison.OrdinalIgnoreCase))?.Book ?? Unopened(path);
        }
        return book?.Sheets.FirstOrDefault(s => s.HasCells && s.Name.Equals(place, StringComparison.OrdinalIgnoreCase)) is { } sheet ? new RangeObject(sheet, range) : throw Excel4Failed();
    }

    /// <summary>The file read last for such a cell, as macros ask for one after the other.</summary>
    (string Path, DateTime Modified, Workbook Book)? unopened;

    Workbook? Unopened(string path)
    {
        if (Host.Files?.Find(path) is not { IsFolder: false } file || active == null)
            return null;
        if (unopened is { } known && known.Path.Equals(path, StringComparison.OrdinalIgnoreCase) && known.Modified == file.Modified)
            return known.Book;
        if (Source(active, path) is not { } book)
            return null;
        unopened = (path, file.Modified, book);
        // Its objects belong to an application of their own.
        return book;
    }

    /// <summary>What one of the functions of macro sheets gives; null for a name that is none of those here.</summary>
    async ValueTask<VbaValue?> Excel4CallAsync(string name, string[] a)
    {
        switch (name)
        {
            case "GET.WORKSPACE":
                return await Whole(0) switch { 1 => ApplicationObject.SystemName, 2 => ApplicationObject.VersionName, 26 => UserName, _ => VbaValue.Error(2042) };
            case "GET.DOCUMENT":
                return Document(await Whole(0));
            case "GET.WORKBOOK":
                return active == null ? VbaValue.Error(2042) : await Whole(0) switch
                {
                    1 or 3 => $"[{NameOf(active)}]{active.Sheets[0].Name}", 4 => VbaValue.Double(active.Sheets.Count), 16 => NameOf(active), 24 => !active.Saved, 38 => active.ActiveSheet.Name, _ => VbaValue.Error(2042),
                };
            case "GET.WINDOW":
                return active == null ? VbaValue.Error(2042) : await Whole(0) switch { 1 => $"[{NameOf(active)}]{active.ActiveSheet.Name}", 2 => VbaValue.Double(1), _ => VbaValue.Error(2042) };
            case "GET.CELL":
                if (a.Length < 2 && ActiveSheet is { HasCells: false })
                    return VbaValue.Error(2042);
                return CellFact(await Whole(0), a.Length > 1 ? Cells(a[1]) : new RangeObject(ActiveSheet ?? throw Excel4Failed(), new RangeRef(ActiveSheet.ActiveCell)));
            case "GET.TOOLBAR" or "SHOW.TOOLBAR" or "SHOW.BAR":
                // Macros hide the ribbon with these, which is no toolbar here.
                return RunsMacroSheets && !a.Any(t => t.Trim('"').Equals("Ribbon", StringComparison.OrdinalIgnoreCase)) ? null : true;
            case "ACTIVE.CELL" or "SELECTION":
                // Pieces of charts and objects have names, which the macro sheets' own commands know.
                if (RunsMacroSheets && (ActiveSheet is { Kind: SheetKind.Chart } || name == "SELECTION" && SelectedObject != null))
                    return null;
                return Here(name) is { } at ? at.Area.IsSingleCell ? CellsValue(at) : VbaValue.Error(2015) : VbaValue.Error(2042);
            case "REFTEXT":
                return Named(CallIn(a[0]) is ("ACTIVE.CELL" or "SELECTION", _) && Here(CallIn(a[0])!.Value.Name) is { } here ? here : Cells(a[0]), a.Length > 1 && (await Excel4ValueAsync(a[1])).ToBoolean());
            case "SELECT":
                if (RunsMacroSheets && a.Length > 0 && !a[0].StartsWith('"'))
                    return null;
                if (a.Length > 0 && ActiveSheet is { HasCells: true } front && RangeReader.Of((await Excel4ValueAsync(a[0])).ToText()) is { } wanted)
                    await SelectAsync(front, wanted);
                else
                    return RunsMacroSheets ? null : throw Excel4Failed();
                return true;
            case "FORMULA" when a.Length > 1 || SelectedObject == null && ActiveSheet is { HasCells: true }:
                {
                    var target = a.Length > 1 ? Cells(a[1]) : Here("ACTIVE.CELL") ?? throw Excel4Failed();
                    var value = await Excel4ValueAsync(a[0]);
                    target.Let("FormulaR1C1", value);
                    return true;
                }
            case "CALCULATE.NOW" or "CALCULATE.DOCUMENT":
                await CalculateAsync();
                return true;
            case "ECHO":
                ScreenUpdating = a.Length == 0 ? !ScreenUpdating : (await Excel4ValueAsync(a[0])).ToBoolean();
                return true;
            case "MESSAGE":
                StatusBar = (await Excel4ValueAsync(a[0])).ToBoolean() ? a.Length > 1 ? (await Excel4ValueAsync(a[1])).ToText() : "" : null;
                return true;
            case "ALERT":
                {
                    // Types: 1 a question with OK and Cancel, 2 a note, 3 an error.
                    var kind = a.Length > 1 ? await Whole(1) : 2;
                    return await Host.ShowMessage(new VbaMessage((await Excel4ValueAsync(a[0])).ToText(), kind switch { 1 => 1 + 32, 3 => 16, _ => 64 }, "Microsoft Excel")) == VbaMessageButton.Ok;
                }
            case "BEEP":
                Host.Beep();
                return true;
            case "DIRECTORY":
                return Host.Files?.Start.TrimEnd('\\') ?? "C:";
            case "EVALUATE":
                return await Excel4ValueAsync((await Excel4ValueAsync(a[0])).ToText());
            default:
                return null;
        }

        async ValueTask<int> Whole(int index) => index < a.Length ? (await Excel4ValueAsync(a[index])).ToInt32() : throw Excel4Failed();

        RangeObject Cells(string text) => Excel4Cells(text) ?? throw Excel4Failed();

        RangeObject? Here(string which) => ActiveSheet is not { HasCells: true } sheet ? null : which == "SELECTION" ? new RangeObject(sheet, sheet.Selection) : new RangeObject(sheet, new RangeRef(sheet.ActiveCell));
    }

    /// <summary>What a cell is worth where Excel wants a value: 0 for an empty one (measured).</summary>
    static VbaValue CellsValue(RangeObject cells) => cells.GetDefault() is { IsEmpty: false } value ? value : VbaValue.Double(0);

    string Named(RangeObject cells, bool byLetters) =>
        $"[{NameOf(cells.Book)}]{cells.Sheet.Name}!" + cells.Sheet.Address(cells.Area, style: byLetters ? ReferenceStyle.A1 : ReferenceStyle.R1C1);

    /// <summary>What GET.DOCUMENT says of a sheet, the one in front where none is given.</summary>
    internal VbaValue Document(int kind, Worksheet? of = null)
    {
        if ((of ?? ActiveSheet) is not { } sheet)
            return VbaValue.Error(2042);
        var used = sheet.HasCells ? sheet.UsedRange : null;
        return kind switch
        {
            1 or 76 => $"[{NameOf(sheet.Workbook)}]{sheet.Name}",
            2 => sheet.Workbook.FileName is { } path && path.LastIndexOfAny(['\\', '/']) is > 0 and var end ? path[..end] : VbaValue.Error(2042),
            3 => VbaValue.Double(sheet.Kind switch { SheetKind.Chart => 2, SheetKind.Macro => 3, _ => 1 }),
            4 => !sheet.Workbook.Saved,
            5 => IsReadOnly(sheet.Workbook),
            6 => HasPassword(sheet.Workbook),
            7 => sheet.IsProtected,
            8 => false,
            9 => VbaValue.Double(used is { } u9 ? u9.Row + 1 : 0),
            10 => VbaValue.Double(used is { } u10 ? u10.LastRow + 1 : 0),
            11 => VbaValue.Double(used is { } u11 ? u11.Column + 1 : 0),
            12 => VbaValue.Double(used is { } u12 ? u12.LastColumn + 1 : 0),
            14 => VbaValue.Double(Calculation switch { Automatically => 1, ExceptTables => 2, _ => 3 }),
            15 => Iterates,
            16 => VbaValue.Double(MaxIterations),
            17 => VbaValue.Double(MaxChange),
            88 => NameOf(sheet.Workbook),
            _ => MoreOf(kind, sheet),
        };
    }

    /// <summary>What GET.DOCUMENT says of the pages, the outline and the settings of a sheet; #N/A for what is not known here, or is none (measured).</summary>
    VbaValue MoreOf(int kind, Worksheet sheet)
    {
        static VbaValue Whole(int value) => VbaValue.Double(value);
        var isSheet = sheet.Kind == SheetKind.Worksheet || sheet.Kind == SheetKind.Macro;
        if (!isSheet)
            return VbaValue.Error(2042);
        var of = ObjectOf(sheet);
        VbaObject Setup() => of.Call("PageSetup").AsObject!;
        VbaValue Page(string member) => Setup().Call(member);
        VbaValue Flags(params string[] members) => MacroSheetRun.Across([.. members.Select(Page)]);
        VbaValue Inches(params string[] members) => MacroSheetRun.Across([.. members.Select(m => VbaValue.Double(Page(m).ToDouble() / 72))]);
        var book = new WorkbookObject(sheet.Workbook);
        try
        {
            switch (kind)
            {
                case 13:
                    return Whole(1);
                case 18 or 67:
                    return true;
                case 19:
                    return book.Call("PrecisionAsDisplayed");
                case 20:
                    return book.Call("Date1904");
                case >= 21 and <= 26:
                    {
                        var font = sheet.Workbook.Styles.DefaultFont;
                        return kind switch { 21 => font.Name, 22 => VbaValue.Double(font.Size), 23 => font.Bold, 24 => font.Italic, 25 => font.Underline != default, _ => font.Strike };
                    }
                case 27 or 31:
                    return Whole(9);
                case 28 or 29 or 32 or 33 or 34 or 35 or 40 or 44 or 47 or 56 or 66 or 80 or 83:
                    return kind switch { 44 => of.Call("ProtectDrawingObjects"), 56 => Flags("CenterHorizontally", "CenterVertically"), 80 => Page("PrintComments").ToInt32() == 1, 83 => of.Call("ProtectScenarios"), _ => false };
                case 37:
                    return Whole(book.Call("FileFormat").ToInt32());
                case 38 or 39:
                    return of.Call("Outline").AsObject!.Call(kind == 38 ? "SummaryRow" : "SummaryColumn").ToInt32() == (kind == 38 ? 1 : -4152);
                case 41:
                    return Whole(1);
                case 42:
                    {
                        var shapes = of.Call("Shapes").AsObject!;
                        return MacroSheetRun.Across([.. Enumerable.Range(1, shapes.Call("Count").ToInt32()).Select(i => shapes.Call("Item", i).AsObject!.Call("Name"))]);
                    }
                case 43 or 69:
                    return true;
                case 45 or 51:
                    return Whole(0);
                case 46:
                    return "";
                case 48:
                    return of.Call("StandardWidth");
                case 49:
                    return Page("FirstPageNumber").ToInt32() is var first && first > 0 ? Whole(first) : VbaValue.Error(2042);
                case 50:
                    return Whole(sheet.PageRanges().Count);
                case 52:
                    return Inches("LeftMargin", "RightMargin", "TopMargin", "BottomMargin");
                case 53:
                    return Whole(Page("Orientation").ToInt32());
                case 54:
                    return sheet.PageSetup.Header.ToString() ?? "";
                case 55:
                    return sheet.PageSetup.Footer.ToString() ?? "";
                case 57:
                    return Page("PrintHeadings");
                case 58:
                    return Page("PrintGridlines");
                case 59:
                    return Page("BlackAndWhite");
                case 61:
                    return Whole(Page("Order").ToInt32());
                case 62:
                    return Page("Zoom") is { Kind: not VbaKind.Boolean } zoom ? VbaValue.Double(zoom.ToDouble()) : VbaValue.Error(2042);
                case 63:
                    return Page("Zoom").Kind == VbaKind.Boolean ? Flags("FitToPagesWide", "FitToPagesTall") : VbaValue.Error(2042);
                case 64 or 65:
                    {
                        var breaks = of.Call(kind == 64 ? "HPageBreaks" : "VPageBreaks").AsObject!;
                        return MacroSheetRun.Across([.. Enumerable.Range(1, breaks.Call("Count").ToInt32()).Select(i => Whole(breaks.Call("Item", i).AsObject!.Call("Location").AsObject!.Call(kind == 64 ? "Row" : "Column").ToInt32()))]);
                    }
                case 68:
                    return NameOf(sheet.Workbook);
                case 70:
                    return MacroSheetRun.Across([.. sheet.PivotTables.Select(p => (VbaValue)p.Name)]);
                case 71:
                    {
                        var styles = book.Call("Styles").AsObject!;
                        return MacroSheetRun.Across([.. Enumerable.Range(1, styles.Call("Count").ToInt32()).Select(i => styles.Call("Item", i).AsObject!.Call("NameLocal"))]);
                    }
                case 77:
                    return Whole(Page("PaperSize").ToInt32());
                case 78:
                    return VbaValue.Double(600);
                case 79:
                    return Page("Draft");
                case 81:
                    return Page("PrintArea");
                case 82:
                    return Page("PrintTitleRows");
                case 85:
                    return of.Call("FilterMode");
                case 86:
                    return of.Call("AutoFilterMode");
                case 87:
                    return Whole(sheet.Index + 1);
                default:
                    return VbaValue.Error(2042);
            }
        }
        catch (VbaException)
        {
            return VbaValue.Error(2042);
        }
    }

    internal VbaValue CellFact(int kind, RangeObject cells)
    {
        var (sheet, row, column) = (cells.Sheet, cells.Area.Row, cells.Area.Column);
        VbaValue Of(string member) => new RangeObject(sheet, new RangeRef(row, column, row, column)).Call(member);
        VbaValue Look(string part, string member) => Of(part).AsObject!.Call(member);
        // The first color of the palette that is meant by a number, 0 for none.
        static VbaValue Index(VbaValue color) => VbaValue.Double(color.IsNull || color.ToInt32() < 0 ? 0 : color.ToInt32());
        return kind switch
        {
            1 => Named(new RangeObject(sheet, new RangeRef(row, column, row, column)), false),
            2 => VbaValue.Double(row + 1),
            3 => VbaValue.Double(column + 1),
            5 => CellsValue(new RangeObject(sheet, new RangeRef(row, column, row, column))),
            6 => Of("FormulaR1C1").ToText(),
            7 => Of("NumberFormat"),
            14 => Of("Locked"),
            15 => Of("FormulaHidden"),
            16 => Of("ColumnWidth"),
            17 => Of("RowHeight"),
            18 => Look("Font", "Name"),
            19 => Look("Font", "Size"),
            20 => Look("Font", "Bold"),
            21 => Look("Font", "Italic"),
            22 => Look("Font", "Underline").ToInt32() != -4142,
            23 => Look("Font", "Strikethrough"),
            24 => Index(Look("Font", "ColorIndex")),
            38 or 63 => Index(Look("Interior", "ColorIndex")),
            48 => Of("HasFormula"),
            53 => Of("Text"),
            62 => $"[{NameOf(sheet.Workbook)}]{sheet.Name}",
            66 => NameOf(sheet.Workbook),
            _ => VbaValue.Error(2042),
        };
    }
}
