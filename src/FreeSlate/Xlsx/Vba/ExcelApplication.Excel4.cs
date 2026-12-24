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

    static VbaException Excel4Failed() => ExcelErrors.MethodFailed("ExecuteExcel4Macro", "Application");

    /// <summary>What a call, a reference or another formula is worth.</summary>
    async ValueTask<VbaValue> Excel4ValueAsync(string text)
    {
        if (CallIn(text) is var (name, parts))
        {
            if (await Excel4CallAsync(name, parts) is { } result)
                return result;
            // A function of a module is unknown without its workbook (measured).
            if (opened.Exists(o => o.Functions?.Spelled(name) != null))
                return VbaValue.Error(2029);
        }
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
        if (open <= 0 || !text.EndsWith(')') || !text.AsSpan(0, open).TrimEnd().ToString().All(c => char.IsAsciiLetterOrDigit(c) || c == '.'))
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
                return CellFact(await Whole(0), a.Length > 1 ? Cells(a[1]) : new RangeObject(ActiveSheet ?? throw Excel4Failed(), new RangeRef(ActiveSheet.ActiveCell)));
            case "GET.TOOLBAR":
                return true;
            case "ACTIVE.CELL" or "SELECTION":
                return Here(name) is { } at ? at.Area.IsSingleCell ? CellsValue(at) : VbaValue.Error(2015) : VbaValue.Error(2042);
            case "REFTEXT":
                return Named(CallIn(a[0]) is ("ACTIVE.CELL" or "SELECTION", _) && Here(CallIn(a[0])!.Value.Name) is { } here ? here : Cells(a[0]), a.Length > 1 && (await Excel4ValueAsync(a[1])).ToBoolean());
            case "SELECT":
                if (a.Length > 0 && ActiveSheet is { HasCells: true } front && RangeReader.Of((await Excel4ValueAsync(a[0])).ToText()) is { } wanted)
                    await SelectAsync(front, wanted);
                else
                    throw Excel4Failed();
                return true;
            case "FORMULA":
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
            case "SHOW.TOOLBAR" or "SHOW.BAR":
                return true;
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

    VbaValue Document(int kind)
    {
        if (ActiveSheet is not { } sheet)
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
            _ => VbaValue.Error(2042),
        };
    }

    VbaValue CellFact(int kind, RangeObject cells)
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
