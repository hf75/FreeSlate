using FreeSlate.Vba;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The names of a workbook, those of its sheets among them, or the names of one sheet; in the order of the alphabet.</summary>
sealed class NamesObject(Workbook book, Worksheet? sheet = null) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<NamesObject>("Names", t =>
    {
        t.Method("Add([Name], [RefersTo], [Visible], [MacroType], [ShortcutKey], [Category], [NameLocal], [RefersToLocal], [CategoryLocal], [RefersToR1C1], [RefersToR1C1Local]) As Name", async (o, a) => await o.AddAsync(a));
        t.Method("Item([Index], [IndexLocal], [RefersTo]) As Name", (o, a) => o.Find(a));
        t.Method("_Default([Index], [IndexLocal], [RefersTo]) As Name", (o, a) => o.Find(a));
        t.Hide("_Default");
        t.Default("_Default");
        t.Get("Count As Long", o => o.Members.Count);
        t.Each(o => o.Members.Select(n => (VbaValue)new NameObject(n)));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => sheet != null ? Excel.ObjectOf(sheet) : new WorkbookObject(Book);

    /// <summary>The names in their order. Those Excel makes itself without showing them (the range of a filter) are among them only where it has them so: by a name it shows.</summary>
    IReadOnlyList<DefinedName> Members => sheet == null ? Excel.NamesOf(Book) : [.. Excel.NamesOf(Book).Where(n => n.Sheet == sheet)];

    VbaObject Find(VbaArguments a)
    {
        if (a.Has(2))
        {
            var text = a[2].ToText();
            return Members.FirstOrDefault(n => string.Equals(NameObject.RefersTo(n), text, StringComparison.OrdinalIgnoreCase)) is { } found ? new NameObject(found) : throw ExcelErrors.MethodFailed("Item", "Names");
        }
        var index = a.Has(0) ? a[0] : a.Has(1) ? a[1] : throw ExcelErrors.MethodFailed("Item", "Names");
        if (!index.IsText)
            return Members is var all && ArgumentReading.Place(index, all.Count) is >= 0 and var place ? new NameObject(all[place]) : throw ExcelErrors.OutOfRange();
        // A name of a sheet is found by itself where the sheet is in front, or is asked, and by the sheet's name before it.
        var (at, own) = Split(Book, index.ToText());
        var front = at ?? sheet ?? Book.ActiveSheet;
        return Book.Names.Find(NameObject.Written(own), front) is { } name && (at == null && sheet == null || name.Sheet == front) ? new NameObject(name) : throw ExcelErrors.MethodFailed("Item", "Names");
    }

    /// <summary>A name with a sheet before it ("Data!Total", "'My data'!Total") as the sheet and the name; no sheet where there is none, or none of the workbook's.</summary>
    internal static (Worksheet? Sheet, string Name) Split(Workbook book, string text)
    {
        if (text.LastIndexOf('!') is not (> 0 and var mark))
            return (null, text);
        var name = text[..mark];
        if (name is ['\'', .., '\''])
            name = name[1..^1].Replace("''", "'", StringComparison.Ordinal);
        return (book.Sheet(name), text[(mark + 1)..]);
    }

    async ValueTask<VbaValue> AddAsync(VbaArguments a)
    {
        var given = a.Text(0) ?? a.Text(6) ?? throw ExcelErrors.MethodFailed("Add", "Names");
        var (at, name) = Split(Book, given);
        // Names.Add of the workbook changes the name of the sheet in front where that has one of its own (measured).
        var front = Book.ActiveSheet;
        var target = at ?? sheet ?? (Book.Names.Find(name, front) is { Sheet: { } own } ? own : null);
        var made = NameObject.Give(Book, name, a, (1, 9, 7, 10), target);
        if (a.Has(2))
            made.Hidden = !a[2].ToBoolean();
        // What begins there: 1 a function of a macro sheet, 2 a command, 3 neither.
        if (a.Has(3) && !a[3].IsText)
            NameObject.SetMacro(made, a[3].ToInt32());
        if (a.Has(4) && made.MacroKind == MacroNameKind.Command)
            made.ShortcutKey = a[4].ToText() is [var key, ..] ? key : null;
        if ((a.Has(5) ? 5 : 8) is var group && a.Has(group) && made.MacroKind == MacroNameKind.Function)
            made.Group = a[group].ToText();
        await Excel.Affected(Book);
        return new NameObject(made);
    }
}

/// <summary>A name: what it stands for.</summary>
sealed class NameObject(DefinedName name) : BookPart(name.Book!)
{
    public static readonly VbaType Described = VbaType.Of<NameObject>("Name", t =>
    {
        t.Get("_Default As String", o => RefersTo(o.Name));
        t.Default("_Default");
        t.Get("Name As String", o => o.FullName);
        t.Let("Name As String", async (o, _, value) => await o.RenameAsync(value.ToText()));
        t.Get("NameLocal As String", o => o.FullName);
        t.Let("NameLocal As String", async (o, _, value) => await o.RenameAsync(value.ToText()));
        t.Get("Index As Long", o => o.Excel.NamesOf(o.Book).ToList().IndexOf(o.Name) + 1);
        Refers("RefersTo", false, false);
        Refers("RefersToLocal", false, true);
        Refers("RefersToR1C1", true, false);
        Refers("RefersToR1C1Local", true, true);
        Refers("Value As String", false, false);
        t.Get("RefersToRange As Range", o => o.Cells ?? throw ExcelErrors.CannotGet("RefersToRange", "Name"));
        t.Property("Visible As Boolean", o => !o.Name.Hidden, (o, value) => o.Name.Hidden = !value.ToBoolean());
        t.Property("Comment As String", o => o.Name.Comment ?? "", (o, value) => o.Name.Comment = value.ToText());
        t.Method("Delete", async (o, _) =>
        {
            o.Book.Names.Remove(o.Name.Name, o.Name.Sheet);
            await o.Excel.Affected(o.Book);
        });
        // Only names of Excel 4 macros have a key and a category; others have no macro (xlNone).
        t.Property("MacroType As XlXLMMacroType", o => o.Name.MacroKind switch { MacroNameKind.Function => 1, MacroNameKind.Command => 2, _ => -4142 }, (o, value) => SetMacro(o.Name, value.ToInt32()));
        t.Property("ShortcutKey As String", o => o.Name.MacroKind == MacroNameKind.Command ? o.Name.ShortcutKey?.ToString() ?? "" : throw ExcelErrors.CannotGet("ShortcutKey", "Name"), (o, value) =>
        {
            if (o.Name.MacroKind != MacroNameKind.Command)
                throw ExcelErrors.CannotSet("ShortcutKey", "Name");
            o.Name.ShortcutKey = value.ToText() is [var key, ..] ? key : null;
        });
        foreach (var name in new[] { "Category", "CategoryLocal" })
        {
            t.Property(name + " As String", o => o.Name.MacroKind == MacroNameKind.Function ? o.Name.Group ?? o.Name.FunctionGroup ?? "" : throw ExcelErrors.CannotGet(name, "Name"), (o, value) =>
            {
                if (o.Name.MacroKind != MacroNameKind.Function)
                    throw ExcelErrors.CannotSet(name, "Name");
                o.Name.Group = value.ToText();
            });
        }
        t.Get("ValidWorkbookParameter As Boolean", _ => false);
        t.Property("WorkbookParameter As Boolean", _ => false, (_, value) => { if (value.ToBoolean()) throw ExcelErrors.CannotSet("WorkbookParameter", "Name"); });
        t.Harmless("ValidWorkbookParameter, WorkbookParameter");
        t.Inherits(Shared);

        void Refers(string signature, bool isByNumbers, bool isLocal)
        {
            t.Get(signature, o => RefersTo(o.Name, isByNumbers, isLocal));
            t.Let(signature, async (o, a, value) =>
            {
                Give(o.Book, o.Name.Name, value, isByNumbers, isLocal, o.Name.Sheet);
                await o.Excel.Affected(o.Book);
            });
        }
    });

    public override VbaType Type => Described;

    public override object Identity => name;

    public override VbaObject? Parent => Name.Sheet is { } sheet ? Excel.ObjectOf(sheet) : new WorkbookObject(Book);

    /// <summary>The name, which raises an error once it is deleted (measured: 424).</summary>
    DefinedName Name => Book.Names.Find(name.Name, name.Sheet) == name ? name : throw ExcelErrors.Deleted();

    /// <summary>The name as macros read it: with the sheet before it where it belongs to one, and the names Excel makes itself without the sign files have for them.</summary>
    string FullName => (Name.Sheet is { } sheet ? Culture.EnUS.SheetName(sheet.Name) + "!" : "") + (Name.IsBuiltIn ? Name.Name[6..] : Name.Name);

    /// <summary>A name as files write it: Print_Area and the others of Excel's own have a sign before them there.</summary>
    public static string Written(string name) => name.ToLowerInvariant() is "print_area" or "print_titles" or "criteria" or "extract" or "_filterdatabase" ? "_xlnm." + name : name;

    async ValueTask RenameAsync(string to)
    {
        // A name none can have is no error and changes nothing (measured).
        if (!FormulaParser.IsName(to, Book.Culture) || to == Name.Name)
            return;
        Book.Names.Rename(Name, to);
        await Excel.Affected(Book);
    }

    /// <summary>The cells the name stands for, seen from the active cell where they move with it (measured); null where it stands for something else.</summary>
    public RangeObject? Cells => Excel.CellsOf(Name, Name.Sheet ?? Front(Book));

    /// <summary>The sheet a formula without one is meant for: that in front, or the first with cells.</summary>
    static Worksheet Front(Workbook book) => book.ActiveSheet is { HasCells: true } front ? front : book.Sheets.First(s => s.HasCells);

    /// <summary>What a name stands for, as it reads from the cell that takes what is typed.</summary>
    public static string RefersTo(DefinedName name, bool isByNumbers = false, bool isLocal = false)
    {
        var style = isByNumbers ? ReferenceStyle.R1C1 : ReferenceStyle.A1;
        var active = name.Book!.ActiveSheet is { HasCells: true } sheet ? sheet.ActiveCell : default;
        return name.RefersToLocal(active, style, isLocal ? null : Culture.EnUS);
    }

    /// <summary>Gives a name what the arguments of Names.Add say, which has them in four places: in A1 and by numbers, in English and in the user's language.</summary>
    /// <summary>Says what begins at the cell a name means: 1 a function, 2 a command of a macro sheet, 3 or xlNone neither. Another cell begins none.</summary>
    public static void SetMacro(DefinedName name, int kind)
    {
        var begins = kind switch { 1 => MacroNameKind.Function, 2 => MacroNameKind.Command, 3 or -4142 => MacroNameKind.None, _ => throw ExcelErrors.CannotSet("MacroType", "Name") };
        if (begins != name.MacroKind)
            name.MacroKind = begins;
    }

    public static DefinedName Give(Workbook book, string name, VbaArguments a, (int A1, int R1C1, int LocalA1, int LocalR1C1) places, Worksheet? sheet)
    {
        foreach (var (place, isByNumbers, isLocal) in new[] { (places.A1, false, false), (places.R1C1, true, false), (places.LocalA1, false, true), (places.LocalR1C1, true, true) })
        {
            if (a.Has(place))
                return Give(book, name, a[place], isByNumbers, isLocal, sheet);
        }
        throw ExcelErrors.MethodFailed("Add", "Names");
    }

    /// <summary>
    /// Gives a name something to stand for: cells, a formula, or a value (measured: 5 is "=5", "abc" is the text ="abc", True is "=TRUE", a date its number, an array "={1,2,3}").
    /// </summary>
    public static DefinedName Give(Workbook book, string name, VbaValue value, bool isByNumbers, bool isLocal, Worksheet? sheet)
    {
        var front = Front(book);
        try
        {
            if (value.AsObject is RangeObject cells)
                return book.Names.Set(name, "=" + string.Join(",", cells.Areas.Select(area => Culture.EnUS.SheetName(cells.Sheet.Name) + "!" + area.Address())), sheet);
            if (value.AsArray is { } many)
                return book.Names.Set(name, "=" + Constant(many), sheet);
            if (!value.IsText)
                return book.Names.Set(name, "=" + Constant(value), sheet);
            var text = value.ToText();
            if (text.Length == 0)
                throw ExcelErrors.MethodFailed("Add", "Names");
            if (text[0] != '=')
                return book.Names.Set(name, "=" + Constant(value), sheet);
            // Cells named without a sheet are those of the sheet in front, and relative ones count from its first cell (measured: "=A1" is RC, whatever cell is active).
            return book.Names.SetLocal(name, text, front, default, sheet, isByNumbers ? ReferenceStyle.R1C1 : ReferenceStyle.A1, isLocal ? null : Culture.EnUS);
        }
        catch (Exception e) when (e is ArgumentException or FormatException or InvalidOperationException)
        {
            throw ExcelErrors.Failed(e.Message);
        }
    }

    /// <summary>A value as a constant of a formula.</summary>
    static string Constant(VbaValue value)
    {
        if (value.AsArray is not { } many)
        {
            var cell = CellValues.From(value);
            return cell.Kind switch
            {
                ValueKind.Text => "\"" + cell.Text.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"",
                ValueKind.Logical => cell.Logical ? "TRUE" : "FALSE",
                ValueKind.Error => cell.Error.Text(),
                _ => Culture.EnUS.General(cell.Number, 21),
            };
        }
        if (many.Rank == 1)
            return "{" + string.Join(",", Enumerable.Range(0, many.Length).Select(i => Constant(many.ElementAt(i)))) + "}";
        return "{" + string.Join(";", Enumerable.Range(many.Lower(), many.Upper() - many.Lower() + 1).Select(r => string.Join(",", Enumerable.Range(many.Lower(1), many.Upper(1) - many.Lower(1) + 1).Select(c => Constant(many[r, c]))))) + "}";
    }
}
