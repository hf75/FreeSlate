using System.Collections;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

/// <summary>What begins at the cell of a macro sheet a name means.</summary>
public enum MacroNameKind
{
    /// <summary>Nothing: the name stands for its cells alone, as all names of cells that are on no macro sheet.</summary>
    None,

    /// <summary>A function formulas may call.</summary>
    Function,

    /// <summary>A command: a macro the user runs.</summary>
    Command,
}

/// <summary>
/// A defined name: a name for a formula, most often for a range ("Sales" for Data!$A$2:$A$90), also for a constant or
/// a function made by LAMBDA. A name belongs to the workbook or to one sheet; a sheet's name wins on its sheet.
/// </summary>
public sealed class DefinedName
{
    internal DefinedName(string name, Worksheet? sheet, string text)
    {
        Name = name;
        Sheet = sheet;
        Text = text;
    }

    public string Name { get; internal set; }

    /// <summary>The sheet the name belongs to; null for a name of the workbook.</summary>
    public Worksheet? Sheet { get; }

    /// <summary>The name's formula as the file writes it, without the equals sign.</summary>
    internal string Text { get; set; }

    /// <summary>The name's formula as the file writes it, with the equals sign in front ("=Data!$A$2:$A$90").</summary>
    public string Formula => "=" + Text;

    /// <summary>
    /// The name's formula in the file's words with relative references as they read where a cell is the active one
    /// (Excel's RefersTo and RefersToR1C1): they are counted from the cell that uses the name, so that a name for the
    /// cell to the left is "=Data!C30" for D30 and "=Data!E40" for F40, and by numbers "=Data!RC[-1]" for both.
    /// </summary>
    public string RefersTo(CellRef active, ReferenceStyle style = ReferenceStyle.A1) =>
        "=" + (Parts is { } parts ? FormulaWriter.Write(parts, active.Row, active.Column, style == ReferenceStyle.R1C1) : Text);

    /// <summary>The name's formula as Excel shows it to a user of the workbook's language where a cell is the active one (RefersToLocal, RefersToR1C1Local).</summary>
    /// <param name="style">How cells are named: as the workbook shows them (<see cref="Workbook.ReferenceStyle"/>) where it is left out.</param>
    /// <param name="culture">Another language than the workbook's.</param>
    public string RefersToLocal(CellRef active, ReferenceStyle? style = null, Culture? culture = null) =>
        "=" + (Parts is { } parts ? FormulaWriter.Show(Languages.MacroNames.Shown(Book != null && Text.Contains('[') ? Book.WithPaths(parts) : parts, culture ?? Book?.Culture ?? Culture.EnUS), active.Row, active.Column, culture ?? Book?.Culture ?? Culture.EnUS, null, (style ?? Book?.ReferenceStyle) == ReferenceStyle.R1C1) : Text);

    /// <summary>Whether the name is hidden from the user's lists of names.</summary>
    public bool Hidden
    {
        get => hidden;
        set
        {
            hidden = value;
            Book?.NamesChanged();
        }
    }

    bool hidden;

    /// <summary>What the workbook's author notes about the name; null for nothing.</summary>
    public string? Comment
    {
        get => comment ?? (string?)Markup?.Attribute("comment");
        set
        {
            comment = value ?? "";
            Book?.NamesChanged();
        }
    }

    string? comment;

    /// <summary>What begins at the cell of a macro sheet the name means (Excel 4): a function that formulas call, or a command, which Excel shows among its macros. A macro runs by its name whatever this says.</summary>
    public MacroNameKind MacroKind
    {
        get => macroKind ?? (Is("function") ? MacroNameKind.Function : Is("xlm") ? MacroNameKind.Command : MacroNameKind.None);
        set
        {
            macroKind = value;
            Book?.NamesChanged();
        }
    }

    MacroNameKind? macroKind;

    bool Is(string attribute) => (string?)Markup?.Attribute(attribute) is "1" or "true";

    /// <summary>The key that runs the macro of a macro sheet together with Ctrl, a capital letter with Shift as well; null for none.</summary>
    public char? ShortcutKey
    {
        get => shortcutKey is { } own ? own == '\0' ? null : own : (string?)Markup?.Attribute("shortcutKey") is [var letter, ..] ? letter : null;
        set
        {
            shortcutKey = value ?? '\0';
            Book?.NamesChanged();
        }
    }

    char? shortcutKey;

    /// <summary>The group a macro gave the function of a macro sheet, by its number or its English name; null where the file says it.</summary>
    internal string? Group
    {
        get => group;
        set
        {
            group = value;
            Book?.NamesChanged();
        }
    }

    string? group;

    /// <summary>Whether the name is that of a function on a macro sheet, which Excel lets formulas call.</summary>
    public bool IsMacroFunction => MacroKind == MacroNameKind.Function;

    /// <summary>The group Excel lists a macro sheet's function in, by its English name ("Financial", "User Defined") or as the workbook calls it (<see cref="Workbook.FunctionGroups"/>); null for other names.</summary>
    public string? FunctionGroup => !IsMacroFunction || Book == null ? null
        : Book.FunctionGroup(uint.TryParse((string?)Markup?.Attribute("functionGroupId"), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var id) ? id : 0);

    /// <summary>The workbook, once the name is one of its names.</summary>
    internal Workbook? Book;

    /// <summary>Whether the file has the name not among its names, but as that of a range of data (table:database-range of an OpenDocument file) which is no table for its first row holds no headings.</summary>
    internal bool OfData;

    /// <summary>The name's element as the file wrote it: what else it says (a comment, a function group) is kept when the names are written again.</summary>
    internal System.Xml.Linq.XElement? Markup { get; init; }

    /// <summary>
    /// Whether the name only says that there is a function of a module of the name: files of the older kind have one for each function a formula calls, which stands for nothing else.
    /// </summary>
    internal bool IsMacro => Text is "" or "#NAME?" && (marked ??= (Markup?.Attribute("vbProcedure") ?? Markup?.Attribute("function"))?.Value is "1" or "true");

    bool? marked;

    /// <summary>Whether the name is one of Excel's own (the print area, the filter's range): their names begin with _xlnm.</summary>
    public bool IsBuiltIn => Name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase);

    object? parsed;
    static readonly object Unreadable = new();

    /// <summary>
    /// The formula read into its parts, null where it cannot be read. A relative reference in a name is written as it
    /// reads at the sheet's first cell and counts from the cell that uses the name.
    /// </summary>
    internal ParsedFormula? Parts
    {
        get
        {
            parsed ??= Text.Length == 0 ? Unreadable : (object?)FormulaParser.TryParse(Text, 0, 0) ?? Unreadable;
            return parsed as ParsedFormula;
        }
    }

    internal void Reset() => parsed = null;

    /// <summary>What the name's element says beside its formula, with what was set since it was read.</summary>
    internal System.Xml.Linq.XElement Said()
    {
        var said = Markup != null ? new System.Xml.Linq.XElement(Markup) : new System.Xml.Linq.XElement("definedName");
        WriteMacro(said);
        return said;
    }

    /// <summary>What the element of the name says of macros of macro sheets, where a program or a macro said another thing than the file.</summary>
    internal void WriteMacro(System.Xml.Linq.XElement written)
    {
        if (macroKind is { } kind)
        {
            written.SetAttributeValue("function", kind == MacroNameKind.Function ? "1" : null);
            written.SetAttributeValue("xlm", kind == MacroNameKind.None ? null : "1");
            if (kind == MacroNameKind.None)
                written.SetAttributeValue("functionGroupId", null);
            else if (group != null || written.Attribute("functionGroupId") == null)
                written.SetAttributeValue("functionGroupId", GroupNumber());
        }
        if (shortcutKey is { } key)
            written.SetAttributeValue("shortcutKey", key == '\0' ? null : key.ToString());
    }

    /// <summary>The number of the group a macro gave the function; 14, the user's own, where Excel has none of the name.</summary>
    string GroupNumber()
    {
        const int Own = 14;
        var number = uint.TryParse(group, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var given) && given <= Own ? given : Own;
        for (var id = 0u; group != null && id < Own; id++)
        {
            if (string.Equals(Book?.FunctionGroup(id), group, StringComparison.OrdinalIgnoreCase))
                number = id;
        }
        return number.ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    internal DefinedNames.Kept Keep() => new(this, Name, Text, hidden, comment, macroKind, shortcutKey, group);

    internal void Restore(in DefinedNames.Kept kept)
    {
        (Name, Text, hidden, comment, macroKind, shortcutKey, group) = (kept.Called, kept.Text, kept.Hidden, kept.Comment, kept.MacroKind, kept.ShortcutKey, kept.Group);
        Reset();
    }

    public override string ToString() => Sheet == null ? Name : $"{Sheet.Name}!{Name}";
}

/// <summary>The defined names of a workbook.</summary>
public sealed partial class DefinedNames : IReadOnlyCollection<DefinedName>
{
    readonly Workbook book;
    readonly List<DefinedName> names = [];
    readonly Dictionary<(string Name, Worksheet? Sheet), DefinedName> index = new(new Comparer());

    sealed class Comparer : IEqualityComparer<(string Name, Worksheet? Sheet)>
    {
        public bool Equals((string Name, Worksheet? Sheet) a, (string Name, Worksheet? Sheet) b) =>
            ReferenceEquals(a.Sheet, b.Sheet) && string.Equals(a.Name, b.Name, StringComparison.OrdinalIgnoreCase);

        public int GetHashCode((string Name, Worksheet? Sheet) key) => StringComparer.OrdinalIgnoreCase.GetHashCode(key.Name);
    }

    internal DefinedNames(Workbook book) => this.book = book;

    /// <summary>A name with what it says at a moment.</summary>
    internal readonly record struct Kept(DefinedName Name, string Called, string Text, bool Hidden, string? Comment, MacroNameKind? MacroKind, char? ShortcutKey, string? Group);

    internal Kept[] Take()
    {
        var kept = new Kept[names.Count];
        for (var i = 0; i < kept.Length; i++)
            kept[i] = names[i].Keep();
        return kept;
    }

    /// <summary>Gives the workbook the names it had with what they said; whether they are others than before.</summary>
    internal bool Restore(Kept[] kept)
    {
        if (Take().AsSpan().SequenceEqual(kept))
            return false;
        names.Clear();
        index.Clear();
        foreach (var name in kept)
        {
            name.Name.Restore(name);
            Load(name.Name);
        }
        return true;
    }

    /// <summary>Adds a name read from the file.</summary>
    internal void Load(DefinedName name)
    {
        names.Add(name);
        index[(name.Name, name.Sheet)] = name;
        name.Book = book;
    }

    public int Count => names.Count;

    public IEnumerator<DefinedName> GetEnumerator() => names.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>The name a formula on a sheet means: the sheet's own, else the workbook's; null where there is none.</summary>
    public DefinedName? Find(string name, Worksheet? sheet)
    {
        if (names.Count == 0)
            return null;
        if (sheet != null && index.TryGetValue((name, sheet), out var local) || index.TryGetValue((name, null), out local))
            return local;
        return Plain(name) is var plain && plain.Length < name.Length ? Find(plain, sheet) : null;
    }

    /// <summary>
    /// A name of a file without the prefix that stands before one that would read as something else (<see cref="FormulaParser.Filed"/>). Excel takes it
    /// from every name but those it keeps for itself (measured: _xlnm.Print_Area_0 is the name Print_Area_0).
    /// </summary>
    internal static string Plain(string name) =>
        name.Length > FormulaParser.CellPrefix.Length && name.StartsWith(FormulaParser.CellPrefix, StringComparison.OrdinalIgnoreCase)
        && !Array.Exists(BuiltIn, own => name.AsSpan(FormulaParser.CellPrefix.Length).Equals(own, StringComparison.OrdinalIgnoreCase)) ? name[FormulaParser.CellPrefix.Length..] : name;

    /// <summary>A name of the workbook; null where there is none.</summary>
    public DefinedName? this[string name] => Find(name, null);

    /// <summary>
    /// Gives a name a formula, written as the file writes it, with or without the equals sign ("=Data!$A$2:$A$90",
    /// "0.19"); a name there already takes the new formula. With a sheet the name belongs to that sheet. Excel refuses
    /// a name with a space or other signs, one that begins with a digit, and one that reads as a cell, by letters or
    /// by numbers, in English or the workbook's language (A1, R1C1, R, C; Z1S1, Z, S in German). A reference that names
    /// no sheet means the one the name belongs to, for a name of the workbook the active one, and gets its name; it means
    /// the sheet the name is used on with an exclamation mark alone before it ("=!$B$2").
    /// </summary>
    /// <param name="style">How the formula names cells: in A1 relative references are written as they read at the sheet's first cell, by numbers as distances ("=Data!RC[-1]", the cell to the left of the one that uses the name).</param>
    public DefinedName Set(string name, string formula, Worksheet? sheet = null, ReferenceStyle style = ReferenceStyle.A1)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(formula);
        CheckName(name);
        return Put(name, OnSheet(book.Completed(Notation.Read(formula.StartsWith('=') ? formula[1..] : formula, 0, 0, style, other => Find(other, sheet) != null), sheet, 0, 0), sheet), sheet);
    }

    /// <summary>A name's formula with the sheets of its references: Excel opens no workbook in which one names none (measured).</summary>
    string OnSheet(string formula, Worksheet? sheet) =>
        (sheet ?? (book.Sheets.Count > 0 ? book.ActiveSheet : null)) is { } home && FormulaParser.TryParse(formula, 0, 0) is { } parts && Notation.On(home, parts) is var placed && !ReferenceEquals(placed, parts)
            ? FormulaWriter.Write(placed, 0, 0) : formula;

    /// <summary>
    /// Gives a name a formula as a user types it in Excel's name manager: in the workbook's language ("=SUMME($A$1:$A$9)"),
    /// relative references counted from the active cell, those without a sheet meant for the active one, whose name
    /// Excel puts before them ("=SUMME(Data!$A$1:$A$9)"). A text that is no formula is a constant, read as if it were
    /// typed into a cell, in the workbook's language whatever that of the formula.
    /// </summary>
    /// <param name="active">The sheet on which the name is given.</param>
    /// <param name="at">The active cell.</param>
    /// <param name="sheet">The sheet the name belongs to; null for a name of the workbook.</param>
    /// <param name="style">How the formula names cells: as the workbook shows them (<see cref="Workbook.ReferenceStyle"/>) where it is left out.</param>
    /// <param name="culture">Another language than the workbook's.</param>
    /// <exception cref="FormatException">The text is no formula.</exception>
    public DefinedName SetLocal(string name, string formula, Worksheet active, CellRef at = default, Worksheet? sheet = null, ReferenceStyle? style = null, Culture? culture = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(formula);
        ArgumentNullException.ThrowIfNull(active);
        CheckName(name);
        return Put(name, formula.StartsWith('=') ? book.Numbered(Typed(formula), 0, 0) : Constant(formula), sheet);

        string Typed(string text) =>
            FormulaWriter.Write(Notation.On(active, FormulaParser.Parse(active.FormulaFromLocal(text, at, null, style, culture, true), at.Row, at.Column)), 0, 0);

        // Measured in German: 1.5 is =46143 (the first of May), 5% is =0.05, 1 1/2 is =1.5, WAHR is =TRUE and TRUE is
        // ="TRUE", #NV is =#N/A, abc is ="abc", nothing is a formula of nothing; what begins with a sign and is no
        // value is a formula as in a cell (-abc is =-abc), except that one of cells (+A1) is refused, and anything
        // behind an at sign (@abc, @5); a sign alone is a text.
        string Constant(string text)
        {
            if (text.Length == 0)
                return "";
            var value = book.Culture.ReadEntry(text, book.Date1904, (book.Clock?.Invoke() ?? DateTime.Now).Year, true, out _);
            return value.Kind switch
            {
                ValueKind.Number => FormulaWriter.Number(value.Number, Culture.EnUS),
                ValueKind.Logical => value.Logical ? "TRUE" : "FALSE",
                ValueKind.Error => value.Error.Text(),
                _ when text.Length > 1 && text[0] is '+' or '-' or '@' => text[0] == '@' || Typed("=" + text) is var signed && Editing.Mentions.Of(FormulaParser.Parse(signed, 0, 0)).Sheets.Count > 0
                    ? throw new FormatException($"'{text}' is neither a formula nor a value.") : signed,
                _ => "\"" + text.Replace("\"", "\"\"") + "\"",
            };
        }
    }

    /// <summary>
    /// Refuses what is no name, and the name of a table, which stands for the table in every formula. The names Excel
    /// keeps for itself are taken as files write them (_xlnm.Print_Area), by which Excel gives them to no one.
    /// </summary>
    void CheckName(string name)
    {
        if (!FormulaParser.IsName(name, book.Culture) && !(name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) && Array.Exists(BuiltIn, b => name.AsSpan(6).Equals(b, StringComparison.OrdinalIgnoreCase))))
            throw new ArgumentException($"'{name}' cannot be a name: it has to begin with a letter or an underscore, have no spaces, and not read as a cell.", nameof(name));
        if (book.Tables[name] != null)
            throw new ArgumentException($"'{name}' is the name of a table.", nameof(name));
    }

    /// <summary>The names Excel has a use for itself (ECMA-376 part 1, 18.2.5).</summary>
    static readonly string[] BuiltIn =
    [
        "Print_Area", "Print_Titles", "Criteria", "_FilterDatabase", "Extract", "Consolidate_Area", "Database", "Sheet_Title",
        "Auto_Open", "Auto_Close", "Auto_Activate", "Auto_Deactivate", "Recorder", "Data_Form",
    ];

    /// <summary>Gives a name a formula, whatever the name is.</summary>
    internal DefinedName Put(string name, string formula, Worksheet? sheet)
    {
        var text = formula.StartsWith('=') ? formula[1..] : formula;
        if (text.Length > Openable.LongestFormula)
            throw new FormatException("A formula has no more than 8,192 characters, the equals sign among them.");
        if (index.TryGetValue((name, sheet), out var existing))
        {
            existing.Text = text;
            existing.Reset();
        }
        else
        {
            existing = new DefinedName(name, sheet, text);
            Load(existing);
        }
        book.NamesChanged();
        Latest(existing);
        return existing;
    }

    /// <summary>Takes a name away; false where there was none.</summary>
    public bool Remove(string name, Worksheet? sheet = null)
    {
        if (!index.Remove((name, sheet), out var existing))
            return false;
        names.Remove(existing);
        book.NamesChanged();
        Latest();
        return true;
    }
}
