using System.Collections;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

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

    /// <summary>Whether the name is that of a function on a macro sheet, which Excel lets formulas call.</summary>
    public bool IsMacroFunction => (string?)Markup?.Attribute("function") is "1" or "true";

    /// <summary>The group Excel lists a macro sheet's function in, by its English name ("Financial", "User Defined") or as the workbook calls it (<see cref="Workbook.FunctionGroups"/>); null for other names.</summary>
    public string? FunctionGroup => !IsMacroFunction || Book == null ? null
        : Book.FunctionGroup(uint.TryParse((string?)Markup!.Attribute("functionGroupId"), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var id) ? id : 0);

    /// <summary>The workbook, once the name is one of its names.</summary>
    internal Workbook? Book;

    /// <summary>The name's element as the file wrote it: what else it says (a comment, a function group) is kept when the names are written again.</summary>
    internal System.Xml.Linq.XElement? Markup { get; init; }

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

    internal DefinedNames.Kept Keep() => new(this, Name, Text, hidden, comment);

    internal void Restore(in DefinedNames.Kept kept)
    {
        (Name, Text, hidden, comment) = (kept.Called, kept.Text, kept.Hidden, kept.Comment);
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
    internal readonly record struct Kept(DefinedName Name, string Called, string Text, bool Hidden, string? Comment);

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
        if (sheet != null && index.TryGetValue((name, sheet), out var local))
            return local;
        return index.TryGetValue((name, null), out var global) ? global : null;
    }

    /// <summary>A name of the workbook; null where there is none.</summary>
    public DefinedName? this[string name] => Find(name, null);

    /// <summary>
    /// Gives a name a formula, written as the file writes it, with or without the equals sign ("=Data!$A$2:$A$90",
    /// "0.19"); a name there already takes the new formula. With a sheet the name belongs to that sheet. Excel refuses
    /// a name with a space or other signs, one that begins with a digit, and one that reads as a cell (A1, R1C1).
    /// </summary>
    public DefinedName Set(string name, string formula, Worksheet? sheet = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(formula);
        formula = book.Numbered(TypedFormula.Prefixed(formula), 0, 0);
        if (!FormulaParser.IsName(name) && !name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException($"'{name}' cannot be a name: it has to begin with a letter or an underscore, have no spaces, and not read as a cell.", nameof(name));
        return Put(name, formula, sheet);
    }

    /// <summary>Gives a name a formula, whatever the name is.</summary>
    internal DefinedName Put(string name, string formula, Worksheet? sheet)
    {
        var text = formula.StartsWith('=') ? formula[1..] : formula;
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
        return existing;
    }

    /// <summary>Takes a name away; false where there was none.</summary>
    public bool Remove(string name, Worksheet? sheet = null)
    {
        if (!index.Remove((name, sheet), out var existing))
            return false;
        names.Remove(existing);
        book.NamesChanged();
        return true;
    }
}
