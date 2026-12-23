using System.Globalization;
using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// The tables a binary workbook keeps for its formulas: the workbooks they refer to (this one, the former add-in,
/// others) with their sheets and names, the pairs of sheets references name, and the names. A workbook's own names
/// come first in the order of the file; what formulas name and nothing defines is added as they are written, so the
/// tables are put down when all formulas are.
/// </summary>
sealed class FormulaTables : TokenTables
{
    internal enum LinkKind : byte { Own, AddIn, Other }

    /// <summary>A workbook formulas refer to.</summary>
    internal sealed class Link(LinkKind kind, int number)
    {
        public readonly LinkKind Kind = kind;

        /// <summary>The number of another workbook in formulas ([1]).</summary>
        public readonly int Number = number;

        /// <summary>The sheets the file knows of another workbook, and behind them the ones only formulas name.</summary>
        public readonly List<string> Sheets = [];

        /// <summary>The names of another workbook or of the add-in, each with its sheet (-1 for the workbook's), and behind them the ones only formulas name.</summary>
        public readonly List<(string Name, int Sheet)> Names = [];
    }

    /// <summary>A name of the workbook: one it defines, or one only formulas name.</summary>
    internal sealed class Named(string name, int scope, DefinedName? defined, NameKind kind)
    {
        public readonly string Name = name;

        /// <summary>The place of the sheet the name belongs to; -1 for the workbook's.</summary>
        public readonly int Scope = scope;

        /// <summary>What the workbook says of it; null for a name nothing defines.</summary>
        public readonly DefinedName? Defined = defined;

        public readonly NameKind Kind = kind;
    }

    internal enum NameKind : byte
    {
        /// <summary>A name of the workbook's.</summary>
        Defined,

        /// <summary>A name formulas use and nothing defines, or a function of the user's: it has no formula.</summary>
        Undefined,

        /// <summary>A function newer than the format (_xlfn.CONCAT): #NAME? where it is not known.</summary>
        Future,

        /// <summary>A parameter of LET or LAMBDA (_xlpm.x) or a function given as a value (_xleta.SUM).</summary>
        Parameter,
    }

    readonly Workbook book;
    readonly TokenFormat format;
    readonly Link own = new(LinkKind.Own, 0);
    Link? addIn;
    readonly Dictionary<string, int> sheets = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<(string Name, int Scope), int> names = new(new ByName());
    readonly Dictionary<(int Link, int First, int Last), int> places = [];
    readonly Dictionary<string, int> prefixes = new(StringComparer.Ordinal);
    readonly Dictionary<Table, uint> numbers = [];

    /// <summary>The place of the sheet the formulas written now stand on; -1 for a name of the workbook.</summary>
    int current = -1;

    /// <summary>The workbooks: this one first, the others in the order of their numbers, the add-in where formulas call it.</summary>
    public List<Link> Links { get; } = [];

    /// <summary>The table of sheets (Xti): each entry a workbook, the first sheet and the last; -1 for a lost sheet, -2 for the workbook's names.</summary>
    public List<(int Link, int First, int Last)> Places { get; } = [];

    /// <summary>The names; formulas count them from one.</summary>
    public List<Named> Names { get; } = [];

    sealed class ByName : IEqualityComparer<(string Name, int Scope)>
    {
        public bool Equals((string Name, int Scope) a, (string Name, int Scope) b) => a.Scope == b.Scope && string.Equals(a.Name, b.Name, StringComparison.OrdinalIgnoreCase);
        public int GetHashCode((string Name, int Scope) key) => StringComparer.OrdinalIgnoreCase.GetHashCode(key.Name) * 31 + key.Scope;
    }

    public FormulaTables(Workbook book, TokenFormat format)
    {
        (this.book, this.format) = (book, format);
        for (var i = 0; i < book.Sheets.Count; i++)
            sheets.TryAdd(book.Sheets[i].Name, i);
        Links.Add(own);
        for (var number = 1; number <= book.Links.Count; number++)
        {
            var link = new Link(LinkKind.Other, number);
            if (book.Links.Book(number.ToString(CultureInfo.InvariantCulture)) is { } other)
            {
                link.Sheets.AddRange(other.Sheets);
                link.Names.AddRange(other.Names.Select(n => (n.Name, n.Sheet)));
            }
            Links.Add(link);
        }
        foreach (var name in book.Names)
            Add(new Named(name.Name, name.Sheet == null ? -1 : book.IndexOf(name.Sheet), name, NameKind.Defined));
    }

    /// <summary>Says which sheet the formulas written next stand on; null for the names of the workbook.</summary>
    public void Stand(Worksheet? sheet) => current = sheet == null ? -1 : book.IndexOf(sheet);

    Worksheet? Standing => current >= 0 ? book.Sheets[current] : null;

    int Add(Named name)
    {
        Names.Add(name);
        names.TryAdd((name.Name, name.Scope), Names.Count);
        return Names.Count;
    }

    int Place(int link, int first, int last)
    {
        if (!places.TryGetValue((link, first, last), out var place))
        {
            places.Add((link, first, last), place = Places.Count);
            Places.Add((link, first, last));
        }
        return place;
    }

    public override int Sheet(Worksheet sheet) => book.IndexOf(sheet) is >= 0 and var index ? Place(0, index, index) : LostSheet;

    public override int OwnSheet => current >= 0 ? Place(0, current, current) : LostSheet;

    public override int LostSheet => Place(0, -1, -1);

    public override int Sheets(SheetPrefix prefix)
    {
        // Cells of the workbook without a sheet ([0]!A1) are ones of its names' entry.
        if (prefix.First == null)
            return Linked(prefix) is { Kind: LinkKind.Own } ? Place(0, -2, -2) : -1;
        if (prefixes.TryGetValue(prefix.Text, out var known))
            return known;
        var found = Find(prefix);
        prefixes.Add(prefix.Text, found);
        return found;
    }

    int Find(SheetPrefix prefix)
    {
        if (Linked(prefix) is not { } link)
            return -1;
        int first, last;
        if (link.Kind == LinkKind.Own)
        {
            if (!sheets.TryGetValue(prefix.First!, out first) || !sheets.TryGetValue(prefix.Last ?? prefix.First!, out last))
                return -1;
        }
        else
            (first, last) = (Known(link, prefix.First!), Known(link, prefix.Last ?? prefix.First!));
        return Place(Links.IndexOf(link), Math.Min(first, last), Math.Max(first, last));
    }

    /// <summary>The workbook a prefix names: this one for none or [0], another by its number.</summary>
    Link? Linked(SheetPrefix prefix)
    {
        if (prefix.Book is null or "0")
            return own;
        if (!int.TryParse(prefix.Book, NumberStyles.None, CultureInfo.InvariantCulture, out var number))
            number = ByFile(prefix.Book);
        return number >= 1 ? Links.Find(l => l.Kind == LinkKind.Other && l.Number == number) : null;
    }

    /// <summary>
    /// The number of the link to a workbook a formula names by its file: other programs write [rates.xlsx]Data!A1 where Excel
    /// has [1]Data!A1, and Excel finds the link by the name (measured). 0 where none leads there.
    /// </summary>
    int ByFile(string file)
    {
        for (var i = 0; i < book.Links.Count; i++)
        {
            if (book.Links.Books[i] is { Kind: LinkSourceKind.Workbook } link && LinkPath.Split(LinkPath.Shown(link.Address, null)).File.Equals(file, StringComparison.OrdinalIgnoreCase))
                return i + 1;
        }
        return 0;
    }

    /// <summary>The place of a sheet of another workbook, which is added where the file does not know it.</summary>
    static int Known(Link link, string sheet)
    {
        var index = link.Sheets.FindIndex(s => string.Equals(s, sheet, StringComparison.OrdinalIgnoreCase));
        if (index < 0)
        {
            index = link.Sheets.Count;
            link.Sheets.Add(sheet);
        }
        return index;
    }

    public override int Name(string name, bool called)
    {
        if (current >= 0 && names.TryGetValue((name, current), out var local))
            return local;
        if (names.TryGetValue((name, -1), out var found))
            return found;
        var kind = name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) ? NameKind.Future
            : name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) || name.StartsWith("_xleta.", StringComparison.OrdinalIgnoreCase)
              || name.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase) ? NameKind.Parameter
            : NameKind.Undefined;
        return Add(new Named(name, -1, null, kind));
    }

    public override (int Sheets, int Name) Name(SheetPrefix prefix, string name, bool called)
    {
        if (Linked(prefix) is not { } link)
            return (LostSheet, Name(name, called));
        if (link.Kind == LinkKind.Own)
        {
            var place = Place(0, -2, -2);
            if (prefix.First == null)
                return (place, names.TryGetValue((name, -1), out var global) ? global : Add(new Named(name, -1, null, NameKind.Undefined)));
            if (!sheets.TryGetValue(prefix.First, out var scope))
                return (place, Name(name, called));
            // A sheet's own name; the workbook's where the sheet has none and the workbook defines one.
            return (place, names.TryGetValue((name, scope), out var known) || names.TryGetValue((name, -1), out known) && Names[known - 1].Defined != null
                ? known : Add(new Named(name, scope, null, NameKind.Undefined)));
        }
        var sheet = prefix.First == null ? -1 : Known(link, prefix.First);
        return (Place(Links.IndexOf(link), -2, -2), NumberOf(link, name, sheet));
    }

    /// <summary>The number of a name of another workbook or the add-in, which is added where the file does not know it.</summary>
    static int NumberOf(Link link, string name, int sheet)
    {
        var index = link.Names.FindIndex(n => n.Sheet == sheet && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase));
        if (index < 0)
        {
            index = link.Names.Count;
            link.Names.Add((name, sheet));
        }
        return index + 1;
    }

    public override (int Sheets, int Name) AddIn(string function)
    {
        if (addIn == null)
            Links.Add(addIn = new Link(LinkKind.AddIn, 0));
        return (Place(Links.IndexOf(addIn), -2, -2), NumberOf(addIn, function, -1));
    }

    public override Table? Table(string? name, int row, int column) =>
        name != null ? book.Tables[name] : Standing is { } sheet ? book.Tables.At(sheet, row, column) : null;

    public override uint Number(Table table)
    {
        if (!numbers.TryGetValue(table, out var number))
            numbers.Add(table, number = table.Number);
        return number;
    }

    public override bool Several(Node part, int row, int column) =>
        Standing is { } sheet && book.Calculator.MayBeSeveral(part, sheet, row, column);

    public override bool MakesFunction(string name) =>
        format == TokenFormat.Xls && book.Names.Find(name, Standing)?.Parts?.Root is FunctionNode function && Functions.Plain(function.Name).Equals("LAMBDA", StringComparison.OrdinalIgnoreCase);
}
