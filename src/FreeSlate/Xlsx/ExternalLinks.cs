using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

/// <summary>The other workbooks a workbook's formulas refer to, by their number in formulas ([1] is the first).</summary>
sealed class ExternalLinks
{
    static int versions;

    /// <summary>In the order of their numbers.</summary>
    public readonly List<ExternalBook> Books = [];

    /// <summary>The parts of links that were taken out, by the ids of the relationships that name them: they go with the next writing.</summary>
    public readonly List<string> Gone = [];

    /// <summary>Whether links came in, went or hold something else than their parts: these are to be written.</summary>
    public bool Changed;

    /// <param name="stories">What is known of the links beside their parts, where these are those of an earlier state of the workbook (<see cref="Tell"/>).</param>
    public ExternalLinks(Workbook book, string part, XDocument markup, Dictionary<string, ExternalBook.Story>? stories)
    {
        var root = markup.Root!;
        var main = root.Name.Namespace;
        foreach (var reference in root.Element(main + "externalReferences")?.Elements(main + "externalReference") ?? [])
        {
            var id = reference.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
            var relationship = id == null ? null : book.Package.Relationship(part, id);
            Books.Add(relationship is { External: false } && book.Package.Exists(relationship.Target) ? ExternalBook.Read(book, relationship.Target, id!) : new ExternalBook { Id = id });
            if (id != null && stories?.GetValueOrDefault(id) is { } story)
                Books[^1].Recall(story);
        }
        Renewed();
    }

    /// <summary>What is known of the links beside their parts, by the ids of the relationships that name these: a state of the workbook keeps it.</summary>
    public Dictionary<string, ExternalBook.Story>? Tell()
    {
        Dictionary<string, ExternalBook.Story>? stories = null;
        foreach (var book in Books)
        {
            if (book.Id is { } id && book.Tell() is { } story)
                (stories ??= [])[id] = story;
        }
        return stories;
    }

    /// <summary>What references found out about sheets of other workbooks holds as long as this stays; no two objects have the same.</summary>
    int version;

    /// <summary>The sheets the links have kept values of are others now, or some more.</summary>
    public void Renewed() => version = Interlocked.Increment(ref versions);

    /// <summary>Whether a formula names another workbook by its number: [1]One!A1, '[1]My Sheet'!A1, [1]!Total.</summary>
    public static bool NamesOne(string formula)
    {
        for (var at = formula.IndexOf('['); at >= 0; at = formula.IndexOf('[', at + 1))
        {
            var end = at + 1;
            while (end < formula.Length && char.IsAsciiDigit(formula[end]))
                end++;
            // What follows a column's name in a table's brackets (Sales[2024]) is no name.
            if (end > at + 1 && end + 1 < formula.Length && formula[end] == ']' && (char.IsLetterOrDigit(formula[end + 1]) || formula[end + 1] is '!' or '_'))
                return true;
        }
        return false;
    }

    /// <summary>Where the file of a linked object lies that names it by its number, and the program it belongs to; null where the workbook does not say.</summary>
    public (string Address, string Program)? Object(string number) =>
        Book(number) is { Kind: LinkSourceKind.Ole } link ? (link.Address, link.Program) : null;

    /// <summary>The place of the DDE link to a program about a subject; -1 where there is none.</summary>
    public int Dde(string program, string about) => Books.FindIndex(b => b.Kind == LinkSourceKind.Dde && string.Equals(b.Program, program, StringComparison.OrdinalIgnoreCase) && string.Equals(b.About, about, StringComparison.OrdinalIgnoreCase));

    /// <summary>The name of an item as the formula that asked for it first wrote it, behind the program and the subject with the bar between them; other names stay.</summary>
    public string Item(SheetPrefix prefix, string name) =>
        prefix.Book?.IndexOf('|') is > 0 and var bar && Dde(prefix.Book[..bar], prefix.Book[(bar + 1)..]) is >= 0 and var at
            ? Books[at].Items.Find(i => string.Equals(i.Name, name, StringComparison.OrdinalIgnoreCase)).Name ?? name : name;

    /// <summary>Another program gave an item of a DDE link a new value: the file keeps it.</summary>
    public void Keep(string program, string about, string name, Value value)
    {
        if (Dde(program, about) is not (>= 0 and var at) || Books[at].Items.FindIndex(i => string.Equals(i.Name, name, StringComparison.OrdinalIgnoreCase)) is not (>= 0 and var item))
            return;
        Books[at].Items[item] = (Books[at].Items[item].Name, value);
        Books[at].Changed = Changed = true;
    }

    /// <summary>How many other workbooks the file names, those it does not have a part for too.</summary>
    public int Count => Books.Count;

    /// <summary>The other workbook a formula names by its number; null where the file does not have it.</summary>
    public ExternalBook? Book(string number) =>
        int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var index) && index >= 1 && index <= Books.Count ? Books[index - 1] : null;

    sealed class Span(Worksheet first, Worksheet? last)
    {
        public readonly Worksheet First = first;
        public readonly Worksheet? Last = last;
    }

    /// <summary>A sheet of another workbook nothing is kept of.</summary>
    sealed class Lost(ExternalBook book, string sheet)
    {
        public Worksheet Of(RangeRef range) => book.Without(sheet, range);
    }

    /// <summary>
    /// A range of another workbook, or of several of its sheets, among the kept values: a cell without one is empty. Where
    /// the file does not know the sheet or keeps nothing of it, each cell is #REF! (Excel's answer to both, measured; a
    /// sheet that is only marked as kept, without a cell, has empty ones); of several sheets with such a one all is #REF!.
    /// </summary>
    public Value Refer(SheetPrefix prefix, RangeRef range)
    {
        if (prefix.BoundVersion != version)
        {
            prefix.Bound = Find(prefix);
            prefix.BoundVersion = version;
        }
        return prefix.Bound switch
        {
            Span span => Value.Of(new Reference(span.First, range, span.Last)),
            Lost lost => Value.Of(new Reference(lost.Of(range), range)),
            _ => Value.BadReference,
        };
    }

    object? Find(SheetPrefix prefix)
    {
        if (Book(prefix.Book!) is not { } book || prefix.First == null)
            return null;
        var (first, last) = (book.SheetIndex(prefix.First), book.SheetIndex(prefix.Last ?? prefix.First));
        if (first == last && book.Held(first) == null)
            return new Lost(book, prefix.First);
        if (first < 0 || last < 0)
            return null;
        for (var i = Math.Min(first, last); i <= Math.Max(first, last); i++)
        {
            if (book.Held(i) == null)
                return null;
        }
        return new Span(book.Held(first)!, first == last ? null : book.Held(last));
    }

    /// <summary>
    /// A name of another workbook: the kept values of the range it stands for. One that stands for something else is
    /// #REF!, one the file does not list #NAME? (measured: a constant or a formula by its name is #REF! while the other
    /// workbook is closed; [1]!Local, a name of its sheet One, and [1]One!Global, one of the workbook's, are #NAME?,
    /// [1]One!Local is the range).
    /// </summary>
    public Value Named(ExternalBook book, SheetPrefix prefix, string name)
    {
        var owner = prefix.First == null ? -1 : book.SheetIndex(prefix.First) is >= 0 and var index ? index : int.MaxValue;
        foreach (var (known, sheet, formula) in book.Names)
        {
            if (sheet != owner || formula == null || !string.Equals(known, name, StringComparison.OrdinalIgnoreCase))
                continue;
            return Range(formula) is { } reference ? Refer(new SheetPrefix("", prefix.Book, reference.Sheet!.First, reference.Sheet.Last), reference.Resolve(0, 0)) : Value.BadReference;
        }
        return Value.BadName;
    }

    /// <summary>The cells of the other workbook a name's formula stands for; null where it stands for something else.</summary>
    public static RefNode? Range(string formula) =>
        FormulaParser.TryParse(formula.StartsWith('=') ? formula[1..] : formula, 0, 0) is { Root: RefNode { Sheet: { Book: null, First: not null } } reference } ? reference : null;
}

/// <summary>What a workbook's formulas read of another one.</summary>
sealed class LinkUse
{
    readonly HashSet<(int Sheet, long Cell)> cells = [];
    readonly HashSet<(int Sheet, RangeRef Area)> areas = [];

    /// <summary>Whether something else than a cell or a name leads there (a chart, a rule, a button's macro): what says the link's number in a part of its own.</summary>
    public bool Fixed;

    /// <summary>The sheets formulas refer to, by their numbers.</summary>
    public readonly SortedSet<int> Sheets = [];

    /// <summary>The names formulas use, in capitals, with the number of the sheet they belong to (-1 for the workbook's).</summary>
    public readonly HashSet<(string Name, int Sheet)> Names = [];

    /// <summary>The cells and names of this workbook that read the other.</summary>
    public readonly List<(Worksheet Sheet, int Row, int Column)> Readers = [];

    /// <summary>Whether anything refers to it: cells, names, rules, charts, also a shape's macro.</summary>
    public bool Any;

    public void Add(int sheet, RangeRef range)
    {
        Sheets.Add(sheet);
        if (range.IsSingleCell)
            cells.Add((sheet, Grid.Key(range.Row, range.Column)));
        else
            areas.Add((sheet, range));
    }

    /// <summary>The ranges read, by sheet.</summary>
    public IEnumerable<(int Sheet, RangeRef Range)> Ranges =>
        cells.Select(c => (c.Sheet, new RangeRef(Grid.Cell(c.Cell).Row, Grid.Cell(c.Cell).Column, Grid.Cell(c.Cell).Row, Grid.Cell(c.Cell).Column))).Concat(areas);
}
