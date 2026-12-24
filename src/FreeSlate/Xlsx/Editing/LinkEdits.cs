using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>Goes through all that refers to other workbooks: cells, names, rules, charts.</summary>
sealed class LinkUses : NodeRewriter
{
    readonly ExternalLinks links;
    readonly LinkUse[] uses;

    // The names of this workbook that lead to other ones, by themselves or through others: the links' places.
    readonly Dictionary<DefinedName, HashSet<int>> names = [];
    readonly Workbook book;
    Worksheet? sheet;
    int row, column;
    readonly HashSet<int> met = [];

    LinkUses(Workbook book)
    {
        (this.book, links) = (book, book.Links);
        uses = [.. links.Books.Select(_ => new LinkUse())];
    }

    /// <summary>
    /// What the workbook's formulas read of each link, in the order of the links; the cells whose formulas lead there, also
    /// those that do so only through a defined name (measured: breaking a link makes values of those too).
    /// </summary>
    public static LinkUse[] Of(Workbook book)
    {
        var walk = new LinkUses(book);
        foreach (var name in book.Names)
            walk.Through(name, 0);
        foreach (var sheet in book.Sheets.Where(s => s.HasCells))
        {
            sheet.Load();
            walk.sheet = sheet;
            var cells = sheet.Cells;
            for (var r = 0; r < cells.RowCount; r++)
            {
                if (cells.Row(r) is not { } line)
                    continue;
                for (var i = 0; i < line.Count; i++)
                {
                    if (line.Cells[i].Formula is not { } formula || !walk.Concerns(formula.Text) || FormulaText.Parts(formula) is not { } parts)
                        continue;
                    (walk.row, walk.column) = (r, line.Cells[i].Column);
                    foreach (var link in walk.Met(parts))
                        walk.uses[link].Readers.Add((sheet, r, walk.column));
                }
            }
            (walk.row, walk.column) = (0, 0);
            foreach (var part in sheet.Part == null ? [] : book.Package.Relationships(sheet.Part).Where(r => r.Is("table") && !r.External && book.Package.Exists(r.Target)))
                walk.Others(book.Package.ReadXml(part.Target).Root!);
            foreach (var section in sheet.Sections)
            {
                if (section.Name is "conditionalFormatting" or "dataValidations" or "extLst" && section.Markup is { } markup && markup.Contains('[') && SheetMarkup.Parse(markup) is { } element)
                    walk.Others(element);
            }
        }
        walk.sheet = null;
        foreach (var chart in SheetEdits.ChartParts(book.Package))
            walk.Others(book.Package.ReadXml(chart).Root!);
        foreach (var number in book.NumberedPlaces())
        {
            if (number < 1 || number > walk.uses.Length)
                continue;
            walk.uses[number - 1].Any = walk.uses[number - 1].Fixed = true;
            // Of a workbook that is known by its macros alone Excel marks the only sheet as one it could not read.
            if (walk.links.Books[number - 1] is { New: true, Updated: false, Sheets.Count: 1 })
                walk.uses[number - 1].Sheets.Add(0);
        }
        return walk.uses;
    }

    bool Concerns(string text) => text.Contains('[') || names.Count > 0;

    void Others(XElement element)
    {
        foreach (var formula in element.Descendants().Where(e => e.Name.LocalName is "formula" or "formula1" or "formula2" or "f" or "calculatedColumnFormula" or "totalsRowFormula" && !e.HasElements && e.Value.Contains('[')))
        {
            if (FormulaParser.TryParse(formula.Value, 0, 0) is not { } parts)
                continue;
            foreach (var link in Met(parts))
                uses[link].Fixed = true;
        }
    }

    /// <summary>The links a formula leads to, which are told what it reads.</summary>
    HashSet<int> Met(ParsedFormula parts)
    {
        met.Clear();
        Visit(parts.Root);
        foreach (var link in met)
            uses[link].Any = true;
        return met;
    }

    /// <summary>
    /// Gives a chart's series the numbers and texts it shows in the place of references to a workbook, by its number:
    /// a range of numbers with its cache is a list of them, a series' name its text (measured with a broken link).
    /// Whether the chart had any.
    /// </summary>
    public static bool Freeze(XElement chart, string number)
    {
        var any = false;
        foreach (var formula in chart.Descendants().Where(e => e.Name.LocalName == "f" && !e.HasElements && e.Value.Contains('[')).ToList())
        {
            if (formula.Parent is not { Parent: { } holder } reference || FormulaParser.TryParse(formula.Value, 0, 0) is not { } parts || !Mentions.Of(parts).Sheets.Exists(s => s.Book == number))
                continue;
            var main = reference.Name.Namespace;
            var cache = reference.Elements().FirstOrDefault(e => e.Name.LocalName is "numCache" or "strCache" or "multiLvlStrCache");
            string First() => cache?.Descendants(main + "v").FirstOrDefault()?.Value ?? "";
            switch (reference.Name.LocalName)
            {
                case "strRef" when holder.Name.LocalName == "tx" && holder.Parent?.Name.LocalName == "ser":
                    reference.ReplaceWith(new XElement(main + "v", First()));
                    break;
                case "strRef" when holder.Name.LocalName == "tx":
                    {
                        // A title shows the text as one typed.
                        XNamespace text = "http://schemas.openxmlformats.org/drawingml/2006/main";
                        reference.ReplaceWith(new XElement(main + "rich", new XElement(text + "bodyPr"), new XElement(text + "p", new XElement(text + "r", new XElement(text + "t", First())))));
                        break;
                    }
                case "numRef":
                    reference.ReplaceWith(new XElement(main + "numLit", cache?.Elements() ?? [new XElement(main + "ptCount", new XAttribute("val", 0))]));
                    break;
                case "strRef":
                    reference.ReplaceWith(new XElement(main + "strLit", cache?.Elements() ?? [new XElement(main + "ptCount", new XAttribute("val", 0))]));
                    break;
                case "multiLvlStrRef":
                    // Lists have one level: the one next to the axis.
                    reference.ReplaceWith(new XElement(main + "strLit", cache?.Element(main + "ptCount"), cache?.Element(main + "lvl")?.Elements()));
                    break;
                default:
                    // The charts of 2016 have no lists without a reference.
                    continue;
            }
            any = true;
        }
        return any;
    }

    void Through(DefinedName name, int depth)
    {
        if (depth > 64 || names.ContainsKey(name) || name.Parts is not { } parts)
            return;
        var own = Mentions.Of(parts);
        var found = new HashSet<int>();
        if (name.Text.Contains('['))
        {
            found.UnionWith(Met(parts));
        }
        foreach (var inner in own.Names)
        {
            if (book.Names.Find(inner, name.Sheet) is not { } other || ReferenceEquals(other, name))
                continue;
            Through(other, depth + 1);
            if (names.TryGetValue(other, out var further))
                found.UnionWith(further);
        }
        if (found.Count > 0)
            names[name] = found;
    }

    protected override Node Reference(RefNode node)
    {
        if (node.Sheet?.Book is { } number && Place(number) is >= 0 and var link)
        {
            met.Add(link);
            Reads(link, node.Sheet, node.Resolve(row, column));
        }
        return node;
    }

    void Reads(int link, SheetPrefix prefix, RangeRef range)
    {
        var other = links.Books[link];
        if (prefix.First == null || other.SheetIndex(prefix.First) is not (>= 0 and var first))
            return;
        var last = prefix.Last == null ? first : other.SheetIndex(prefix.Last);
        for (var i = Math.Min(first, last); last >= 0 && i <= Math.Max(first, last); i++)
            uses[link].Add(i, range);
    }

    protected override Node Named(NameNode node)
    {
        if (node.Sheet?.Book is { } number)
        {
            if (Place(number) is not (>= 0 and var link))
                return node;
            met.Add(link);
            var other = links.Books[link];
            var owner = node.Sheet.First == null ? -1 : other.SheetIndex(node.Sheet.First);
            uses[link].Names.Add((node.Name.ToUpperInvariant(), owner));
            foreach (var (name, of, formula) in other.Names)
            {
                if (of == owner && formula != null && string.Equals(name, node.Name, StringComparison.OrdinalIgnoreCase) && ExternalLinks.Range(formula) is { } range)
                    Reads(link, range.Sheet!, range.Resolve(0, 0));
            }
        }
        else if (names.Count > 0 && book.Names.Find(node.Name, node.Sheet?.First is { } first ? book.Sheet(first) : sheet) is { } own && names.TryGetValue(own, out var through))
            met.UnionWith(through);
        return node;
    }

    protected override Node Table(TableRefNode table)
    {
        if (table.Table is { } named && named.LastIndexOf('!') is > 0 and var mark && FormulaParser.PrefixOf(named[..mark]).Book is { } number && Place(number) is >= 0 and var link)
            met.Add(link);
        return table;
    }

    /// <summary>A function of another workbook's macros: [1]!Rate(A1).</summary>
    protected override Node Called(FunctionNode function)
    {
        if (function.Name.LastIndexOf('!') is > 0 and var mark && FormulaParser.PrefixOf(function.Name[..mark]).Book is { } number && Place(number) is >= 0 and var link)
        {
            met.Add(link);
            uses[link].Names.Add((function.Name[(mark + 1)..].ToUpperInvariant(), -1));
        }
        return function;
    }

    int Place(string number) => int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var n) && n >= 1 && n <= uses.Length ? n - 1 : -1;
}

/// <summary>
/// Gives formulas other numbers for the workbooks they refer to, and other names for their sheets: a prefix is what the
/// function makes of it, the same where nothing changes.
/// </summary>
sealed class LinkRewriter(Func<SheetPrefix, SheetPrefix> change) : BookRewriter
{
    public override bool Concerns(string text) => text.Contains('[');

    protected override Node Reference(RefNode node)
    {
        if (node.Sheet is not { Book: not null } prefix || change(prefix) is var changed && ReferenceEquals(changed, prefix))
            return node;
        return With(node, changed);
    }

    /// <summary>What a name behind a prefix is called where that is another program's, by whose name the link has it.</summary>
    public Func<SheetPrefix, string, string>? Items { get; init; }

    /// <summary>The file a prefix without a workbook names where a sheet's name would stand (Rates.xlsx!Usd); null for a sheet.</summary>
    public Func<SheetPrefix, string?>? Files { get; init; }

    protected override Node Named(NameNode node)
    {
        if (node.Sheet is not { } prefix)
            return node;
        if (prefix.Book == null)
        {
            if (Files?.Invoke(prefix) is not { } file)
                return node;
            prefix = new SheetPrefix(prefix.Text, file, null, null);
        }
        return change(prefix) is var changed && ReferenceEquals(changed, prefix) ? node : new NameNode(changed.Text.Length == 0 ? null : changed, Items?.Invoke(prefix, node.Name) ?? node.Name) { Space = node.Space, Quoted = node.Quoted };
    }

    protected override Node Table(TableRefNode table)
    {
        // [1]!Sales[Amount]
        if (table.Table is not { } named || named.LastIndexOf('!') is not (> 0 and var mark))
            return table;
        var prefix = FormulaParser.PrefixOf(named[..mark]);
        if (prefix.Book == null)
        {
            if (Files?.Invoke(prefix) is not { } file)
                return table;
            prefix = new SheetPrefix(prefix.Text, file, null, null);
        }
        if (change(prefix) is var changed && ReferenceEquals(changed, prefix))
            return table;
        return new TableRefNode(changed.Text.Length == 0 ? named[(mark + 1)..] : changed.Text + named[mark..], table.Specifier) { Space = table.Space };
    }

    /// <summary>The file of the add-in that has a function named alone; null for others.</summary>
    public Func<string, string?>? AddIns { get; init; }

    /// <summary>Whether functions of a workbook stand without its name.</summary>
    public Func<SheetPrefix, bool>? StandAlone { get; init; }

    protected override Node Called(FunctionNode function)
    {
        // [1]!Rate(A1), Tools.xlsm!Rate(A1)
        SheetPrefix prefix;
        var name = function.Name;
        if (name.LastIndexOf('!') is > 0 and var mark)
        {
            prefix = FormulaParser.PrefixOf(name[..mark]);
            name = name[(mark + 1)..];
            if (prefix.Book == null)
            {
                if (Files?.Invoke(prefix) is not { } file)
                    return function;
                prefix = new SheetPrefix(prefix.Text, file, null, null);
            }
        }
        else if (AddIns?.Invoke(name) is { } adding)
            prefix = new SheetPrefix(adding, adding, null, null);
        else
            return function;
        if (StandAlone?.Invoke(prefix) != true)
        {
            if (change(prefix) is var changed && ReferenceEquals(changed, prefix))
                return function;
            if (changed.Text.Length > 0)
                name = changed.Text + "!" + name;
        }
        return new FunctionNode(name, function.Arguments, function.CloseSpace) { Space = function.Space, Gaps = function.Gaps };
    }

    /// <summary>The prefix for a workbook by its number and a sheet or a range of them, quoted as a whole where a sheet's name needs it.</summary>
    public static SheetPrefix Prefix(string number, string? first, string? last)
    {
        var plain = (first == null || Culture.EnUS.SheetName(first) == first) && (last == null || Culture.EnUS.SheetName(last) == last);
        var text = $"[{number}]{first}{(last == null ? "" : ":" + last)}";
        return new SheetPrefix(plain ? text : "'" + text.Replace("'", "''") + "'", number, first, last);
    }

    /// <summary>
    /// The prefix as Excel shows it while the other workbook is closed: its path, the file's name in brackets
    /// ('C:\Reports\[Sales.xlsx]Data'!A1), before a name of its own without them ('C:\Reports\Sales.xlsx'!Total).
    /// </summary>
    public static SheetPrefix Shown(string path, SheetPrefix prefix)
    {
        var (folder, file) = LinkPath.Split(path);
        var sheets = prefix.First + (prefix.Last == null ? "" : ":" + prefix.Last);
        var text = prefix.First == null ? path : $"{folder}[{file}]{sheets}";
        // Without a folder quotes stand where the file's or a sheet's name needs them.
        var plain = folder.Length == 0 && Word(file) && (prefix.First == null || Culture.EnUS.SheetName(prefix.First) == prefix.First) && (prefix.Last == null || Culture.EnUS.SheetName(prefix.Last) == prefix.Last);
        return new SheetPrefix(plain ? text : "'" + text.Replace("'", "''") + "'", prefix.Book, prefix.First, prefix.Last);
    }

    /// <summary>Whether a file's name stands without apostrophes before a sheet's or a name: letters and digits, dots and underlines, no digit first.</summary>
    static bool Word(string file)
    {
        foreach (var c in file)
        {
            if (!char.IsLetterOrDigit(c) && c is not ('_' or '.'))
                return false;
        }
        return file.Length > 0 && !char.IsDigit(file[0]);
    }
}

/// <summary>What a formula names of other workbooks: cells of their sheets, and names.</summary>
sealed class LinkReads(int row, int column) : NodeRewriter
{
    readonly List<(string Link, string? First, string? Last, string? Name, RangeRef Range)> found = [];

    public static List<(string Link, string? First, string? Last, string? Name, RangeRef Range)> Of(ParsedFormula formula, int row, int column)
    {
        var walk = new LinkReads(row, column);
        walk.Visit(formula.Root);
        return walk.found;
    }

    protected override Node Reference(RefNode node)
    {
        if (node.Sheet is { Book: { } book } prefix)
            found.Add((book, prefix.First, prefix.Last, null, node.Resolve(row, column)));
        return node;
    }

    protected override Node Named(NameNode node)
    {
        if (node.Sheet is { Book: { } book } prefix)
            found.Add((book, prefix.First, null, node.Name, default));
        return node;
    }

    protected override Node Table(TableRefNode table) => table;

    /// <summary>A function of another workbook's macros is kept as a name that stands for nothing (measured in Excel's files).</summary>
    protected override Node Called(FunctionNode function)
    {
        if (function.Name.LastIndexOf('!') is > 0 and var mark && FormulaParser.PrefixOf(function.Name[..mark]) is { Book: { } book, First: null })
            found.Add((book, null, null, function.Name[(mark + 1)..], default));
        return function;
    }
}
