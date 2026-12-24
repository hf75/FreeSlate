using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

enum SheetChangeKind { Rename, Delete, Move, Copy }

/// <summary>A change of a workbook's sheets, as the references of formulas see it.</summary>
sealed class SheetChange(SheetChangeKind kind, Worksheet sheet, List<Worksheet> before)
{
    public readonly SheetChangeKind Kind = kind;

    /// <summary>The sheet renamed, deleted or moved; the one copied.</summary>
    public readonly Worksheet Sheet = sheet;

    /// <summary>The sheets in their order before the change.</summary>
    public readonly List<Worksheet> Before = before;

    /// <summary>The sheets in their order after a move.</summary>
    public List<Worksheet> After = before;

    /// <summary>The new name of a renamed sheet.</summary>
    public string? Name;

    /// <summary>The copy of a copied sheet.</summary>
    public Worksheet? Copy;

    /// <summary>The names of the tables of a copied sheet and of their copies; the tables a deleted sheet takes along.</summary>
    public Dictionary<string, string>? Tables;
}

/// <summary>Rewrites every formula of a workbook: those of cells, names, rules, tables and charts (see <see cref="SheetEdits"/>).</summary>
abstract class BookRewriter : NodeRewriter
{
    /// <summary>Whether a formula of this text can come out changed: one that cannot is not read.</summary>
    public virtual bool Concerns(string text) => true;

    /// <summary>A cell's formula after the change; null where it stays.</summary>
    public ParsedFormula? Cell(ParsedFormula formula, int row, int column) => Name(formula);

    /// <summary>A defined name's or a chart's formula after the change; null where it stays.</summary>
    public ParsedFormula? Name(ParsedFormula formula)
    {
        var root = Visit(formula.Root);
        return ReferenceEquals(root, formula.Root) ? null : new ParsedFormula(root, formula.Trailing);
    }

    protected static RefNode With(RefNode node, SheetPrefix prefix) => new()
    {
        Space = node.Space, Sheet = prefix, Kind = node.Kind,
        Row1 = node.Row1, Row2 = node.Row2, Column1 = node.Column1, Column2 = node.Column2,
        RowAbsolute1 = node.RowAbsolute1, RowAbsolute2 = node.RowAbsolute2, ColumnAbsolute1 = node.ColumnAbsolute1, ColumnAbsolute2 = node.ColumnAbsolute2,
    };
}

/// <summary>
/// Rewrites references for a change of sheets (measured against Excel): a renamed sheet is named anew, quoted where its
/// name needs quotes ('Sheet 3'!A1, 'A1'!A1, 'TRUE'!A1, 'x''y'!A1); a reference to a deleted sheet is #REF! (Excel
/// shows what it named behind it in a cell, #REF!A1, but keeps #REF! alone in the file, and opens no file with #REF!A1
/// in a formula: =Jan!A1+May!A1 is saved as #REF!+May!A1 once Jan is deleted); a range of sheets whose first or last sheet
/// is deleted ends at the sheet beside it (Feb:Apr is Mar:Apr without Feb), and one whose first sheet comes to stand
/// behind its last by a move ends at the sheet that stood beside the moved one (Jan:Mar is Feb:Mar when Jan moves
/// behind May; Feb:Apr stays when Apr moves behind May). In a copy, references to the copied sheet name the copy, and
/// a range of sheets that begins or ends with it is #REF!.
/// </summary>
sealed class SheetRewriter(SheetChange change) : BookRewriter
{
    /// <summary>Whether a formula names the sheet given, alone or among a range of sheets, in a reference or before a name.</summary>
    public static bool Names(ParsedFormula formula, Worksheet sheet, List<Worksheet> order)
    {
        foreach (var prefix in Mentions.Of(formula).Sheets)
        {
            if (prefix is not { Book: null, First: { } first })
                continue;
            var (a, b) = (order.FindIndex(s => Same(s.Name, first)), order.FindIndex(s => Same(s.Name, prefix.Last ?? first)));
            var at = order.IndexOf(sheet);
            if (a >= 0 && b >= 0 && at >= Math.Min(a, b) && at <= Math.Max(a, b))
                return true;
        }
        return false;
    }

    static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    Worksheet? Find(string sheet) => change.Before.Find(s => Same(s.Name, sheet));

    protected override Node Reference(RefNode node)
    {
        if (node.Sheet is not { Book: null, First: { } firstName } prefix || Find(firstName) is not { } first
            || (prefix.Last == null ? first : Find(prefix.Last)) is not { } last)
            return node;
        var single = ReferenceEquals(first, last);
        var sheet = change.Sheet;
        if (!ReferenceEquals(first, sheet) && !ReferenceEquals(last, sheet))
            return node;
        switch (change.Kind)
        {
            case SheetChangeKind.Rename:
                return With(node, Prefix(first, last));
            case SheetChangeKind.Delete:
                if (single)
                    return Lost(node);
                var at = change.Before.IndexOf(sheet);
                return ReferenceEquals(first, sheet) ? With(node, Prefix(change.Before[at + 1], last)) : With(node, Prefix(first, change.Before[at - 1]));
            case SheetChangeKind.Move:
                if (single || change.After.IndexOf(first) <= change.After.IndexOf(last))
                    return node;
                var was = change.Before.IndexOf(sheet);
                return ReferenceEquals(first, sheet) ? With(node, Prefix(change.Before[was + 1], last)) : With(node, Prefix(first, change.Before[was - 1]));
            default:
                return single ? With(node, Prefix(change.Copy!, change.Copy!)) : Lost(node);
        }
    }

    protected override Node Table(TableRefNode table)
    {
        if (table.Table == null || change.Tables == null || !change.Tables.TryGetValue(table.Table, out var renamed))
            return table;
        return change.Kind == SheetChangeKind.Copy
            ? new TableRefNode(renamed, table.Specifier) { Space = table.Space }
            : new ErrorNode(CellError.Reference, "#REF!") { Space = table.Space };
    }

    protected override Node Named(NameNode node)
    {
        if (node.Sheet is not { Book: null, First: { } first, Last: null } || Find(first) is not { } sheet || !ReferenceEquals(sheet, change.Sheet))
            return node;
        return change.Kind switch
        {
            SheetChangeKind.Rename => new NameNode(Prefix(sheet, sheet), node.Name) { Space = node.Space },
            SheetChangeKind.Delete => new ErrorNode(CellError.Reference, "#REF!") { Space = node.Space },
            SheetChangeKind.Copy => new NameNode(Prefix(change.Copy!, change.Copy!), node.Name) { Space = node.Space },
            _ => node,
        };
    }

    string NameOf(Worksheet sheet) => change.Kind == SheetChangeKind.Rename && ReferenceEquals(sheet, change.Sheet) ? change.Name! : sheet.Name;

    /// <summary>The prefix for one sheet or a range of them, quoted as a whole where one of the names needs it.</summary>
    SheetPrefix Prefix(Worksheet first, Worksheet last)
    {
        var (a, b) = (NameOf(first), NameOf(last));
        if (ReferenceEquals(first, last))
            return new SheetPrefix(Culture.EnUS.SheetName(a), null, a, null);
        var quoted = Culture.EnUS.SheetName(a) != a || Culture.EnUS.SheetName(b) != b;
        return new SheetPrefix(quoted ? $"'{a.Replace("'", "''")}:{b.Replace("'", "''")}'" : $"{a}:{b}", null, a, b);
    }

    /// <summary>A reference whose sheet is gone: #REF!, in a cell's formula as in a name's.</summary>
    static Node Lost(RefNode node) => new ErrorNode(CellError.Reference, "#REF!") { Space = node.Space };
}

/// <summary>Has formulas name other sheets in the place of some: those of sheets copied together refer to each other.</summary>
sealed class SheetsReplaced(Workbook book, IReadOnlyDictionary<Worksheet, Worksheet> others) : BookRewriter
{
    SheetPrefix? Other(SheetPrefix? prefix)
    {
        if (prefix is not { Book: null, First: { } first, Last: null } || book.Sheet(first) is not { } sheet || !others.TryGetValue(sheet, out var other))
            return null;
        return new SheetPrefix(Culture.EnUS.SheetName(other.Name), null, other.Name, null);
    }

    protected override Node Reference(RefNode node) => Other(node.Sheet) is { } prefix ? With(node, prefix) : node;

    protected override Node Named(NameNode node) => Other(node.Sheet) is { } prefix ? new NameNode(prefix, node.Name) { Space = node.Space } : node;
}

/// <summary>Has formulas read sheets in another workbook that were in the same one before: Data!A1 is [1]Data!A1, [1]!Sales[Amount] a table's column.</summary>
/// <param name="book">The workbook of the formulas.</param>
/// <param name="isAbroad">Which of its sheets are elsewhere from now on.</param>
/// <param name="abroad">The prefix for a sheet, a range of them, or the other workbook alone.</param>
sealed class SheetsAbroad(Workbook book, Func<Worksheet, bool> isAbroad, Func<SheetPrefix, SheetPrefix> abroad) : BookRewriter
{
    protected override Node Reference(RefNode node)
    {
        if (node.Sheet is not { Book: null, First: { } first } prefix || book.Sheet(first) is not { } from || (prefix.Last == null ? from : book.Sheet(prefix.Last)) is not { } to)
            return node;
        if (prefix.Last == null)
            return isAbroad(from) ? With(node, abroad(prefix)) : node;
        // A range of sheets that is not in one workbook as a whole is none any more (measured).
        var (a, b) = (Math.Min(from.Index, to.Index), Math.Max(from.Index, to.Index));
        var gone = Enumerable.Range(a, b - a + 1).Count(i => isAbroad(book.Sheets[i]));
        return gone == 0 ? node : gone == b - a + 1 ? With(node, abroad(prefix)) : new ErrorNode(CellError.Reference, "#REF!") { Space = node.Space };
    }

    protected override Node Named(NameNode node) =>
        node.Sheet is { Book: null, First: { } first, Last: null } prefix && book.Sheet(first) is { } sheet && isAbroad(sheet) ? new NameNode(abroad(prefix), node.Name) { Space = node.Space } : node;

    protected override Node Table(TableRefNode table) =>
        table.Table is { } name && book.Tables.FirstOrDefault(t => t.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) is { } known && isAbroad(known.Sheet)
            ? new TableRefNode(abroad(new SheetPrefix("", null, null, null)).Text + "!" + name, table.Specifier) { Space = table.Space } : table;
}

/// <summary>Reads which names formulas use, and leaves them as they are.</summary>
sealed class NamesUsed : BookRewriter
{
    public readonly HashSet<string> Names = new(StringComparer.OrdinalIgnoreCase);

    protected override Node Reference(RefNode node) => node;

    protected override Node Named(NameNode node)
    {
        if (node.Sheet == null)
            Names.Add(node.Name);
        return node;
    }

    protected override Node Table(TableRefNode table) => table;
}

/// <summary>The passes a change of sheets, or of names, makes over what holds formulas.</summary>
static class SheetEdits
{
    /// <summary>Rewrites the formulas of the cells, the conditional formats, validations and tables of the sheets given.</summary>
    public static void Sheets(Workbook book, IEnumerable<Worksheet> sheets, BookRewriter rewriter)
    {
        foreach (var sheet in sheets)
        {
            if (!sheet.HasCells)
                continue;
            sheet.Load();
            var changed = Cells(sheet, rewriter);
            changed |= Markup(sheet, rewriter);
            Tables(book, sheet, rewriter);
            if (changed)
            {
                sheet.MarkupChanged();
                sheet.Touch();
            }
        }
    }

    /// <summary>Rewrites the formulas of a sheet's cells; gives whether any changed.</summary>
    public static bool Cells(Worksheet sheet, BookRewriter rewriter)
    {
        var cells = sheet.Cells;
        Dictionary<(Formula, string), Formula>? made = null;
        var changed = false;
        for (var r = 0; r < cells.RowCount; r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            for (var i = 0; i < row.Count; i++)
            {
                ref readonly var cell = ref row.Cells[i];
                if (cell.Formula is not { } formula || !rewriter.Concerns(formula.Text) || FormulaText.Parts(formula) is not { } parts
                    || rewriter.Cell(parts, r, cell.Column) is not { } rewritten)
                    continue;
                var key = FormulaWriter.Write(rewritten, 0, 0);
                made ??= [];
                if (!made.TryGetValue((formula, key), out var replacement))
                    made[(formula, key)] = replacement = new Formula(FormulaWriter.Write(rewritten, r, cell.Column), r, cell.Column) { Parsed = rewritten };
                cells.Edit(r)!.Cells[i].SetFormula(replacement);
                changed = true;
            }
        }
        return changed;
    }

    /// <summary>The formulas of conditional formats, validations and the extensions' sparklines and formats.</summary>
    static bool Markup(Worksheet sheet, BookRewriter rewriter)
    {
        var changed = false;
        foreach (var section in sheet.Sections)
        {
            if (section.Name is not ("conditionalFormatting" or "dataValidations" or "extLst") || section.Markup is not { } markup
                || SheetMarkup.Parse(markup) is not { } element)
                continue;
            var any = false;
            foreach (var formula in element.Descendants().Where(e => e.Name.LocalName is "formula" or "formula1" or "formula2" or "f" && !e.HasElements))
            {
                if (!rewriter.Concerns(formula.Value) || FormulaParser.TryParse(formula.Value, 0, 0) is not { } parsed || rewriter.Name(parsed) is not { } rewritten)
                    continue;
                formula.Value = FormulaWriter.Write(rewritten, 0, 0);
                any = true;
            }
            if (!any)
                continue;
            section.Markup = element.ToString(SaveOptions.DisableFormatting);
            changed = true;
        }
        return changed;
    }

    /// <summary>
    /// The formulas of the sheet's tables, read as the cells' are: a reference to a sheet deleted is #REF! (measured:
    /// VLOOKUP([@[Row Labels]],FavoriteGUI!A:B,2,FALSE) is VLOOKUP(...,#REF!,2,FALSE) in the table; Excel shows
    /// VLOOKUP(...,#REF!A:B,2,FALSE) in its cells, and keeps #REF! there too).
    /// </summary>
    static void Tables(Workbook book, Worksheet sheet, BookRewriter rewriter)
    {
        if (sheet.Part is not { } part)
            return;
        var package = book.Package;
        foreach (var relationship in package.Relationships(part).Where(r => r.Is("table") && !r.External && package.Exists(r.Target)))
        {
            var document = package.ReadXml(relationship.Target);
            var any = false;
            foreach (var formula in document.Root!.Descendants().Where(e => e.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula"))
            {
                if (!rewriter.Concerns(formula.Value) || FormulaParser.TryParse(formula.Value, 0, 0) is not { } parsed || rewriter.Cell(parsed, 0, 0) is not { } rewritten)
                    continue;
                formula.Value = FormulaWriter.Write(rewritten, 0, 0);
                any = true;
            }
            if (any)
                package.Replace(relationship.Target, PackageParts.Bytes(document));
        }
    }

    /// <summary>Rewrites the formulas of the defined names given.</summary>
    public static void Names(Workbook book, IEnumerable<DefinedName> names, BookRewriter rewriter)
    {
        var changed = false;
        foreach (var name in names.ToList())
        {
            if (!rewriter.Concerns(name.Text) || name.Parts is not { } parts || rewriter.Name(parts) is not { } rewritten)
                continue;
            name.Text = FormulaWriter.Write(rewritten, 0, 0);
            name.Reset();
            changed = true;
        }
        if (changed)
            book.NamesChanged();
        if (ReferenceEquals(names, book.Names))
            book.QueryTableParts.Parameters(rewriter.Name);
    }

    /// <summary>The parts of the workbook's charts.</summary>
    public static IEnumerable<string> ChartParts(OpcPackage package) =>
        package.PartNames.Where(n => n.StartsWith("/xl/charts/chart", StringComparison.OrdinalIgnoreCase) && n.EndsWith(".xml", StringComparison.OrdinalIgnoreCase));

    /// <summary>Rewrites the series formulas of the charts given (all of the workbook's where none are given, and what its other objects name).</summary>
    public static void Charts(Workbook book, BookRewriter rewriter, IEnumerable<string>? parts = null)
    {
        var package = book.Package;
        foreach (var chart in (parts ?? ChartParts(package)).ToList())
        {
            var document = package.ReadXml(chart);
            var any = false;
            foreach (var formula in document.Root!.Descendants().Where(e => e.Name.LocalName is "f" or "sqref" && !e.HasElements))
            {
                if (!rewriter.Concerns(formula.Value) || FormulaParser.TryParse(formula.Value, 0, 0) is not { } parsed || rewriter.Name(parsed) is not { } rewritten)
                    continue;
                formula.Value = FormulaWriter.Write(rewritten, 0, 0);
                any = true;
            }
            if (any)
                package.Replace(chart, PackageParts.Bytes(document));
        }
        if (parts == null)
            Objects.ObjectEdits.Formulas(book.Sheets, (parsed, _) => rewriter.Name(parsed));
    }

    /// <summary>Gives the sources of pivot caches on a renamed sheet its new name.</summary>
    public static void PivotSources(Workbook book, string oldName, string newName)
    {
        var package = book.Package;
        foreach (var part in package.PartNames.Where(n => n.Contains("/pivotCache/pivotCacheDefinition", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            var document = package.ReadXml(part);
            var any = false;
            foreach (var source in document.Root!.Descendants().Where(e => e.Name.LocalName is "worksheetSource" or "rangeSet"))
            {
                if ((string?)source.Attribute("sheet") is { } sheet && string.Equals(sheet, oldName, StringComparison.OrdinalIgnoreCase))
                {
                    source.SetAttributeValue("sheet", newName);
                    any = true;
                }
            }
            if (any)
                package.Replace(part, PackageParts.Bytes(document));
        }
    }
}

/// <summary>Parts a change of sheets adds, copies or takes away, with their relationships and content types.</summary>
static class SheetParts
{
    static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";

    /// <summary>A part name in a folder not taken yet: the folder's prefix and the smallest number free ("/xl/worksheets/sheet" gives sheet4.xml).</summary>
    public static string Free(OpcPackage package, string prefix, string extension)
    {
        var names = package.PartNames.ToHashSet(StringComparer.OrdinalIgnoreCase);
        for (var n = 1; ; n++)
        {
            var name = $"{prefix}{n}{extension}";
            if (!names.Contains(name))
                return name;
        }
    }

    /// <summary>Adds a part with its bytes and content type, named by a relationship of the source part; gives the relationship's id.</summary>
    public static string Add(OpcPackage package, string source, string name, byte[] bytes, string type, string contentType)
    {
        package.Replace(name, bytes);
        var relationship = Relate(package, source, name, type);
        SetType(package, name, contentType);
        return relationship;
    }

    /// <summary>Has a part name another one by a relationship of a type; gives the relationship's id.</summary>
    public static string Relate(OpcPackage package, string source, string name, string type)
    {
        var relationshipsPart = OpcPackage.RelationshipsPart(source);
        var relationships = package.Exists(relationshipsPart) ? package.ReadXml(relationshipsPart) : new XDocument(new XElement(Relationships + "Relationships"));
        var ids = relationships.Root!.Elements(Relationships + "Relationship").Select(r => (string?)r.Attribute("Id")).ToHashSet();
        var number = ids.Count + 1;
        while (ids.Contains("rId" + number))
            number++;
        relationships.Root.Add(new XElement(Relationships + "Relationship",
            new XAttribute("Id", "rId" + number), new XAttribute("Type", type), new XAttribute("Target", Relative(source, name))));
        package.Replace(relationshipsPart, PackageParts.Bytes(relationships));
        return "rId" + number;
    }

    /// <summary>Takes a relationship of a part away, the part it names left where it is.</summary>
    public static void Unrelate(OpcPackage package, string source, string id)
    {
        var part = OpcPackage.RelationshipsPart(source);
        var relationships = package.ReadXml(part);
        relationships.Root!.Elements(Relationships + "Relationship").Where(r => (string?)r.Attribute("Id") == id).Remove();
        package.Replace(part, PackageParts.Bytes(relationships));
    }

    internal static void SetType(OpcPackage package, string name, string contentType)
    {
        var types = package.ReadXml(OpcPackage.ContentTypesPart);
        types.Root!.Elements(ContentTypes + "Override").Where(o => string.Equals((string?)o.Attribute("PartName"), name, StringComparison.OrdinalIgnoreCase)).Remove();
        types.Root.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", name), new XAttribute("ContentType", contentType)));
        package.Replace(OpcPackage.ContentTypesPart, PackageParts.Bytes(types));
    }

    /// <summary>A part's name as a relationship of another part names it: relative to the other's folder.</summary>
    public static string Relative(string source, string target)
    {
        var from = source.Split('/')[..^1];
        var to = target.Split('/');
        var common = 0;
        while (common < from.Length && common < to.Length - 1 && string.Equals(from[common], to[common], StringComparison.OrdinalIgnoreCase))
            common++;
        return string.Join('/', Enumerable.Repeat("..", from.Length - common).Concat(to[common..]));
    }

    /// <summary>
    /// Takes away a part the workbook part names, with every part reachable only through it (a deleted sheet's
    /// drawings, charts, notes, tables), their relationships and content types.
    /// </summary>
    public static void Remove(OpcPackage package, string workbook, Relationship relationship)
    {
        var gone = Reachable(package, relationship.Target, null);
        RangeEditor.Unrelate(package, workbook, relationship.Id);
        var kept = Reachable(package, "/", null);
        // A picture or an embedded file may be another sheet's too, which copies share: then only its name here goes.
        if (kept.Contains(relationship.Target))
            return;
        PackageEdits.Remove(package, workbook, relationship);
        var types = package.ReadXml(OpcPackage.ContentTypesPart);
        var any = false;
        foreach (var part in gone.Where(p => !kept.Contains(p) && package.Exists(p)))
        {
            package.Remove(part);
            if (package.Exists(OpcPackage.RelationshipsPart(part)))
                package.Remove(OpcPackage.RelationshipsPart(part));
            types.Root!.Elements(ContentTypes + "Override").Where(o => string.Equals((string?)o.Attribute("PartName"), part, StringComparison.OrdinalIgnoreCase)).Remove();
            any = true;
        }
        if (any)
            package.Replace(OpcPackage.ContentTypesPart, PackageParts.Bytes(types));
    }

    /// <summary>The parts reachable from a part by relationships, not going through the part to avoid.</summary>
    public static HashSet<string> Reachable(OpcPackage package, string start, string? avoid)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var queue = new Queue<string>([start]);
        while (queue.Count > 0)
        {
            var part = queue.Dequeue();
            if (part != "/" && !package.Exists(part))
                continue;
            foreach (var relationship in package.Relationships(part))
            {
                if (relationship.External || avoid != null && string.Equals(relationship.Target, avoid, StringComparison.OrdinalIgnoreCase))
                    continue;
                if (seen.Add(relationship.Target))
                    queue.Enqueue(relationship.Target);
            }
        }
        return seen;
    }

    /// <summary>Relationships whose targets a copy of a sheet shares with the sheet rather than copying them.</summary>
    internal static bool Shared(Relationship relationship) =>
        relationship.External || relationship.Is("image") || relationship.Is("pivotCacheDefinition") || relationship.Is("externalLink")
        || relationship.Is("slicerCache") || relationship.Is("timelineCache") || relationship.Is("oleObject") || relationship.Is("package")
        || relationship.Is("person");

    /// <summary>
    /// Copies the parts a part names by its relationships (and theirs in turn) beside them under free names, and
    /// gives the copy of the part itself the relationships part that names the copies; pictures, pivot caches and
    /// embedded objects are shared. The copies made, by the names of their originals.
    /// </summary>
    public static Dictionary<string, string> CopyRelated(OpcPackage package, string source, string copy)
    {
        var copies = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { [source] = copy };
        var queue = new Queue<string>([source]);
        while (queue.Count > 0)
        {
            var part = queue.Dequeue();
            var relationshipsPart = OpcPackage.RelationshipsPart(part);
            if (!package.Exists(relationshipsPart))
                continue;
            var relationships = package.ReadXml(relationshipsPart);
            foreach (var element in relationships.Root!.Elements(Relationships + "Relationship"))
            {
                var relationship = package.Relationship(part, (string?)element.Attribute("Id") ?? "");
                if (relationship == null || Shared(relationship) || !package.Exists(relationship.Target))
                {
                    if (relationship is { External: false } && package.Exists(relationship.Target))
                        element.SetAttributeValue("Target", Relative(copies[part], relationship.Target));
                    continue;
                }
                if (!copies.TryGetValue(relationship.Target, out var made))
                {
                    var (prefix, extension) = Numbered(relationship.Target);
                    made = Free(package, prefix, extension);
                    copies[relationship.Target] = made;
                    package.Replace(made, package.ReadBytes(relationship.Target));
                    SetType(package, made, package.ContentType(relationship.Target));
                    queue.Enqueue(relationship.Target);
                }
                element.SetAttributeValue("Target", Relative(copies[part], made));
            }
            package.Replace(OpcPackage.RelationshipsPart(copies[part]), PackageParts.Bytes(relationships));
        }
        return copies;
    }

    /// <summary>
    /// Copies the parts a part of another package names by its relationships, and theirs in turn, under names free here, and gives the copies relationships of the same ids. Slicers and the parts of links stay
    /// behind. What is copied once is not copied again: sheets may share a picture or a pivot cache.
    /// </summary>
    /// <param name="from">The other package.</param>
    /// <param name="source">The part there, whose copy is among <paramref name="copies"/>.</param>
    /// <param name="package">The package the copies go to.</param>
    /// <param name="copies">The copies made so far, by the names of their originals.</param>
    /// <returns>The parts copied now with their originals.</returns>
    public static List<(string Original, string Copy)> TakeRelated(OpcPackage from, string source, OpcPackage package, Dictionary<string, string> copies)
    {
        var made = new List<(string, string)>();
        var queue = new Queue<string>([source]);
        while (queue.Count > 0)
        {
            var part = queue.Dequeue();
            var relationshipsPart = OpcPackage.RelationshipsPart(part);
            if (!from.Exists(relationshipsPart))
                continue;
            var relationships = from.ReadXml(relationshipsPart);
            foreach (var element in relationships.Root!.Elements(Relationships + "Relationship").ToList())
            {
                var relationship = from.Relationship(part, (string?)element.Attribute("Id") ?? "");
                if (relationship is { External: true })
                    continue;
                if (relationship == null || !from.Exists(relationship.Target) || relationship.Is("slicer") || relationship.Is("timeline") || relationship.Is("slicerCache") || relationship.Is("timelineCache")
                    || relationship.Is("externalLink") || relationship.Is("person"))
                {
                    element.Remove();
                    continue;
                }
                if (!copies.TryGetValue(relationship.Target, out var copy))
                {
                    var (prefix, extension) = Numbered(relationship.Target);
                    copies[relationship.Target] = copy = Free(package, prefix, extension);
                    package.Replace(copy, from.ReadBytes(relationship.Target));
                    SetType(package, copy, from.ContentType(relationship.Target));
                    made.Add((relationship.Target, copy));
                    queue.Enqueue(relationship.Target);
                }
                element.SetAttributeValue("Target", Relative(copies[part], copy));
            }
            if (relationships.Root.HasElements)
                package.Replace(OpcPackage.RelationshipsPart(copies[part]), PackageParts.Bytes(relationships));
        }
        return made;
    }

    /// <summary>Copies the part a relationship names, with the parts that names in turn, and has a part name the copy; the relationship's id.</summary>
    public static string Copy(OpcPackage package, string source, Relationship relationship)
    {
        var (prefix, extension) = Numbered(relationship.Target);
        var made = Free(package, prefix, extension);
        package.Replace(made, package.ReadBytes(relationship.Target));
        SetType(package, made, package.ContentType(relationship.Target));
        CopyRelated(package, relationship.Target, made);
        return Relate(package, source, made, relationship.Type);
    }

    /// <summary>A part's name without its number and extension ("/xl/drawings/drawing3.xml" is "/xl/drawings/drawing", ".xml").</summary>
    public static (string Prefix, string Extension) Numbered(string name)
    {
        var dot = name.LastIndexOf('.');
        var (stem, extension) = dot > name.LastIndexOf('/') ? (name[..dot], name[dot..]) : (name, "");
        var end = stem.Length;
        while (end > 0 && char.IsAsciiDigit(stem[end - 1]))
            end--;
        return (stem[..end], extension);
    }
}

/// <summary>
/// What a formula mentions: the sheets its references and names are qualified with, the names it names without a
/// sheet, and whether it names a table.
/// </summary>
sealed class Mentions : NodeRewriter
{
    public readonly List<SheetPrefix> Sheets = [];
    public readonly List<string> Names = [];
    public bool Tables;

    public static Mentions Of(ParsedFormula formula)
    {
        var mentions = new Mentions();
        mentions.Visit(formula.Root);
        return mentions;
    }

    protected override Node Reference(RefNode node)
    {
        if (node.Sheet != null)
            Sheets.Add(node.Sheet);
        return node;
    }

    protected override Node Named(NameNode node)
    {
        if (node.Sheet != null)
            Sheets.Add(node.Sheet);
        else
            Names.Add(node.Name);
        return node;
    }

    protected override Node Table(TableRefNode table)
    {
        Tables |= table.Table != null;
        return table;
    }
}

/// <summary>Names named without a sheet that are given the sheet of a copy, where their names were copied to it.</summary>
sealed class NameQualifier(HashSet<string> names, Worksheet sheet) : NodeRewriter
{
    public ParsedFormula? Rewrite(ParsedFormula formula)
    {
        var root = Visit(formula.Root);
        return ReferenceEquals(root, formula.Root) ? null : new ParsedFormula(root, formula.Trailing);
    }

    protected override Node Reference(RefNode node) => node;

    protected override Node Named(NameNode node) =>
        node.Sheet == null && names.Contains(node.Name)
            ? new NameNode(new SheetPrefix(Culture.EnUS.SheetName(sheet.Name), null, sheet.Name, null), node.Name) { Space = node.Space }
            : node;
}
