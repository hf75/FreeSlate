using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.XmlData;

/// <summary>
/// Writes what the cells and tables bound to a map hold as a document of its schema (see <see cref="XmlMap.Export(out bool)"/>): in the order of the schema,
/// with the spaces, prefixes and values Excel writes (measured: questions/vba/vbaexcel3/38-xmlexport).
/// </summary>
sealed class XmlExporter
{
    const string Instance = "http://www.w3.org/2001/XMLSchema-instance";

    /// <summary>An element or attribute with something bound at it or further in.</summary>
    sealed class Branch(SchemaNode node, int place)
    {
        public readonly SchemaNode Node = node;

        /// <summary>Its place among the others of the element around it.</summary>
        public readonly int Place = place;

        public Bound? Bound;
        public readonly List<Branch> Inner = [];

        public IEnumerable<Bound> All => (Bound == null ? Enumerable.Empty<Bound>() : [Bound]).Concat(Inner.SelectMany(i => i.All));
    }

    readonly bool date1904;
    readonly SchemaSet schemas;

    /// <summary>The namespaces of the document with their prefixes, in the order the root declares them.</summary>
    readonly List<(string Prefix, string Space)> spaces = [];

    readonly StringBuilder text = new();
    bool fits, any;

    XmlExporter(Workbook book, SchemaSet schemas) => (date1904, this.schemas) = (book.Date1904, schemas);

    // ---------------------------------------------------------------- what can be written

    /// <summary>Why a map cannot be written; null for one that can be.</summary>
    public static string? Problem(Workbook book, XmlMap map) => Read(book, map, out _, out _);

    /// <summary>
    /// Puts together what is bound. A document can be told from the cells where every element that repeats has one table (or cells) of its own and nothing in
    /// it repeats again, a table has nothing but the elements of one list, and no element has a place the schema leaves open.
    /// </summary>
    static string? Read(Workbook book, XmlMap map, out Branch? root, out SchemaSet schemas)
    {
        var part = book.XmlMaps.Part;
        (root, schemas) = (null, part.SetOf(map.Element));
        var top = schemas.Roots.Select((r, i) => new Branch(r, i)).FirstOrDefault(r => r.Node.Name.LocalName == map.RootElement);
        var (lists, holders) = (new Dictionary<Table, Branch>(), new Dictionary<Branch, Table>());
        var bound = book.Sheets.SelectMany(XmlBindings.Of).Where(b => b.Map == map.Id).ToList();
        if (bound.Count == 0 || top == null)
            return XmlImporter.NotBound;
        foreach (var one in bound)
        {
            if (part.Steps(one.Path) is not { } steps || steps[0].Name != top.Node.Name)
                return $"The schema of the XML map has no {one.Path}.";
            var (at, list) = (top, (Branch?)null);
            foreach (var step in steps.Skip(1))
            {
                if (at.Inner.Find(i => i.Node.Name == step.Name && i.Node.IsAttribute == step.IsAttribute) is not { } next)
                {
                    var content = schemas.Content(at.Node);
                    var place = content.FindIndex(c => c.Name == step.Name && c.IsAttribute == step.IsAttribute);
                    if (place < 0)
                        return $"The schema of the XML map has no {one.Path}.";
                    next = new Branch(content[place], place);
                    at.Inner.Insert(at.Inner.FindIndex(i => i.Place > place) is >= 0 and var before ? before : at.Inner.Count, next);
                }
                at = next;
                if (at.Node.Unplaced)
                    return $"{one.Path} is one of a choice, or of a sequence that repeats: cells do not tell where it belongs.";
                if (!at.Node.Repeats)
                    continue;
                if (list != null)
                    return $"{one.Path} is in a list within a list.";
                list = at;
            }
            if (at.Bound != null)
                return $"{one.Path} is bound more than once.";
            at.Bound = one;
            if (one.Table == null)
                continue;
            if (list == null)
                return $"{one.Path} comes only once and is in a table.";
            if (!lists.TryAdd(one.Table, list) && lists[one.Table] != list)
                return $"The table {one.Table.Name} has elements of several lists.";
            if (!holders.TryAdd(list, one.Table) && holders[list] != one.Table)
                return $"The elements of {part.Path(steps)[..part.Path(steps).LastIndexOf('/')]} are in several tables.";
        }
        root = top;
        return null;
    }

    // ---------------------------------------------------------------- the document

    /// <exception cref="InvalidOperationException">The map cannot be written, or nothing of it has a row.</exception>
    public static string Write(Workbook book, XmlMap map, bool isFile, out bool fits)
    {
        if (Read(book, map, out var root, out var schemas) is { } problem)
            throw new InvalidOperationException(problem);
        var writer = new XmlExporter(book, schemas);
        writer.Document(root!, book.XmlMaps.Part, isFile);
        if (!writer.any)
            throw new InvalidOperationException("The cells and tables of the XML map hold nothing.");
        fits = writer.fits;
        return writer.text.ToString();
    }

    void Document(Branch root, MapPart part, bool isFile)
    {
        text.Append("<?xml version=\"1.0\" ").Append(isFile ? "encoding=\"UTF-8\" " : "").Append("standalone=\"yes\"?>").Append(isFile ? "\r\n" : "");
        var used = new HashSet<string>(StringComparer.Ordinal);
        void Use(Branch branch)
        {
            used.Add(branch.Node.Name.NamespaceName);
            branch.Inner.ForEach(Use);
        }
        Use(root);
        spaces.AddRange(MapPart.Declared(part.Namespaces).Where(p => used.Contains(p.Value)).Select(p => (p.Key, p.Value)));
        if (Leaves(root).Any(l => l.Node.Nillable))
            spaces.Add(("xsi", Instance));
        fits = Element(root, 0, 0) is { } whole && XmlChecker.Fits(schemas, root.Node, whole);
    }

    static IEnumerable<Branch> Leaves(Branch branch) => (branch.Bound != null && !branch.Node.IsAttribute ? new[] { branch } : []).Concat(branch.Inner.SelectMany(Leaves));

    /// <summary>What a cell bound by itself, or that of a column in a row of its table, says: null for an empty one, no letters for an error (measured).</summary>
    string? Value(Bound bound, int row)
    {
        var (sheet, at) = (bound.Sheet, bound.Range);
        // A cell that goes with a list says something of its first element and nothing of the others.
        if (at.Row + row > at.LastRow)
            return "";
        any = true;
        // Lines end with one sign in a document, whatever the cell has.
        var value = XmlValue.Text(bound.Type, sheet[at.Row + row, at.Column], date1904)?.ReplaceLineEndings("\n");
        return value == null || IsLegal(value) ? value : throw new FormatException("A cell bound to the XML map has a character that XML does not allow.");
    }

    /// <summary>How many rows a list has: those of its table, or one where only cells are bound.</summary>
    static int Rows(Branch list) => list.All.Max(b => b.Table is not { } table ? 1 : table.IsEmpty ? 0 : table.DataRows.Last - table.DataRows.First + 1);

    string Named(XName name) => name.NamespaceName.Length == 0 ? name.LocalName : spaces.Find(s => s.Space == name.NamespaceName) is ({ Length: > 0 } prefix, _) ? $"{prefix}:{name.LocalName}" : name.LocalName;

    /// <summary>
    /// Writes an element with what is bound in it. One that has a cell of its own and nothing else is left out where the cell is empty and the schema does not
    /// ask for it; elements around others are always written (measured). Gives it as the check of the schema takes it; null for one left out.
    /// </summary>
    XElement? Element(Branch branch, int row, int depth)
    {
        var (node, name) = (branch.Node, Named(branch.Node.Name));
        var own = branch.Bound is { } bound ? Value(bound, row) : null;
        var isNil = branch.Bound != null && own == null && node.Required && node.Nillable;
        if (branch.Bound != null && own == null && !isNil && !node.Required && branch.Inner.Count == 0 && depth > 0)
            return null;
        if (depth > 0)
            Line(depth);
        text.Append('<').Append(name);
        if (depth == 0)
        {
            foreach (var (prefix, space) in spaces)
                Attribute("xmlns:" + prefix, space);
        }
        var made = new XElement(node.Name);
        foreach (var inner in branch.Inner.Where(i => i.Node.IsAttribute))
        {
            if ((Value(inner.Bound!, row) ?? (inner.Node.Required ? "" : null)) is not { } value)
                continue;
            Attribute(Named(inner.Node.Name), value);
            made.SetAttributeValue(inner.Node.Name, value);
        }
        if (isNil)
        {
            Attribute("xsi:nil", "true");
            made.SetAttributeValue(XName.Get("nil", Instance), "true");
        }
        var start = text.Length;
        text.Append('>');
        if (own is { Length: > 0 })
        {
            Escaped(own, false);
            made.Value = own;
        }
        var inside = text.Length;
        foreach (var inner in branch.Inner.Where(i => !i.Node.IsAttribute))
        {
            if (!inner.Node.Repeats)
            {
                made.Add(Element(inner, row, depth + 1));
                continue;
            }
            var rows = Rows(inner);
            for (var r = 0; r < rows; r++)
                made.Add(Element(inner, r, depth + 1));
        }
        if (text.Length == start + 1)
        {
            text.Insert(start, '/');
            return made;
        }
        if (text.Length > inside)
            Line(depth);
        text.Append("</").Append(name).Append('>');
        return made;
    }

    void Line(int depth) => text.Append("\r\n").Append('\t', depth);

    void Attribute(string name, string value)
    {
        text.Append(' ').Append(name).Append("=\"");
        Escaped(value, true);
        text.Append('"');
    }

    /// <summary>Whether XML has a place for all the signs of a text: it has none for most controls, nor for half a sign.</summary>
    static bool IsLegal(string value)
    {
        for (var i = 0; i < value.Length; i++)
        {
            if (XmlConvert.IsXmlChar(value[i]))
                continue;
            if (i + 1 == value.Length || !XmlConvert.IsXmlSurrogatePair(value[i + 1], value[i]))
                return false;
            i++;
        }
        return true;
    }

    void Escaped(string value, bool isAttribute)
    {
        foreach (var c in value)
        {
            _ = c switch
            {
                '&' => text.Append("&amp;"),
                '<' => text.Append("&lt;"),
                '>' => text.Append("&gt;"),
                '"' when isAttribute => text.Append("&quot;"),
                '\n' => text.Append(isAttribute ? "&#xA;" : "\r\n"),
                _ => text.Append(c),
            };
        }
    }
}
