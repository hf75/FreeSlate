using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace XlsxCheck.Binary;

/// <summary>
/// Holds the markup of a workbook's parts against that of another one's of the same contents: elements in their order,
/// attributes in any, numbers by their value, relationships by what they lead to. The cells are left to others.
/// </summary>
sealed class MarkupCompare(int show)
{
    /// <summary>What differs, how often, with examples.</summary>
    public readonly Dictionary<string, (int Count, int Books, string Last, List<string> Examples)> Differences = new(StringComparer.Ordinal);

    /// <summary>How many parts of a kind are the same, and how many are not.</summary>
    public readonly SortedDictionary<string, (int Same, int Other)> Parts = new(StringComparer.Ordinal);

    /// <summary>Whether what goes without saying counts as said: attributes with the value the schema gives them, elements without anything.</summary>
    public bool Silent { get; init; }

    /// <summary>Whether both files are ones Excel saved in different sessions: where its window stood, when it saved and how it numbers caches says nothing.</summary>
    public bool Saved { get; init; }

    /// <summary>Kinds of parts that are not compared.</summary>
    public List<string> Leave { get; init; } = [];

    static readonly XNamespace Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string StrictRelations = "http://purl.oclc.org/ooxml/officeDocument/relationships";

    /// <summary>The kind of a part, from its name.</summary>
    public static string Kind(string part)
    {
        var name = Path.GetFileName(part);
        var stem = new string(name.TakeWhile(c => !char.IsDigit(c) && c != '.').ToArray());
        return stem is "sheet" && part.Contains('/') ? part.Split('/')[^2].TrimEnd('s') : stem;
    }

    /// <summary>What differs by nature: identities Excel gives with every file.</summary>
    static bool Passing(string element, string attribute) => (element, attribute) is ("workbookView", "uid") or ("revisionPtr", "documentId") or ("revisionPtr", "coauthVersionLast") or ("revisionPtr", "coauthVersionMax")
        or ("revisionPtr", "xr6:coauthVersionLast") or ("revisionPtr", "xr6:coauthVersionMax") or ("absPath", "url");

    /// <summary>What differs between two sessions of Excel's.</summary>
    static bool Session(string element, string attribute) => (element, attribute) is ("workbookView", "xWindow" or "yWindow" or "windowWidth" or "windowHeight") or ("pivotCache" or "pivotTableDefinition", "cacheId");

    XElement? Load(byte[] bytes)
    {
        // The cells are compared as cells.
        var start = Kind(part).EndsWith("sheet", StringComparison.Ordinal) ? bytes.AsSpan().IndexOf("sheetData"u8) : -1;
        while (start >= 0 && start < bytes.Length && bytes[start] != '>')
            start++;
        var end = bytes.AsSpan().LastIndexOf("sheetData>"u8);
        while (end > start && bytes[end] != '<')
            end--;
        if (start > 0 && end > start)
            bytes = [.. bytes.AsSpan(0, start + 1), .. bytes.AsSpan(end)];
        try
        {
            using var stream = new MemoryStream(bytes, false);
            using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true, IgnoreProcessingInstructions = true, CheckCharacters = false });
            return XElement.Load(reader, LoadOptions.PreserveWhitespace);
        }
        catch (XmlException)
        {
            return null;
        }
    }

    string where = "", book = "";
    OpcPackage? first, second;
    string part = "", partner = "";
    bool same;

    /// <summary>Which part of the other package stands for one of the first's where they are numbered otherwise.</summary>
    Dictionary<string, string> partners = [];

    /// <summary>Compares a part both packages have; whether it says the same.</summary>
    public bool Compare(string name, OpcPackage excel, OpcPackage engine, string path, string? other = null)
    {
        (book, part, partner, first, second, where, same) = (name, path, other ?? path, excel, engine, name + " " + path, true);
        var kind = Kind(path);
        var (a, b) = (excel.ReadBytes(path), engine.ReadBytes(partner));
        if (!a.AsSpan().SequenceEqual(b))
        {
            var (x, y) = (Load(a), Load(b));
            if (x == null || y == null)
                Note(kind + ": " + (x == null ? "Excel's" : "ours") + " does not parse", "");
            else
                Compare(kind, x, y);
        }
        var (alike, unlike) = Parts.GetValueOrDefault(kind);
        Parts[kind] = same ? (alike + 1, unlike) : (alike, unlike + 1);
        return same;
    }

    /// <summary>Finds the pivot tables of the one file in the other by their names and places, and their caches by them: Excel numbers these parts as it likes.</summary>
    static Dictionary<string, string> Partners(OpcPackage excel, OpcPackage engine)
    {
        var partners = new Dictionary<string, string>(StringComparer.Ordinal);
        var (one, two) = (Tables(excel), Tables(engine));
        foreach (var (key, table) in one)
        {
            if (!two.TryGetValue(key, out var other))
                continue;
            partners[table] = other;
            if (Next(excel, table, "pivotCacheDefinition") is { } cache && Next(engine, other, "pivotCacheDefinition") is { } theirs)
            {
                partners[cache] = theirs;
                if (Next(excel, cache, "pivotCacheRecords") is { } rows && Next(engine, theirs, "pivotCacheRecords") is { } others)
                    partners[rows] = others;
            }
        }
        // What is left stands for what is left, in its order.
        foreach (var kind in new[] { "pivotTable", "pivotCacheDefinition", "pivotCacheRecords" })
        {
            var left = excel.PartNames.Where(p => Kind(p) == kind && !partners.ContainsKey(p)).Order(StringComparer.Ordinal);
            var right = engine.PartNames.Where(p => Kind(p) == kind && !partners.ContainsValue(p)).Order(StringComparer.Ordinal).ToList();
            foreach (var (a, b) in left.Zip(right))
                partners[a] = b;
        }
        return partners;

        static string? Next(OpcPackage package, string part, string type) => package.FirstRelationship(part, type)?.Target;

        static Dictionary<string, string> Tables(OpcPackage package)
        {
            var tables = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var part in package.PartNames.Where(p => Kind(p) == "pivotTable" && p.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
            {
                using var stream = new MemoryStream(package.ReadBytes(part), false);
                var root = XElement.Load(stream);
                tables.TryAdd((string?)root.Attribute("name") + "\0" + (string?)root.Elements().FirstOrDefault(e => Tag(e) == "location")?.Attribute("ref"), part);
            }
            return tables;
        }
    }

    /// <summary>Holds every part of markup against the other package's; whether all say the same.</summary>
    public bool Packages(string name, OpcPackage excel, OpcPackage engine, List<string> parts)
    {
        bool Wanted(string part) => part.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) && part != OpcPackage.ContentTypesPart && !Leave.Contains(Kind(part)) && (parts.Count == 0 || parts.Contains(Kind(part)));
        var alike = true;
        partners = Saved ? Partners(excel, engine) : [];
        foreach (var part in excel.PartNames.Where(Wanted).Order(StringComparer.Ordinal))
        {
            if (partners.TryGetValue(part, out var partner))
                alike &= Compare(name, excel, engine, part, partner);
            else if (engine.Exists(part))
                alike &= Compare(name, excel, engine, part);
            else
            {
                Alone(name, part, excel: true);
                alike = false;
            }
        }
        foreach (var part in engine.PartNames.Where(Wanted).Order(StringComparer.Ordinal))
        {
            if (!excel.Exists(part) && !partners.ContainsValue(part))
            {
                Alone(name, part, excel: false);
                alike = false;
            }
        }
        return alike;
    }

    /// <summary>A part one of the packages has alone.</summary>
    public void Alone(string name, string path, bool excel)
    {
        (book, where) = (name, name + " " + path);
        var kind = Kind(path);
        Note(kind + (excel ? ": a part is missing" : ": a part more"), "");
        var (alike, other) = Parts.GetValueOrDefault(kind);
        Parts[kind] = (alike, other + 1);
    }

    /// <summary>What two pieces of markup say otherwise; null where they say the same.</summary>
    public static string? Difference(string a, string b)
    {
        var compare = new MarkupCompare(1) { Silent = true };
        compare.Compare("", XElement.Parse($"<si>{a}</si>", LoadOptions.PreserveWhitespace), XElement.Parse($"<si>{b}</si>", LoadOptions.PreserveWhitespace));
        return compare.Differences.Count == 0 ? null : string.Join("; ", compare.Differences.Select(d => d.Key + d.Value.Examples.FirstOrDefault()?.Replace("\n         ", "", StringComparison.Ordinal)));
    }

    static string Name(XAttribute attribute, XElement element) => attribute.Name.NamespaceName.Length == 0 ? attribute.Name.LocalName : (element.GetPrefixOfNamespace(attribute.Name.Namespace) ?? "?") + ":" + attribute.Name.LocalName;

    Dictionary<string, string> Attributes(XElement element, OpcPackage package, string part)
    {
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var attribute in element.Attributes())
        {
            if (attribute.IsNamespaceDeclaration || attribute.Name.LocalName == "Ignorable" && attribute.Name.NamespaceName.EndsWith("markup-compatibility/2006", StringComparison.Ordinal))
                continue;
            var value = attribute.Value;
            if ((attribute.Name.Namespace == Relations || attribute.Name.NamespaceName == StrictRelations) && package.Relationship(part, value) is { } relation)
                value = relation.External ? relation.Target : "-> " + (package == first ? partners.GetValueOrDefault(relation.Target, relation.Target) : relation.Target);
            values[Name(attribute, element)] = value;
        }
        return values;
    }

    static bool Same(string a, string b)
    {
        if (a == b)
            return true;
        if (a is "1" or "true" && b is "1" or "true" || a is "0" or "false" && b is "0" or "false")
            return true;
        if (a.Length == 38 && b.Length == 38 && a[0] == '{')
            return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
        return double.TryParse(a, NumberStyles.Float, CultureInfo.InvariantCulture, out var x) && double.TryParse(b, NumberStyles.Float, CultureInfo.InvariantCulture, out var y)
            && (x == y || Math.Abs(x - y) <= 1e-15 * Math.Abs(x) || a.Length < 17 && b.Length < 17 && (float)x == (float)y && a.Length != b.Length);
    }

    static string Tag(XElement element) => element.Name.LocalName;

    /// <summary>What an attribute says that is not in the schema but in what Excel makes of it: the same as being silent.</summary>
    static bool Usual(XElement element, string attribute, string value)
    {
        var tag = Tag(element);
        var off = value is "0" or "false";
        return (tag, attribute) switch
        {
            // Formats: a cell's own does not say what it applies unless it does, a style's does unless it does not.
            ("xf", "applyNumberFormat" or "applyFont" or "applyFill" or "applyBorder" or "applyAlignment" or "applyProtection") => element.Parent?.Name.LocalName == "cellStyleXfs" ? !off : off,
            ("alignment", "horizontal") => value == "general",
            ("alignment", "vertical") => value == "bottom",
            ("alignment", _) => off,
            ("protection", "locked") => !off,
            ("protection", "hidden") => off,
            ("border", "diagonalUp" or "diagonalDown") => off,
            ("family", "val") or ("charset", "val") => value == "0",
            ("vertAlign", "val") => value == "baseline",
            ("b" or "i" or "strike" or "outline" or "shadow" or "condense" or "extend", "val") => off,
            ("u", "val") => value == "none",
            ("left" or "right" or "top" or "bottom" or "diagonal" or "vertical" or "horizontal", "style") => value == "none",
            ("cellStyle", "customBuiltin" or "hidden") => off,
            ("sheetView", "topLeftCell") => value == "A1",
            ("cfvo", "val") => (string?)element.Attribute("type") is "min" or "max" or "autoMin" or "autoMax",
            ("comment", "shapeId") => value == "0",
            ("pivotArea", "fieldPosition") => value == "0",
            ("c", "i") => true,
            ("bgColor", "indexed") => value == "65",
            ("xf", "numFmtId" or "fontId" or "fillId" or "borderId" or "xfId") => value == "0",
            // Blanks have to be kept only where a text has some at an end.
            ("t" or "f" or "v", "xml:space") => element.Value.Trim() == element.Value,
            // The height a sheet sets for its rows.
            ("row", "ht") => element.Document?.Root?.Elements().FirstOrDefault(e => Tag(e) == "sheetFormatPr") is { } defaults && defaults.Attribute("customHeight") != null
                && Same(value, (string?)defaults.Attribute("defaultRowHeight") ?? ""),
            ("pivotCacheDefinition", "refreshedDate" or "recordCount") => value == "0",
            _ => false,
        };
    }

    static bool SaysNothing(XElement element, string name, string value) => SchemaDefaults.Is(Tag(element), name, value) || Usual(element, name, value);

    /// <summary>What a record always holds and markup says only where it is wanted: more of these is no loss.</summary>
    static bool Given(string element, string attribute) => (element, attribute) is ("sst", "count" or "uniqueCount") or (_, "xr:uid" or "xr6:uid" or "xr2:uid" or "xr3:uid" or "xr10:uid" or "xr16:uid")
        or ("fileVersion", _) or ("workbookView", "xWindow" or "yWindow" or "windowWidth" or "windowHeight") or ("calcPr", "calcId") or ("pivotTableStyleInfo", _)
        or ("cellStyleXfs" or "cellXfs" or "fonts" or "fills" or "borders" or "dxfs" or "cellStyles" or "tableStyles" or "numFmts" or "pivotFields" or "cacheFields" or "pivotCacheRecords" or "formats" or "items", "count");

    /// <summary>Elements Excel writes into every file it makes of a binary one.</summary>
    static bool Given(string element) => element is "bookViews" or "workbookView" or "calcPr" or "tableStyles" or "dxfs" or "slicerStyles" or "timelineStyles" or "sheetViews" or "sheetFormatPr" or "pageMargins" or "dimension" or "fileVersion"
        or "cellStyles" or "cellStyleXfs" or "fonts" or "fills" or "borders" or "patternFill";

    /// <summary>Whether two widths are the same to the 256th of a character the format counts in, and two colors in what covers: how much they cover says nothing to Excel (measured).</summary>
    static bool Near(string element, string attribute, string a, string b) => attribute == "rgb" && element != "rgbColor"
        && string.Equals(a.PadLeft(6, '0')[^6..], b.PadLeft(6, '0')[^6..], StringComparison.OrdinalIgnoreCase) || (element, attribute) is ("col", "width") or ("sheetFormatPr", "defaultColWidth")
        && double.TryParse(a, NumberStyles.Float, CultureInfo.InvariantCulture, out var x) && double.TryParse(b, NumberStyles.Float, CultureInfo.InvariantCulture, out var y) && Math.Abs(x - y) <= 1.0 / 256;

    void Compare(string path, XElement a, XElement b)
    {
        if (a.Name.LocalName != b.Name.LocalName)
        {
            Note($"{path}: Excel {Tag(a)}, engine {Tag(b)}", Text(a) + "\n          engine " + Text(b));
            return;
        }
        path += " " + Tag(a);
        var (left, right) = (Attributes(a, first!, part), Attributes(b, second!, partner));
        foreach (var (name, value) in left)
        {
            if (Passing(Tag(a), name) || Saved && Session(Tag(a), name) || Silent && !right.ContainsKey(name) && SaysNothing(a, name, value))
                continue;
            if (!right.TryGetValue(name, out var other))
                Note($"{path}@{name}: missing", Text(a) + "\n          engine " + Text(b));
            else if (!Same(value, other) && !(Silent && (Near(Tag(a), name, value, other) || Given(Tag(a), name))))
                Note($"{path}@{name}: other", $"{Short(value)} | {Short(other)} in {Text(a)}");
        }
        foreach (var name in right.Keys)
        {
            if (!left.ContainsKey(name) && !Passing(Tag(a), name) && !(Silent && (Given(Tag(a), name) || SaysNothing(b, name, right[name]))))
                Note($"{path}@{name}: more", Text(b) + "\n          Excel  " + Text(a));
        }
        var (children, others) = (Children(a), Children(b));
        if (children.Count == 0 && others.Count == 0)
        {
            if (!Same(a.Value, b.Value) && !(Saved && Tag(a) is "modified" or "lastModifiedBy") && !(Silent && (a.HasElements || b.HasElements || a.Value.Trim() == b.Value.Trim())))
                Note($"{path}: other text", $"{Short(a.Value)} | {Short(b.Value)}");
            return;
        }
        if (Silent && Distinct(children) && Distinct(others))
        {
            // Of what stands once in an element the place says nothing.
            foreach (var child in children)
            {
                if (others.Find(o => Tag(o) == Tag(child)) is { } other)
                    Compare(path, child, other);
                else if (Tag(child) == "extLst")
                    Extensions(path + " extLst", Children(child), []);
                else
                    Note($"{path} {Tag(child)}: missing", Text(child));
            }
            foreach (var child in others.Where(o => !children.Exists(c => Tag(c) == Tag(o))))
            {
                // A font has a size and a name, a line a color.
                if (Tag(a) == "font" && Tag(child) is "sz" or "name" || Tag(child) == "color" && (string?)child.Attribute("auto") == "1")
                    continue;
                if (!Given(Tag(child)) && !(Tag(child) == "extLst" && child.Elements().Elements().All(c => Given(Tag(c)))))
                    Note($"{path} {Tag(child)}: more", Text(child));
            }
            return;
        }
        if (Silent && (Tag(a) == "definedNames" || children.Count + others.Count > 1 && children.Concat(others).All(c => Tag(c) is "pane" or "selection")))
        {
            // Excel gives names in the order of their texts; a view has one selection for each pane.
            static string Key(XElement name) => Tag(name) != "definedName" ? Tag(name) + ((string?)name.Attribute("pane") ?? "topLeft") : (string?)name.Attribute("name") + "\0" + (string?)name.Attribute("localSheetId");
            (children, others) = ([.. children.OrderBy(Key, StringComparer.OrdinalIgnoreCase)], [.. others.OrderBy(Key, StringComparer.OrdinalIgnoreCase)]);
            foreach (var child in children)
            {
                if (others.Find(o => string.Equals(Key(o), Key(child), StringComparison.OrdinalIgnoreCase)) is { } other)
                    Compare(path, child, other);
                else
                    Note($"{path} {Tag(child)}: missing", Text(child));
            }
            foreach (var child in others.Where(o => !children.Exists(c => string.Equals(Key(c), Key(o), StringComparison.OrdinalIgnoreCase))))
                Note($"{path} {Tag(child)}: more", Text(child));
            return;
        }
        if (Tag(a) == "extLst")
        {
            // Extensions stand in any order.
            Extensions(path, children, others);
            return;
        }
        Children(path, children, others);
    }

    /// <summary>An element's children, without those that say nothing.</summary>
    List<XElement> Children(XElement element) => Silent ? [.. element.Elements().Where(e => !Nothing(e))] : [.. element.Elements()];

    static bool Distinct(List<XElement> elements) => elements.Count > 1 && elements.Select(Tag).Distinct(StringComparer.Ordinal).Count() == elements.Count;

    static bool Nothing(XElement element) => Tag(element) switch
    {
        "b" when element.Parent?.Name.LocalName is not ("font" or "rPr") => false,
        "b" or "i" or "strike" or "outline" or "shadow" or "condense" or "extend" => (string?)element.Attribute("val") is "0" or "false",
        "u" => (string?)element.Attribute("val") == "none",
        "numFmts" => !element.HasElements,
        "m" or "x" or "color" or "font" or "fill" or "border" or "xf" or "dxf" or "item" or "sheet" or "field" or "filters" or "sheetView" or "calculatedColumnFormula" or "autoFilter" => false,
        // The pane that shows the first cell has the first cell selected, unless it says otherwise.
        "selection" => (string?)element.Attribute("activeCell") is null or "A1" && (string?)element.Attribute("sqref") is null or "A1" && (string?)element.Attribute("pane") is null or "topLeft",
        _ => element.Elements().All(Nothing) && (element.HasElements || element.Value.Length == 0) && element.Attributes().All(a => a.IsNamespaceDeclaration || a.Name.LocalName == "uri" || SaysNothing(element, a.Name.LocalName, a.Value)),
    };

    static string Address(XElement extension) => ((string?)extension.Attribute("uri") ?? "").ToUpperInvariant();

    void Extensions(string path, List<XElement> a, List<XElement> b)
    {
        foreach (var extension in a)
        {
            var other = b.Find(e => Address(e) == Address(extension));
            if (other == null)
                Note($"{path} {extension.Elements().FirstOrDefault()?.Name.LocalName} {Address(extension)}: missing", Text(extension));
            else
            {
                b.Remove(other);
                Children(path, extension.Elements().ToList(), other.Elements().ToList());
            }
        }
        foreach (var extension in b.Where(e => !Silent || !e.Elements().All(c => Given(Tag(c)))))
            Note($"{path} {extension.Elements().FirstOrDefault()?.Name.LocalName}: more", Text(extension));
    }

    void Children(string path, List<XElement> a, List<XElement> b)
    {
        int i = 0, j = 0;
        while (i < a.Count || j < b.Count)
        {
            if (i < a.Count && j < b.Count && Tag(a[i]) == Tag(b[j]))
            {
                Compare(path, a[i++], b[j++]);
                continue;
            }
            var (skipA, skipB) = Nearest(a, i, b, j);
            for (var k = 0; k < skipA; k++, i++)
                Note($"{path} {Tag(a[i])}: missing", Text(a[i]));
            for (var k = 0; k < skipB; k++, j++)
            {
                if (!Silent || !Given(Tag(b[j])))
                    Note($"{path} {Tag(b[j])}: more", Text(b[j]));
            }
        }
    }

    static (int A, int B) Nearest(List<XElement> a, int i, List<XElement> b, int j)
    {
        const int Far = 200;
        for (var sum = 1; sum <= Far; sum++)
        {
            for (var x = 0; x <= sum; x++)
            {
                var y = sum - x;
                if (i + x < a.Count && j + y < b.Count && Tag(a[i + x]) == Tag(b[j + y]))
                    return (x, y);
            }
        }
        return (Math.Min(Far, a.Count - i), Math.Min(Far, b.Count - j));
    }

    static string Short(string text) => text.Length > 160 ? text[..160] + "…" : text;

    static string Text(XElement element)
    {
        var text = new StringBuilder("<").Append(Tag(element));
        foreach (var attribute in element.Attributes())
        {
            if (!attribute.IsNamespaceDeclaration)
                text.Append(' ').Append(Name(attribute, element)).Append("=\"").Append(attribute.Value).Append('"');
        }
        text.Append('>');
        foreach (var child in element.Elements().Take(3))
            text.Append(Tag(child)).Append(' ');
        if (!element.HasElements)
            text.Append(element.Value);
        return text.Length > 330 ? text.ToString(0, 330) + "…" : text.ToString();
    }

    void Note(string what, string example)
    {
        same = false;
        var (count, books, last, examples) = Differences.GetValueOrDefault(what, (0, 0, "", null!));
        examples ??= [];
        if (examples.Count < show && last != book)
            examples.Add(where + "\n          Excel  " + example);
        Differences[what] = (count + 1, last == book ? books : books + 1, book, examples);
    }

    /// <summary>What was found, the most frequent first.</summary>
    public void Print(int most)
    {
        foreach (var (what, (count, books, _, examples)) in Differences.OrderByDescending(d => d.Value.Books).ThenByDescending(d => d.Value.Count).Take(most))
        {
            Console.WriteLine($"  {count,6} in {books,3}  {what}");
            foreach (var example in examples)
                Console.WriteLine("        " + example);
        }
        Console.WriteLine("parts the same / otherwise: " + string.Join(", ", Parts.Select(p => $"{p.Key} {p.Value.Same}/{p.Value.Other}")));
    }
}
