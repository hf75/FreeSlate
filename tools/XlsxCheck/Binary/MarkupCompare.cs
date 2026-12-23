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

    XElement? Load(byte[] bytes)
    {
        // The cells are compared as cells.
        var start = bytes.AsSpan().IndexOf("<sheetData>"u8);
        var end = bytes.AsSpan().LastIndexOf("</sheetData>"u8);
        if (start >= 0 && end > start)
            bytes = [.. bytes.AsSpan(0, start + 11), .. bytes.AsSpan(end)];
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
    string part = "";
    bool same;

    /// <summary>Compares a part both packages have; whether it says the same.</summary>
    public bool Compare(string name, OpcPackage excel, OpcPackage engine, string path)
    {
        (book, part, first, second, where, same) = (name, path, excel, engine, name + " " + path, true);
        var kind = Kind(path);
        var (a, b) = (excel.ReadBytes(path), engine.ReadBytes(path));
        if (!a.AsSpan().SequenceEqual(b))
        {
            var (x, y) = (Load(a), Load(b));
            if (x == null || y == null)
                Note(kind + ": " + (x == null ? "Excel's" : "ours") + " does not parse", "");
            else
                Compare(kind, x, y);
        }
        var (alike, other) = Parts.GetValueOrDefault(kind);
        Parts[kind] = same ? (alike + 1, other) : (alike, other + 1);
        return same;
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

    static string Name(XAttribute attribute, XElement element) => attribute.Name.NamespaceName.Length == 0 ? attribute.Name.LocalName : (element.GetPrefixOfNamespace(attribute.Name.Namespace) ?? "?") + ":" + attribute.Name.LocalName;

    Dictionary<string, string> Attributes(XElement element, OpcPackage package)
    {
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var attribute in element.Attributes())
        {
            if (attribute.IsNamespaceDeclaration || attribute.Name.LocalName == "Ignorable" && attribute.Name.NamespaceName.EndsWith("markup-compatibility/2006", StringComparison.Ordinal))
                continue;
            var value = attribute.Value;
            if ((attribute.Name.Namespace == Relations || attribute.Name.NamespaceName == StrictRelations) && package.Relationship(part, value) is { } relation)
                value = relation.External ? relation.Target : "-> " + relation.Target;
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
        return double.TryParse(a, NumberStyles.Float, CultureInfo.InvariantCulture, out var x) && double.TryParse(b, NumberStyles.Float, CultureInfo.InvariantCulture, out var y)
            && (x == y || Math.Abs(x - y) <= 1e-15 * Math.Abs(x) || a.Length < 17 && b.Length < 17 && (float)x == (float)y && a.Length != b.Length);
    }

    static string Tag(XElement element) => element.Name.LocalName;

    void Compare(string path, XElement a, XElement b)
    {
        if (a.Name.LocalName != b.Name.LocalName)
        {
            Note($"{path}: Excel {Tag(a)}, engine {Tag(b)}", Text(a) + "\n          engine " + Text(b));
            return;
        }
        path += " " + Tag(a);
        var (left, right) = (Attributes(a, first!), Attributes(b, second!));
        foreach (var (name, value) in left)
        {
            if (Passing(Tag(a), name))
                continue;
            if (!right.TryGetValue(name, out var other))
                Note($"{path}@{name}: missing", Text(a) + "\n          engine " + Text(b));
            else if (!Same(value, other))
                Note($"{path}@{name}: other", $"{Short(value)} | {Short(other)} in {Text(a)}");
        }
        foreach (var name in right.Keys)
        {
            if (!left.ContainsKey(name) && !Passing(Tag(a), name))
                Note($"{path}@{name}: more", Text(b) + "\n          Excel  " + Text(a));
        }
        var (children, others) = (a.Elements().ToList(), b.Elements().ToList());
        if (children.Count == 0 && others.Count == 0)
        {
            if (!Same(a.Value, b.Value))
                Note($"{path}: other text", $"{Short(a.Value)} | {Short(b.Value)}");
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

    static string Address(XElement extension) => ((string?)extension.Attribute("uri") ?? "").ToUpperInvariant();

    void Extensions(string path, List<XElement> a, List<XElement> b)
    {
        foreach (var extension in a)
        {
            var other = b.Find(e => Address(e) == Address(extension));
            if (other == null)
                Note($"{path} {extension.Elements().FirstOrDefault()?.Name.LocalName}: missing", Text(extension));
            else
            {
                b.Remove(other);
                Children(path, extension.Elements().ToList(), other.Elements().ToList());
            }
        }
        foreach (var extension in b)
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
                Note($"{path} {Tag(b[j])}: more", Text(b[j]));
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
