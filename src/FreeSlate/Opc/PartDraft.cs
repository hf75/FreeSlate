using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Opc;

/// <summary>
/// A part's XML under change (catalog: package.opc): a copy that is changed in any way, and the part's bytes with what became
/// different written into them. Every element knows the one it was read from, so that what nobody touched stays byte for byte as
/// it was, also where it was only moved, and of a changed element only its own tag or the stretch between two others is written anew.
/// </summary>
sealed class PartDraft
{
    readonly PartText text;

    /// <summary>The element of the text each element of the copy was made of.</summary>
    readonly Dictionary<XElement, XElement> origins = new(ReferenceEqualityComparer.Instance);

    /// <summary>Whether an element, once asked for, is the one it was made of with all it holds.</summary>
    readonly Dictionary<XElement, bool> same = new(ReferenceEqualityComparer.Instance);

    public PartDraft(byte[] bytes)
    {
        text = new PartText(bytes);
        var read = BoundedXml.Parse(text.Text, LoadOptions.PreserveWhitespace | LoadOptions.SetLineInfo);
        Root = Copy(read.Root ?? throw new InvalidDataException("A part of the file holds no XML."));
        _ = new XDocument(Root);
    }

    /// <summary>The part's root, to be changed.</summary>
    public XElement Root { get; }

    XElement Copy(XElement read)
    {
        var made = new XElement(read.Name, read.Attributes());
        foreach (var node in read.Nodes())
            made.Add(node is XElement element ? Copy(element) : node);
        if (!read.IsEmpty && made.IsEmpty)
            made.Add("");
        origins[made] = read;
        return made;
    }

    /// <summary>Where the element an element of the copy was made of begins in the text; null for one made since.</summary>
    public int? Start(XElement element) => origins.TryGetValue(element, out var origin) ? text.Start(origin) : null;

    /// <summary>Where an element that was read of the same bytes elsewhere begins in the text (see PartText.Start).</summary>
    public int StartOf(XElement read) => text.Start(read);

    /// <summary>The part's bytes with the changes; null where there are none.</summary>
    public byte[]? Changed()
    {
        same.Clear();
        var changes = new List<(int Start, int End, string Text)>();
        Compare(origins[Root], Root, changes);
        return changes.Count == 0 ? null : text.Spliced(changes);
    }

    /// <summary>Whether two elements have the same attributes in the same order.</summary>
    static bool SameTag(XElement was, XElement now) =>
        was.Name == now.Name && was.Attributes().Select(a => (a.Name, a.Value)).SequenceEqual(now.Attributes().Select(a => (a.Name, a.Value)));

    bool Same(XElement now)
    {
        if (same.TryGetValue(now, out var known))
            return known;
        return same[now] = origins.TryGetValue(now, out var was) && SameTag(was, now) && was.IsEmpty == now.IsEmpty && SameNodes(was.Nodes().ToList(), now.Nodes().ToList());
    }

    bool SameNodes(List<XNode> was, List<XNode> now)
    {
        if (was.Count != now.Count)
            return false;
        for (var i = 0; i < was.Count; i++)
        {
            if (now[i] is XElement element && origins.TryGetValue(element, out var origin) ? !ReferenceEquals(origin, was[i]) || !Same(element) : !XNode.DeepEquals(was[i], now[i]))
                return false;
        }
        return true;
    }

    static bool IsBlank(XNode node) => node is XElement or XComment or XProcessingInstruction || node is XText { Value: var said } && string.IsNullOrWhiteSpace(said);

    /// <summary>Notes what became different in an element: where in the text, and what stands there now.</summary>
    void Compare(XElement was, XElement now, List<(int Start, int End, string Text)> changes)
    {
        if (Same(now))
            return;
        var (start, before, after) = (text.Start(was), was.Nodes().ToList(), now.Nodes().ToList());
        if (was.Name != now.Name || was.IsEmpty != now.IsEmpty || before.Count == 0 != (after.Count == 0) || !before.All(IsBlank) || !after.All(IsBlank))
        {
            changes.Add((start, text.End(start), Written(now)));
            return;
        }
        var open = text.TagEnd(start);
        if (!SameTag(was, now))
        {
            Declare(now);
            changes.Add((start, open, PartText.Tag(now)));
        }
        if (was.IsEmpty)
            return;
        var close = text.Text.LastIndexOf("</", text.End(start) - 1, StringComparison.Ordinal);
        // The elements that are still there in the order they had stay where they are; what lies between two of them is written anew where it is another.
        var places = new Dictionary<XNode, int>(ReferenceEqualityComparer.Instance);
        for (var i = 0; i < before.Count; i++)
            places[before[i]] = i;
        var (atWas, atNow, from) = (0, 0, open);
        foreach (var (i, k) in Staying(after, places).Append((before.Count, after.Count)))
        {
            var (gone, come) = (before[atWas..i], after[atNow..k]);
            var to = i < before.Count ? text.Start((XElement)before[i]) : close;
            if (!SameNodes(gone, come))
                changes.Add((from, to, string.Concat(come.Select(Written))));
            if (i == before.Count)
                break;
            Compare((XElement)before[i], (XElement)after[k], changes);
            (atWas, atNow, from) = (i + 1, k + 1, text.End(to));
        }
    }

    /// <summary>The longest row of elements that still follow one another as they did: the places each had and has.</summary>
    List<(int Was, int Now)> Staying(List<XNode> after, Dictionary<XNode, int> places)
    {
        // For each length the row found that ends earliest, and for each element the one before it in its row.
        var held = new List<(int Was, int Now)>();
        for (var k = 0; k < after.Count; k++)
        {
            if (after[k] is XElement element && origins.TryGetValue(element, out var origin) && places.TryGetValue(origin, out var i))
                held.Add((i, k));
        }
        var (ends, prior) = (new List<int>(), new int[held.Count]);
        for (var n = 0; n < held.Count; n++)
        {
            var (low, high) = (0, ends.Count);
            while (low < high)
            {
                var middle = (low + high) / 2;
                if (held[ends[middle]].Was < held[n].Was)
                    low = middle + 1;
                else
                    high = middle;
            }
            prior[n] = low > 0 ? ends[low - 1] : -1;
            if (low == ends.Count)
                ends.Add(n);
            else
                ends[low] = n;
        }
        var row = new List<(int, int)>();
        for (var n = ends.Count > 0 ? ends[^1] : -1; n >= 0; n = prior[n])
            row.Add(held[n]);
        row.Reverse();
        return row;
    }

    // ---- Writing

    string Written(XNode node)
    {
        var s = new StringBuilder();
        Write(s, node);
        return s.ToString();
    }

    void Write(StringBuilder s, XNode node)
    {
        if (node is not XElement element)
        {
            PartText.Write(s, node);
            return;
        }
        if (origins.TryGetValue(element, out var was) && Same(element) && SameScope(was, element))
        {
            var start = text.Start(was);
            s.Append(text.Text, start, text.End(start) - start);
            return;
        }
        Declare(element);
        s.Append(PartText.Tag(element));
        if (element.IsEmpty)
            return;
        foreach (var child in element.Nodes())
            Write(s, child);
        s.Append("</").Append(PartText.NameOf(element)).Append('>');
    }

    /// <summary>Whether the prefixes that count where an element was mean the same where it is now.</summary>
    static bool SameScope(XElement was, XElement now)
    {
        if (was.Parent == null)
            return true;
        var seen = new HashSet<XName>();
        for (var above = was.Parent; above != null; above = above.Parent)
        {
            foreach (var declared in above.Attributes().Where(a => a.IsNamespaceDeclaration))
            {
                if (!seen.Add(declared.Name))
                    continue;
                var there = now.Parent?.AncestorsAndSelf().Select(e => e.Attribute(declared.Name)).FirstOrDefault(a => a != null)?.Value;
                if (there != declared.Value)
                    return false;
            }
        }
        // A name without a prefix must not come under another namespace either.
        return seen.Contains("xmlns") || now.Parent?.GetDefaultNamespace() is null or { NamespaceName: "" };
    }

    static readonly Dictionary<string, string> Prefixes = new(StringComparer.Ordinal)
    {
        ["http://schemas.openxmlformats.org/drawingml/2006/main"] = "a", ["http://schemas.openxmlformats.org/presentationml/2006/main"] = "p", ["http://schemas.openxmlformats.org/officeDocument/2006/relationships"] = "r",
        ["http://schemas.openxmlformats.org/drawingml/2006/chart"] = "c", ["http://schemas.openxmlformats.org/drawingml/2006/diagram"] = "dgm", ["http://schemas.openxmlformats.org/markup-compatibility/2006"] = "mc",
        ["http://schemas.microsoft.com/office/powerpoint/2010/main"] = "p14", ["http://schemas.microsoft.com/office/powerpoint/2012/main"] = "p15", ["http://schemas.microsoft.com/office/drawing/2010/main"] = "a14",
        ["http://schemas.microsoft.com/office/drawing/2014/main"] = "a16", ["http://schemas.microsoft.com/office/drawing/2016/SVG/main"] = "asvg",
    };

    /// <summary>Says the prefixes of an element's own names on it where none in scope means their namespace.</summary>
    static void Declare(XElement element)
    {
        foreach (var name in element.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => (a.Name.Namespace, Attribute: true)).Prepend((element.Name.Namespace, false)).ToList())
        {
            var (space, isAttribute) = name;
            if (space == XNamespace.None || space == XNamespace.Xml || element.GetPrefixOfNamespace(space) != null || !isAttribute && element.GetDefaultNamespace() == space)
                continue;
            var prefix = Prefixes.GetValueOrDefault(space.NamespaceName) ?? "ns";
            for (var n = 1; element.GetNamespaceOfPrefix(prefix) != null; n++)
                prefix = prefix.TrimEnd("0123456789".ToCharArray()) + "x" + n.ToString(System.Globalization.CultureInfo.InvariantCulture);
            element.Add(new XAttribute(XNamespace.Xmlns + prefix, space.NamespaceName));
        }
    }
}
