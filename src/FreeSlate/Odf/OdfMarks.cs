using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Docx;

namespace FreeSlate.Odf;

/// <summary>
/// The marks by which what is saved finds what it was read from. While a document of OpenDocument becomes one of Office, each of its
/// paragraphs, tables, cells, frames and notes hands its number on, which is its place among all elements, and each style and list its
/// name; the writer hands them on once more. What stays the same can then be left as the file has it (see <see cref="OdfMerge"/>).
/// </summary>
static class OdfMarks
{
    /// <summary>The number of the element something was made of; 0 for what the reader has added itself.</summary>
    public static readonly XName Number = Wml.Own + "o";

    /// <summary>What a style, a list, a mark or a change is called in the file it comes from; empty for one it does not have.</summary>
    public static readonly XName Called = Wml.Own + "called";

    /// <summary>The page styles of a section's first, even and odd pages, one name after the other.</summary>
    public static readonly XName Masters = Wml.Own + "masters";

    /// <summary>What tells whether a paragraph or table still says what it said: a number made of all of its markup.</summary>
    public static readonly XName Print = Wml.Own + "print";

    /// <summary>How many rows or cells one of the file stood for before each got an element of its own; at the first of them.</summary>
    public static readonly XName Repeated = Wml.Own + "repeated";

    static readonly HashSet<string> Shapes =
    [
        "frame", "rect", "line", "polyline", "polygon", "regular-polygon", "path", "circle", "ellipse", "g", "page-thumbnail", "measure", "caption", "connector", "control", "custom-shape", "text-box", "page",
    ];

    /// <summary>Whether something of the document remembers which element of this name it was made of.</summary>
    static bool Kept(XName name) => name.Namespace == OdfNs.Text ? name.LocalName is "p" or "h" or "section" or "note"
        : name.Namespace == OdfNs.Table || name.Namespace == OdfNs.Loext ? name.LocalName is "table" or "table-row" or "table-cell" or "covered-table-cell"
        : name.Namespace == OdfNs.Draw ? Shapes.Contains(name.LocalName)
        : name.Namespace == OdfNs.Style ? name.LocalName is "header" or "footer" or "header-left" or "footer-left" or "header-first" or "footer-first" or "master-page"
        : name == OdfNs.Office + "annotation" || name == OdfNs.Dr3d + "scene" || name == OdfNs.Presentation + "notes";

    /// <summary>All elements that have a number, in its order: those of the body, then those of the master pages. The first has the number 1.</summary>
    /// <param name="roots">The document's parts.</param>
    public static IEnumerable<XElement> All(IReadOnlyList<XElement> roots) => new[] { "body", "master-styles" }.SelectMany(holder => roots.Elements(OdfNs.Office + holder)).SelectMany(Within);

    /// <summary>
    /// An element and all within it, without the documents and pictures a flat file has at the places where a package names them, and
    /// without the text somebody deleted, which is not where it was.
    /// </summary>
    static IEnumerable<XElement> Within(XElement top)
    {
        for (var e = top; ;)
        {
            yield return e;
            // Words typed onto a picture follow its data.
            if (e.Name != OdfNs.Text + "tracked-changes" && e.Elements().FirstOrDefault(Holds(e) ? inner => e.Name == OdfNs.Draw + "image" && inner.Name.Namespace == OdfNs.Text : _ => true) is { } first)
            {
                e = first;
                continue;
            }
            while (e != top && e.ElementsAfterSelf().FirstOrDefault() is null)
                e = e.Parent!;
            if (e == top)
                yield break;
            e = e.ElementsAfterSelf().First();
        }
    }

    /// <summary>Whether what stands in an element is a picture or a document of its own.</summary>
    static bool Holds(XElement e) => e.Name.Namespace == OdfNs.Draw && e.Name.LocalName is "object" or "object-ole" or "image" or "plugin" or "fill-image"
        && e.Elements().FirstOrDefault() is { } first && (first.Name == OdfNs.Office + "binary-data" || first.Name == OdfNs.Office + "document" || first.Name.LocalName == "math");

    /// <summary>What rows or cells have in common that were one in the file.</summary>
    sealed class Origin;

    /// <summary>The most rows or cells one of the file is written out as.</summary>
    const int Most = 256;

    /// <summary>Gives rows and cells that stand for several an element each, so that each has a number of its own.</summary>
    static void Unfold(IReadOnlyList<XElement> roots)
    {
        static bool Names(XElement e, string name) => e.Name == OdfNs.Table + name;
        foreach (var element in All(roots).Where(e => Names(e, "table-row") && e.Attribute(OdfNs.Table + "number-rows-repeated") != null).Reverse().ToList())
            Single(element, OdfNs.Table + "number-rows-repeated");
        foreach (var element in All(roots).Where(e => (Names(e, "table-cell") || Names(e, "covered-table-cell")) && e.Attribute(OdfNs.Table + "number-columns-repeated") != null).Reverse().ToList())
            Single(element, OdfNs.Table + "number-columns-repeated");

        static void Single(XElement element, XName repeated)
        {
            var times = OdfUnits.Whole((string?)element.Attribute(repeated)) ?? 1;
            if (times is <= 1 or > Most)
                return;
            var origin = new Origin();
            var others = new List<XElement>();
            element.Attribute(repeated)!.Remove();
            for (var i = 1; i < times; i++)
            {
                var copy = new XElement(element);
                foreach (var inner in copy.DescendantsAndSelf())
                {
                    inner.Attribute(OdfNs.Xml + "id")?.Remove();
                    inner.Attribute(OdfNs.Draw + "id")?.Remove();
                }
                copy.AddAnnotation(origin);
                others.Add(copy);
            }
            element.Add(new XAttribute(Repeated, times));
            element.AddAnnotation(origin);
            element.AddAfterSelf(others);
        }
    }

    /// <summary>Lets rows and cells stand for several again as they did in the file, as far as they still say the same.</summary>
    public static void Fold(XElement root)
    {
        var marked = root.Descendants().Where(e => e.Annotation<Origin>() != null).ToList();
        // The cells first, for these tell whether two rows say the same.
        foreach (var group in new[] { marked.Where(e => e.Name.LocalName != "table-row").ToList(), marked.Where(e => e.Name.LocalName == "table-row").ToList() })
        {
            foreach (var first in group)
            {
                if (first.Parent == null)
                    continue;
                var (origin, times) = (first.Annotation<Origin>(), 1);
                var (nodes, said) = (first.Nodes().ToList(), first.Attributes().Where(a => a.Name != Repeated).ToList());
                bool Alike(XElement other) => ReferenceEquals(other.Annotation<Origin>(), origin) && other.Name == first.Name && other.Attribute(Repeated) == null && Same(said, [.. other.Attributes()])
                    && other.Nodes().ToList() is var others && others.Count == nodes.Count && nodes.Zip(others).All(p => XNode.DeepEquals(p.First, p.Second));
                while (first.NextNode is XElement next && Alike(next))
                {
                    next.Remove();
                    times++;
                }
                var repeated = OdfNs.Table + (first.Name.LocalName == "table-row" ? "number-rows-repeated" : "number-columns-repeated");
                first.Attribute(Repeated)?.Remove();
                if (times > 1)
                    first.SetAttributeValue(repeated, times);
            }
        }

        static bool Same(List<XAttribute> a, List<XAttribute> b) => a.Count == b.Count && a.All(x => b.Exists(y => y.Name == x.Name && y.Value == x.Value));
    }

    /// <summary>Gives the elements of a document that is read their numbers.</summary>
    public static void Put(IReadOnlyList<XElement> roots)
    {
        Unfold(roots);
        var number = 0;
        foreach (var element in All(roots))
        {
            number++;
            if (Kept(element.Name))
                element.SetAttributeValue(Number, number.ToString(CultureInfo.InvariantCulture));
        }
    }

    /// <summary>Hands the number of an element on to what is made of it, where that has none yet.</summary>
    public static T Hand<T>(XElement? from, T made) where T : XElement?
    {
        if (made != null && from?.Attribute(Number) is { } number && made.Attribute(Number) == null)
            made.Add(new XAttribute(number));
        return made;
    }

    static readonly Regex Marks = new("(?<=<[^<>]*) fs:(?:o|called|masters)=\"[^\"]*\"", RegexOptions.CultureInvariant);

    /// <summary>A part of a document of Office without its marks, for a file of its own; null for one that has none.</summary>
    public static byte[]? Without(byte[] part)
    {
        if (part.AsSpan().IndexOf(" fs:o=\""u8) < 0 && part.AsSpan().IndexOf(" fs:called=\""u8) < 0 && part.AsSpan().IndexOf(" fs:masters=\""u8) < 0)
            return null;
        return Encoding.UTF8.GetBytes(Marks.Replace(Encoding.UTF8.GetString(part), ""));
    }

    /// <summary>Says of what is written which numbers the blocks have it is written for, and what they say.</summary>
    public static void Tell(XElement made, IEnumerable<XElement> blocks)
    {
        var print = 14695981039346656037UL;
        var numbers = new List<string>();
        foreach (var block in blocks)
        {
            if ((string?)block.Attribute(Number) is { } number && !numbers.Contains(number))
                numbers.Add(number);
            foreach (var element in block.DescendantsAndSelf())
            {
                Add(element.Name.LocalName);
                foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration && !a.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal) && a.Name.LocalName is not ("paraId" or "textId")))
                {
                    Add(attribute.Name.LocalName);
                    Add(attribute.Value);
                }
                foreach (var text in element.Nodes().OfType<XText>())
                    Add(text.Value);
            }
        }
        if (numbers.Count > 0)
            made.SetAttributeValue(Number, string.Join(' ', numbers));
        made.SetAttributeValue(Print, print.ToString("x16", CultureInfo.InvariantCulture));

        void Add(string text)
        {
            foreach (var c in text)
                print = (print ^ c) * 1099511628211UL;
            print = (print ^ 0xFFFF) * 1099511628211UL;
        }
    }

    /// <summary>Hands it on to all blocks a text has got since a place.</summary>
    public static void Hand(XElement from, List<XElement> blocks, int since)
    {
        for (var i = since; i < blocks.Count; i++)
            Hand(from, blocks[i]);
    }
}
