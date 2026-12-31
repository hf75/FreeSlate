using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Pptx.SmartArt;

/// <summary>A point of a <see cref="PointTree"/> with the transitions before and after it.</summary>
public sealed class TreePoint
{
    internal TreePoint(XElement element) => Element = element;

    /// <summary>The point in the data model (dgm:pt).</summary>
    public XElement Element { get; }

    /// <summary>The connection that hangs the point on its parent (dgm:cxn); null for the document.</summary>
    public XElement? Link { get; internal init; }

    /// <summary>The transition from the parent (dgm:pt of the type parTrans).</summary>
    public XElement? Before { get; internal init; }

    /// <summary>The transition to the next point (dgm:pt of the type sibTrans).</summary>
    public XElement? After { get; internal init; }

    public string Id => (string?)Element.Attribute("modelId") ?? "";
    public TreePoint? Parent { get; internal set; }

    internal List<TreePoint> Under { get; } = [];

    /// <summary>The points below it, assistants among them.</summary>
    public IReadOnlyList<TreePoint> Children => Under;

    /// <summary>Whether it is an assistant in the chart of an organization.</summary>
    public bool IsAssistant => (string?)Element.Attribute("type") == "asst";

    /// <summary>The document 0, the points at the top 1, those below them 2 and so on.</summary>
    public int Level => Parent == null ? 0 : Parent.Level + 1;

    /// <summary>The points below it at any depth, each before those below it.</summary>
    public IEnumerable<TreePoint> Descendants()
    {
        foreach (var child in Under)
        {
            yield return child;
            foreach (var deeper in child.Descendants())
                yield return deeper;
        }
    }
}

/// <summary>
/// The points of a SmartArt data model (catalog: smartart.data) as a tree that can be changed. Points are moved and taken
/// away the way Office does it (measured in Excel): what lies below a point goes along or moves up, nothing is lost. The
/// presentation points are left alone; they are made anew when the diagram is laid out (<see cref="Output.BuildDrawing"/>).
/// </summary>
public sealed class PointTree
{
    static readonly XNamespace D = DataModel.Dgm;
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    readonly XElement points;
    readonly XElement links;

    public PointTree(XElement dataModel)
    {
        Element = dataModel;
        points = dataModel.Element(D + "ptLst") ?? Added(new XElement(D + "ptLst"), null);
        links = dataModel.Element(D + "cxnLst") ?? Added(new XElement(D + "cxnLst"), points);
        var byId = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var point in points.Elements(D + "pt"))
            byId.TryAdd((string?)point.Attribute("modelId") ?? "", point);
        if (points.Elements(D + "pt").FirstOrDefault(p => (string?)p.Attribute("type") == "doc") is not { } document)
            points.AddFirst(document = new XElement(D + "pt", new XAttribute("modelId", NewId()), new XAttribute("type", "doc"), new XElement(D + "prSet"), new XElement(D + "spPr")));
        Document = new TreePoint(document);
        var below = links.Elements(D + "cxn").Where(c => (string?)c.Attribute("type") is null or "parOf")
            .GroupBy(c => (string?)c.Attribute("srcId") ?? "", StringComparer.Ordinal)
            .ToDictionary(g => g.Key, g => g.OrderBy(c => (int?)c.Attribute("srcOrd") ?? 0).ToList(), StringComparer.Ordinal);
        var seen = new HashSet<string>(StringComparer.Ordinal) { Document.Id };
        var open = new Stack<TreePoint>([Document]);
        while (open.TryPop(out var parent))
        {
            foreach (var link in below.GetValueOrDefault(parent.Id) ?? [])
            {
                // A damaged file may hang a point below itself.
                if (!byId.TryGetValue((string?)link.Attribute("destId") ?? "", out var element) || !seen.Add((string?)element.Attribute("modelId") ?? ""))
                    continue;
                XElement? Transition(string name) => (string?)link.Attribute(name) is { } id && byId.TryGetValue(id, out var found) ? found : null;
                var child = new TreePoint(element) { Link = link, Before = Transition("parTransId"), After = Transition("sibTransId"), Parent = parent };
                parent.Under.Add(child);
                open.Push(child);
            }
        }
    }

    XElement Added(XElement list, XElement? after)
    {
        if (after == null)
            Element.AddFirst(list);
        else
            after.AddAfterSelf(list);
        return list;
    }

    /// <summary>The data model.</summary>
    public XElement Element { get; }

    /// <summary>The point of the document, above all others.</summary>
    public TreePoint Document { get; }

    /// <summary>All points, each before those below it.</summary>
    public IEnumerable<TreePoint> All => Document.Descendants();

    /// <summary>The point of an id; null where there is none (any more).</summary>
    public TreePoint? Find(string id) => All.FirstOrDefault(p => p.Id == id);

    internal static string NewId() => "{" + Guid.NewGuid().ToString("D").ToUpperInvariant() + "}";

    /// <summary>Puts a new point without words below another one, before the child of that place.</summary>
    /// <param name="parent">The point it goes below.</param>
    /// <param name="place">Its place among the children, from 0.</param>
    /// <param name="assistant">Whether it is an assistant.</param>
    /// <param name="language">The language its words will be in, as files name it.</param>
    public TreePoint Insert(TreePoint parent, int place, bool assistant = false, string language = "en-US")
    {
        var (id, before, after, link) = (NewId(), NewId(), NewId(), NewId());
        XElement Point(string of, string? type, string? connection, XElement prSet) => new(D + "pt", new XAttribute("modelId", of), type == null ? null : new XAttribute("type", type),
            connection == null ? null : new XAttribute("cxnId", connection), prSet, new XElement(D + "spPr"),
            new XElement(D + "t", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p", new XElement(A + "endParaRPr", new XAttribute("lang", language)))));
        var child = new TreePoint(Point(id, assistant ? "asst" : null, null, new XElement(D + "prSet", new XAttribute("phldrT", "[Text]"), new XAttribute("phldr", "1"))))
        {
            Link = new XElement(D + "cxn", new XAttribute("modelId", link), new XAttribute("srcId", parent.Id), new XAttribute("destId", id), new XAttribute("srcOrd", place), new XAttribute("destOrd", 0),
                new XAttribute("parTransId", before), new XAttribute("sibTransId", after)),
            Before = Point(before, "parTrans", link, new XElement(D + "prSet")),
            After = Point(after, "sibTrans", link, new XElement(D + "prSet")),
        };
        // Before the presentation points, where Office writes them.
        object[] made = [child.Element, child.Before, child.After];
        if (points.Elements(D + "pt").FirstOrDefault(p => (string?)p.Attribute("type") == "pres") is { } first)
            first.AddBeforeSelf(made);
        else
            points.Add(made);
        if (links.Elements(D + "cxn").FirstOrDefault(c => (string?)c.Attribute("type") is not (null or "parOf")) is { } other)
            other.AddBeforeSelf(child.Link);
        else
            links.Add(child.Link);
        Hang(child, parent, place);
        return child;
    }

    /// <summary>
    /// Takes a point away. Where others lie below it, the first of them takes its place, an assistant too; the others
    /// follow behind what lies below that one (measured).
    /// </summary>
    public void Delete(TreePoint point)
    {
        if (point.Parent is not { } parent)
            throw new ArgumentException("The document cannot be taken away.", nameof(point));
        var place = parent.Under.IndexOf(point);
        var children = point.Under.ToList();
        point.Under.Clear();
        parent.Under.RemoveAt(place);
        if (children.Count > 0)
        {
            Hang(children[0], parent, place, taken: true);
            foreach (var child in children.Skip(1))
                Hang(child, children[0], children[0].Under.Count, taken: true);
        }
        foreach (var gone in new[] { point.Element, point.Link, point.Before, point.After })
            gone?.Remove();
        Number(parent);
        point.Parent = null;
    }

    /// <summary>
    /// Raises a point by a level: it stands behind its parent then, what lies below it goes along, and the siblings that
    /// followed it come below it (measured). False for one at the top.
    /// </summary>
    public bool Promote(TreePoint point)
    {
        if (point.Parent is not { Parent: { } above } parent)
            return false;
        var following = parent.Under.Skip(parent.Under.IndexOf(point) + 1).ToList();
        Hang(point, above, above.Under.IndexOf(parent) + 1);
        foreach (var sibling in following)
            Hang(sibling, point, point.Under.Count);
        return true;
    }

    /// <summary>
    /// Lowers a point by a level: it comes below the sibling before it, as the last there; what lay below it keeps its
    /// level and follows it (measured). False for the first of its siblings.
    /// </summary>
    public bool Demote(TreePoint point)
    {
        if (point.Parent is not { } parent || point == parent.Under[0])
            return false;
        var before = parent.Under[parent.Under.IndexOf(point) - 1];
        var children = point.Under.ToList();
        Hang(point, before, before.Under.Count);
        foreach (var child in children)
            Hang(child, before, before.Under.Count);
        return true;
    }

    /// <summary>Changes places with the sibling before it or after it, with all that lies below both. False where there is none.</summary>
    public bool Move(TreePoint point, bool up)
    {
        if (point.Parent is not { } parent)
            return false;
        var place = parent.Under.IndexOf(point) + (up ? -1 : 1);
        if (place < 0 || place >= parent.Under.Count)
            return false;
        parent.Under.Remove(point);
        parent.Under.Insert(place, point);
        Number(parent);
        return true;
    }

    /// <summary>Puts a new point in the place of another one, which goes below it with all it has.</summary>
    internal TreePoint InsertAbove(TreePoint point, string language)
    {
        var parent = point.Parent!;
        var above = Insert(parent, parent.Under.IndexOf(point), point.IsAssistant, language);
        Hang(point, above, 0);
        return above;
    }

    void Hang(TreePoint point, TreePoint parent, int place, bool taken = false)
    {
        if (!taken && point.Parent is { } old && old.Under.Remove(point))
            Number(old);
        point.Parent = parent;
        parent.Under.Insert(Math.Min(place, parent.Under.Count), point);
        point.Link!.SetAttributeValue("srcId", parent.Id);
        Number(parent);
    }

    static void Number(TreePoint parent)
    {
        for (var i = 0; i < parent.Under.Count; i++)
            parent.Under[i].Link!.SetAttributeValue("srcOrd", i.ToString(CultureInfo.InvariantCulture));
    }
}
