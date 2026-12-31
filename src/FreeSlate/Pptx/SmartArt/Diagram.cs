using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Text;

namespace FreeSlate.Pptx.SmartArt;

/// <summary>
/// A SmartArt diagram that can be changed (catalog: smartart.data): its points, the layout that arranges them, its colors
/// and its QuickStyle, as a file keeps them. A change is made in the data model; <see cref="Arrange"/> then makes the
/// shapes and the presentation points anew. What becomes of the points, of their looks and of what somebody set by hand
/// follows Excel (measured).
/// </summary>
public sealed class Diagram
{
    static readonly XNamespace D = DataModel.Dgm;
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace Dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";
    static readonly XNamespace Described = "http://schemas.microsoft.com/office/drawing/2010/diagram";
    static readonly XNamespace Numbering = "http://schemas.microsoft.com/office/drawing/2016/11/diagram";

    /// <summary>What an organization chart's points below another one are arranged by (dgm:hierBranch), in the order Office counts them from 1 on.</summary>
    static readonly string[] BranchWays = ["std", "hang", "l", "r", "init"];

    PointTree? points;

    /// <param name="data">The data model (dgm:dataModel), which changes are made in.</param>
    /// <param name="layout">The layout (dgm:layoutDef).</param>
    /// <param name="colors">The colors (dgm:colorsDef).</param>
    /// <param name="style">The QuickStyle (dgm:styleDef).</param>
    /// <param name="drawing">The shapes as they were saved (dsp:drawing); null where the file has none.</param>
    public Diagram(XElement data, XElement layout, XElement? colors, XElement? style, XElement? drawing = null) => (Data, Layout, Colors, Style, Drawing) = (data, layout, colors, style, drawing);

    /// <summary>The points, their words and how they hang together (dgm:dataModel). Whatever is changed, it stays this element, and the points stay theirs.</summary>
    public XElement Data { get; }

    public XElement Layout { get; private set; }
    public XElement? Colors { get; private set; }
    public XElement? Style { get; private set; }

    /// <summary>The shapes as they were arranged last (dsp:drawing).</summary>
    public XElement? Drawing { get; private set; }

    /// <summary>The points as a tree.</summary>
    public PointTree Points => points ??= new PointTree(Data);

    /// <summary>The language of new words, as files name it.</summary>
    public string Language { get; init; } = "en-US";

    /// <summary>How large the picture is that a relationship of the data model names; without it pictures in places for some are not cropped to them.</summary>
    public Func<string, (double Width, double Height)?>? PictureSize { get; init; }

    /// <summary>
    /// A new diagram with the points its layout begins with: as many and on the same levels as in Office, without words.
    /// </summary>
    public static Diagram New(Library.Definition layout, Library.Definition colors, Library.Definition style, string language = "en-US")
    {
        var data = new XElement(D + "dataModel", new XAttribute(XNamespace.Xmlns + "dgm", D.NamespaceName), new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName),
            new XElement(D + "ptLst"), new XElement(D + "cxnLst"), new XElement(D + "bg"), new XElement(D + "whole"));
        var made = new Diagram(data, layout.Parse(), colors.Parse(), style.Parse()) { Language = language };
        var document = made.Points.Document;
        document.Element.Add(Words(language, null));
        made.Say("lo", layout);
        made.Say("qs", style);
        made.Say("cs", colors);
        made.Set(document.Element).SetAttributeValue("phldr", "1");
        if (made.Layout.Element(D + "sampData")?.Element(D + "dataModel") is { } sample)
            Grow(new PointTree(new XElement(sample)).Document, document);
        made.Number(true);
        return made;

        void Grow(TreePoint from, TreePoint to)
        {
            foreach (var child in from.Children)
                Grow(child, made.Points.Insert(to, to.Children.Count, child.IsAssistant, language));
        }
    }

    static XElement Words(string language, string? words) => new(D + "t", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"),
        new XElement(A + "p", words == null ? new XElement(A + "endParaRPr", new XAttribute("lang", language))
            : new XElement(A + "r", new XElement(A + "rPr", new XAttribute("lang", language)), new XElement(A + "t", words))));

    /// <summary>The properties of a point (dgm:prSet), made where there are none.</summary>
    XElement Set(XElement point)
    {
        if (point.Element(D + "prSet") is { } there)
            return there;
        var made = new XElement(D + "prSet");
        point.AddFirst(made);
        return made;
    }

    /// <summary>Names the layout (lo), the QuickStyle (qs) or the colors (cs) with the document's point.</summary>
    void Say(string prefix, Library.Definition definition)
    {
        var set = Set(Points.Document.Element);
        set.SetAttributeValue(prefix + "TypeId", definition.UniqueId);
        set.SetAttributeValue(prefix + "CatId", definition.Category);
    }

    // ---- The points

    /// <summary>
    /// Puts a new point without words into the diagram, seen from another one; from the document's point it goes to the top.
    /// Null where the layout takes none there.
    /// </summary>
    public TreePoint? Add(TreePoint at, PointPosition position = PointPosition.Default, bool assistant = false) =>
        Changed(PointPlaces.Add(Layout, Points, at, position, assistant, Language));

    /// <summary>Puts a new point below another one, behind those there, whether the layout has a shape for it or not.</summary>
    public TreePoint AddBelow(TreePoint point) => Changed(Points.Insert(point, point.Children.Count, false, Language));

    /// <summary>Takes a point away; what lies below it stays (<see cref="PointTree.Delete"/>).</summary>
    public void Delete(TreePoint point)
    {
        Points.Delete(point);
        Changed(true);
    }

    /// <summary>Raises a point by a level (<see cref="PointTree.Promote"/>).</summary>
    public bool Promote(TreePoint point) => Changed(Points.Promote(point));

    /// <summary>Lowers a point by a level (<see cref="PointTree.Demote"/>).</summary>
    public bool Demote(TreePoint point) => Changed(Points.Demote(point));

    /// <summary>Changes places with the sibling before or after (<see cref="PointTree.Move"/>).</summary>
    public bool Move(TreePoint point, bool up) => Changed(Points.Move(point, up));

    /// <summary>Puts new points in the place of all there are.</summary>
    /// <param name="outline">Their levels, from 1 on, and their words; one more than a level below the point before it stands right below that.</param>
    public void Write(IEnumerable<(int Level, string Words)> outline)
    {
        Data.Element(D + "ptLst")?.Elements(D + "pt").Where(p => (string?)p.Attribute("type") != "doc").Remove();
        Data.Element(D + "cxnLst")?.RemoveNodes();
        points = null;
        var last = Points.Document;
        foreach (var (level, words) in outline)
        {
            while (last.Level >= Math.Max(1, level))
                last = last.Parent!;
            last = Points.Insert(last, last.Children.Count, false, Language);
            if (words.Length == 0)
                continue;
            last.Element.Element(D + "t")!.ReplaceWith(Words(Language, words));
            Worded(last.Element);
        }
        Changed(true);
    }

    T Changed<T>(T made)
    {
        if (made is null or false)
            return made;
        Set(Points.Document.Element).SetAttributeValue("phldr", "0");
        Number(false);
        return made;
    }

    /// <summary>
    /// Writes the numbers a layout has Office write behind its top points into the words of their transitions
    /// ([MS-ODRAWXML] 2.28), where nobody wrote others there.
    /// </summary>
    void Number(bool isNew)
    {
        if (Layout.Descendants(Numbering + "autoBuNodeInfo").FirstOrDefault(i => (int?)i.Attribute("lvl") == 1 && (string?)i.Attribute("ptType") == "sibTrans")?.Element(Numbering + "buPr") is not { } way)
            return;
        var format = (string?)way.Attribute("leadZeros") is "1" or "true" ? "00" : "0";
        var place = 0;
        foreach (var after in Points.Document.Children.Select(p => p.After))
        {
            var number = (string?)way.Attribute("prefix") + (++place).ToString(format, CultureInfo.InvariantCulture);
            if (after == null)
                continue;
            var set = Set(after);
            var said = string.Concat(after.Descendants(A + "t").Select(t => t.Value));
            if (said.Length > 0 && said != (string?)set.Attribute("phldrT"))
                continue;
            set.SetAttributeValue("phldrT", number);
            set.SetAttributeValue("phldr", isNew ? null : "0");
            if (said.Length > 0)
                after.Descendants(A + "t").First().Value = number;
            else if (after.Element(D + "t") is { } words)
                words.ReplaceWith(Words(Language, number));
            else
                after.Add(Words(Language, number));
        }
    }

    /// <summary>A point's words were changed: it is none of those any more that only wait for some.</summary>
    /// <param name="point">The point (dgm:pt).</param>
    public void Worded(XElement point)
    {
        var set = Set(point);
        set.SetAttributeValue("phldr", null);
        // Whether letters have a size of their own is said beside them.
        set.SetAttributeValue("custT", point.Element(D + "t")?.Descendants(A + "rPr").Any(r => r.Attribute("sz") != null) == true ? "1" : null);
        Set(Points.Document.Element).SetAttributeValue("phldr", "0");
    }

    // ---- The definitions

    /// <summary>
    /// Arranges the points by another layout. They keep their words and looks, but not what was set by hand of their shapes'
    /// sizes, places and turns; their pictures go to the places the new layout has for some (measured).
    /// </summary>
    public void SetLayout(Library.Definition layout)
    {
        var saved = new DataModel(Data);
        var pictures = saved.Points.Values.Where(p => p.Type == "pres" && p.Element.Element(D + "spPr")?.Element(A + "blipFill") != null)
            .GroupBy(p => p.Prop("presAssocID") ?? "", StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First().Element.Element(D + "spPr")!.Element(A + "blipFill")!, StringComparer.Ordinal);
        Data.Element(D + "ptLst")?.Elements(D + "pt").Where(p => (string?)p.Attribute("type") == "pres").Remove();
        Data.Element(D + "cxnLst")?.Elements(D + "cxn").Where(c => (string?)c.Attribute("type") is "presOf" or "presParOf").Remove();
        Layout = layout.Parse();
        Say("lo", layout);
        Changed(true);
        if (pictures.Count == 0)
            return;
        foreach (var node in Tree().Descendants().Where(HoldsPicture))
        {
            if (!pictures.Remove(node.Point.Id, out var picture))
                continue;
            Look(Kept(node)).Add(new XElement(picture));
        }
    }

    /// <summary>Gives the diagram other colors. What somebody colored by hand follows them again: fills but pictures, lines, effects and the colors of letters (measured).</summary>
    public void SetColors(Library.Definition colors)
    {
        Colors = colors.Parse();
        Say("cs", colors);
        Undress(false);
    }

    /// <summary>Gives the diagram another QuickStyle. With what new colors take away goes what single shapes had of depth, and their styles (measured).</summary>
    public void SetStyle(Library.Definition style)
    {
        Style = style.Parse();
        Say("qs", style);
        Undress(true);
    }

    /// <summary>Takes the colors away that somebody gave points by hand.</summary>
    /// <param name="all">Whether their depth and their styles go, too.</param>
    void Undress(bool all)
    {
        foreach (var point in Data.Element(D + "ptLst")?.Elements(D + "pt") ?? [])
        {
            point.Element(D + "spPr")?.Elements().Where(e => e.Name.LocalName is "ln" or "effectLst" or "effectDag" || IsColored(e) || all && e.Name.LocalName is "scene3d" or "sp3d").Remove();
            if (all)
                point.Element(D + "prSet")?.Elements(D + "style").Remove();
            foreach (var letters in point.Element(D + "t")?.Descendants().Where(e => e.Name.LocalName is "rPr" or "endParaRPr").ToList() ?? [])
                letters.Elements().Where(e => e.Name.LocalName == "ln" || IsColored(e)).Remove();
        }

        static bool IsColored(XElement part) => Fills.Contains(part.Name.LocalName) && part.Name.LocalName != "blipFill";
    }

    /// <summary>
    /// Takes away what was set by hand (Reset Graphic): colors, QuickStyle, looks, sizes, places, the direction. The layout,
    /// the words, how an organization chart's branches hang and the pictures in places for some stay (measured).
    /// </summary>
    public void Reset()
    {
        if (Library.Colors("accent1_2") is { } colors)
            SetColors(colors);
        if (Library.Style("simple1") is { } style)
            SetStyle(style);
        var places = Tree().Descendants().Where(HoldsPicture).Select(n => n.Saved?.Id).OfType<string>().ToHashSet(StringComparer.Ordinal);
        foreach (var point in Data.Element(D + "ptLst")?.Elements(D + "pt").ToList() ?? [])
        {
            var (set, id) = (point.Element(D + "prSet"), (string?)point.Attribute("modelId") ?? "");
            set?.Attributes().Where(a => a.Name.LocalName.StartsWith("cust", StringComparison.Ordinal)).Remove();
            set?.Elements(D + "style").Remove();
            set?.Element(D + "presLayoutVars")?.Element(D + "dir")?.Attribute("val")?.Remove();
            point.Element(D + "spPr")?.Elements().Where(e => !(places.Contains(id) && e.Name == A + "blipFill")).Remove();
            if (point.Element(D + "t") is not { } words)
                continue;
            words.Element(A + "bodyPr")?.Attributes().Where(a => a.Name.LocalName != "vert").Remove();
            words.Element(A + "bodyPr")?.Elements().Remove();
            words.Element(A + "lstStyle")?.RemoveNodes();
            words.Elements(A + "p").Elements(A + "pPr").Remove();
            foreach (var letters in words.Descendants().Where(e => e.Name.LocalName is "rPr" or "endParaRPr"))
            {
                letters.Attributes().Where(a => a.Name.LocalName is not ("lang" or "altLang")).Remove();
                letters.RemoveNodes();
            }
        }
        Data.Element(D + "bg")?.RemoveNodes();
        Data.Element(D + "whole")?.RemoveNodes();
    }

    // ---- What is set by hand

    /// <summary>Whether the diagram runs the other way; null where its layout knows none.</summary>
    /// <exception cref="InvalidOperationException">The layout has one direction only.</exception>
    public bool? IsReversed
    {
        get => Tree().Variables.TryGetValue("dir", out var way) ? way == "rev" : null;
        set
        {
            var root = Tree();
            if (!root.Variables.ContainsKey("dir"))
                throw new InvalidOperationException("This layout has one direction only.");
            Variable(root, "dir", value == true ? "rev" : null);
        }
    }

    /// <summary>
    /// How the points below one of an organization chart hang: 1 beside each other, 2 on both sides, 3 on the left, 4 on
    /// the right, 5 as the layout has it; null for a point of another diagram.
    /// </summary>
    public int? Branches(TreePoint point) => Branching(point) is { } node ? Array.IndexOf(BranchWays, node.Variables["hierBranch"]) + 1 : null;

    /// <summary>Has the points below one hang in one of the ways 1 to 4; false where that cannot be.</summary>
    public bool SetBranches(TreePoint point, int way)
    {
        if (way is < 1 or > 4 || Branching(point) is not { } node)
            return false;
        Variable(node, "hierBranch", way == 1 ? null : BranchWays[way - 1]);
        return true;
    }

    LayoutNode? Branching(TreePoint point) => Tree().Descendants().FirstOrDefault(n => n.Point.Id == point.Id && n.Variables.ContainsKey("hierBranch"));

    /// <summary>
    /// Makes the shape with a point's words a tenth larger, but not than the diagram, or as much smaller again. False for a
    /// point no shape shows.
    /// </summary>
    /// <param name="point">The point.</param>
    /// <param name="larger">Larger or smaller.</param>
    /// <param name="width">The diagram's width in points.</param>
    /// <param name="height">Its height.</param>
    public bool Scale(TreePoint point, bool larger, double width, double height)
    {
        if (Shapes(point) is not [var shape, ..] || Presentation(shape) is not { } shown)
            return false;
        var size = shape.Element(Dsp + "spPr")?.Element(A + "xfrm")?.Element(A + "ext");
        var set = Set(shown);
        foreach (var (name, side, room) in new[] { ("custScaleX", "cx", width), ("custScaleY", "cy", height) })
        {
            var (has, most) = ((double?)size?.Attribute(side) ?? 0, room * Units.EmuPerPoint);
            var factor = !larger ? 1 / 1.1 : has > 0 ? Math.Min(1.1, most / has) : 1.1;
            // A side as long as the diagram's stays as it is.
            if (!larger || factor > 1 + 1e-6)
                set.SetAttributeValue(name, Math.Round((double.TryParse((string?)set.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var had) ? had : 100000) * factor).ToString(CultureInfo.InvariantCulture));
        }
        return true;
    }

    // ---- The shapes

    /// <summary>
    /// The shapes that stand for a point, as they were arranged last: first the one with its words, then the others that are
    /// of it or show its words among others, from the hindmost on; none for a point the layout has no room for.
    /// </summary>
    public IReadOnlyList<XElement> Shapes(TreePoint point)
    {
        var showing = Links("presOf").Where(c => (string?)c.Attribute("srcId") == point.Id).Select(c => (string?)c.Attribute("destId") ?? "").ToHashSet(StringComparer.Ordinal);
        var own = Data.Element(D + "ptLst")?.Elements(D + "pt").Where(p => (string?)p.Attribute("type") == "pres" && (string?)p.Element(D + "prSet")?.Attribute("presAssocID") == point.Id)
            .Select(p => (string?)p.Attribute("modelId") ?? "").ToHashSet(StringComparer.Ordinal) ?? [];
        var all = AllShapes.Where(s => (string?)s.Attribute("modelId") is { } id && (showing.Contains(id) || own.Contains(id))).ToList();
        if (all.FindIndex(s => s.Element(Dsp + "txBody") != null && showing.Contains((string)s.Attribute("modelId")!)) is > 0 and var worded)
        {
            var first = all[worded];
            all.RemoveAt(worded);
            all.Insert(0, first);
        }
        return all;
    }

    /// <summary>All shapes as they were arranged last, from the hindmost on.</summary>
    public IEnumerable<XElement> AllShapes => Drawing?.Descendants(Dsp + "sp") ?? [];

    /// <summary>The shape of an id (modelId), which it keeps when the diagram is arranged anew; null where there is none any more.</summary>
    public XElement? Shape(string id) => AllShapes.FirstOrDefault(s => (string?)s.Attribute("modelId") == id);

    /// <summary>The points whose words a shape shows, in their order.</summary>
    public IReadOnlyList<XElement> Shown(XElement shape)
    {
        var id = (string?)shape.Attribute("modelId");
        var by = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var point in Data.Element(D + "ptLst")?.Elements(D + "pt") ?? [])
            by.TryAdd((string?)point.Attribute("modelId") ?? "", point);
        return [.. Links("presOf").Where(c => (string?)c.Attribute("destId") == id).OrderBy(c => (int?)c.Attribute("destOrd") ?? 0).Select(c => by.GetValueOrDefault((string?)c.Attribute("srcId") ?? "")).OfType<XElement>()];
    }

    /// <summary>
    /// Changes a point's words. What they say of the text as a whole, its margins, its anchor and its way, belongs to the
    /// shape: the other points it shows say it from then on, too (measured).
    /// </summary>
    /// <param name="point">The point.</param>
    /// <param name="change">Changes its text (dgm:t).</param>
    public void Word(TreePoint point, Action change)
    {
        XElement? Frame(XElement of) => of.Element(D + "t")?.Element(A + "bodyPr");
        var before = Frame(point.Element) is { } had ? new XElement(had) : null;
        change();
        Worded(point.Element);
        if (Frame(point.Element) is not { } now || XNode.DeepEquals(before ?? new XElement(now.Name), now) || Shapes(point) is not [var shape, ..])
            return;
        foreach (var other in Shown(shape).Where(p => p != point.Element))
        {
            if (Frame(other) is { } there)
                there.ReplaceWith(new XElement(now));
            else
                other.Element(D + "t")?.AddFirst(new XElement(now));
        }
    }

    /// <summary>
    /// The paragraphs with which a shape shows a point's words, as they were arranged last: their letters have the size that
    /// fits. None for a point without a shape.
    /// </summary>
    public IReadOnlyList<XElement> Paragraphs(TreePoint point)
    {
        if (Shapes(point) is not [var shape, ..] || shape.Element(Dsp + "txBody") is not { } body)
            return [];
        var before = 0;
        foreach (var shown in Shown(shape))
        {
            var count = shown.Element(D + "t")?.Elements(A + "p").Count() ?? 0;
            if (shown == point.Element)
                return [.. body.Elements(A + "p").Skip(before).Take(count)];
            before += count;
        }
        return [];
    }

    IEnumerable<XElement> Links(string type) => Data.Element(D + "cxnLst")?.Elements(D + "cxn").Where(c => (string?)c.Attribute("type") == type) ?? [];

    XElement? Presentation(XElement shape) => (string?)shape.Attribute("modelId") is { } id ? Data.Element(D + "ptLst")?.Elements(D + "pt").FirstOrDefault(p => (string?)p.Attribute("modelId") == id) : null;

    /// <summary>
    /// Changes the look of a shape. What it then has otherwise than before becomes that of all points whose words it shows,
    /// or of the shape alone where it shows none (measured); it holds until the diagram is reset.
    /// </summary>
    /// <param name="shape">One of <see cref="AllShapes"/>.</param>
    /// <param name="change">Changes the shape's properties (dsp:spPr).</param>
    public void Format(XElement shape, Action<XElement> change)
    {
        var look = shape.Element(Dsp + "spPr") ?? throw new ArgumentException("The shape has no properties.", nameof(shape));
        var before = new XElement(look);
        change(look);
        var looks = Holders(shape).Select(Look).ToList();
        foreach (var kinds in new[] { Fills, ["ln"], ["effectLst", "effectDag"], ["scene3d"], ["sp3d"] })
        {
            var (was, now) = (Find(before, kinds), Find(look, kinds));
            if (XNode.DeepEquals(was, now))
                continue;
            foreach (var place in looks)
            {
                var had = Find(place, kinds);
                var made = kinds is not ["ln"] || now == null || was == null ? now == null ? null : new XElement(now) : Differing(had ?? new XElement(now.Name), was, now);
                if (had?.Parent != null)
                    had.Remove();
                if (made == null)
                    continue;
                place.Add(made);
                place.ReplaceNodes(place.Elements().OrderBy(e => Array.FindIndex(LookOrder, n => n == e.Name.LocalName)).ToList());
            }
        }

        static XElement? Find(XElement parent, string[] names) => parent.Elements().FirstOrDefault(e => Array.IndexOf(names, e.Name.LocalName) >= 0);
    }

    static readonly string[] Fills = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];
    static readonly string[] LookOrder = ["xfrm", "custGeom", "prstGeom", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"];
    static readonly string[] LineOrder = ["noFill", "solidFill", "gradFill", "pattFill", "prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"];

    /// <summary>A line with only that of another one which that has otherwise than before: the rest goes on following the QuickStyle.</summary>
    static XElement Differing(XElement line, XElement was, XElement now)
    {
        foreach (var attribute in now.Attributes().Where(a => (string?)was.Attribute(a.Name) != a.Value))
            line.SetAttributeValue(attribute.Name, attribute.Value);
        foreach (var part in now.Elements().Where(e => !was.Elements(e.Name).Any(o => XNode.DeepEquals(o, e))))
        {
            line.Elements().Where(e => e.Name == part.Name || Fills.Contains(e.Name.LocalName) && Fills.Contains(part.Name.LocalName)).Remove();
            line.Add(new XElement(part));
        }
        foreach (var gone in was.Elements().Where(e => now.Element(e.Name) == null && !Fills.Contains(e.Name.LocalName)))
            line.Elements(gone.Name).Remove();
        line.ReplaceNodes(line.Elements().OrderBy(e => Array.IndexOf(LineOrder, e.Name.LocalName)).ToList());
        return line;
    }

    /// <summary>The points that hold the look of a shape and what it says to those who do not see it: those whose words it shows, else its own presentation point.</summary>
    public IReadOnlyList<XElement> Holders(XElement shape) => Shown(shape) is { Count: > 0 } worded ? worded : Presentation(shape) is { } own ? [own] : [];

    /// <summary>The look of a point (dgm:spPr), made where it has none.</summary>
    static XElement Look(XElement point)
    {
        if (point.Element(D + "spPr") is { } there)
            return there;
        var made = new XElement(D + "spPr");
        if (point.Element(D + "prSet") is { } set)
            set.AddAfterSelf(made);
        else
            point.AddFirst(made);
        return made;
    }

    /// <summary>Gives a shape a style of its own, by its places in the lists of the theme (lnRef, fillRef, effectRef, fontRef).</summary>
    /// <param name="shape">One of <see cref="AllShapes"/>.</param>
    /// <param name="references">The four references.</param>
    /// <param name="own">A fill and a line that are said beside them.</param>
    public void Dress(XElement shape, IEnumerable<XElement> references, params ReadOnlySpan<XElement> own)
    {
        var made = references.Select(r => new XElement(r)).ToList();
        foreach (var point in Holders(shape))
        {
            var set = Set(point);
            set.Elements(D + "style").Remove();
            set.Add(new XElement(D + "style", made));
            // What it had of its own gives way to the style.
            var look = Look(point);
            look.Elements().Where(e => e.Name.LocalName is not ("xfrm" or "extLst")).Remove();
            foreach (var part in own)
                look.Add(new XElement(part));
            look.ReplaceNodes(look.Elements().OrderBy(e => Array.IndexOf(LookOrder, e.Name.LocalName)).ToList());
        }
    }

    /// <summary>Turns a shape by hand.</summary>
    /// <param name="shape">One of <see cref="AllShapes"/>.</param>
    /// <param name="degrees">By how much it is turned clockwise, or by how much more.</param>
    /// <param name="more">Whether what it is turned by already counts.</param>
    public void Turn(XElement shape, double degrees, bool more = false)
    {
        if (Presentation(shape) is not { } point)
            return;
        var set = Set(point);
        if (more && double.TryParse((string?)set.Attribute("custAng"), NumberStyles.Float, CultureInfo.InvariantCulture, out var had))
            degrees += had / 60000;
        degrees = (degrees % 360 + 360) % 360;
        set.SetAttributeValue("custAng", degrees == 0 ? null : Math.Round(degrees * 60000).ToString(CultureInfo.InvariantCulture));
    }

    /// <summary>
    /// How the diagram as a whole looks, as the properties of a shape: the fill and the effects behind its shapes (dgm:bg)
    /// and the line around it (dgm:whole). What is set takes their place; what stands in three dimensions is not kept.
    /// </summary>
    public XElement Frame
    {
        get => new(D + "spPr", Data.Element(D + "bg")?.Elements(), Data.Element(D + "whole")?.Elements().Where(e => e.Name.LocalName == "ln" || Data.Element(D + "bg")?.Element(e.Name) == null));
        set
        {
            foreach (var (name, parts) in new[] { ("bg", value.Elements().Where(e => Fills.Contains(e.Name.LocalName) || e.Name.LocalName is "effectLst" or "effectDag")), ("whole", value.Elements(A + "ln")) })
            {
                var made = new XElement(D + name, parts.Select(e => new XElement(e)));
                if (Data.Element(D + name) is { } there)
                    there.ReplaceWith(made);
                else if (name == "whole" && Data.Element(D + "bg") is { } ground)
                    ground.AddAfterSelf(made);
                else if (Data.Element(D + "cxnLst") is { } links)
                    links.AddAfterSelf(made);
            }
        }
    }

    /// <summary>What a point says to those who do not see its shape: its alternative text (descr) or that text's title (title); null for nothing.</summary>
    public static string? Said(XElement point, string name) => (string?)Output.Described(point)?.Attribute(name);

    /// <summary>Has a point say something to those who do not see its shape.</summary>
    public static void Describe(XElement point, string name, string? text)
    {
        var list = point.Element(D + "extLst");
        var said = Output.Described(point);
        if (said == null)
        {
            if (string.IsNullOrEmpty(text))
                return;
            if (list == null)
                point.Add(list = new XElement(D + "extLst"));
            list.Add(new XElement(A + "ext", new XAttribute("uri", Output.DescribedUri),
                said = new XElement(Described + "cNvPr", new XAttribute(XNamespace.Xmlns + "dgm14", Described.NamespaceName), new XAttribute("id", 0), new XAttribute("name", ""))));
        }
        said.SetAttributeValue(name, string.IsNullOrEmpty(text) ? null : text);
    }

    // ---- Arranging

    /// <summary>
    /// Lays the diagram out for a size and makes its shapes and presentation points anew. The document's relationship to the
    /// part of the shapes is kept.
    /// </summary>
    /// <param name="width">The width in points.</param>
    /// <param name="height">The height in points.</param>
    /// <param name="colors">The colors of the theme.</param>
    /// <param name="measure">Lays out a text body in a width, in points; null for an estimate.</param>
    /// <param name="relationship">The relationship of the drawing's part to that of the shapes, which the data model names; null for the one it names already.</param>
    public void Arrange(double width, double height, ColorContext colors, Func<XElement, double, LaidOutText>? measure, string? relationship = null)
    {
        relationship ??= Relationship ?? "";
        Drawing = Output.Arrange(Layout, Data, Colors, Style, width, height, colors, measure, relationship);
        if (PictureSize != null && Crop())
            Drawing = Output.Arrange(Layout, Data, Colors, Style, width, height, colors, measure, relationship);
    }

    /// <summary>The relationship by which the data model names the part of its shapes; null for none.</summary>
    public string? Relationship => (string?)Data.Element(D + "extLst")?.Descendants(Dsp + "dataModelExt").FirstOrDefault()?.Attribute("relId");

    /// <summary>
    /// Has the pictures in places for some fill them and keep their proportions, as Excel does whenever it arranges a
    /// diagram, however they were cropped before (measured). Pictures side by side stay as they are.
    /// </summary>
    /// <returns>Whether one is cropped otherwise than before.</returns>
    bool Crop()
    {
        var pictures = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var point in Data.Element(D + "ptLst")?.Elements(D + "pt").Where(p => (string?)p.Attribute("type") == "pres") ?? [])
        {
            if (point.Element(D + "spPr")?.Element(A + "blipFill") is { } fill && fill.Element(A + "tile") == null && (string?)point.Attribute("modelId") is { } id)
                pictures.TryAdd(id, fill);
        }
        var any = false;
        if (pictures.Count > 0)
        {
            foreach (var id in Tree().Descendants().Where(HoldsPicture).Select(n => n.Saved?.Id).OfType<string>())
                any |= pictures.Remove(id, out var fill) && Shape(id) is { } shape && Crop(shape, fill);
        }
        return any;
    }

    /// <summary>Has a picture fill its place, both sides as far beyond it as they must be.</summary>
    bool Crop(XElement shape, XElement fill)
    {
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var size = shape.Element(Dsp + "spPr")?.Element(A + "xfrm")?.Element(A + "ext");
        if ((string?)fill.Element(A + "blip")?.Attribute(r + "embed") is not { } link
            || PictureSize!(link) is not { Width: > 0, Height: > 0 } own || (double?)size?.Attribute("cx") is not > 0 || (double?)size.Attribute("cy") is not > 0)
            return false;
        var (wide, high) = ((double)size.Attribute("cx")! / own.Width, (double)size.Attribute("cy")! / own.Height);
        static string? Beyond(double factor) => factor > 1.005 ? (-Math.Round((factor - 1) * 50) * 1000).ToString(CultureInfo.InvariantCulture) : null;
        var (across, down) = (Beyond(high / wide), Beyond(wide / high));
        var (whole, stretch) = (new XElement(A + "srcRect"), new XElement(A + "stretch", new XElement(A + "fillRect", across == null ? null : new[] { new XAttribute("l", across), new XAttribute("r", across) },
            down == null ? null : new[] { new XAttribute("t", down), new XAttribute("b", down) })));
        if (XNode.DeepEquals(fill.Element(A + "srcRect"), whole) && XNode.DeepEquals(fill.Element(A + "stretch"), stretch))
            return false;
        fill.Elements().Where(e => e.Name.LocalName is "srcRect" or "stretch").Remove();
        fill.Element(A + "blip")!.AddAfterSelf(whole, stretch);
        return true;
    }

    /// <summary>The nodes of the layout for the points as they are now, without places.</summary>
    LayoutNode Tree() => new LayoutTree(Layout, new DataModel(Data)).Root;

    /// <summary>Whether a node of a layout is a place for a picture.</summary>
    static bool HoldsPicture(LayoutNode node) => (string?)node.Shape?.Attribute("blipPhldr") is "1" or "true";

    /// <summary>The presentation point of a node, made where the file has none.</summary>
    XElement Kept(LayoutNode node)
    {
        if (node.Saved is { } saved)
            return saved.Element;
        var made = new XElement(D + "pt", new XAttribute("modelId", PointTree.NewId()), new XAttribute("type", "pres"),
            new XElement(D + "prSet", new XAttribute("presAssocID", node.Point.Id), new XAttribute("presName", node.Name)), new XElement(D + "spPr"));
        Data.Element(D + "ptLst")!.Add(made);
        return made;
    }

    void Variable(LayoutNode node, string name, string? value)
    {
        var set = Set(Kept(node));
        var held = set.Element(D + "presLayoutVars");
        if (held == null)
            set.AddFirst(held = new XElement(D + "presLayoutVars", node.Variables.Select(v => new XElement(D + v.Key, new XAttribute("val", v.Value)))));
        if (held.Element(D + name) is not { } variable)
            held.Add(variable = new XElement(D + name));
        variable.SetAttributeValue("val", value);
    }
}
