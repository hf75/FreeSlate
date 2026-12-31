using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Text;

namespace FreeSlate.Pptx.SmartArt;

/// <summary>
/// The shapes of a laid-out SmartArt diagram (catalog: smartart.layout, smartart.styles), written the way PowerPoint
/// writes a diagram's drawing (measured from the drawings of all 159 layouts):
/// <list type="bullet">
/// <item>every layout node with a shape type draws a shape (type none draws nothing), in tree order, a node's shape
/// behind its children's; zOrderOff moves a node among its siblings;</item>
/// <item>text is laid out by the text algorithm's nodes: a shape showing the same data points as a text node takes
/// that node's text and text rectangle, and a text node without geometry (hideGeom) whose text a shape takes draws
/// nothing itself (a connector's text, a Venn circle's text); one without such a shape draws its text alone;</item>
/// <item>a shape turned by its shape's rot takes the size whose turned bounds are its box (a quarter turn: width and
/// height swapped); text stays upright unless the text algorithm says otherwise (autoTxRot);</item>
/// <item>colors, lines and effects come from the color and style definitions by the shape's style label (the saved
/// presentation point's, the layout node's, the label of the nearest ancestor showing the same data point, else by
/// the point's type and depth: node1 to node4, parChTrans1D/2D by depth, sibTrans1D1/2D1, asst), each label's
/// colors spread over its shapes; the style references take the colors, and hidden geometry has no fill and line.</item>
/// </list>
/// </summary>
public static class Output
{
    static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace D = DataModel.Dgm;
    static readonly XNamespace Dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";
    const double EmuPerMm = 36000;

    static readonly string[] LayoutVarOrder = ["orgChart", "chMax", "chPref", "bulletEnabled", "dir", "hierBranch", "animOne", "animLvl", "resizeHandles"];

    /// <summary>Adjust values of presets that are angles (degrees in the layout, 60000ths of a degree in the shape).</summary>
    static readonly HashSet<(string Preset, int Index)> Angles =
    [
        ("arc", 1), ("arc", 2), ("blockArc", 1), ("blockArc", 2), ("chord", 1), ("chord", 2), ("pie", 1), ("pie", 2),
        ("circularArrow", 2), ("circularArrow", 3), ("circularArrow", 4), ("leftCircularArrow", 2), ("leftCircularArrow", 3),
        ("leftCircularArrow", 4), ("leftRightCircularArrow", 2), ("leftRightCircularArrow", 3), ("leftRightCircularArrow", 4),
        ("mathNotEqual", 2),
    ];

    /// <summary>A shape's geometry: preset (or null for a line), adjust values, box (mm), rotation and flips.</summary>
    sealed record Geometry(string? Preset, List<XElement> Adjust, double X, double Y, double W, double H, double Rotation, bool Line, bool HeadArrow, bool TailArrow)
    {
        /// <summary>A text rectangle the algorithm sets instead of the preset's (mm, relative to the box, unturned).</summary>
        public (double L, double T, double R, double B)? Text { get; init; }
    }

    /// <summary>The shapes of the diagram as a PresentationML shape tree, in EMU relative to the diagram's frame.</summary>
    public static XElement Shapes(LayoutNode root, Styling styling, XElement? listStyle) =>
        Shapes(root, styling, listStyle, modelIds: null);

    /// <param name="modelIds">The ids of the presentation points made anew for the nodes; null for those saved.</param>
    static XElement Shapes(LayoutNode root, Styling styling, XElement? listStyle, Dictionary<LayoutNode, string>? modelIds)
    {
        var all = root.Descendants().Prepend(root).ToList();
        var byText = all.Where(n => n.Text.Count > 0).GroupBy(TextKey).ToDictionary(g => g.Key, g => g.ToList(), StringComparer.Ordinal);
        var textNodes = all.ToDictionary(n => n, n => TextLayout(n, byText));
        // Text nodes without geometry whose text a shape takes draw nothing themselves.
        var merged = new HashSet<LayoutNode>();
        foreach (var node in all)
        {
            if (Visible(node) && textNodes[node] is { } textNode && textNode != node && Hidden(textNode))
                merged.Add(textNode);
        }
        var labels = all.ToDictionary(n => n, Label);
        var indices = StyleIndices(all, labels, modelIds == null);

        var tree = new XElement(P + "spTree",
            new XElement(P + "nvGrpSpPr", new XElement(P + "cNvPr", new XAttribute("id", 0), new XAttribute("name", "")), new XElement(P + "cNvGrpSpPr"), new XElement(P + "nvPr")),
            new XElement(P + "grpSpPr"));
        var number = 0;
        foreach (var node in Ordered(root))
        {
            if (merged.Contains(node))
                continue;
            // Without geometry only the nodes laying out text are drawn, not those naming a point for a connector
            // (measured: an organization chart's connector boxes).
            if (!Visible(node) && !(Hidden(node) && node.Text.Count > 0 && node.AlgorithmType == "tx"))
                continue;
            var label = labels[node];
            var textNode = textNodes[node];
            var textLabel = textNode != null ? labels[textNode] : label;
            var nodeIndex = indices.GetValueOrDefault(node, (0, 1));
            var textIndex = textNode != null ? indices.GetValueOrDefault(textNode, nodeIndex) : nodeIndex;
            var modelId = modelIds != null && modelIds.TryGetValue(node, out var assigned) ? assigned : null;
            if (Shape(node, textNode, label, nodeIndex, textLabel, textIndex, styling, listStyle, ++number, modelId) is { } shape)
                tree.Add(shape);
        }
        return tree;
    }

    /// <summary>
    /// Lays out a SmartArt diagram and produces Word's pair of parts (catalog: smartart.layout, smartart.drawing):
    /// the data model enriched with presentation points (pres, presOf, presParOf) and a dsp:dataModelExt link to the
    /// drawing, and the saved dsp:drawing shape tree with fill, line and effect properties resolved from the theme's
    /// format scheme. Presentation points that were there are made anew, too: those of the same points and nodes keep
    /// their ids and what somebody set of them by hand, the others go.
    /// </summary>
    public static (XElement DataModel, XElement Drawing) BuildDrawing(
        XElement layoutDef,
        XElement dataModel,
        XElement? colorsDef,
        XElement? styleDef,
        double widthPt,
        double heightPt,
        Drawing.ColorContext colors,
        Func<XElement, double, LaidOutText>? measure,
        string drawingRelId)
    {
        var enriched = new XElement(dataModel);
        return (enriched, Arrange(layoutDef, enriched, colorsDef, styleDef, widthPt, heightPt, colors, measure, drawingRelId));
    }

    /// <summary>The same with the data model enriched in place: its points stay the elements they are. Gives the drawing.</summary>
    internal static XElement Arrange(XElement layoutDef, XElement enriched, XElement? colorsDef, XElement? styleDef, double widthPt, double heightPt, Drawing.ColorContext colors,
        Func<XElement, double, LaidOutText>? measure, string drawingRelId)
    {
        var ptLst = enriched.Element(D + "ptLst") ?? throw new ArgumentException("The data model has no ptLst.", nameof(enriched));
        var cxnLst = enriched.Element(D + "cxnLst");
        if (cxnLst == null)
        {
            cxnLst = new XElement(D + "cxnLst");
            ptLst.AddAfterSelf(cxnLst);
        }

        var model = new DataModel(enriched);
        var root = Engine.Layout(layoutDef, model, widthPt, heightPt, measure);
        var all = root.Descendants().Prepend(root).ToList();
        var labels = all.ToDictionary(n => n, Label);
        var indices = StyleIndices(all, labels, false);
        var presIds = all.ToDictionary(n => n, n => n.Saved?.Id is { Length: > 0 } had ? had : PointTree.NewId());

        ptLst.Elements(D + "pt").Where(p => (string?)p.Attribute("type") == "pres").Remove();
        var linked = new Dictionary<(string Type, string Source, string Target), string>();
        foreach (var link in cxnLst.Elements(D + "cxn").Where(c => (string?)c.Attribute("type") is "presOf" or "presParOf").ToList())
        {
            linked.TryAdd(((string)link.Attribute("type")!, (string?)link.Attribute("srcId") ?? "", (string?)link.Attribute("destId") ?? ""), (string?)link.Attribute("modelId") ?? PointTree.NewId());
            link.Remove();
        }

        // Presentation points (type="pres"), matching Word's data*.xml schema.
        foreach (var node in all)
        {
            var prSet = new XElement(D + "prSet",
                new XAttribute("presAssocID", node.Point.Id),
                new XAttribute("presName", node.Name));
            if (ShapeType(node) is { } type && type != "none")
            {
                var (idx, cnt) = indices.GetValueOrDefault(node, (0, 1));
                prSet.Add(
                    new XAttribute("presStyleLbl", labels[node]),
                    new XAttribute("presStyleIdx", idx),
                    new XAttribute("presStyleCnt", cnt));
            }
            else
            {
                prSet.Add(new XAttribute("presStyleCnt", 0));
            }
            var set = node.Saved?.Element;
            prSet.Add(node.Saved?.PropertySet?.Attributes().Where(a => a.Name.LocalName.StartsWith("cust", StringComparison.Ordinal)).Select(a => new XAttribute(a)));
            if (node.Variables.Count > 0)
            {
                var vars = new XElement(D + "presLayoutVars");
                foreach (var key in LayoutVarOrder)
                {
                    if (!node.Variables.TryGetValue(key, out var val))
                        continue;
                    var el = new XElement(D + key);
                    if (val.Length > 0 && !(key == "dir" && val == "norm"))
                        el.SetAttributeValue("val", val);
                    vars.Add(el);
                }
                if (vars.HasElements)
                    prSet.Add(vars);
            }
            if (node.Saved?.PropertySet?.Element(D + "style") is { } ownStyle)
                prSet.Add(new XElement(ownStyle));
            ptLst.Add(new XElement(D + "pt",
                new XAttribute("modelId", presIds[node]),
                new XAttribute("type", "pres"),
                prSet,
                set?.Element(D + "spPr") is { } look ? new XElement(look) : new XElement(D + "spPr"),
                set?.Element(D + "extLst") is { } more ? new XElement(more) : null));
        }

        var layoutId = (string?)layoutDef.Attribute("uniqueId") ?? "";
        void Link(string type, string source, string target, int from, int to) => cxnLst.Add(new XElement(D + "cxn",
            new XAttribute("modelId", linked.GetValueOrDefault((type, source, target)) ?? PointTree.NewId()),
            new XAttribute("type", type),
            new XAttribute("srcId", source),
            new XAttribute("destId", target),
            new XAttribute("srcOrd", from),
            new XAttribute("destOrd", to),
            new XAttribute("presId", layoutId)));
        // A point counts where it is shown, a node the points it shows (measured).
        var shown = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var node in all)
        {
            var place = 0;
            foreach (var point in node == root && node.Text.Count == 0 ? [node.Point] : node == root || node.PresOf != null ? node.Text : [])
            {
                var times = shown.GetValueOrDefault(point.Id);
                shown[point.Id] = times + 1;
                Link("presOf", point.Id, presIds[node], times, place++);
            }
        }
        foreach (var node in all)
        {
            for (var k = 0; k < node.Children.Count; k++)
                Link("presParOf", presIds[node], presIds[node.Children[k]], k, 0);
        }

        // Extensions of others stay.
        var extensions = enriched.Element(D + "extLst");
        extensions?.Remove();
        extensions ??= new XElement(D + "extLst");
        extensions.Elements(A + "ext").Where(e => (string?)e.Attribute("uri") == Dsp.NamespaceName).Remove();
        if (enriched.Element(D + "bg") == null)
            cxnLst.AddAfterSelf(new XElement(D + "bg"));
        if (enriched.Element(D + "whole") == null)
            enriched.Element(D + "bg")!.AddAfterSelf(new XElement(D + "whole"));
        extensions.Add(new XElement(A + "ext", new XAttribute("uri", Dsp.NamespaceName),
            new XElement(Dsp + "dataModelExt",
                new XAttribute(XNamespace.Xmlns + "dsp", Dsp.NamespaceName),
                new XAttribute("relId", drawingRelId),
                new XAttribute("minVer", D.NamespaceName))));
        enriched.Add(extensions);

        var styling = new Styling(colorsDef, styleDef, colors);
        var listStyle = Styling.ListStyle(layoutDef);
        var spTree = Shapes(root, styling, listStyle, presIds);
        var theme = colors.Theme.FillStyles.Count > 0 ? colors.Theme : Drawing.Theme.WordDefault();
        foreach (var sp in spTree.Elements(P + "sp"))
            ResolveStyleIntoSpPr(sp, theme);

        var drawing = new XElement(Dsp + "drawing",
            new XAttribute(XNamespace.Xmlns + "dgm", D.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "dsp", Dsp.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName),
            ToDiagramElement(spTree));
        return drawing;
    }

    /// <summary>
    /// Materializes a shape's p:style references (fillRef, lnRef, effectRef) into p:spPr using the theme's format
    /// scheme, preserving schemeClr references so the drawing matches Word immediately and adapts to theme changes.
    /// </summary>
    static void ResolveStyleIntoSpPr(XElement sp, Drawing.Theme theme)
    {
        var spPr = sp.Element(P + "spPr");
        var style = sp.Element(P + "style");
        if (spPr == null || style == null)
            return;

        static bool IsFill(XElement e) => e.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal);

        if (!spPr.Elements().Any(IsFill) && style.Element(A + "fillRef") is { } fillRef)
        {
            var idx = int.TryParse((string?)fillRef.Attribute("idx"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var i) ? i : 0;
            var color = fillRef.Elements().FirstOrDefault();
            if (idx == 0)
                spPr.Add(new XElement(A + "noFill"));
            else if (idx >= 1001 && idx - 1001 < theme.BackgroundFillStyles.Count)
                spPr.Add(ReplacePlaceholderColor(theme.BackgroundFillStyles[idx - 1001], color));
            else if (idx >= 1 && idx <= theme.FillStyles.Count)
                spPr.Add(ReplacePlaceholderColor(theme.FillStyles[idx - 1], color));
            // Gradients keep their direction where a diagram's shapes are turned (measured in PowerPoint's drawings).
            spPr.Element(A + "gradFill")?.SetAttributeValue("rotWithShape", "0");
        }

        if (style.Element(A + "lnRef") is { } lnRef)
        {
            var idx = int.TryParse((string?)lnRef.Attribute("idx"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var i) ? i : 0;
            var color = lnRef.Elements().FirstOrDefault();
            var existing = spPr.Element(A + "ln");
            if (existing == null)
            {
                if (idx == 0)
                    spPr.Add(new XElement(A + "ln", new XElement(A + "noFill")));
                else if (idx >= 1 && idx <= theme.LineStyles.Count)
                    spPr.Add(ThemeLine(theme.LineStyles[idx - 1], color));
            }
            else if (!existing.Elements().Any(IsFill))
            {
                if (idx == 0)
                    existing.AddFirst(new XElement(A + "noFill"));
                else if (idx >= 1 && idx <= theme.LineStyles.Count)
                {
                    var resolved = ThemeLine(theme.LineStyles[idx - 1], color);
                    foreach (var attr in resolved.Attributes())
                    {
                        if (existing.Attribute(attr.Name) == null)
                            existing.SetAttributeValue(attr.Name, attr.Value);
                    }
                    foreach (var child in resolved.Elements())
                    {
                        if (existing.Element(child.Name) == null)
                            existing.Add(child);
                    }
                    var ordered = existing.Elements().OrderBy(LineOrder).ToList();
                    existing.ReplaceNodes(ordered);
                }
            }
        }

        if (spPr.Element(A + "effectLst") == null && spPr.Element(A + "effectDag") == null)
        {
            var effRef = style.Element(A + "effectRef");
            var idx = int.TryParse((string?)effRef?.Attribute("idx"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var i) ? i : 0;
            var color = effRef?.Elements().FirstOrDefault();
            var effects = idx >= 1 && idx <= theme.EffectStyles.Count ? theme.EffectStyles[idx - 1] : null;
            var effect = effects?.Element(A + "effectLst") ?? effects?.Element(A + "effectDag");
            spPr.Add(effect != null ? ReplacePlaceholderColor(effect, color) : new XElement(A + "effectLst"));
            // The effect style's relief, where the label brings none of its own.
            foreach (var name in new[] { A + "scene3d", A + "sp3d" })
            {
                if (spPr.Element(name) == null && !spPr.Elements(A + "noFill").Any() && effects?.Element(name) is { } relief)
                    spPr.Add(ReplacePlaceholderColor(relief, color));
            }
        }

        // Enforce ECMA-376 CT_ShapeProperties child order.
        var sorted = spPr.Elements().OrderBy(SpPrOrder).ToList();
        spPr.ReplaceNodes(sorted);
    }

    /// <summary>A theme's line in a color: of the theme's line only what is not its color (measured: Office 2007's thin
    /// line is darker than its color, a diagram's is not).</summary>
    static XElement ThemeLine(XElement line, XElement? color)
    {
        var result = ReplacePlaceholderColor(line, color);
        if (color != null && line.Element(A + "solidFill")?.Element(A + "schemeClr") is { } own && (string?)own.Attribute("val") == "phClr")
            result.Element(A + "solidFill")!.ReplaceNodes(new XElement(color));
        return result;
    }

    static XElement ReplacePlaceholderColor(XElement element, XElement? color)
    {
        if (element.Name == A + "schemeClr" && (string?)element.Attribute("val") == "phClr" && color != null)
        {
            var replaced = new XElement(color);
            foreach (var mod in element.Elements())
                replaced.Add(new XElement(mod));
            return replaced;
        }
        return new XElement(element.Name, element.Attributes(),
            element.Nodes().Select(n => n is XElement child ? ReplacePlaceholderColor(child, color) : n));
    }

    static int SpPrOrder(XElement e) => e.Name.LocalName switch
    {
        "xfrm" => 0,
        "custGeom" or "prstGeom" => 1,
        "noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill" => 2,
        "ln" => 3,
        "effectLst" or "effectDag" => 4,
        "scene3d" => 5,
        "sp3d" => 6,
        "extLst" => 7,
        _ => 8,
    };

    static int LineOrder(XElement e) => e.Name.LocalName switch
    {
        "noFill" or "solidFill" or "gradFill" or "pattFill" => 0,
        "prstDash" or "custDash" => 1,
        "round" or "bevel" or "miter" => 2,
        "headEnd" => 3,
        "tailEnd" => 4,
        "extLst" => 5,
        _ => 6,
    };

    /// <summary>Maps PresentationML shape tree elements to Diagram Drawing (dsp:*) and strips p:nvPr.</summary>
    static XElement ToDiagramElement(XElement element)
    {
        var name = element.Name.Namespace == P ? Dsp + element.Name.LocalName : element.Name;
        return new XElement(name, element.Attributes(),
            element.Nodes().Where(n => n is not XElement x || x.Name != P + "nvPr")
                .Select(n => n is XElement child ? ToDiagramElement(child) : n));
    }

    static string? ShapeType(LayoutNode node) => (string?)node.Shape?.Attribute("type");

    static bool HideGeometry(LayoutNode node) => (string?)node.Shape?.Attribute("hideGeom") is "1" or "true";

    /// <summary>A node drawing a shape of its own: a shape type, geometry not hidden.</summary>
    static bool Visible(LayoutNode node) => ShapeType(node) is { } type && type != "none" && !HideGeometry(node);

    /// <summary>A node with a shape type whose geometry is hidden: it shows only text.</summary>
    static bool Hidden(LayoutNode node) => ShapeType(node) is { } type && type != "none" && HideGeometry(node);

    static string TextKey(LayoutNode node) => string.Join("|", node.Text.Select(p => p.Id));

    /// <summary>
    /// The shape showing a text node's text where the text node draws no geometry of its own (a pyramid's level showing
    /// its hidden text node's text), or null.
    /// </summary>
    public static LayoutNode? ShownBy(LayoutNode textNode)
    {
        if (Visible(textNode) || textNode.Text.Count == 0)
            return null;
        var root = textNode;
        while (root.Parent != null)
            root = root.Parent;
        var all = root.Descendants().Prepend(root).ToList();
        var byText = all.Where(n => n.Text.Count > 0).GroupBy(TextKey).ToDictionary(g => g.Key, g => g.ToList(), StringComparer.Ordinal);
        return all.FirstOrDefault(n => n != textNode && Visible(n) && TextLayout(n, byText) == textNode);
    }

    /// <summary>The node whose text and font sizes a node's shape shows (a text node of the same data), or null.</summary>
    public static LayoutNode? TextSource(LayoutNode root, LayoutNode node)
    {
        var all = root.Descendants().Prepend(root).ToList();
        var byText = all.Where(n => n.Text.Count > 0).GroupBy(TextKey).ToDictionary(g => g.Key, g => g.ToList(), StringComparer.Ordinal);
        return TextLayout(node, byText);
    }

    /// <summary>
    /// The node laying out a node's text: the node itself if it runs the text algorithm, else a text node showing the
    /// same data points (its own descendants first, then its siblings, then any), else the node itself.
    /// </summary>
    static LayoutNode? TextLayout(LayoutNode node, Dictionary<string, List<LayoutNode>> byText)
    {
        if (node.Text.Count == 0)
            return null;
        if (node.AlgorithmType == "tx")
            return node;
        if (!byText.TryGetValue(TextKey(node), out var same))
            return node;
        var candidates = same.Where(n => n != node && n.AlgorithmType == "tx").ToList();
        return candidates.FirstOrDefault(n => IsAncestor(node, n))
               ?? candidates.FirstOrDefault(n => n.Parent == node.Parent)
               ?? candidates.FirstOrDefault()
               ?? node;
    }

    static bool IsAncestor(LayoutNode ancestor, LayoutNode node)
    {
        for (var p = node.Parent; p != null; p = p.Parent)
        {
            if (p == ancestor)
                return true;
        }
        return false;
    }

    /// <summary>
    /// The nodes in drawing order: a node before its children. A child with a zOrderOff is then moved by so many nodes:
    /// down through everything drawn so far, up to the end of its group at most (measured: hierarchy5's background
    /// rectangles under all its lines and boxes). With chOrder t the first node lies on top.
    /// </summary>
    static List<LayoutNode> Ordered(LayoutNode root)
    {
        var order = new List<LayoutNode>();
        Add(root);
        if ((string?)root.Definition.Attribute("chOrder") == "t")
            order.Reverse();
        return order;

        static int Offset(LayoutNode node) =>
            int.TryParse((string?)node.Shape?.Attribute("zOrderOff"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var z) ? z : 0;

        void Add(LayoutNode node)
        {
            order.Add(node);
            foreach (var child in node.Children)
                Add(child);
            var moved = node.Children.Select((child, index) => (Child: child, Offset: Offset(child), Place: index + (long)Offset(child))).ToList();
            foreach (var (child, offset, _) in moved.Where(m => m.Offset < 0).Concat(moved.Where(m => m.Offset > 0).OrderBy(m => m.Place)))
            {
                var at = order.IndexOf(child);
                order.RemoveAt(at);
                order.Insert((int)Math.Clamp(at + (long)offset, 0, order.Count), child);
            }
        }
    }

    /// <summary>
    /// The style label of a node: its saved presentation point's, its own, that of the nearest ancestor showing the
    /// same data point, else by the point's type and depth.
    /// </summary>
    static string Label(LayoutNode node)
    {
        if (node.Saved?.Prop("presStyleLbl") is { Length: > 0 } saved)
            return saved;
        for (var n = node; n != null && n.Point == node.Point; n = n.Parent)
        {
            if (n.StyleLabel is { Length: > 0 } label)
                return label;
        }
        var point = node.Point;
        var depth = DataModel.Depth(point);
        var oneD = Connector(node) is { } connector && connector.Param("dim") == "1D";
        return point.Type switch
        {
            "parTrans" => (oneD ? "parChTrans1D" : "parChTrans2D") + Math.Clamp(depth, 1, 4),
            "sibTrans" => oneD ? "sibTrans1D1" : "sibTrans2D1",
            "asst" => "asst" + Math.Clamp(depth - 1, 0, 4),
            "doc" => "node1",
            _ => "node" + Math.Clamp(depth, 0, 4),
        };
    }

    /// <summary>The connector a node belongs to: itself or the nearest ancestor running the connector algorithm.</summary>
    static LayoutNode? Connector(LayoutNode node)
    {
        for (var n = node; n != null; n = n.Parent)
        {
            if (n.AlgorithmType == "conn")
                return n;
            if (n.Point != node.Point)
                break;
        }
        return null;
    }

    /// <summary>
    /// Each node's index among the nodes of its style label and their count: the saved presentation point's where it is
    /// to hold, else counted in tree order, nodes showing the same data points sharing an index (measured).
    /// </summary>
    static Dictionary<LayoutNode, (int Index, int Count)> StyleIndices(List<LayoutNode> all, Dictionary<LayoutNode, string> labels, bool saved)
    {
        var result = new Dictionary<LayoutNode, (int, int)>();
        // Only nodes of a shape type count: a node with an empty shape (the diagram's root, a space) takes no colour (measured:
        // Word's colourful cycle starting at the first colour, its root's presentation point saved with presStyleCnt 0).
        foreach (var group in all.Where(n => ShapeType(n) is { } type && type != "none").GroupBy(n => labels[n]))
        {
            var keys = new List<string>();
            var keyOf = new Dictionary<LayoutNode, int>();
            foreach (var node in group)
            {
                var key = node.Text.Count > 0 ? "t:" + TextKey(node) : "n:" + keyOf.Count.ToString(CultureInfo.InvariantCulture) + ":" + node.Name;
                var index = keys.IndexOf(key);
                if (index < 0)
                {
                    keys.Add(key);
                    index = keys.Count - 1;
                }
                keyOf[node] = index;
            }
            foreach (var node in group)
            {
                if (saved && node.Saved is { } known && int.TryParse(known.Prop("presStyleIdx"), out var i) && int.TryParse(known.Prop("presStyleCnt"), out var c) && c > 0)
                    result[node] = (i, c);
                else
                    result[node] = (keyOf[node], keys.Count);
            }
        }
        return result;
    }

    static double Number(string? text, double fallback = 0) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && double.IsFinite(v) ? v : fallback;

    static string Emu(double mm) => ((long)Math.Round(mm * EmuPerMm)).ToString(CultureInfo.InvariantCulture);

    static string Angle(double degrees) => ((long)Math.Round(degrees * 60000)).ToString(CultureInfo.InvariantCulture);

    /// <summary>
    /// A text node's primary and secondary font sizes as its text body is written: whole points, as Office writes every
    /// size of a diagram (see Fitting.SecondaryFont).
    /// </summary>
    public static (double Primary, double Secondary) FontSizes(LayoutNode textNode) =>
        (Math.Round(Fitting.Font(textNode), MidpointRounding.AwayFromZero), Fitting.SecondaryFont(textNode));

    /// <summary>The box of the geometry a node draws (millimeters, a quarter-turned shape's box turned), or null.</summary>
    public static (double X, double Y, double W, double H)? DrawnBox(LayoutNode node) =>
        GeometryOf(node) is { } g ? (g.X, g.Y, g.W, g.H) : null;

    /// <summary>The geometry a node draws, or null for none.</summary>
    static Geometry? GeometryOf(LayoutNode node)
    {
        var type = ShapeType(node);
        if (type is null or "none")
            return null;
        var turn = Number((string?)node.Shape!.Attribute("rot"));
        var (x, y, w, h) = (node.X, node.Y, node.W, node.H);
        if (type == "conn")
            return ConnectorGeometry(node, x, y, w, h);
        // A turned shape takes the size whose turned bounds fit its box, centered: maximizing area inside (w, h)
        // gives (h/(2 sin), h/(2 cos)) when h <= w sin(2θ) (measured: balance1's 4° beam, 414.1 × 29.0 in 460 × 57.8),
        // symmetrically when w <= h sin(2θ), else the exact rectangle whose turned AABB is (w, h) (gear1's third gear
        // at 15°, arrow3's divider at 5°, DescendingProcess's arrow at 73.27°); at 45° it keeps its proportions.
        // A line without height or width has no turn (measured: a level line turned by 90°).
        if (w <= 0 || h <= 0)
            turn = 0;
        var radians = turn * Math.PI / 180;
        var (cos, sin) = (Math.Abs(Math.Cos(radians)), Math.Abs(Math.Sin(radians)));
        if (sin > 1e-9)
        {
            var determinant = cos * cos - sin * sin;
            var sin2 = 2 * sin * cos;
            double tw, th;
            if (Math.Abs(determinant) > 1e-6 && h <= w * sin2 + 1e-9)
                (tw, th) = (h / (2 * sin), h / (2 * cos));
            else if (Math.Abs(determinant) > 1e-6 && w <= h * sin2 + 1e-9)
                (tw, th) = (w / (2 * cos), w / (2 * sin));
            else
            {
                (tw, th) = Math.Abs(determinant) > 1e-6 ? ((w * cos - h * sin) / determinant, (h * cos - w * sin) / determinant) : (0, 0);
                if (!(tw > 0 && th > 0))
                {
                    var fit = Math.Min(w / (w * cos + h * sin), h / (w * sin + h * cos));
                    (tw, th) = (w * fit, h * fit);
                }
            }
            (x, y, w, h) = (x + (w - tw) / 2, y + (h - th) / 2, tw, th);
        }
        var adjust = new List<XElement>();
        var names = PresetGeometries.Get(type)?.AdjustValues.Select(a => a.Name).ToList() ?? [];
        foreach (var adj in node.Shape.Element(D + "adjLst")?.Elements(D + "adj") ?? [])
        {
            var index = (int)Number((string?)adj.Attribute("idx"), 1);
            if (index < 1 || index > names.Count)
                continue;
            var value = Number((string?)adj.Attribute("val"));
            var formula = Angles.Contains((type, index))
                ? Angle(((value % 360) + 360) % 360)
                : ((long)Math.Round(value * 100000)).ToString(CultureInfo.InvariantCulture);
            adjust.Add(new XElement(A + "gd", new XAttribute("name", names[index - 1]), new XAttribute("fmla", "val " + formula)));
        }
        // A pyramid level's trapezoid continues the pyramid's sides (Engine.Pyramid); its text takes the middle 0.65 of
        // its width, the apex's its whole box (measured: pyramid1's and pyramid3's text rectangles).
        (double L, double T, double R, double B)? text = null;
        if (node.Values.TryGetValue("pyraAdj", out var pyramid) && type == "trapezoid")
        {
            adjust = [new XElement(A + "gd", new XAttribute("name", "adj"), new XAttribute("fmla", "val " + ((long)Math.Round(pyramid * 100000)).ToString(CultureInfo.InvariantCulture)))];
            text = w - 2 * pyramid * Math.Min(w, h) < 0.01 * w ? (0, 0, w, h) : (0.175 * w, 0, 0.825 * w, h);
        }
        // The notes beside it are slanted along it, their text beside the slant.
        if (type == "nonIsoscelesTrapezoid" && node.Values.TryGetValue("pyraNoteLeft", out var fromLeft) && node.Values.TryGetValue("pyraNoteRight", out var fromRight))
        {
            XElement Inset(string name, double inset) => new(A + "gd", new XAttribute("name", name),
                new XAttribute("fmla", "val " + ((long)Math.Round(inset / Math.Max(1e-9, Math.Min(w, h)) * 100000)).ToString(CultureInfo.InvariantCulture)));
            adjust = [Inset("adj1", fromLeft), Inset("adj2", fromRight)];
            text = (fromLeft, 0, w - fromRight, h);
        }
        return new Geometry(type, adjust, x, y, w, h, turn + node.Rotation, false, false, false) { Text = text };
    }

    /// <summary>
    /// A connector's geometry (shape type conn): a block arrow for two-dimensional connectors (right arrow, left arrow
    /// or both by begSty and endSty; a rectangle without arrows), a line with arrowheads for one-dimensional ones.
    /// </summary>
    static Geometry ConnectorGeometry(LayoutNode node, double x, double y, double w, double h)
    {
        var connector = Connector(node) ?? node;
        var begin = connector.Param("begSty") == "arr";
        var end = connector.Param("endSty") is null or "arr" or "auto";
        // A cycle's curved connector: a circular arrow along the circle (Engine.Arc).
        if (connector.Values.TryGetValue("arcSweep", out var sweep) && connector.Param("dim") != "1D")
        {
            var box = Math.Max(connector.W, 1e-6);
            var thickness = connector.Values["arcThickness"];
            var start = connector.Values["arcStart"];
            var head = connector.Values["arcHead"];
            static string Ratio(double v) => ((long)Math.Round(v * 100000)).ToString(CultureInfo.InvariantCulture);
            static string Degrees(double v) => ((long)Math.Round((v % 360 + 360) % 360 * 60000)).ToString(CultureInfo.InvariantCulture);
            XElement Guide(string name, string value) => new(A + "gd", new XAttribute("name", name), new XAttribute("fmla", "val " + value));
            // Counterclockwise (arcDir negative) the arrow mirrors: a left circular arrow from the start back to its end,
            // the head before the end (measured: gear1's second arrow).
            var back = connector.Values.TryGetValue("arcDir", out var arcDir) && arcDir < 0;
            var arcPreset = back ? (end ? "leftCircularArrow" : begin ? "circularArrow" : "blockArc")
                : begin && !end ? "leftCircularArrow" : end || begin ? "circularArrow" : "blockArc";
            var stemRatio = connector.Values.TryGetValue("arcStem", out var stem) ? stem / box : 0.6 * thickness / box;
            var wingRatio = connector.Values.TryGetValue("arcWing", out var wing) ? wing / box : 0.7 * thickness / box;
            List<XElement> arc = arcPreset == "blockArc"
                ? back
                    ? [Guide("adj1", Degrees(start - sweep)), Guide("adj2", Degrees(start)), Guide("adj3", Ratio(stemRatio))]
                    : [Guide("adj1", Degrees(start)), Guide("adj2", Degrees(start + sweep)), Guide("adj3", Ratio(stemRatio))]
                : back
                    ? [Guide("adj1", Ratio(stemRatio)), Guide("adj2", Degrees(head)), Guide("adj3", Degrees(start - sweep + head)),
                       Guide("adj4", Degrees(start)), Guide("adj5", Ratio(wingRatio))]
                    : [Guide("adj1", Ratio(stemRatio)), Guide("adj2", Degrees(head)), Guide("adj3", Degrees(start + sweep - head)),
                       Guide("adj4", Degrees(start)), Guide("adj5", Ratio(wingRatio))];
            return new Geometry(arcPreset, arc, connector.X, connector.Y, connector.W, connector.H, 0, false, false, false);
        }
        if (connector.Param("dim") == "1D")
            return new Geometry(null, [], x, y, w, h, connector.Rotation, true, begin, end);
        var preset = (begin, end) switch
        {
            (true, true) => "leftRightArrow",
            (false, true) => "rightArrow",
            (true, false) => "leftArrow",
            _ => "rect",
        };
        List<XElement> adjust = preset == "rect"
            ? []
            : [new XElement(A + "gd", new XAttribute("name", "adj1"), new XAttribute("fmla", "val 60000")),
               new XElement(A + "gd", new XAttribute("name", "adj2"), new XAttribute("fmla", "val 50000"))];
        return new Geometry(preset, adjust, x, y, w, h, connector.Rotation, false, false, false);
    }

    /// <summary>The text rectangle of a geometry (mm, relative to its box, unturned).</summary>
    static (double L, double T, double R, double B) TextRect(Geometry geometry)
    {
        if (geometry.Text is { } set)
            return set;
        if (geometry.Preset == null || PresetGeometries.Get(geometry.Preset) is not { } definition)
            return (0, 0, geometry.W, geometry.H);
        var adjust = geometry.Adjust.Select(g => new Guide((string)g.Attribute("name")!, (string)g.Attribute("fmla")!)).ToList();
        var evaluated = GeometryEvaluator.Evaluate(definition, geometry.W * EmuPerMm, geometry.H * EmuPerMm, adjust);
        var mmPerPx = Units.EmuPerPixel / EmuPerMm;
        return (evaluated.TextLeft * mmPerPx, evaluated.TextTop * mmPerPx, evaluated.TextRight * mmPerPx, evaluated.TextBottom * mmPerPx);
    }

    /// <summary>
    /// The size (mm) of the box a node lays its text out in: its geometry's text rectangle, turned with the text
    /// (width and height swapped when the text turns a quarter against its shape); the whole box without geometry.
    /// </summary>
    internal static (double W, double H) TextArea(LayoutNode node)
    {
        if (GeometryOf(node) is not { } geometry)
            return (node.W, node.H);
        var (l, t, r, b) = TextRect(geometry);
        var (width, height) = (r - l, b - t);
        if (Math.Abs(Math.IEEERemainder(TextTurn(node, geometry.Rotation) - geometry.Rotation, 180)) is > 45 and <= 135)
            (width, height) = (height, width);
        return (width, height);
    }

    /// <summary>
    /// The turn of a text node's text: upright (autoTxRot upr, the default), with the shape (none), or with the shape but
    /// never upside down (grav).
    /// </summary>
    static double TextTurn(LayoutNode textNode, double shapeTurn)
    {
        var mode = textNode.Param("autoTxRot") ?? "upr";
        var turn = ((shapeTurn % 360) + 360) % 360;
        return mode switch
        {
            "none" => turn,
            "grav" => turn is > 90 and < 270 ? turn - 180 : turn,
            _ => 0,
        };
    }

    static XElement? Shape(LayoutNode node, LayoutNode? textNode, string label, (int Index, int Count) index,
        string textLabel, (int Index, int Count) textIndex, Styling styling, XElement? listStyle, int number, string? modelId)
    {
        var geometry = GeometryOf(node);
        if (geometry == null)
            return null;
        // What somebody turned or flipped by hand takes its text along; a flip turns the other way (measured in Excel's drawings).
        var hand = node.Changes;
        var turned = geometry.Rotation + (hand == null ? 0 : hand.FlipX != hand.FlipY ? -hand.Turn : hand.Turn);
        if (hand != null)
            turned = (turned % 360 + 360) % 360;
        var spPr = new XElement(P + "spPr",
            new XElement(A + "xfrm",
                Math.Abs(turned) > 1e-9 ? new XAttribute("rot", Angle(turned)) : null,
                hand is { FlipX: true } ? new XAttribute("flipH", 1) : null, hand is { FlipY: true } ? new XAttribute("flipV", 1) : null,
                new XElement(A + "off", new XAttribute("x", Emu(geometry.X)), new XAttribute("y", Emu(geometry.Y))),
                new XElement(A + "ext", new XAttribute("cx", Emu(Math.Max(0, geometry.W))), new XAttribute("cy", Emu(Math.Max(0, geometry.H))))));
        if (geometry.Line && (Connector(node) ?? node).Values.ContainsKey("elbowX4"))
        {
            // A bent connector: its path in its box (EMU), from the start through its corners to the end.
            var v = (Connector(node) ?? node).Values;
            static XElement Pt(double x, double y) => new(A + "pt", new XAttribute("x", Emu(x)), new XAttribute("y", Emu(y)));
            var path = new XElement(A + "path", new XAttribute("w", Emu(geometry.W)), new XAttribute("h", Emu(geometry.H)), new XAttribute("fill", "none"),
                new XElement(A + "moveTo", Pt(v["elbowX1"], v["elbowY1"])),
                new XElement(A + "lnTo", Pt(v["elbowX2"], v["elbowY2"])),
                new XElement(A + "lnTo", Pt(v["elbowX3"], v["elbowY3"])),
                new XElement(A + "lnTo", Pt(v["elbowX4"], v["elbowY4"])));
            spPr.Add(new XElement(A + "custGeom", new XElement(A + "avLst"), new XElement(A + "gdLst"), new XElement(A + "ahLst"), new XElement(A + "cxnLst"),
                new XElement(A + "rect", new XAttribute("l", 0), new XAttribute("t", 0), new XAttribute("r", 0), new XAttribute("b", 0)),
                new XElement(A + "pathLst", path)));
        }
        else if (geometry.Line && (Connector(node) ?? node).Values.TryGetValue("arcSweep", out var arcSweep))
        {
            // A curved line: along its circle (its box) from where it starts, the way it runs.
            var v = (Connector(node) ?? node).Values;
            var (radius, start) = (geometry.W / 2, v["arcStart"]);
            var sweep = arcSweep * (v.TryGetValue("arcDir", out var dir) && dir < 0 ? -1 : 1);
            var path = new XElement(A + "path", new XAttribute("w", Emu(geometry.W)), new XAttribute("h", Emu(geometry.H)), new XAttribute("fill", "none"),
                new XElement(A + "moveTo", new XElement(A + "pt",
                    new XAttribute("x", Emu(radius + radius * Math.Cos(start * Math.PI / 180))), new XAttribute("y", Emu(radius + radius * Math.Sin(start * Math.PI / 180))))),
                new XElement(A + "arcTo", new XAttribute("wR", Emu(radius)), new XAttribute("hR", Emu(radius)),
                    new XAttribute("stAng", Angle(((start % 360) + 360) % 360)), new XAttribute("swAng", Angle(sweep))));
            spPr.Add(new XElement(A + "custGeom", new XElement(A + "avLst"), new XElement(A + "gdLst"), new XElement(A + "ahLst"), new XElement(A + "cxnLst"),
                new XElement(A + "rect", new XAttribute("l", 0), new XAttribute("t", 0), new XAttribute("r", 0), new XAttribute("b", 0)),
                new XElement(A + "pathLst", path)));
        }
        else if (geometry.Line)
        {
            spPr.Add(new XElement(A + "custGeom", new XElement(A + "avLst"), new XElement(A + "gdLst"), new XElement(A + "ahLst"), new XElement(A + "cxnLst"),
                new XElement(A + "rect", new XAttribute("l", "l"), new XAttribute("t", "t"), new XAttribute("r", "r"), new XAttribute("b", "b")),
                new XElement(A + "pathLst", new XElement(A + "path", new XAttribute("w", 1), new XAttribute("h", 2), new XAttribute("fill", "none"),
                    new XElement(A + "moveTo", new XElement(A + "pt", new XAttribute("x", 0), new XAttribute("y", 1))),
                    new XElement(A + "lnTo", new XElement(A + "pt", new XAttribute("x", 1), new XAttribute("y", 1)))))));
        }
        else
            spPr.Add(new XElement(A + "prstGeom", new XAttribute("prst", geometry.Preset!), new XElement(A + "avLst", geometry.Adjust)));

        var hidden = HideGeometry(node);
        if (hidden)
            spPr.Add(new XElement(A + "noFill"), new XElement(A + "ln", new XElement(A + "noFill")));
        else if (geometry.Line)
        {
            var line = new XElement(A + "ln");
            if (geometry.HeadArrow)
                line.Add(new XElement(A + "headEnd", new XAttribute("type", "arrow")));
            if (geometry.TailArrow)
                line.Add(new XElement(A + "tailEnd", new XAttribute("type", "arrow")));
            spPr.Add(new XElement(A + "noFill"), line);
        }
        // The label's 3D properties, where the style definition sets any (PowerPoint writes them only then).
        if (!hidden && styling.StyleElement(label, "scene3d") is { } scene && !DefaultScene(scene))
            spPr.Add(new XElement(A + "scene3d", scene.Elements()));
        if (!hidden && styling.StyleElement(label, "sp3d") is { } sp3d && (sp3d.HasAttributes || sp3d.HasElements))
            spPr.Add(new XElement(A + "sp3d", sp3d.Attributes(), sp3d.Elements()));
        // Formatting saved with the data point whose text the shape shows (a node's own fill or line), then the one
        // saved with the shape's presentation point, override the style; shapes without geometry stay invisible
        // (measured: LibreOffice's smartart-cycle-matrix, the quadrant of B1 filled and the box of B2 outlined in
        // accent 6).
        static bool IsFill(XElement e) => e.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal);
        foreach (var own in new[] { hidden ? null : node.Text.FirstOrDefault()?.Element.Element(D + "spPr"), node.Saved?.Element.Element(D + "spPr") })
        {
            foreach (var element in own?.Elements().Where(e => e.Name.LocalName != "xfrm") ?? [])
            {
                foreach (var replaced in spPr.Elements().Where(e => e.Name == element.Name || IsFill(element) && IsFill(e)).ToList())
                    replaced.Remove();
                spPr.Add(new XElement(element));
            }
        }

        var style = Style(label, index, textLabel, textIndex, styling, geometry.Line);
        // A style of its own that somebody gave a point or a shape takes the place of its label's (measured).
        if (((hidden ? null : node.Text.FirstOrDefault()?.PropertySet?.Element(D + "style")) ?? node.Saved?.PropertySet?.Element(D + "style")) is { } chosen)
            style.ReplaceNodes(style.Elements().Select(e => chosen.Element(e.Name) is { } given ? new XElement(given) : e).ToList());
        var named = new XElement(P + "cNvPr", new XAttribute("id", 0), new XAttribute("name", ""));
        if (node.Text.FirstOrDefault() is { } worded && Described(worded.Element) is { } said)
            named.Add(said.Attributes().Where(a => a.Name.LocalName is "descr" or "title").Select(a => new XAttribute(a)));
        var shape = new XElement(P + "sp",
            new XAttribute("modelId", modelId ?? node.Saved?.Id ?? "{generated-" + number.ToString(CultureInfo.InvariantCulture) + "}"),
            new XElement(P + "nvSpPr", named, new XElement(P + "cNvSpPr"), new XElement(P + "nvPr")),
            spPr, style);

        if (textNode != null)
        {
            var (primary, secondary) = FontSizes(textNode);
            var body = TextBody.Build(textNode, primary, secondary);
            if (listStyle != null)
                Styling.ApplyListStyle(body, textNode.Text, listStyle);
            // The label's text properties of the style definition go into the body (measured: the 3d9 quick style's
            // a:sp3d extrusion in PowerPoint's drawings).
            if ((styling.StyleElement(textLabel, "txPr") ?? styling.StyleElement(label, "txPr")) is { HasElements: true } txPr)
                body.Element(A + "bodyPr")?.Add(txPr.Elements().Select(e => new XElement(e)));
            body.Name = P + "txBody";
            shape.Add(body);
            // A text node without a box of its own lays its text out in the shape showing it, as it is fitted there (see
            // Fitting.Check: a pyramid's level showing its text node's text, its text in the level's text rectangle).
            var shown = textNode == node || textNode.W * textNode.H <= 1e-9 ? geometry : GeometryOf(textNode) ?? geometry;
            shape.Add(TextTransform(geometry, shown, textNode));
        }
        return shape;
    }

    /// <summary>What a point says to those who do not see its shape (dgm14:cNvPr, descr and title); null for nothing.</summary>
    internal static XElement? Described(XElement point) =>
        point.Element(D + "extLst")?.Elements(A + "ext").FirstOrDefault(e => string.Equals((string?)e.Attribute("uri"), DescribedUri, StringComparison.OrdinalIgnoreCase))?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvPr");

    internal const string DescribedUri = "{E40237B7-FDA0-4F09-8148-C483321AD2D9}";

    /// <summary>
    /// The text rectangle (p:txXfrm, EMU): the text node's geometry's text rectangle turned with its shape about its
    /// center, the text turned by its own rule, written relative to the turn of the shape that shows it.
    /// </summary>
    static XElement TextTransform(Geometry shape, Geometry text, LayoutNode textNode)
    {
        var (l, t, r, b) = TextRect(text);
        var (cx, cy) = (text.X + text.W / 2, text.Y + text.H / 2);
        // The rectangle's center turns with the text node's shape about that shape's center.
        var (dx, dy) = ((l + r) / 2 - text.W / 2, (t + b) / 2 - text.H / 2);
        var angle = text.Rotation * Math.PI / 180;
        var (ox, oy) = (cx + dx * Math.Cos(angle) - dy * Math.Sin(angle), cy + dx * Math.Sin(angle) + dy * Math.Cos(angle));
        var (width, height) = (r - l, b - t);
        var turn = TextTurn(textNode, text.Rotation);
        // Text turned by a quarter relative to its rectangle runs along the rectangle's other side.
        if (Math.Abs(Math.IEEERemainder(turn - text.Rotation, 180)) is > 45 and <= 135)
            (width, height) = (height, width);
        var relative = turn - shape.Rotation;
        return new XElement(P + "txXfrm",
            Math.Abs(relative) > 1e-9 ? new XAttribute("rot", Angle(relative)) : null,
            new XElement(A + "off", new XAttribute("x", Emu(ox - width / 2)), new XAttribute("y", Emu(oy - height / 2))),
            new XElement(A + "ext", new XAttribute("cx", Emu(Math.Max(0, width))), new XAttribute("cy", Emu(Math.Max(0, height)))));
    }

    static bool DefaultScene(XElement scene)
    {
        var camera = scene.Element(A + "camera");
        var light = scene.Element(A + "lightRig");
        return (camera == null || (string?)camera.Attribute("prst") == "orthographicFront" && !camera.HasElements)
               && (light == null || (string?)light.Attribute("rig") == "threePt" && (string?)light.Attribute("dir") is null or "t" && !light.HasElements);
    }

    /// <summary>The style references of a label with the colors of its color lists for the shape's index.</summary>
    static XElement Style(string label, (int Index, int Count) index, string textLabel, (int Index, int Count) textIndex, Styling styling, bool line)
    {
        var references = styling.Style(label);
        XElement Reference(string name, string list, string fallbackIndex)
        {
            var reference = references?.Element(A + name);
            var color = styling.Color(label, list, index.Index, index.Count)
                        ?? reference?.Elements().FirstOrDefault()
                        ?? new XElement(A + "scrgbClr", new XAttribute("r", 0), new XAttribute("g", 0), new XAttribute("b", 0));
            return new XElement(A + name, new XAttribute("idx", (string?)reference?.Attribute("idx") ?? fallbackIndex), new XElement(color));
        }
        var fontReference = styling.Style(textLabel)?.Element(A + "fontRef") ?? references?.Element(A + "fontRef");
        var fontColor = styling.Color(textLabel, "txFillClrLst", textIndex.Index, textIndex.Count)
                        ?? styling.Color(label, "txFillClrLst", index.Index, index.Count)
                        ?? fontReference?.Elements().FirstOrDefault()
                        ?? references?.Element(A + "fontRef")?.Elements().FirstOrDefault();
        var font = new XElement(A + "fontRef", new XAttribute("idx", (string?)fontReference?.Attribute("idx") ?? "minor"), fontColor != null ? new XElement(fontColor) : null);
        // A connector line takes its color from the line list (the fill list colors block arrows).
        return new XElement(P + "style",
            Reference("lnRef", "linClrLst", line ? "1" : "0"),
            Reference("fillRef", "fillClrLst", "1"),
            Reference("effectRef", "effectClrLst", "0"),
            font);
    }
}
