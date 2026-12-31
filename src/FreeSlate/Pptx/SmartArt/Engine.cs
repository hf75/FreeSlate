using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Text;

namespace FreeSlate.Pptx.SmartArt;

/// <summary>
/// Lays out a SmartArt diagram without a saved drawing (catalog: smartart.layout). The layout tree is instantiated for
/// the data model and its constraints evaluated at the diagram's size; then every node, given its box by its parent's
/// algorithm, evaluates its constraint list again, so that its children's values follow its actual size (lengths that
/// follow font sizes stay), and its algorithm places them: composite where their values put them, lin one after the
/// other, snake in rows, cycle around a circle, hierarchies as trees, pyramids in levels, connectors between the nodes
/// they join. A composite takes the room of its children's bounding box (measured: process3's composite, 1000 times as
/// high as wide, is as high as its shapes); lin and snake apply their rules on their children's size when they do not
/// fit (lin by halving the step, snake in 32nds of the way), shrink them uniformly when they still do not, and align
/// them by the room they actually take; a composite root's drawing is centered in the frame. The text is then fitted by
/// the rules and the diagram laid out again with the fitted values until nothing changes. Lengths in millimeters.
/// </summary>
public static class Engine
{
    public const double PtPerMm = 72 / 25.4;

    /// <summary>
    /// Lays out the diagram in a frame of <paramref name="width"/> × <paramref name="height"/> points; with
    /// <paramref name="measure"/> (a text body laid out in a width, points) the text is fitted by the rules.
    /// </summary>
    public static LayoutNode Layout(XElement layoutDef, DataModel model, double width, double height, Func<XElement, double, LaidOutText>? measure = null)
    {
        var root = new LayoutTree(layoutDef, model).Root;
        var (w, h) = (width / PtPerMm, height / PtPerMm);
        var pins = new Pins { Measure = measure };
        Run(root, w, h, pins);
        if (measure != null)
        {
            for (var round = 0; round < 32 && Fitting.Fit(root, measure, pins); round++)
                Run(root, w, h, pins);
        }
        Reconnect(root, pins);
        // A composite root's drawing, where it fits the frame with the root's own connectors, is centered in it
        // (measured: AccentedPicture's picture and descriptions, pyramid2, funnel1; gear1's arrows reach beyond the
        // frame, its gears stay; the roots that align their children themselves, lin and snake, keep it where they put
        // it, IncreasingCircleProcess's at the top).
        if (root.AlgorithmType == "composite" && Bounds(root) is var drawn
            && Union(drawn, root.Children.Where(c => c.AlgorithmType == "conn" && c.W + c.H > 0).Select(c => (c.X, c.Y, c.W, c.H))) is var all
            && all.W <= w + 1e-6 && all.H <= h + 1e-6)
            Translate(root, (w - drawn.W) / 2 - drawn.X, (h - drawn.H) / 2 - drawn.Y);
        Move(root, w, h, pins);
        return root;
    }

    /// <summary>
    /// Moves the shapes somebody moved by hand from where the layout puts them, by parts of the size it gives them, or of the
    /// room between them and their neighbor in a line (custLinFactNeighborX, custLinFactNeighborY), but not out of the
    /// diagram, with those that go with them; their connectors join them there. The points of a circle move only on it and
    /// from its middle (custRadScaleInc, custRadScaleRad; measured with Excel, five layouts and circles of three to five).
    /// </summary>
    static void Move(LayoutNode root, double w, double h, Pins pins)
    {
        var moves = new List<(LayoutNode Node, double X, double Y)>();
        foreach (var node in root.Descendants().Where(n => n.With == null && n.Changes is { Moves: true }))
        {
            var (change, parent) = (node.Changes!, node.Parent!);
            if (parent.AlgorithmType == "cycle")
            {
                if (!node.Values.TryGetValue("ringX", out var ringX) || !node.Values.TryGetValue("ringY", out var ringY))
                    continue;
                var turn = change.Around * node.Values["ringStep"] / 2 * Math.PI / 180;
                var (toX, toY) = (change.Radius * (ringX * Math.Cos(turn) - ringY * Math.Sin(turn)), change.Radius * (ringX * Math.Sin(turn) + ringY * Math.Cos(turn)));
                Add(toX - ringX, toY - ringY);
                continue;
            }
            var (width, height) = (node.W / (node.FactorX > 0 ? node.FactorX : 1), node.H / (node.FactorY > 0 ? node.FactorY : 1));
            var across = (parent.Param("linDir") ?? "fromL") is "fromL" or "fromR";
            var line = parent.AlgorithmType == "lin" ? parent.Children.Where(c => !IsTransition(c) && c.AlgorithmType != "conn").ToList() : [];
            var at = line.IndexOf(node);
            var beside = at < 0 ? null : line.ElementAtOrDefault(at + 1) ?? line.ElementAtOrDefault(at - 1);
            double Room(bool x) => beside == null ? x ? width : height
                : x ? Math.Max(beside.X - node.X - node.W, node.X - beside.X - beside.W) : Math.Max(beside.Y - node.Y - node.H, node.Y - beside.Y - beside.H);
            Add(change.MoveX * width + change.BesideX * (across ? Room(true) : width), change.MoveY * height + change.BesideY * (across ? height : Room(false)));

            void Add(double dx, double dy) =>
                moves.Add((node, Math.Clamp(node.X + dx, Math.Min(0, node.X), Math.Max(w - node.W, node.X)) - node.X,
                    Math.Clamp(node.Y + dy, Math.Min(0, node.Y), Math.Max(h - node.H, node.Y)) - node.Y));
        }
        if (moves.Count == 0)
            return;
        var moved = new HashSet<LayoutNode>();
        foreach (var (node, dx, dy) in moves)
        {
            foreach (var one in node.Parent!.Descendants().Where(n => n.With == node).Prepend(node))
            {
                Translate(one, dx, dy);
                moved.UnionWith(one.Descendants().Prepend(one));
            }
        }
        foreach (var connector in root.Descendants().Where(n => n.AlgorithmType == "conn").ToList())
        {
            var (start, end) = Ends(connector);
            if ((start == null || !moved.Contains(start)) && (end == null || !moved.Contains(end)))
                continue;
            // The distance of a bend is one of the hierarchy, which has been scaled since.
            if (Finite(connector, "bendDist") is { } bend)
                connector.Values["bendDist"] = bend * connector.Scale;
            Connector(connector, pins);
        }
    }

    /// <summary>
    /// Connectors that join a node outside their parent's subtree are placed again once every node stands where its
    /// ancestors moved it (measured: SubStepProcess's lines from a step's circle, beside the column of its sub-steps,
    /// to the middle of the rows' sides).
    /// </summary>
    static void Reconnect(LayoutNode root, Pins pins)
    {
        static bool Within(LayoutNode node, LayoutNode ancestor)
        {
            for (var n = node; n != null; n = n.Parent)
                if (n == ancestor)
                    return true;
            return false;
        }
        foreach (var connector in root.Descendants().Where(n => n.AlgorithmType == "conn").ToList())
        {
            if (connector.Parent is not { AlgorithmType: not ("hierRoot" or "hierChild") } parent)
                continue;
            var (start, end) = Ends(connector);
            if (start != null && end != null && (!Within(start, parent) || !Within(end, parent)))
                Connector(connector, pins);
        }
    }

    /// <summary>Lays the tree out from scratch with the values the fitting fixed.</summary>
    static void Run(LayoutNode root, double w, double h, Pins pins)
    {
        foreach (var node in root.Descendants().Prepend(root))
        {
            node.Values.Clear();
            node.Rotation = 0;
            node.Scale = 1;
            node.Placed = false;
            (node.X, node.Y, node.W, node.H) = (0, 0, 0, 0);
        }
        root.Values["w"] = w;
        root.Values["h"] = h;
        Constraints.Evaluate(root, pins);
        Place(root, 0, 0, w, h, pins);
    }

    static double Value(LayoutNode node, string type, double fallback = 0) =>
        Constraints.Get(node, type) is { } v && double.IsFinite(v) ? v : fallback;

    static double? Finite(LayoutNode node, string type) =>
        Constraints.Get(node, type) is { } v && double.IsFinite(v) ? v : null;

    static double? Number(string? text) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null;

    static bool IsTransition(LayoutNode node) => node.Point.IsTransition;

    /// <summary>Gives a node its box: its list is evaluated again for that size, then its algorithm places its children.</summary>
    static void Place(LayoutNode node, double x, double y, double w, double h, Pins pins)
    {
        // A composite keeps its aspect ratio (width : height) within its box, centered.
        var (fw, fh) = Fitted(node, w, h);
        (x, y, w, h) = (x + (w - fw) / 2, y + (h - fh) / 2, fw, fh);
        (node.X, node.Y, node.W, node.H) = (x, y, w, h);
        node.Placed = true;
        node.Values["w"] = w;
        node.Values["h"] = h;
        Constraints.EvaluateFollowers(node, pins);
        Constraints.EvaluateList(node, pins);
        foreach (var child in node.Children)
            Constraints.EvaluateOwn(child, pins);
        switch (node.AlgorithmType)
        {
            case "lin":
                Linear(node, pins);
                break;
            case "snake":
                Snake(node, pins);
                break;
            case "cycle":
                Cycle(node, pins);
                break;
            case "hierRoot" or "hierChild":
                Hierarchy(node, pins);
                break;
            case "pyra":
                Pyramid(node, pins);
                break;
            default:
                Composite(node, pins);
                break;
        }
        // Connectors are placed between the nodes their parent placed (a hierarchy places its own).
        if (node.AlgorithmType is not ("hierRoot" or "hierChild"))
        {
            var connectors = node.Children.Where(c => c.AlgorithmType == "conn").ToList();
            foreach (var child in connectors)
                Connector(child, pins);
            // Connectors an equ constraint without a value makes equal in their distance take the shortest one's
            // (measured: bProcess2's triangles, all as long as between its first circle and the next allows).
            foreach (var constraint in node.Constraints.Where(c => (string?)c.Attribute("type") == "connDist" && (string?)c.Attribute("op") == "equ"
                         && c.Attribute("val") == null && c.Attribute("refType") == null))
            {
                var group = Constraints.Targets(node, (string?)constraint.Attribute("for"), (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType"))
                    .Where(connectors.Contains).Where(c => c.Values.ContainsKey("connDist")).ToList();
                if (group.Count < 2)
                    continue;
                var shortest = group.Min(c => c.Values["connDist"]);
                foreach (var connector in group)
                {
                    connector.Values["connDistEqu"] = shortest;
                    Connector(connector, pins);
                }
            }
        }
    }

    /// <summary>
    /// A child's box in its parent's (l, t, r, b, ctrX, ctrY, w, h; where no size is given, as far as the parent's box
    /// reaches from the given edge, else the parent's size; measured: PictureLineup's captions, from half their
    /// composite's height down to its bottom), each value moved by its offset (wOff, bOff …, measured: chevron2's
    /// descriptions as wide as the row less its title, wOff −1 title width, and ending half a title width above its
    /// bottom, bOff). One scaled by hand keeps the middle of the box it would have, and one that goes with it moves as far
    /// as its corner does (measured: the invisible box an organization chart's lines start from, in the corner of its text's).
    /// </summary>
    static (double X, double Y, double W, double H) ChildRect(LayoutNode child, double parentW, double parentH)
    {
        double? Raw(string type) =>
            child.Values.TryGetValue(type, out var v) && double.IsFinite(v)
                ? v + (child.Values.TryGetValue(type + "Off", out var o) && double.IsFinite(o) ? o : 0)
                : null;
        var (l, r, ctrX, w) = (Raw("l"), Raw("r"), Raw("ctrX"), Raw("w"));
        var (t, b, ctrY, h) = (Raw("t"), Raw("b"), Raw("ctrY"), Raw("h"));
        var (fx, fy) = (child.FactorX, child.FactorY);
        (w, h) = (fx > 0 ? w / fx : w, fy > 0 ? h / fy : h);
        var cw = w ?? (l is { } left ? (r is { } right ? right - left : parentW > 0 ? parentW - left : 0) : r is { } r0 && parentW > 0 ? r0 : parentW);
        var ch = h ?? (t is { } top ? (b is { } bottom ? bottom - top : parentH > 0 ? parentH - top : 0) : b is { } b0 && parentH > 0 ? b0 : parentH);
        var cx = l ?? (ctrX is { } cX ? cX - cw / 2 : r is { } rr ? rr - cw : 0);
        var cy = t ?? (ctrY is { } cY ? cY - ch / 2 : b is { } bb ? bb - ch : 0);
        if (child.With is { } leader && leader.Parent == child.Parent && fx > 0 && fy > 0 && (fx != 1 || fy != 1))
        {
            var lead = ChildRect(leader, parentW, parentH);
            return (cx + lead.W * (1 / fx - 1) / 2, cy + lead.H * (1 / fy - 1) / 2, cw * fx, ch * fy);
        }
        return (cx + (cw - cw * fx) / 2, cy + (ch - ch * fy) / 2, cw * fx, ch * fy);
    }

    /// <summary>The composite algorithm: the children where their values put them in the node's box.</summary>
    static void Composite(LayoutNode node, Pins pins)
    {
        var first = true;
        foreach (var child in node.Children.Where(c => c.AlgorithmType != "conn"))
        {
            // Values that refer to the size of a node placed meanwhile follow its laid-out size (see
            // Constraints.Referenced): the list is evaluated again before each further child.
            if (!first)
            {
                Constraints.EvaluateList(node, pins);
                Constraints.EvaluateOwn(child, pins);
            }
            first = false;
            // A child of the root taller than the diagram is as high as it, a square one keeping its shape, and the values
            // referring to it follow (measured: target3's outer circle, 0.6 of the width, no taller than the diagram).
            if (node.Parent == null && node.H > 0
                && child.Values.TryGetValue("h", out var tall) && double.IsFinite(tall) && tall > node.H + 1e-9)
            {
                var square = child.Values.TryGetValue("w", out var wide) && Math.Abs(wide - tall) < 1e-6;
                pins.Set(child, "h", node.H);
                if (square)
                    pins.Set(child, "w", node.H);
                Constraints.EvaluateList(node, pins);
                Constraints.EvaluateOwn(child, pins);
            }
            var (cx, cy, cw, ch) = KeepRatioBounds(node, child, ChildRect(child, node.W, node.H));
            Place(child, node.X + cx, node.Y + cy, cw, ch, pins);
            // A composite in it whose place nothing gives keeps its shapes where they were in the middle, somebody having
            // made one larger or smaller (measured: balance1's two titles).
            if (child.AlgorithmType == "composite" && !new[] { "l", "r", "ctrX" }.Any(child.Values.ContainsKey) && Changed(child) is var changed)
                Translate(child, child.X + child.W / 2 - changed.X - changed.W / 2, 0);
        }
    }

    /// <summary>
    /// A child that takes its composite's box keeps the bounds the composite sets between the child's width and height
    /// by giving up room across, centered: w ≥ 2 h leaves a box as wide as the composite and half as high (measured:
    /// CircularPictureCallout's callouts, 840 × 420 in the middle of an 840 × 460 diagram).
    /// </summary>
    static (double X, double Y, double W, double H) KeepRatioBounds(LayoutNode node, LayoutNode child, (double X, double Y, double W, double H) rect)
    {
        if (child.Values.ContainsKey("w") || child.Values.ContainsKey("h"))
            return rect;
        foreach (var constraint in node.Constraints)
        {
            var op = (string?)constraint.Attribute("op");
            var (type, refType) = ((string?)constraint.Attribute("type"), (string?)constraint.Attribute("refType"));
            if (op is not ("gte" or "lte") || (string?)constraint.Attribute("for") != "ch" || (string?)constraint.Attribute("refFor") != "ch"
                || (string?)constraint.Attribute("forName") != (string?)constraint.Attribute("refForName")
                || !(type == "w" && refType == "h" || type == "h" && refType == "w")
                || !Constraints.Targets(node, "ch", (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType")).Contains(child))
                continue;
            var fact = Number((string?)constraint.Attribute("fact")) ?? 1;
            if (fact <= 0)
                continue;
            var (value, reference) = type == "w" ? (rect.W, rect.H) : (rect.H, rect.W);
            if (op == "gte" && value < fact * reference - 1e-9)
            {
                // The value cannot outgrow the box: what it refers to shrinks.
                var shrunk = value / fact;
                rect = type == "w" ? rect with { Y = rect.Y + (rect.H - shrunk) / 2, H = shrunk } : rect with { X = rect.X + (rect.W - shrunk) / 2, W = shrunk };
            }
            else if (op == "lte" && value > fact * reference + 1e-9)
            {
                var limited = fact * reference;
                rect = type == "w" ? rect with { X = rect.X + (rect.W - limited) / 2, W = limited } : rect with { Y = rect.Y + (rect.H - limited) / 2, H = limited };
            }
        }
        return rect;
    }

    /// <summary>
    /// The room a node takes in its parent's layout, relative to its own origin, from its current values: its size; for
    /// a composite the bounding box of its children; for a lin node without a finite size its children one after the
    /// other; <paramref name="pins"/> are the layout's, with which a hierarchy arranges its subtree.
    /// </summary>
    static (double X, double Y, double W, double H) Extent(LayoutNode node, Pins pins)
    {
        // A hierarchy takes the room of its tree arranged in the units of its constraints (measured: hierarchy5's tree
        // in a lin node with fallback 2D, scaled to fit it).
        if (IsHierarchy(node))
        {
            var box = Arrange(node, pins);
            return (box.X - node.X, box.Y - node.Y, box.W, box.H);
        }
        var (w, h) = (Finite(node, "w"), Finite(node, "h"));
        var children = node.Children.Where(c => c.AlgorithmType != "conn").ToList();
        if (node.AlgorithmType is "composite" && children.Count > 0)
        {
            var (pw, ph) = (w ?? 0, h ?? 0);
            // A composite kept to its aspect ratio takes the room of its children in the box it keeps (measured:
            // TitlePictureLineup's pictures, as wide as half their height, in a row as wide as the diagram).
            if (Fitted(node, pw, ph) is var (aw, ah) && (aw != pw || ah != ph))
            {
                (node.Values["w"], node.Values["h"]) = (aw, ah);
                Constraints.EvaluateList(node, pins);
                foreach (var child in node.Children)
                {
                    Constraints.EvaluateOwn(child, pins);
                    Refresh(child, pins);
                }
                (pw, ph) = (aw, ah);
            }
            double minX = double.MaxValue, minY = double.MaxValue, maxX = double.MinValue, maxY = double.MinValue;
            foreach (var child in children)
            {
                var (cx, cy, cw, ch) = KeepRatioBounds(node, child, ChildRect(child, pw, ph));
                var e = child.Children.Count > 0 ? Extent(child, pins) : (0, 0, cw, ch);
                // A tree fits its box, as it will be placed in it.
                if (IsHierarchy(child) && cw > 0 && ch > 0 && e.W > 0 && e.H > 0)
                {
                    var fit = Math.Min(1, Math.Min(cw / e.W, ch / e.H));
                    e = ((cw - e.W * fit) / 2, (ch - e.H * fit) / 2, e.W * fit, e.H * fit);
                }
                // A lin child without a size of its own takes the composite's box and shrinks its children into it
                // (measured: lProcess2's inner lists, as high as their composites, their items shrunk to fit).
                if (child.AlgorithmType == "lin")
                {
                    if (Finite(child, "w") == null && !Grows(child, "w"))
                        (e.X, e.W) = (0, cw);
                    if (Finite(child, "h") == null && !Grows(child, "h"))
                        (e.Y, e.H) = (0, ch);
                }
                minX = Math.Min(minX, cx + e.X);
                minY = Math.Min(minY, cy + e.Y);
                maxX = Math.Max(maxX, cx + e.X + e.W);
                maxY = Math.Max(maxY, cy + e.Y + e.H);
            }
            if (pw != (w ?? 0) || ph != (h ?? 0))
                (node.Values["w"], node.Values["h"]) = (w ?? 0, h ?? 0);
            return (minX, minY, maxX - minX, maxY - minY);
        }
        var (growsW, growsH) = (Grows(node, "w"), Grows(node, "h"));
        // A lin node all of whose children stay narrower across its own line takes the room of the widest, centered
        // (measured: SubStepProcess' column of sub-steps, 0.77 of its width, between the step circles; hProcess3's
        // columns keep their box with a spacer as wide as them).
        if (node.AlgorithmType == "lin" && children.Count > 0 && w is { } boxW && h is { } boxH && !growsW && !growsH)
        {
            var vertical = (node.Param("linDir") ?? "fromL") is "fromT" or "fromB";
            var across = children.Max(c => ChildRect(c, boxW, boxH) is var r ? vertical ? r.W : r.H : 0);
            var full = vertical ? boxW : boxH;
            if (across > 0 && across < full - 1e-6)
                return vertical ? ((boxW - across) / 2, 0, across, boxH) : (0, (boxH - across) / 2, boxW, across);
        }
        if (node.AlgorithmType == "lin" && children.Count > 0 && (w == null || h == null || growsW || growsH))
        {
            var horizontal = (node.Param("linDir") ?? "fromL") is "fromL" or "fromR";
            children = Placed(node, horizontal);
            var extents = children.Select(c => Extent(c, pins)).ToList();
            var along = Reach(children, extents.Select(e => horizontal ? e.W : e.H).ToList(), Value(node, "sp"));
            var across = extents.Max(e => horizontal ? e.H : e.W);
            var (ew, eh) = horizontal ? (along, across) : (across, along);
            return (0, 0, w is { } fw ? growsW ? Math.Max(fw, ew) : fw : ew, h is { } fh ? growsH ? Math.Max(fh, eh) : fh : eh);
        }
        // A leaf's own size, its offsets added (ChildRect).
        var (_, _, ow, oh) = ChildRect(node, 0, 0);
        return (0, 0, ow, oh);
    }

    /// <summary>A placed lin node's room: its box, narrowed across its line to its children where all are narrower (see Extent).</summary>
    static (double X, double Y, double W, double H) LinRoom(LayoutNode node)
    {
        var box = (node.X, node.Y, node.W, node.H);
        if (Grows(node, "w") || Grows(node, "h"))
            return box;
        var kids = node.Children.Where(c => c.AlgorithmType != "conn" && c.Placed).ToList();
        if (kids.Count == 0)
            return box;
        // Along its line too (measured: vList5's rows, a node without children no wider than its parent text, stand
        // at the left with nodeHorzAlign l, in the middle with ctr and at the right with r, whatever the row's
        // direction and horzAlign; local/vlist-*).
        var (x, w) = Narrower(kids.Min(k => Math.Min(k.X, k.X + k.W)), kids.Max(k => Math.Max(k.X, k.X + k.W)), node.X, node.W);
        var (y, h) = Narrower(kids.Min(k => Math.Min(k.Y, k.Y + k.H)), kids.Max(k => Math.Max(k.Y, k.Y + k.H)), node.Y, node.H);
        return (x, y, w, h);
    }

    /// <summary>The span from low to high where it lies within the node's span and is shorter, else the node's.</summary>
    static (double Start, double Length) Narrower(double low, double high, double start, double length) =>
        high - low > 0 && high - low < length - 1e-6 && low >= start - 1e-6 && high <= start + length + 1e-6 ? (low, high - low) : (start, length);

    /// <summary>
    /// Whether a lin node grows with its content in a dimension (w, h): a rule lets it (type w val INF, measured:
    /// hierarchy4's rows of boxes as wide as the boxes under them), or a lin child of it grows so.
    /// </summary>
    static bool Grows(LayoutNode node, string type) =>
        node.AlgorithmType == "lin"
        && (node.Rules.Any(r => (string?)r.Attribute("type") == type && (string?)r.Attribute("val") == "INF")
            || node.Children.Any(c => c.AlgorithmType == "lin" && Grows(c, type)));

    /// <summary>
    /// The room a placed subtree takes: the boxes of its nodes that draw (a shape type) and of its leaves, else its own
    /// box.
    /// </summary>
    static (double X, double Y, double W, double H) Bounds(LayoutNode node)
    {
        double minX = double.MaxValue, minY = double.MaxValue, maxX = double.MinValue, maxY = double.MinValue;
        foreach (var n in node.Descendants().Prepend(node))
        {
            // Leaves count drawn or not (measured: AlternatingCircleProcess's anchors, invisible and as high as their
            // items, keep the items' circles level), but not a line or a tree that has nothing to arrange (measured: the
            // names beside a tree over bands, where there are none, the tree in the middle of the diagram).
            if ((string?)n.Shape?.Attribute("type") is null or "none" && (n == node || n.Children.Count > 0 || n.AlgorithmType is "lin" or "snake" or "cycle" or "hierChild" or "hierRoot")
                || InConnector(n, node))
                continue;
            minX = Math.Min(minX, Math.Min(n.X, n.X + n.W));
            minY = Math.Min(minY, Math.Min(n.Y, n.Y + n.H));
            maxX = Math.Max(maxX, Math.Max(n.X, n.X + n.W));
            maxY = Math.Max(maxY, Math.Max(n.Y, n.Y + n.H));
        }
        return minX == double.MaxValue ? (node.X, node.Y, node.W, node.H) : (minX, minY, maxX - minX, maxY - minY);
    }

    /// <summary>
    /// Whether a node is a connector or inside one, below <paramref name="top"/>: its text takes no room of its own
    /// (measured: hierarchy5's connector texts, left where a previous layout put them).
    /// </summary>
    static bool InConnector(LayoutNode node, LayoutNode top)
    {
        for (var n = node; n != null; n = n.Parent)
        {
            if (n.AlgorithmType == "conn")
                return true;
            if (n == top)
                break;
        }
        return false;
    }

    static void Translate(LayoutNode node, double dx, double dy)
    {
        if (Math.Abs(dx) < 1e-12 && Math.Abs(dy) < 1e-12)
            return;
        foreach (var n in node.Descendants().Prepend(node))
        {
            n.X += dx;
            n.Y += dy;
        }
    }

    /// <summary>
    /// Places a child scaled by <paramref name="factor"/>: its own size scaled (a composite's as wide as its own width,
    /// as high as its room unless it has a sensible height of its own), its room's corner at the origin.
    /// </summary>
    static void PlaceScaled(LayoutNode child, (double X, double Y, double W, double H) extent, double factor, Pins pins)
    {
        child.Scale = factor;
        var w = Finite(child, "w") ?? extent.X + extent.W;
        var h = Finite(child, "h") ?? extent.Y + extent.H;
        (w, h) = Fitted(child, w, h);
        if (child.AlgorithmType == "composite" && h > 100 * Math.Max(w, 1e-6))
            h = extent.Y + extent.H;
        Place(child, -extent.X * factor, -extent.Y * factor, w * factor, h * factor, pins);
    }

    /// <summary>
    /// Places a child at its own size, its room's corner at the origin, and then scales the laid-out subtree by
    /// <paramref name="factor"/> (measured: hList9's columns, laid out by the unscaled width of the circles beside them,
    /// then scaled with the whole row to fit).
    /// </summary>
    static void PlaceThenScale(LayoutNode child, (double X, double Y, double W, double H) extent, double factor, Pins pins)
    {
        var w = Finite(child, "w") ?? extent.X + extent.W;
        var h = Finite(child, "h") ?? extent.Y + extent.H;
        (w, h) = Fitted(child, w, h);
        if (child.AlgorithmType == "composite" && h > 100 * Math.Max(w, 1e-6))
            h = extent.Y + extent.H;
        Place(child, -extent.X, -extent.Y, w, h, pins);
        ScaleSubtree(child, factor, 0, 0);
        // Values that follow the nodes' sizes (margins of a fraction of the width) follow the scaled sizes (measured:
        // venn3's circles, their margins 0.156 of their width as drawn).
        foreach (var n in child.Descendants().Prepend(child))
        {
            (n.Values["w"], n.Values["h"]) = (n.W, n.H);
            Constraints.EvaluateOwnValues(n, pins);
        }
    }

    /// <summary>Scales a laid-out subtree about a point: positions, sizes, elbows and the nodes' scale.</summary>
    static void ScaleSubtree(LayoutNode node, double factor, double ox, double oy)
    {
        foreach (var n in node.Descendants().Prepend(node))
        {
            n.X = ox + (n.X - ox) * factor;
            n.Y = oy + (n.Y - oy) * factor;
            n.W *= factor;
            n.H *= factor;
            n.Scale *= factor;
            ScaleElbow(n, factor);
        }
    }

    /// <summary>
    /// A child's size across a line once it has its length along it: what its own constraints make of the new length
    /// (h = 0.6 w follows), or null where they give the across size no relation to it.
    /// </summary>
    static double? Derived(LayoutNode child, string across, string along, double length)
    {
        foreach (var constraint in child.Constraints)
        {
            if ((string?)constraint.Attribute("for") is not (null or "" or "self") || (string?)constraint.Attribute("type") != across
                || (string?)constraint.Attribute("refType") != along || constraint.Attribute("refFor") != null)
                continue;
            var fact = double.TryParse((string?)constraint.Attribute("fact"), NumberStyles.Float, CultureInfo.InvariantCulture, out var f) && double.IsFinite(f) ? f : 1;
            return length * fact * Uneven(child, across, along);
        }
        return null;
    }

    /// <summary>How much more somebody scaled a node one way than the other.</summary>
    static double Uneven(LayoutNode node, string across, string along) => node.Factor(along) is > 0 and var other ? node.Factor(across) / other : 1;

    /// <summary>
    /// A child's value of a type that its parent's list takes from a sibling already placed, from the sibling as placed
    /// (its laid-out width or height times the factor), or null.
    /// </summary>
    static double? SiblingReference(LayoutNode node, LayoutNode child, string type)
    {
        foreach (var constraint in node.Constraints)
        {
            if ((string?)constraint.Attribute("type") != type || (string?)constraint.Attribute("refFor") != "ch"
                || (string?)constraint.Attribute("refType") is not ("w" or "h")
                || !Constraints.Targets(node, (string?)constraint.Attribute("for"), (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType")).Contains(child))
                continue;
            var reference = Constraints.Targets(node, "ch", (string?)constraint.Attribute("refForName"), (string?)constraint.Attribute("refPtType")).FirstOrDefault(r => r.Placed && r != child);
            if (reference == null)
                continue;
            var fact = Number((string?)constraint.Attribute("fact")) is { } f && double.IsFinite(f) ? f : 1;
            var (length, theirs) = (string?)constraint.Attribute("refType") == "w" ? (reference.W, reference.FactorX) : (reference.H, reference.FactorY);
            return length / (theirs > 0 ? theirs : 1) * fact * child.Factor(type);
        }
        return null;
    }

    /// <summary>A node's own lte bound on its size across a line by its length along it (h &lt;= 1.2 w), for a length.</summary>
    static double? UpperAcross(LayoutNode child, string across, string along, double length)
    {
        foreach (var constraint in child.Constraints)
        {
            if ((string?)constraint.Attribute("for") is not (null or "" or "self") || (string?)constraint.Attribute("op") != "lte"
                || (string?)constraint.Attribute("type") != across || (string?)constraint.Attribute("refType") != along || constraint.Attribute("refFor") != null)
                continue;
            var fact = Number((string?)constraint.Attribute("fact")) is { } f && double.IsFinite(f) ? f : 1;
            return length * fact * Uneven(child, across, along);
        }
        return null;
    }

    static double Align(string? alignment, double room, double size) => alignment switch
    {
        "l" or "t" => 0,
        "r" or "b" => room - size,
        _ => (room - size) / 2,
    };

    /// <summary>
    /// The linear algorithm: the children one after another (linDir) by the room they take; where they do not fit the
    /// node, its rules on their length apply first, then they shrink uniformly. The row is aligned in the node along
    /// (horzAlign on a horizontal line; centered) and across (vertAlign; as wide as its widest child), each child across
    /// the row (nodeVertAlign; centered). Negative room (a negative height) overlaps the neighbors.
    /// </summary>
    static void Linear(LayoutNode node, Pins pins)
    {
        var direction = node.Param("linDir") ?? "fromL";
        var horizontal = direction is "fromL" or "fromR";
        var children = Placed(node, horizontal);
        if (children.Count == 0)
            return;
        var (boxAlong, boxAcross) = horizontal ? (node.W, node.H) : (node.H, node.W);
        var ruled = new Dictionary<LayoutNode, double?>();
        // The children's subtrees evaluated for the sizes this node's box gives them before they are measured (measured:
        // SubStepProcess' rows, as high as their texts at the width the column has once the line is scaled).
        foreach (var child in children)
            Refresh(child, pins);
        var extents = ApplyRules(node, children, horizontal, boxAlong, boxAcross, pins, ruled);
        // sp after the rules: it may follow a value they changed (TextCardSideLineWideImage's, 0.12 of the cards' height).
        var gap = Value(node, "sp");
        var along = Reach(children, extents.Select(e => horizontal ? e.W : e.H).ToList(), gap);
        double factor;
        // A tree alone on the line fits and centers itself in the node (measured: hierarchy5's tree, centered in a line
        // aligned to the left).
        if (children.Count == 1 && IsHierarchy(children[0]))
        {
            Place(children[0], node.X, node.Y, node.W, node.H, pins);
            foreach (var (child, before) in ruled)
            {
                if (before is { } value)
                    pins.Set(child, horizontal ? "w" : "h", value);
                else
                    pins.Remove(child, horizontal ? "w" : "h");
            }
            return;
        }
        if (node.Param("fallback") == "2D")
        {
            var across = extents.Max(e => horizontal ? e.H : e.W);
            factor = Math.Min(along > 0 ? boxAlong / along : 1, across > 0 ? boxAcross / across : 1);
            if (!double.IsFinite(factor) || factor <= 0)
                factor = 1;
            for (var i = 0; i < children.Count; i++)
                PlaceThenScale(children[i], extents[i], factor, pins);
        }
        else
        {
            // The children shrink along the line to fit it; across they keep what their constraints make of their new
            // length (a height that follows the width follows it), all shrinking further only where they stick out
            // (measured: VerticalActionList's rows keep the full width while their heights shrink).
            var shrink = along > boxAlong && along > 0 ? boxAlong / along : 1;
            // A composite takes across what its children need at the length the line leaves it, not at the one it asked for
            // (measured: chevrons as high as 0.4 of their unit's width over texts half as high as the diagram, three units
            // sharing its width).
            if (shrink < 1)
            {
                for (var i = 0; i < children.Count; i++)
                {
                    if (AtLength(children[i], horizontal ? "w" : "h", shrink, pins) is { } settled)
                        extents[i] = horizontal ? (settled.X / shrink, settled.Y, settled.W / shrink, settled.H) : (settled.X, settled.Y / shrink, settled.W, settled.H / shrink);
                }
            }
            var sizes = new List<(double Along, double Across)>();
            for (var i = 0; i < children.Count; i++)
            {
                var (alongType, acrossType) = horizontal ? ("w", "h") : ("h", "w");
                var length = (horizontal ? extents[i].W : extents[i].H) * shrink;
                var cross = horizontal ? extents[i].H : extents[i].W;
                // A composite takes the room of its children, whose lengths follow it where they relate to it. A size across
                // the text's fitting made larger holds, shrunk with the line (measured: Word's steps with subpoints, all as
                // high as the highest text needs, up to their rule's 1.6 of their height).
                if (shrink < 1 && children[i].AlgorithmType != "composite" && Derived(children[i], acrossType, alongType, length) is { } derived)
                    cross = pins.TryGet(children[i], acrossType, out var fitted) ? Math.Max(derived, fitted * shrink) : derived;
                // A composite's own bound across by its length holds for its new length (measured: NumberedTitleCard-
                // List's cards, h <= 1.2 w, as high as 1.2 times the width the row leaves them).
                if (children[i].AlgorithmType == "composite" && UpperAcross(children[i], acrossType, alongType, length) is { } cap)
                    cross = Math.Min(cross, cap);
                sizes.Add((length, cross));
            }
            // A composite without a size across, its content following its length, takes as much less room across as
            // along (measured: hProcess10's pictures and texts, w 0.86 of their composite, leaving the arrows between
            // them their full share).
            var widest = sizes.Select((z, i) => shrink < 1 && children[i].AlgorithmType == "composite"
                && Finite(children[i], horizontal ? "h" : "w") == null ? z.Across * shrink : z.Across / Taller(children[i])).Max();
            // One made larger by hand may stick out (measured: hList3's columns, one 1.1 of the others' height).
            double Taller(LayoutNode child) => Math.Max(1, child.Factor(horizontal ? "h" : "w"));
            var more = widest > boxAcross && widest > 0 ? boxAcross / widest : 1;
            // Children sticking out across only lose what sticks out (measured: hierarchy4's column, three rows high in a
            // one-row-high diagram, keeps its full width while its rows shrink to fit it), unless their size across
            // follows their length (h = 0.6 w): those shrink with the row's widest.
            factor = shrink * (children.Any(c => c.AlgorithmType is "lin" or "snake") ? 1 : more);
            for (var i = 0; i < children.Count; i++)
            {
                var (alongType, acrossType) = horizontal ? ("w", "h") : ("h", "w");
                var clamp = children[i].AlgorithmType is "lin" or "snake" || Derived(children[i], acrossType, alongType, sizes[i].Along) == null;
                var (length, cross) = clamp
                    ? (sizes[i].Along, Math.Min(sizes[i].Across, boxAcross * Taller(children[i])))
                    : (sizes[i].Along * more, sizes[i].Across * more);
                var e = extents[i];
                var (w, h) = horizontal ? (length, cross) : (cross, length);
                var (sx, sy) = (e.W > 0 ? w / e.W : factor, e.H > 0 ? h / e.H : factor);
                children[i].Scale = horizontal ? sx : sy;
                var (ow, oh) = (Finite(children[i], "w") ?? e.X + e.W, Finite(children[i], "h") ?? e.Y + e.H);
                (ow, oh) = Fitted(children[i], ow, oh);
                // A size across taken from a sibling placed before follows the sibling as placed (measured: hProcess7's
                // spacers as high as the cards their own bound lowered).
                if (SiblingReference(node, children[i], horizontal ? "h" : "w") is { } placedAcross)
                {
                    if (horizontal && sy > 0)
                        oh = placedAcross / sy;
                    else if (!horizontal && sx > 0)
                        ow = placedAcross / sx;
                }
                if (Grows(children[i], "w"))
                    ow = Math.Max(ow, e.X + e.W);
                if (Grows(children[i], "h"))
                    oh = Math.Max(oh, e.Y + e.H);
                if (children[i].AlgorithmType == "composite" && oh > 100 * Math.Max(ow, 1e-6))
                    oh = e.Y + e.H;
                // A composite shrunk along the line takes its content's room along it (measured: vList3's rows, their
                // pictures as high as wide, shrunk with the row and their composites as high as them).
                if (children[i].AlgorithmType == "composite" && (horizontal ? sx : sy) < 1 - 1e-9)
                {
                    if (horizontal)
                        ow = Math.Min(ow, e.W);
                    else
                        oh = Math.Min(oh, e.H);
                }
                Place(children[i], -e.X * sx, -e.Y * sy, ow * sx, oh * sy, pins);
            }
        }

        // The rules' values hold for this layout only (a value pinned before stays).
        foreach (var (child, before) in ruled)
        {
            if (before is { } value)
                pins.Set(child, horizontal ? "w" : "h", value);
            else
                pins.Remove(child, horizontal ? "w" : "h");
        }

        // A lin child takes the room of its box (measured: hProcess3's columns, their text below a spacer that draws
        // nothing) or, where all its children are narrower across its line, of them (see Extent), any other the room
        // its drawn shapes take.
        var bounds = children.Select(c => c.AlgorithmType == "lin" ? LinRoom(c) : Bounds(c)).ToList();
        var total = Reach(children, bounds.Select(b => horizontal ? b.W : b.H).ToList(), gap * factor);
        var order = (direction is "fromR" or "fromB" ? Enumerable.Range(0, children.Count).Reverse() : Enumerable.Range(0, children.Count)).ToList();
        double After(int k) => k + 1 < order.Count && Spaced(children[order[k]], children[order[k + 1]]) ? gap * factor : 0;
        // The row's room along: from where it starts, or the farthest back a child of negative length reaches, to where
        // it ends (measured: hProcess3's arrow, drawn back over the row from its end, starts the row at the node's left).
        var (low, reach) = (0.0, 0.0);
        for (var k = 0; k < order.Count; k++)
        {
            var size = horizontal ? bounds[order[k]].W : bounds[order[k]].H;
            low = Math.Min(low, reach + Math.Min(0, size));
            reach += size + After(k);
        }
        total -= low;
        var start = Align(horizontal ? node.Param("horzAlign") : node.Param("vertAlign"), boxAlong, total) - low;
        var crossAlignment = horizontal ? node.Param("nodeVertAlign") : node.Param("nodeHorzAlign");
        // The row across: as wide as its widest child, aligned in the node (vertAlign on a horizontal line), each child
        // aligned in it (nodeVertAlign).
        var row = bounds.Max(b => horizontal ? b.H : b.W);
        var rowOffset = Align(horizontal ? node.Param("vertAlign") : node.Param("horzAlign"), boxAcross, row);
        var position = start;
        for (var k = 0; k < order.Count; k++)
        {
            var i = order[k];
            var b = bounds[i];
            var (size, cross) = horizontal ? (b.W, b.H) : (b.H, b.W);
            var offset = rowOffset + Align(crossAlignment, row, cross);
            if (horizontal)
                Translate(children[i], node.X + position - b.X, node.Y + offset - b.Y);
            else
                Translate(children[i], node.X + offset - b.X, node.Y + position - b.Y);
            position += size + After(k);
        }
    }

    /// <summary>
    /// The room a composite with a size of its own both ways takes once its line has shrunk it, its children evaluated for
    /// that length; null for any other node, and where the children along the line do not simply shrink with it.
    /// </summary>
    static (double X, double Y, double W, double H)? AtLength(LayoutNode node, string along, double shrink, Pins pins)
    {
        if (node.AlgorithmType != "composite" || node.Param("ar") != null || Finite(node, "w") is not { } || Finite(node, "h") is not { } || Finite(node, along) is not { } whole)
            return null;
        void Set(double length)
        {
            node.Values[along] = length;
            Constraints.EvaluateList(node, pins);
            foreach (var child in node.Children)
            {
                Constraints.EvaluateOwn(child, pins);
                Refresh(child, pins);
            }
        }
        var before = Extent(node, pins);
        Set(whole * shrink);
        var after = Extent(node, pins);
        Set(whole);
        var (had, has) = along == "w" ? (before.W, after.W) : (before.H, after.H);
        return Math.Abs(has - had * shrink) < 1e-6 * Math.Max(had, 1) ? after : null;
    }

    /// <summary>
    /// The children a line places: the connectors only where they are given a size, which then takes room between the
    /// others (measured: lProcess1's arrows in its columns; lines given a length along a column alone).
    /// </summary>
    static List<LayoutNode> Placed(LayoutNode node, bool horizontal) =>
        node.Children.Where(c => c.AlgorithmType != "conn" || Constraints.Get(c, "w") != null || !horizontal && Constraints.Get(c, "h") != null).ToList();

    /// <summary>
    /// Whether sp separates two neighbors on a line: not where a transition's node (a spacer) is one of them (measured:
    /// TextCardSideLineWideImage's cards, 0.12 of their height apart by spacers and sp alike, apart by that once).
    /// </summary>
    static bool Spaced(LayoutNode a, LayoutNode b) => !IsTransition(a) && !IsTransition(b);

    /// <summary>
    /// How far a row of children reaches along its line from its start: the farthest end, where a child of negative
    /// length steps back over the ones before it (measured: hList9's rows, their circles stepping back under the
    /// descriptions, fitted by the farthest description).
    /// </summary>
    static double Reach(List<LayoutNode> children, List<double> sizes, double gap)
    {
        double position = 0, far = 0;
        for (var i = 0; i < sizes.Count; i++)
        {
            far = Math.Max(far, Math.Max(position, position + sizes[i]));
            position += sizes[i] + (i + 1 < sizes.Count && Spaced(children[i], children[i + 1]) ? gap : 0);
        }
        return far;
    }


    /// <summary>A composite's size kept to its aspect ratio (ar, width : height) within a size; any other node's as given.</summary>
    static (double W, double H) Fitted(LayoutNode node, double w, double h)
    {
        if (node.AlgorithmType == "composite" && Number(node.Param("ar")) is > 0 and var ar && w > 0 && h > 0)
            return w / h > ar ? (h * ar, h) : (w, w / ar);
        return (w, h);
    }

    /// <summary>Evaluates the lists under a node again for its values (as its layout would, without placing it).</summary>
    public static void Refresh(LayoutNode node, Pins? pins)
    {
        if (node.Children.Count == 0)
            return;
        Constraints.EvaluateList(node, pins);
        foreach (var child in node.Children)
        {
            Constraints.EvaluateOwn(child, pins);
            Refresh(child, pins);
        }
    }

    /// <summary>How close to the room the rules bring the children's length: a point (mm).</summary>
    const double CloseEnough = 1 / PtPerMm;

    /// <summary>
    /// Applies a lin node's rules on its children's length along the line (w on a horizontal line) while they do not
    /// fit it, in order: each lowers its targets' value toward its limit (val, or fact times what the value refers to,
    /// see <see cref="Constraints.Reference(LayoutNode, LayoutNode, string)"/>) by halving the step, up to twelve
    /// times, until the children fit with less than a point to spare, keeping the largest value that fits; the values
    /// that follow it are evaluated again (measured: hProcess3's columns, w toward 0, end at
    /// 987/4096 of their width with 0.6 pt to spare, process3's at 279/1024 with 0.83 pt). The values are pinned for the
    /// children's layout (<paramref name="ruled"/>); the children's extents with them.
    /// </summary>
    static List<(double X, double Y, double W, double H)> ApplyRules(LayoutNode node, List<LayoutNode> children, bool horizontal, double box, double across, Pins pins, Dictionary<LayoutNode, double?> ruled)
    {
        var type = horizontal ? "w" : "h";
        Fitting.Grow(node, pins);
        var extents = children.Select(c => Extent(c, pins)).ToList();
        double Left() => box - Reach(children, extents.Select(e => horizontal ? e.W : e.H).ToList(), Value(node, "sp"));
        bool Fits() => Left() >= -1e-9;
        // A font size rule also applies while a child is larger across the line than the node (measured: hList1's
        // columns, title and description sized from the font, at 31 pt in a frame 182.5 pt high; LibreOffice's
        // smartart-dir).
        bool FitsAcross()
        {
            if (across <= 0)
                return true;
            // The children evaluated once more, so that values depending on bounds their own lists apply settle (a
            // description placed below its title's height once the title's h <= 0.4 w has lowered it).
            foreach (var child in children)
            {
                Constraints.EvaluateOwn(child, pins);
                Refresh(child, pins);
            }
            // Strictly (measured: 31 pt, not 32 that would leave the columns 0.26 mm too high).
            return children.Select(c => Extent(c, pins)).All(e => (horizontal ? e.H : e.W) <= across + 1e-6);
        }
        foreach (var rule in node.Rules)
        {
            var fontRule = (string?)rule.Attribute("type") == "primFontSz";
            if (Fits() && (!fontRule || FitsAcross()))
            {
                if (FitsAcross())
                    break;
                continue;
            }
            // A font size rule lowers its targets' size in whole points to the largest that lets the children fit, the
            // values that follow it evaluated again (measured: list1's titles at 44 pt, their rows as high as it makes
            // them); the size stays pinned for the text's own fitting.
            if ((string?)rule.Attribute("type") == "primFontSz")
            {
                var texts = Constraints.Targets(node, (string?)rule.Attribute("for"), (string?)rule.Attribute("forName"), (string?)rule.Attribute("ptType"))
                    .Where(t => t.AlgorithmType == "tx").ToList();
                if (texts.Count == 0)
                    continue;
                var largest = (int)Math.Floor(texts.Max(TextBody.PrimaryFont) + 1e-9);
                var smallest = (int)Math.Ceiling(Number((string?)rule.Attribute("val")) is { } lowest && double.IsFinite(lowest) ? lowest
                    : Number((string?)rule.Attribute("fact")) is { } part && double.IsFinite(part) ? part * largest : 5);
                if (smallest >= largest)
                    continue;
                void Size(int size)
                {
                    foreach (var text in texts)
                    {
                        pins.Set(text, "primFontSz", size);
                        text.Values["primFontSz"] = size;
                    }
                    Constraints.EvaluateList(node, pins);
                    // Twice, as for FitsAcross: values depending on bounds the children's own lists apply settle (measured:
                    // process3's descriptions below their titles' h <= 0.4 w, the composites keeping the row's width).
                    for (var pass = 0; pass < 2; pass++)
                    {
                        foreach (var child in node.Children)
                        {
                            Constraints.EvaluateOwn(child, pins);
                            Refresh(child, pins);
                        }
                    }
                    Fitting.Grow(node, pins);
                    extents = children.Select(c => Extent(c, pins)).ToList();
                }
                var (low, high) = (smallest, largest);
                Size(low);
                if (!Fits() || !FitsAcross())
                    continue;
                while (low < high)
                {
                    var middle = (low + high + 1) / 2;
                    Size(middle);
                    if (Fits() && FitsAcross())
                        low = middle;
                    else
                        high = middle - 1;
                }
                Size(low);
                continue;
            }
            if ((string?)rule.Attribute("type") != type)
                continue;
            var targets = Constraints.Targets(node, (string?)rule.Attribute("for"), (string?)rule.Attribute("forName"), (string?)rule.Attribute("ptType"))
                .Where(children.Contains).ToList();
            var starts = targets.Select(t => Finite(t, type)).ToList();
            if (targets.Count == 0 || starts.Any(s => s == null))
                continue;
            var limits = starts.Select((s, i) => Number((string?)rule.Attribute("val")) is { } v && double.IsFinite(v) ? v
                : Number((string?)rule.Attribute("fact")) is { } f && double.IsFinite(f) ? f * (Constraints.Reference(node, targets[i], type) ?? s!.Value) : double.NaN).ToList();
            if (limits.Any(l => !double.IsFinite(l)) || limits.Select((l, i) => l >= starts[i]!.Value).All(b => b))
                continue;
            void Set(double share)
            {
                for (var i = 0; i < targets.Count; i++)
                {
                    var value = limits[i] + (starts[i]!.Value - limits[i]) * share;
                    if (!ruled.ContainsKey(targets[i]))
                        ruled[targets[i]] = pins.TryGet(targets[i], type, out var before) ? before : null;
                    pins.Set(targets[i], type, value);
                    targets[i].Values[type] = value;
                }
                Constraints.EvaluateList(node, pins);
                foreach (var child in node.Children)
                {
                    Constraints.EvaluateOwn(child, pins);
                    Refresh(child, pins);
                }
                Fitting.Grow(node, pins);
                extents = children.Select(c => Extent(c, pins)).ToList();
            }
            Set(0);
            if (!Fits())
                continue;
            var (fits, fails, spare) = (0.0, 1.0, Left());
            for (var step = 0; step < 12 && spare >= CloseEnough; step++)
            {
                var middle = (fits + fails) / 2;
                Set(middle);
                if (Fits())
                    (fits, spare) = (middle, Left());
                else
                    fails = middle;
            }
            Set(fits);
        }
        return extents;
    }

    /// <summary>
    /// The snake algorithm: the nodes in rows (or columns, flowDir col) of equal cells, as many per row as make them
    /// largest (more per row when equal), shrunk to fit but never grown, after the node's rules where they do not fit;
    /// within a row the cells keep the room of the spacers between them (the transitions' nodes, measured with bList2),
    /// else sp, and the rows sp apart; short rows centered with off ctr, else from the row's start and each row alignOff
    /// further (<see cref="SnakeLines"/>), the grid aligned in the node, growing from the corner grDir names, every other
    /// row reversed with contDir revDir.
    /// </summary>
    static void Snake(LayoutNode node, Pins pins)
    {
        var cells = node.Children.Where(c => !IsTransition(c) && c.AlgorithmType != "conn").ToList();
        if (cells.Count == 0)
            return;
        var columns = node.Param("flowDir") == "col";
        var n = cells.Count;
        List<(double X, double Y, double W, double H)> extents = [];
        double cw = 0, ch = 0, gap = 0, lineGap = 0;
        var best = (Factor: 0.0, Count: 1);
        var uneven = cells.Any(c => c.Descendants().Prepend(c).Any(n => n.FactorX != 1 || n.FactorY != 1));
        // The cells' size and spacing from their current values, and the arrangement that makes them largest.
        bool Measure()
        {
            extents = cells.Select(c => Extent(c, pins)).ToList();
            (cw, ch) = (extents.Max(e => e.X + e.W) - extents.Min(e => e.X), extents.Max(e => e.Y + e.H) - extents.Min(e => e.Y));
            if (cw <= 0 || ch <= 0)
                return false;
            var spacers = node.Children.Where(c => SnakeSpacer(c, columns)).Select(c => Extent(c, pins)).ToList();
            lineGap = Value(node, "sp");
            gap = spacers.Count > 0 ? spacers.Max(e => columns ? e.H : e.W) : lineGap;
            best = (0.0, 1);
            var fixedCount = SnakeBreak(node, n);
            if (uneven)
            {
                best.Factor = FlowFactor(node, extents, fixedCount, gap, lineGap, columns);
                return best.Factor > 0;
            }
            for (var count = fixedCount > 0 ? Math.Min(fixedCount, n) : 1; count <= (fixedCount > 0 ? Math.Min(fixedCount, n) : n); count++)
            {
                var (_, gw, gh) = SnakeArrange(node, extents, count, gap, lineGap, columns);
                var factor = Math.Min(node.W / gw, node.H / gh);
                if (factor > best.Factor * (1 + 1e-9))
                    best = (factor, count);
            }
            return true;
        }
        if (!Measure())
            return;
        var ruled = new Dictionary<(LayoutNode, string), double?>();
        if (best.Factor < 1 - 1e-9)
            SnakeRules(node, pins, ruled, () => Measure() && best.Factor >= 1 - 1e-9);
        // The cells shrink to fit, never grow (measured: the TextCard layouts' cards keep their size in a larger node).
        best.Factor = Math.Min(best.Factor, 1);
        var k = best.Factor;
        // Connectors between the cells shrink with them.
        foreach (var connector in node.Children.Where(c => c.AlgorithmType == "conn"))
            connector.Scale = k;
        SnakeGrid(node, cells, extents, k, uneven ? 0 : best.Count, columns, cw, ch, gap, lineGap, pins);
        foreach (var ((child, type), before) in ruled)
        {
            if (before is { } value)
                pins.Set(child, type, value);
            else
                pins.Remove(child, type);
        }
    }

    /// <summary>
    /// Places a snake's cells scaled by <paramref name="k"/> in a grid: as many per line as the breakpoint or the room
    /// allow, the spacing evaluated again for the placed cells (measured: PictureAccentBlocks' rows 0.113 of the placed
    /// cells' width apart), the grid aligned in the node (horzAlign, vertAlign; centered) and each line in the grid
    /// (horzAlign), the lines growing from the corner grDir names. Without a <paramref name="count"/> the cells are of
    /// different sizes (see <see cref="Flow"/>).
    /// </summary>
    static void SnakeGrid(LayoutNode node, List<LayoutNode> cells, List<(double X, double Y, double W, double H)> extents, double k, int count,
        bool columns, double cw, double ch, double gap, double lineGap, Pins pins)
    {
        var n = cells.Count;
        var fixedCount = SnakeBreak(node, n);
        var perLine = fixedCount > 0 ? fixedCount
            : columns
                ? Math.Max(count, (int)Math.Floor((node.H + gap * k) / ((ch + gap) * k) + 1e-6))
                : Math.Max(count, (int)Math.Floor((node.W + gap * k) / ((cw + gap) * k) + 1e-6));
        perLine = Math.Min(perLine, n);
        for (var i = 0; i < n; i++)
            PlaceScaled(cells[i], extents[i], k, pins);
        var (sgap, slineGap) = (gap * k, lineGap * k);
        // The spacing follows the placed cells where it refers to them (PictureAccentBlocks' sp, 0.113 of a cell's width:
        // of its width as placed, kept to its aspect ratio), else it shrinks with them (bProcess4's, 0.33 of the node's).
        if (PlacedReference(node, "sp") is { } placed)
        {
            slineGap = placed;
            if (!node.Children.Any(c => SnakeSpacer(c, columns)))
                sgap = slineGap;
        }
        var scaled = extents.Select(e => (e.X * k, e.Y * k, e.W * k, e.H * k)).ToList();
        var (boxes, w, h) = count == 0 ? Flow(node, scaled, fixedCount, (columns ? node.H : node.W) * (1 + 1e-9), sgap, slineGap, columns) : SnakeArrange(node, scaled, perLine, sgap, slineGap, columns);
        var (gx, gy) = (Align(node.Param("horzAlign"), node.W, w), Align(node.Param("vertAlign"), node.H, h));
        for (var i = 0; i < n; i++)
        {
            var (cell, e) = (cells[i], scaled[i]);
            var b = Bounds(cell);
            Translate(cell, node.X + gx + boxes[i].X + e.Item1 + (e.Item3 - b.W) / 2 - b.X, node.Y + gy + boxes[i].Y + e.Item2 + (e.Item4 - b.H) / 2 - b.Y);
        }
    }

    /// <summary>
    /// Arranges the cells of a snake where somebody made some larger or smaller than the others: each as long as it is, a
    /// line as high as its highest, its cells in its middle, broken where the room ends or after a fixed number (measured: of
    /// three boxes the first one half as wide again and alone in its line, the other two below it).
    /// </summary>
    static (List<(double X, double Y)> Boxes, double W, double H) Flow(LayoutNode node, List<(double X, double Y, double W, double H)> extents, int perLine, double room, double gap, double lineGap, bool columns)
    {
        double Along(int i) => columns ? extents[i].H : extents[i].W;
        double Across(int i) => columns ? extents[i].W : extents[i].H;
        var lines = new List<List<int>>();
        var length = 0.0;
        for (var i = 0; i < extents.Count; i++)
        {
            if (lines.Count == 0 || (perLine > 0 ? lines[^1].Count >= perLine : length + gap + Along(i) > room))
            {
                lines.Add([]);
                length = -gap;
            }
            lines[^1].Add(i);
            length += gap + Along(i);
        }
        var lengths = lines.Select(line => line.Sum(Along) + (line.Count - 1) * gap).ToList();
        var (whole, deep) = (lengths.Max(), lines.Sum(line => line.Max(Across)) + (lines.Count - 1) * lineGap);
        var (centered, grow) = (node.Param("off") == "ctr", node.Param("grDir") ?? "tL");
        var boxes = new (double X, double Y)[extents.Count];
        var across = 0.0;
        for (var k = 0; k < lines.Count; k++)
        {
            var reversed = node.Param("contDir") == "revDir" && k % 2 == 1;
            var at = centered ? Align(columns ? node.Param("vertAlign") : node.Param("horzAlign"), whole, lengths[k]) : reversed ? whole - lengths[k] : 0;
            var height = lines[k].Max(Across);
            foreach (var i in reversed ? Enumerable.Reverse(lines[k]) : lines[k])
            {
                var beside = across + (height - Across(i)) / 2;
                var (x, y) = columns ? (beside, at) : (at, beside);
                if (grow is "tR" or "bR")
                    x = (columns ? deep : whole) - x - extents[i].W;
                if (grow is "bL" or "bR")
                    y = (columns ? whole : deep) - y - extents[i].H;
                boxes[i] = (x - extents[i].X, y - extents[i].Y);
                at += Along(i) + gap;
            }
            across += height + lineGap;
        }
        return ([.. boxes], columns ? deep : whole, columns ? whole : deep);
    }

    /// <summary>The largest factor, up to 1, at which the cells of different sizes find room in their node (see <see cref="Flow"/>).</summary>
    static double FlowFactor(LayoutNode node, List<(double X, double Y, double W, double H)> extents, int perLine, double gap, double lineGap, bool columns)
    {
        bool Fits(double factor)
        {
            var (_, w, h) = Flow(node, extents, perLine, (columns ? node.H : node.W) / factor, gap, lineGap, columns);
            return w * factor <= node.W * (1 + 1e-9) && h * factor <= node.H * (1 + 1e-9);
        }
        if (Fits(1))
            return 1;
        var (low, high) = (0.0, 1.0);
        for (var i = 0; i < 40; i++)
        {
            var middle = (low + high) / 2;
            if (Fits(middle))
                low = middle;
            else
                high = middle;
        }
        return low;
    }

    /// <summary>
    /// The cells per line a snake's breakpoint sets: bkpt fixed, bkPtFixedVal (measured: PictureAccentBlocks' two per
    /// row); bkpt bal, the square root of their count rounded up (bProcess4's two in a column for two to four nodes, three
    /// for five to nine); else none, as many as make them largest.
    /// </summary>
    static int SnakeBreak(LayoutNode node, int n) => node.Param("bkpt") switch
    {
        "fixed" => Number(node.Param("bkPtFixedVal")) is >= 1 and var f ? (int)f : 2,
        "bal" => (int)Math.Ceiling(Math.Sqrt(n) - 1e-9),
        _ => 0,
    };

    /// <summary>
    /// Whether a snake's child spaces its cells along a line: a transition's node, a connector only given a size along
    /// the line (measured: bProcess4's arrows, a quarter of a cell high, apart its cells in a column).
    /// </summary>
    static bool SnakeSpacer(LayoutNode child, bool columns) =>
        IsTransition(child) && (child.AlgorithmType != "conn" || Constraints.Get(child, columns ? "h" : "w") != null);

    /// <summary>
    /// Arranges a snake's cells, given their extents (their content's offset from their box and its size), in lines of
    /// <paramref name="perLine"/>: each in a slot as large as all cells' content, in place in it by its box, the lines
    /// started as <see cref="SnakeLines"/> starts them, growing from the corner grDir names. Gives each cell's box offset
    /// from the corner of the room their content takes, and that room (measured: StepUpProcess' last step, without its
    /// arrow, a step lower at its top, the steps centered without it).
    /// </summary>
    static (List<(double X, double Y)> Boxes, double W, double H) SnakeArrange(LayoutNode node, List<(double X, double Y, double W, double H)> extents,
        int perLine, double gap, double lineGap, bool columns)
    {
        var n = extents.Count;
        var (ux, uy) = (extents.Min(e => e.X), extents.Min(e => e.Y));
        var (cw, ch) = (extents.Max(e => e.X + e.W) - ux, extents.Max(e => e.Y + e.H) - uy);
        var (cellAlong, cellAcross) = columns ? (ch, cw) : (cw, ch);
        var (starts, gridAlong) = SnakeLines(node, n, perLine, cellAlong, gap, columns);
        var gridAcross = starts.Count * cellAcross + (starts.Count - 1) * lineGap;
        var (gridW, gridH) = columns ? (gridAcross, gridAlong) : (gridAlong, gridAcross);
        var grow = node.Param("grDir") ?? "tL";
        var reverse = node.Param("contDir") == "revDir";
        var boxes = new List<(double X, double Y)>();
        var (minX, minY, maxX, maxY) = (double.MaxValue, double.MaxValue, double.MinValue, double.MinValue);
        for (var i = 0; i < n; i++)
        {
            var (line, index) = (i / perLine, i % perLine);
            var inLine = Math.Min(perLine, n - line * perLine);
            if (reverse && line % 2 == 1)
                index = inLine - 1 - index;
            var along = starts[line] + index * (cellAlong + gap);
            var across = line * (cellAcross + lineGap);
            var (x, y) = columns ? (across, along) : (along, across);
            if (grow is "tR" or "bR")
                x = gridW - x - cw;
            if (grow is "bL" or "bR")
                y = gridH - y - ch;
            var (bx, by) = (x - ux, y - uy);
            boxes.Add((bx, by));
            var e = extents[i];
            (minX, minY) = (Math.Min(minX, bx + e.X), Math.Min(minY, by + e.Y));
            (maxX, maxY) = (Math.Max(maxX, bx + e.X + e.W), Math.Max(maxY, by + e.Y + e.H));
        }
        return (boxes.Select(b => (b.X - minX, b.Y - minY)).ToList(), maxX - minX, maxY - minY);
    }

    /// <summary>
    /// Where each line of a snake with <paramref name="perLine"/> cells starts along the lines, and how far the lines
    /// reach: with off ctr each centered on the full lines (aligned by horzAlign, vertAlign for columns); else each from
    /// its start, alignOff of a cell and its spacing further than the one before (measured: StepUpProcess' steps 1.103
    /// of a cell's width with spacers of 0.103, PictureAccentBlocks' rows a cell further; bProcess3's and the
    /// TextCardSideLine layouts' short rows from the left), a reversed line (contDir revDir) from its far end (process5's).
    /// </summary>
    static (List<double> Starts, double Along) SnakeLines(LayoutNode node, int n, int perLine, double cell, double gap, bool columns)
    {
        var full = perLine * cell + (perLine - 1) * gap;
        var centered = node.Param("off") == "ctr";
        var step = centered ? 0 : Value(node, "alignOff") * (cell + gap);
        var reverse = node.Param("contDir") == "revDir";
        var (starts, ends) = (new List<double>(), new List<double>());
        for (var line = 0; line * perLine < n; line++)
        {
            var inLine = Math.Min(perLine, n - line * perLine);
            var length = inLine * cell + (inLine - 1) * gap;
            var start = centered
                ? Align(columns ? node.Param("vertAlign") : node.Param("horzAlign"), full, length)
                : line * step + (reverse && line % 2 == 1 ? full - length : 0);
            starts.Add(start);
            ends.Add(start + length);
        }
        var low = starts.Min();
        return (starts.Select(s => s - low).ToList(), ends.Max() - low);
    }

    /// <summary>
    /// A node's own value of a type that its constraint takes from a child, from the child as placed (its laid-out width
    /// or height times the factor), or null where the constraint refers to no placed child.
    /// </summary>
    static double? PlacedReference(LayoutNode node, string type)
    {
        foreach (var constraint in node.Constraints)
        {
            if ((string?)constraint.Attribute("type") != type || (string?)constraint.Attribute("for") is not (null or "" or "self")
                || (string?)constraint.Attribute("refFor") != "ch" || (string?)constraint.Attribute("refType") is not ("w" or "h"))
                continue;
            var reference = Constraints.Targets(node, "ch", (string?)constraint.Attribute("refForName"), (string?)constraint.Attribute("refPtType")).FirstOrDefault();
            if (reference is not { Placed: true })
                continue;
            var fact = Number((string?)constraint.Attribute("fact")) is { } f && double.IsFinite(f) ? f : 1;
            return (string?)constraint.Attribute("refType") switch
            {
                "w" => reference.W / (reference.FactorX > 0 ? reference.FactorX : 1) * fact,
                "h" => reference.H / (reference.FactorY > 0 ? reference.FactorY : 1) * fact,
                _ => null,
            };
        }
        return null;
    }

    /// <summary>
    /// Applies a snake node's rules on its children's size while they do not fit it at their own size, in order: each
    /// lowers its targets' value from where it is toward its limit (val, or fact times what the value refers to:
    /// radial5's nodes, 1.25 of the middle circle, a rule of fact 1 takes to 1 of it) in 32nds of the way,
    /// taking the first that fits (measured: MeetTheTeamCard's cards at 12/32 of the way from 50 mm to the row's width,
    /// MeetTheTeam's at 2/32; AccentedPicture's text widths grow the same way), the values that follow it evaluated
    /// again.
    /// </summary>
    static void SnakeRules(LayoutNode node, Pins pins, Dictionary<(LayoutNode, string), double?> ruled, Func<bool> fits)
    {
        foreach (var rule in node.Rules)
        {
            var type = (string?)rule.Attribute("type");
            if (type is not ("w" or "h"))
                continue;
            var targets = Constraints.Targets(node, (string?)rule.Attribute("for"), (string?)rule.Attribute("forName"), (string?)rule.Attribute("ptType"))
                .Where(node.Children.Contains).ToList();
            var starts = targets.Select(t => Finite(t, type)).ToList();
            if (targets.Count == 0 || starts.Any(v => v == null))
                continue;
            var limits = starts.Select((v, i) => Number((string?)rule.Attribute("val")) is { } l && double.IsFinite(l) ? l
                : Number((string?)rule.Attribute("fact")) is { } f && double.IsFinite(f) ? f * (Constraints.Reference(node, targets[i], type) ?? v!.Value) : double.NaN).ToList();
            if (limits.Any(l => !double.IsFinite(l)) || limits.Select((l, i) => l >= starts[i]!.Value).All(b => b))
                continue;
            for (var step = 31; step >= 0; step--)
            {
                for (var i = 0; i < targets.Count; i++)
                {
                    var value = limits[i] + (starts[i]!.Value - limits[i]) * step / 32;
                    if (!ruled.ContainsKey((targets[i], type)))
                        ruled[(targets[i], type)] = pins.TryGet(targets[i], type, out var before) ? before : null;
                    pins.Set(targets[i], type, value);
                    targets[i].Values[type] = value;
                }
                Constraints.EvaluateList(node, pins);
                foreach (var child in node.Children)
                {
                    Constraints.EvaluateOwn(child, pins);
                    Refresh(child, pins);
                }
                if (fits())
                    return;
            }
        }
    }

    /// <summary>
    /// The cycle algorithm: the children around a circle, from stAng (degrees clockwise from the top) over spanAng in
    /// equal steps (the last at the end of the span unless it is a full circle), the first in the middle with ctrShpMap
    /// fNode; the circle as small as keeps neighbors sibSp apart (chord = size + sibSp) and the ring sp away from the
    /// middle one; everything then scaled uniformly to fit the node and centered (measured with cycle2 and radial1 at 1
    /// to 7 nodes, within 0.3 pt). With rotPath alongPath the shapes turn with the circle.
    /// </summary>
    static void Cycle(LayoutNode node, Pins pins)
    {
        var cells = node.Children.Where(c => !IsTransition(c) && c.AlgorithmType != "conn").ToList();
        if (cells.Count == 0)
            return;
        var start = Number(node.Param("stAng")) ?? 0;
        var span = Number(node.Param("spanAng")) ?? 360;
        var center = node.Param("ctrShpMap") == "fNode" && cells.Count > 1 ? cells[0] : null;
        var ring = center != null ? cells.Skip(1).ToList() : cells;
        var n = ring.Count;
        var full = Math.Abs(Math.Abs(span) - 360) < 1e-9;
        var step = full ? span / n : n > 1 ? span / (n - 1) : 0;
        var alongPath = node.Param("rotPath") == "alongPath";
        static (double X, double Y) On(double degrees) => (Math.Sin(degrees * Math.PI / 180), -Math.Cos(degrees * Math.PI / 180));
        Dictionary<LayoutNode, (double X, double Y, double W, double H)> extents = [];
        // Shapes made larger or smaller by hand keep their places on the circle, which is as large as without that: only the
        // whole is centered by what they are now (measured with cycle2, one circle of three from 0.5 to 1.5 of its size).
        Dictionary<LayoutNode, (double X, double Y, double W, double H)> drawn = [];
        var places = new Dictionary<LayoutNode, (double X, double Y, double Angle)>();
        double radius = 0, minX = 0, minY = 0, bw = 0, bh = 0, factor = 1;
        double? spread = null;
        // How far a cell's outline is from its center toward a direction: the shape as laid out, not as turned along the
        // path (measured: arrow5's seven arrows, as far apart as their boxes upright need).
        double Exit(LayoutNode cell, double ux, double uy)
        {
            var (a, b) = (extents[cell].W / 2, extents[cell].H / 2);
            if ((string?)cell.Shape?.Attribute("type") == "ellipse")
                return a * b / Math.Max(Math.Sqrt(b * ux * b * ux + a * uy * a * uy), 1e-12);
            return Math.Min(Math.Abs(ux) > 1e-12 ? a / Math.Abs(ux) : double.MaxValue, Math.Abs(uy) > 1e-12 ? b / Math.Abs(uy) : double.MaxValue);
        }
        // The arrangement from the cells' current values, and the factor that fits it to the node.
        double Measure()
        {
            drawn = cells.ToDictionary(c => c, c => Extent(c, pins));
            extents = drawn.ToDictionary(e => e.Key, e => e.Key.Children.Count == 0 && e.Key.FactorX > 0 && e.Key.FactorY > 0 ? e.Value with { W = e.Value.W / e.Key.FactorX, H = e.Value.H / e.Key.FactorY } : e.Value);
            // The circle as small as keeps each two neighbors' outlines sibSp apart along the line between their
            // centers (measured: cycle7's boxes, half as high as wide, 0.65 of their width apart; cycle5's with its
            // spacers; cycle2's circles), each next but one at least touching (arrow5's and arrow1's arrows, up to 0.9 of
            // their width into each other, no further than that lets four to eight; three not at all), and the ring sp
            // away from the middle one likewise.
            radius = 0;
            for (var i = 0; n > 1 && Math.Abs(step) > 1e-9 && i < (full ? n : n - 1); i++)
            {
                var j = (i + 1) % n;
                var (p, q) = (On(start + i * step), On(start + j * step));
                var chord = Math.Sqrt((q.X - p.X) * (q.X - p.X) + (q.Y - p.Y) * (q.Y - p.Y));
                if (chord < 1e-9)
                    continue;
                var (ux, uy) = ((q.X - p.X) / chord, (q.Y - p.Y) / chord);
                var need = Exit(ring[i], ux, uy) + Exit(ring[j], -ux, -uy) + Value(node, "sibSp");
                radius = Math.Max(radius, need / chord);
            }
            for (var i = 0; n > 2 && Math.Abs(step) > 1e-9 && i < (full ? n : n - 2); i++)
            {
                var j = (i + 2) % n;
                var (p, q) = (On(start + i * step), On(start + j * step));
                var chord = Math.Sqrt((q.X - p.X) * (q.X - p.X) + (q.Y - p.Y) * (q.Y - p.Y));
                if (chord < 1e-9)
                    continue;
                var (ux, uy) = ((q.X - p.X) / chord, (q.Y - p.Y) / chord);
                radius = Math.Max(radius, (Exit(ring[i], ux, uy) + Exit(ring[j], -ux, -uy)) / chord);
            }
            if (center != null)
            {
                for (var i = 0; i < n; i++)
                {
                    var (ux, uy) = On(start + i * step);
                    radius = Math.Max(radius, Exit(center, ux, uy) + Exit(ring[i], -ux, -uy) + Value(node, "sp"));
                }
            }
            if (spread is { } wider)
                radius = Math.Max(radius, wider);
            // The cells' centers about the circle's center.
            places.Clear();
            if (center != null)
                places[center] = (0, 0, 0);
            for (var i = 0; i < n; i++)
            {
                var angle = start + i * step;
                var radians = angle * Math.PI / 180;
                places[ring[i]] = (radius * Math.Sin(radians), -radius * Math.Cos(radians), angle);
            }
            double maxX = double.MinValue, maxY = double.MinValue;
            (minX, minY) = (double.MaxValue, double.MaxValue);
            foreach (var (cell, (px, py, _)) in places)
            {
                var e = extents[cell];
                minX = Math.Min(minX, px - e.W / 2);
                maxX = Math.Max(maxX, px + e.W / 2);
                minY = Math.Min(minY, py - e.H / 2);
                maxY = Math.Max(maxY, py + e.H / 2);
            }
            // Curved connectors run along the circle where the span runs; in a ring with a diameter of its own their arcs
            // (0.65 of their thickness beyond it, 0.3 without arrowheads) take room too (measured: cycle1's around the
            // circle; VerticalCurvedList's along a quarter of it, as far as its points); not one from a point round to
            // itself (cycle3's), which is smaller.
            var arcs = Finite(node, "diam") is > 0
                ? node.Children.Where(c => c.AlgorithmType == "conn" && c.Param("connRout") is "curve" or "longCurve" && c.Param("dim") != "1D" && !Loops(c)).ToList()
                : [];
            if (arcs.Count > 0 && radius > 0)
            {
                var reach = radius + arcs.Max(c => (ArcHeads(c) ? 0.65 : 0.3) * Value(c, "h"));
                var sweep = full ? 360 : step * (n - 1);
                for (var k = 0; k <= 360; k++)
                {
                    var (ax, ay) = On(start + sweep * k / 360);
                    (minX, maxX) = (Math.Min(minX, ax * reach), Math.Max(maxX, ax * reach));
                    (minY, maxY) = (Math.Min(minY, ay * reach), Math.Max(maxY, ay * reach));
                }
            }
            (bw, bh) = (maxX - minX, maxY - minY);
            factor = Math.Min(bw > 0 ? node.W / bw : 1, bh > 0 ? node.H / bh : 1);
            if (!double.IsFinite(factor) || factor <= 0)
                factor = 1;
            return factor;
        }
        // Where it does not fit, the node's rules first (in 32nds, as a snake's; measured: radial4's middle circle,
        // w toward 0.27 of its value, at 30/32 of the way for two nodes and at the limit for one), then it shrinks.
        var ruled = new Dictionary<(LayoutNode, string), double?>();
        if (Measure() < 1 - 1e-9 && node.Rules.Count > 0)
        {
            SnakeRules(node, pins, ruled, () => Measure() >= 1 - 1e-9);
            Measure();
        }
        // A ring with room to spare spreads out until it fills the node, its shapes keeping their size (measured:
        // RadialCluster's nodes about its middle circle), at most to a diameter of its own (VerticalCurvedList's, 1.344
        // of its height, its points on a quarter of it; arrow5's, 1.1 of a node's width, too small to matter); nothing
        // grows.
        if (factor > 1 + 1e-9)
        {
            var most = Finite(node, "diam") is > 0 and var diameter ? diameter / 2 : radius + node.W + node.H;
            if ((n > 1 || n == 1 && center != null) && most > radius)
            {
                var (low, high) = (radius, most);
                spread = most;
                if (Measure() >= 1)
                    low = high;
                for (var i = 0; i < 50; i++)
                {
                    spread = (low + high) / 2;
                    if (Measure() >= 1)
                        low = spread.Value;
                    else
                        high = spread.Value;
                }
                spread = low;
                Measure();
            }
            factor = Math.Min(factor, 1);
        }
        if (cells.Any(c => drawn[c] != extents[c]))
        {
            (minX, minY) = (places.Min(p => p.Value.X - drawn[p.Key].W / 2), places.Min(p => p.Value.Y - drawn[p.Key].H / 2));
            (bw, bh) = (places.Max(p => p.Value.X + drawn[p.Key].W / 2) - minX, places.Max(p => p.Value.Y + drawn[p.Key].H / 2) - minY);
        }
        var (ox, oy) = (node.X + (node.W - bw * factor) / 2 - minX * factor, node.Y + (node.H - bh * factor) / 2 - minY * factor);
        foreach (var (cell, (px, py, angle)) in places)
        {
            PlaceScaled(cell, drawn[cell], factor, pins);
            var b = Bounds(cell);
            Translate(cell, ox + px * factor - (b.X + b.W / 2), oy + py * factor - (b.Y + b.H / 2));
            if (cell.Changes is { Moves: true } && cell != center)
                (cell.Values["ringX"], cell.Values["ringY"], cell.Values["ringStep"]) = (px * factor, py * factor, step);
            if (alongPath && cell != center)
                cell.Rotation = angle;
        }
        foreach (var connector in node.Children.Where(c => c.AlgorithmType == "conn"))
        {
            connector.Scale = factor;
            connector.Values["arcX"] = ox;
            connector.Values["arcY"] = oy;
            connector.Values["arcR"] = radius * factor;
            connector.Values["arcDir"] = Math.Sign(span == 0 ? 1 : span);
        }
        foreach (var ((child, type), before) in ruled)
        {
            if (before is { } value)
                pins.Set(child, type, value);
            else
                pins.Remove(child, type);
        }
    }

    /// <summary>
    /// The pyramid algorithm: the children as levels of equal height, the first at the top, as wide as their place in a
    /// triangle filling the node (linDir fromB: widening downwards; fromT: narrowing, the shapes turned upside down);
    /// the level shape (pyraLvlNode) a trapezoid whose sides continue the triangle's (adj = half a level's widening over
    /// its height; measured with pyramid1 and pyramid3 at 1 to 5 levels, exact). With a share for notes (pyraAcctRatio)
    /// the triangle takes the rest of the width at one side, and a level's notes (pyraAcctBkgdNode, pyraAcctTxNode) reach
    /// from its narrower edge to the other side, their edge along the triangle's, their text beside the level's wider
    /// edge (measured with subpoints at 2 to 4 levels, exact).
    /// </summary>
    static void Pyramid(LayoutNode node, Pins pins)
    {
        var levels = node.Children.Where(c => !IsTransition(c) && c.AlgorithmType != "conn").ToList();
        var n = levels.Count;
        if (n == 0)
            return;
        var downwards = (node.Param("linDir") ?? "fromB") == "fromT";
        var levelName = node.Param("pyraLvlNode");
        string?[] noteNames = [node.Param("pyraAcctBkgdNode"), node.Param("pyraAcctTxNode")];
        var before = node.Param("pyraAcctPos") == "bef";
        var triangle = node.W * (1 - Math.Clamp(Value(node, "pyraAcctRatio"), 0, 1));
        var middle = node.X + (before ? node.W - triangle / 2 : triangle / 2);
        var height = node.H / n;
        var step = triangle / n;
        for (var i = 0; i < n; i++)
        {
            var width = step * (downwards ? n - i : i + 1);
            var (x, y) = (middle - width / 2, node.Y + i * height);
            var level = levels[i];
            var shape = levelName != null ? level.Descendants().FirstOrDefault(d => d.Name == levelName) : null;
            var notes = level.Descendants().Where(d => d.Name != null && noteNames.Contains(d.Name)).ToList();
            if (level.AlgorithmType == "composite" && shape != null)
            {
                // The composite's children refer to the level's box (their placeholders are the algorithm's to set).
                foreach (var (type, value) in new[] { ("w", width), ("h", height), ("ctrX", width / 2), ("ctrY", height / 2) })
                    pins.Set(shape, type, value);
            }
            Place(level, x, y, width, height, pins);
            var narrow = width / 2 - step / 2;
            foreach (var note in notes)
            {
                var (from, to) = before ? (node.X, middle - narrow) : (middle + narrow, node.X + node.W);
                Place(note, from, y, to - from, height, pins);
                // The edge along the triangle is slanted: in from the outer corner at its wider end (shapes unturned).
                (note.Values["pyraNoteLeft"], note.Values["pyraNoteRight"]) = before == downwards ? (0.0, step / 2) : (step / 2, 0.0);
                if (!downwards)
                    note.Rotation = 180;
            }
            var target = shape ?? level;
            target.Values["pyraAdj"] = step / 2 / Math.Max(1e-9, Math.Min(width, height));
            if (downwards)
                target.Rotation = 180;
        }
    }

    static bool IsHierarchy(LayoutNode node) => node.AlgorithmType is "hierRoot" or "hierChild";

    /// <summary>
    /// A hierarchy (hierRoot and hierChild, catalog: smartart.layout): the tree arranged in the units of its constraints
    /// (each node's shape above its children's row, sp between the levels, sibSp between siblings, assistants on a level
    /// of their own beside the line down to the children), its connectors drawn, and the whole fitted into the top
    /// node's box, uniformly scaled and centered (measured with orgChart1 and hierarchy1: a parent centered over its
    /// first and last child, levels sp apart).
    /// </summary>
    static void Hierarchy(LayoutNode node, Pins pins)
    {
        var (bx, by, bw, bh) = (node.X, node.Y, node.W, node.H);
        var box = Arrange(node, pins);
        foreach (var connector in node.Descendants().Where(c => c.AlgorithmType == "conn"))
            Connector(connector, pins);
        box = Union(box, node.Descendants().Where(c => c.AlgorithmType == "conn" && c.W + c.H > 0).Select(c => (c.X, c.Y, c.W, c.H)));
        var factor = Math.Min(box.W > 0 ? bw / box.W : 1, box.H > 0 ? bh / box.H : 1);
        if (!double.IsFinite(factor) || factor <= 0)
            factor = 1;
        // The tree aligned in the node by its horzAlign and vertAlign (centered; measured: SquareAccentList's at the top).
        var (ox, oy) = (bx + Align(node.Param("horzAlign"), bw, box.W * factor), by + Align(node.Param("vertAlign"), bh, box.H * factor));
        foreach (var n in node.Descendants())
        {
            n.X = ox + (n.X - box.X) * factor;
            n.Y = oy + (n.Y - box.Y) * factor;
            n.W *= factor;
            n.H *= factor;
            n.Scale *= factor;
            ScaleElbow(n, factor);
        }
        // Values that follow the shapes' sizes follow them as drawn (measured: NameandTitleOrganizationalChart's names,
        // their bottom margin 0.4 of their height as drawn).
        foreach (var n in node.Descendants().Where(n => n.AlgorithmType == "tx" && !InConnector(n, node)))
        {
            (n.Values["w"], n.Values["h"]) = (n.W, n.H);
            Constraints.EvaluateOwnValues(n, pins);
        }
        (node.X, node.Y, node.W, node.H) = (bx, by, bw, bh);
    }

    static (double X, double Y, double W, double H) Union((double X, double Y, double W, double H) a, IEnumerable<(double X, double Y, double W, double H)> boxes)
    {
        var (minX, minY, maxX, maxY) = (a.X, a.Y, a.X + a.W, a.Y + a.H);
        foreach (var b in boxes)
        {
            minX = Math.Min(minX, b.X);
            minY = Math.Min(minY, b.Y);
            maxX = Math.Max(maxX, b.X + b.W);
            maxY = Math.Max(maxY, b.Y + b.H);
        }
        return (minX, minY, maxX - minX, maxY - minY);
    }

    /// <summary>Arranges a node of a hierarchy at the origin in the units of its constraints; its room afterwards.</summary>
    static (double X, double Y, double W, double H) Arrange(LayoutNode node, Pins pins)
    {
        if (node.AlgorithmType == "hierRoot")
            return ArrangeRoot(node, pins);
        if (node.AlgorithmType == "hierChild")
            return ArrangeRow(node, pins);
        var e = Extent(node, pins);
        var (w, h) = (Finite(node, "w") ?? e.X + e.W, Finite(node, "h") ?? e.Y + e.H);
        if (node.AlgorithmType == "composite" && h > 100 * Math.Max(w, 1e-6))
            h = e.Y + e.H;
        Place(node, 0, 0, w, h, pins);
        return Bounds(node);
    }

    /// <summary>
    /// A hierarchy root: its own shape (the first child that is not a hierarchy), below it the assistants' row (right of
    /// center: to the left of the line down) and the children's row, sp apart; the shape centered over the row's first
    /// and last shapes (hierAlign tCtr), at its left or right (tL, tR) or beside a column of children (lCtrCh, rCtrCh).
    /// </summary>
    static (double X, double Y, double W, double H) ArrangeRoot(LayoutNode node, Pins pins)
    {
        Constraints.EvaluateList(node, pins);
        (node.X, node.Y) = (0, 0);
        var own = node.Children.FirstOrDefault(c => !IsHierarchy(c) && c.AlgorithmType != "conn");
        var rows = node.Children.Where(c => c.AlgorithmType == "hierChild").ToList();
        // A row of assistants alone, beside one for the others (a tree without such a row takes them as any other point).
        var assistants = rows.Count > 1 ? rows.FirstOrDefault(r => r.Children.Count > 0 && r.Children.All(c => c.Point.Type is "asst" or "parTrans")) : null;
        var sp = Value(node, "sp");
        var align = node.Param("hierAlign") ?? "tCtr";
        var horizontal = align is "lCtrCh" or "rCtrCh" or "lT" or "lB" or "rT" or "rB";
        if (own != null)
            Arrange(own, pins);
        // Rows line up with the root's own box (a composite's, not the union of its shapes) and hang sp beyond its shapes
        // (measured: CirclePictureHierarchy's rows sp below the pictures, inside their composites).
        (double X, double Y, double W, double H) shape = own != null ? Changed(own) : (0, 0, 0, 0);
        var drawn = own != null ? Bounds(own) : shape;
        var (centerX, centerY) = (shape.X + shape.W / 2, shape.Y + shape.H / 2);
        var next = horizontal ? (align.StartsWith('l') ? drawn.X + drawn.W + sp : drawn.X - sp) : drawn.Y + drawn.H + sp;
        if (assistants != null && assistants.Children.Count > 0)
        {
            var a = ArrangeRow(assistants, pins);
            // The pairs on both sides of the line from the shape to its children (measured: orgChart1's left and right of
            // the line down; HorizontalOrganizationChart's above and below the line across, sp from the shape and from
            // the children).
            if (horizontal)
            {
                Translate(assistants, align.StartsWith('l') ? next - a.X : next - (a.X + a.W), centerY);
                next = align.StartsWith('l') ? next + a.W + sp : next - a.W - sp;
            }
            else
            {
                Translate(assistants, centerX, next - a.Y);
                next += a.H + sp;
            }
        }
        foreach (var row in rows.Where(r => r != assistants))
        {
            var r = ArrangeRow(row, pins);
            if (r.W <= 0 && r.H <= 0)
                continue;
            if (row.Param("secLinDir") != null)
            {
                // Pairs on both sides of the line, which runs through 0.
                Translate(row, !horizontal ? centerX : align.StartsWith('l') ? next - r.X : next - (r.X + r.W), horizontal ? centerY : next - r.Y);
                next = !horizontal ? next + r.H + sp : align.StartsWith('l') ? next + r.W + sp : next - r.W - sp;
                continue;
            }
            var heads = row.Children.Where(c => c.AlgorithmType != "conn").Select(Head).Where(h => h != null).ToList();
            if (horizontal)
            {
                // Children in a column beside the shape, centered on it by their first and last shapes.
                var middle = heads.Count > 0 ? (heads[0]!.Y + heads[0]!.H / 2 + heads[^1]!.Y + heads[^1]!.H / 2) / 2 : r.Y + r.H / 2;
                var dy = align.EndsWith('T') ? shape.Y - r.Y : align.EndsWith('B') ? shape.Y + shape.H - (r.Y + r.H) : centerY - middle;
                var dx = align.StartsWith('l') ? next - r.X : next - (r.X + r.W);
                Translate(row, dx, dy);
                next = align.StartsWith('l') ? next + r.W + sp : next - r.W - sp;
            }
            else
            {
                var middle = heads.Count > 0 ? (heads[0]!.X + heads[0]!.W / 2 + heads[^1]!.X + heads[^1]!.W / 2) / 2 : r.X + r.W / 2;
                var offset = Value(node, "alignOff") * shape.W;
                var dx = align switch
                {
                    "tL" => shape.X + offset - r.X,
                    "tR" => shape.X + shape.W - offset - (r.X + r.W),
                    _ => centerX - middle,
                };
                Translate(row, dx, next - r.Y);
                next += r.H + sp;
            }
        }
        return Bounds(node);
    }

    /// <summary>
    /// A node's box, its sides as far out or in as those of its shapes that somebody made larger or smaller (measured: points
    /// hanging below one of orgChart1's boxes a quarter of its width from its left as it is drawn).
    /// </summary>
    static (double X, double Y, double W, double H) Changed(LayoutNode node)
    {
        var shapes = node.Descendants().Where(n => Draws(n) && (string?)n.Shape!.Attribute("hideGeom") is not ("1" or "true") && !InConnector(n, node)).ToList();
        if (shapes.All(n => n.FactorX == 1 && n.FactorY == 1))
            return (node.X, node.Y, node.W, node.H);
        (double X, double Y, double W, double H) Given(LayoutNode n)
        {
            var (w, h) = (n.W / (n.FactorX > 0 ? n.FactorX : 1), n.H / (n.FactorY > 0 ? n.FactorY : 1));
            return (n.X + (n.W - w) / 2, n.Y + (n.H - h) / 2, w, h);
        }
        var given = Union(Given(shapes[0]), shapes.Select(Given));
        var now = Union((shapes[0].X, shapes[0].Y, shapes[0].W, shapes[0].H), shapes.Select(n => (n.X, n.Y, n.W, n.H)));
        return (node.X + now.X - given.X, node.Y + now.Y - given.Y, node.W + now.W - given.W, node.H + now.H - given.H);
    }

    /// <summary>The own box of a hierarchy subtree's root (its composite), over which a parent centers.</summary>
    static LayoutNode? Head(LayoutNode node)
    {
        if (node.AlgorithmType == "hierRoot")
        {
            return node.Children.FirstOrDefault(c => !IsHierarchy(c) && c.AlgorithmType != "conn");
        }
        // A composite child is its own head (measured: PictureAccentList's pictures with their texts, as wide as the
        // root above them and at its left).
        if (node.AlgorithmType == "composite")
            return node;
        return node.Descendants().Prepend(node).FirstOrDefault(Draws) ?? node;
    }

    /// <summary>
    /// A hierarchy's row of children (hierChild): the subtrees one after another (linDir) sibSp apart, aligned across
    /// by chAlign (top or left by default).
    /// </summary>
    static (double X, double Y, double W, double H) ArrangeRow(LayoutNode node, Pins pins)
    {
        Constraints.EvaluateList(node, pins);
        (node.X, node.Y) = (0, 0);
        var children = node.Children.Where(c => c.AlgorithmType != "conn").ToList();
        if (children.Count == 0)
            return (0, 0, 0, 0);
        var direction = node.Param("linDir") ?? "fromL";
        var horizontal = direction is "fromL" or "fromR";
        var gap = Value(node, "sibSp");
        var alignment = node.Param("chAlign") ?? (horizontal ? "t" : "l");
        var boxes = children.Select(c => Arrange(c, pins)).ToList();
        if (node.Param("secLinDir") is { } second)
        {
            // Pairs on both sides of a line through 0, the one before it and the one behind it, each half of secSibSp away
            // and the pairs sibSp apart; the subtrees of a side begin at the same place (chAlign), those of a pair too
            // (measured: orgChart1's assistants and points that hang on both sides, two to five of different heights).
            var half = Value(node, "secSibSp") / 2;
            var first = Enumerable.Range(0, 2).Select(side => boxes.Where((_, i) => i % 2 == side).Select(b => horizontal ? b.W : b.H).DefaultIfEmpty().Max()).ToList();
            var along = 0.0;
            for (var i = 0; i < children.Count; i += 2)
            {
                var deep = 0.0;
                foreach (var j in new[] { i, i + 1 }.Where(j => j < children.Count))
                {
                    var (b, before) = (boxes[j], j % 2 == 0 != direction is "fromR" or "fromB");
                    var (size, room) = (horizontal ? b.W : b.H, first[j % 2]);
                    var at = (before ? -half - room : half) + (alignment is "r" or "b" ? room - size : alignment is "ctr" or "mid" ? (room - size) / 2 : 0);
                    var back = second is "fromB" or "fromR" ? -along - (horizontal ? b.H : b.W) : along;
                    Translate(children[j], (horizontal ? at : back) - b.X, (horizontal ? back : at) - b.Y);
                    deep = Math.Max(deep, horizontal ? b.H : b.W);
                }
                along += deep + gap;
            }
            return Bounds(node);
        }
        var across = boxes.Max(b => horizontal ? b.H : b.W);
        var order = direction is "fromR" or "fromB" ? Enumerable.Range(0, children.Count).Reverse() : Enumerable.Range(0, children.Count);
        // Each subtree as close to the ones before as their shapes allow where they lie side by side, sibSp apart
        // (measured: orgChart1's and hierarchy1's second child beside the first, over its children's row).
        var placed = new List<(double X, double Y, double W, double H)>();
        var position = 0.0;
        foreach (var i in order)
        {
            var b = boxes[i];
            var size = horizontal ? b.W : b.H;
            var cross = Align(alignment switch { "b" or "r" => "b", "ctr" or "mid" => "ctr", _ => "t" }, across, horizontal ? b.H : b.W);
            if (horizontal)
                Translate(children[i], 0, cross - b.Y);
            else
                Translate(children[i], cross - b.X, 0);
            var shapes = Shapes(children[i]);
            double? shift = null;
            foreach (var a in placed)
            {
                foreach (var s in shapes)
                {
                    var side = horizontal ? a.Y < s.Y + s.H - 1e-6 && s.Y < a.Y + a.H - 1e-6 : a.X < s.X + s.W - 1e-6 && s.X < a.X + a.W - 1e-6;
                    if (side)
                        shift = Math.Max(shift ?? double.MinValue, horizontal ? a.X + a.W + gap - s.X : a.Y + a.H + gap - s.Y);
                }
            }
            var start = horizontal ? b.X : b.Y;
            var move = placed.Count == 0 ? -start : shift ?? position - start;
            if (horizontal)
                Translate(children[i], move, 0);
            else
                Translate(children[i], 0, move);
            placed.AddRange(Shapes(children[i]));
            position = Math.Max(position, start + move + size + gap);
        }
        return Bounds(node);
    }

    /// <summary>The boxes of a placed subtree's shapes (as <see cref="Bounds"/> counts them).</summary>
    static List<(double X, double Y, double W, double H)> Shapes(LayoutNode node)
    {
        var result = new List<(double X, double Y, double W, double H)>();
        foreach (var n in node.Descendants().Prepend(node))
        {
            if ((string?)n.Shape?.Attribute("type") is null or "none" && (n == node || n.Children.Count > 0) || InConnector(n, node))
                continue;
            result.Add((Math.Min(n.X, n.X + n.W), Math.Min(n.Y, n.Y + n.H), Math.Abs(n.W), Math.Abs(n.H)));
        }
        if (result.Count == 0)
            result.Add((node.X, node.Y, node.W, node.H));
        return result;
    }

    /// <summary>
    /// The layout nodes a connector joins: those showing the transition's nodes (a sibling transition from its node to
    /// the next, the first after the last; a parent transition from the parent to its node), by name where srcNode and
    /// dstNode give one, else the first that draws a shape.
    /// </summary>
    static (LayoutNode? From, LayoutNode? To) Ends(LayoutNode connector)
    {
        var point = connector.Point;
        DataPoint? from = null, to = null;
        if (point.Type == "sibTrans" && point.Owner is { } owner)
        {
            from = owner;
            var siblings = owner.Parent?.Children.Where(c => c.IsNode).ToList() ?? [];
            var index = siblings.IndexOf(owner);
            to = index >= 0 && index + 1 < siblings.Count ? siblings[index + 1] : siblings.FirstOrDefault();
        }
        else if (point.Type == "parTrans" && point.Owner is { } child)
            (from, to) = (child.Parent, child);
        var root = connector;
        while (root.Parent != null)
            root = root.Parent;
        var all = root.Descendants().Prepend(root).Where(n => n.AlgorithmType != "conn").ToList();
        LayoutNode? Find(DataPoint? p, string? name)
        {
            if (p == null)
                return null;
            var candidates = all.Where(n => n.Point == p).ToList();
            // A named end among the point's nodes, else inside them (measured: NumberedDotsVertical's connectors between
            // the number circles its items hold, made for the transitions after them), else the one node of that name the
            // diagram itself holds (cycle8's points beside its wedges).
            if (name != null)
                return candidates.FirstOrDefault(n => n.Name == name)
                       ?? candidates.SelectMany(n => n.Descendants()).FirstOrDefault(n => n.Name == name && n.AlgorithmType != "conn")
                       ?? (all.Where(n => n.Name == name).ToList() is [var only] && only.Point.Type == "doc" ? only : null)
                       ?? candidates.FirstOrDefault(Draws);
            return candidates.FirstOrDefault(n => Draws(n) && (string?)n.Shape?.Attribute("hideGeom") is not ("1" or "true"))
                   ?? candidates.FirstOrDefault(Draws);
        }
        var start = Find(from, connector.Param("srcNode"));
        var end = Find(to, connector.Param("dstNode"));
        // A name the transition's own nodes do not hold names the one node of that name in the diagram, unless that
        // is the other end (measured: gear1's arrows between two points of the same gear).
        LayoutNode? Unique(string? name) => name != null && all.Where(n => n.Name == name).ToList() is [var only] ? only : null;
        var selfLoop = Loops(connector);
        if (end != null && end.Name != connector.Param("dstNode") && Unique(connector.Param("dstNode")) is { } namedEnd && (namedEnd != start || selfLoop))
            end = namedEnd;
        if (start != null && start.Name != connector.Param("srcNode") && Unique(connector.Param("srcNode")) is { } namedStart && namedStart != end)
            start = namedStart;
        if (start != null && end != null)
            return (start, end);
        // Outside transitions, the siblings srcNode and dstNode name (measured: VerticalCurvedList's arc from its first
        // point to its last).
        if (connector.Parent is { } holder && connector.Param("srcNode") is { } source && connector.Param("dstNode") is { } target
            && holder.Children.FirstOrDefault(c => c.Name == source) is { } named && holder.Children.FirstOrDefault(c => c.Name == target) is { } other)
            return (named, other);
        // Without transitions: the siblings before and after the connector.
        var parent = connector.Parent;
        if (parent == null)
            return (null, null);
        var at = parent.Children.IndexOf(connector);
        return (parent.Children.Take(at).LastOrDefault(c => !IsTransition(c) && c.AlgorithmType != "conn"),
                parent.Children.Skip(at + 1).FirstOrDefault(c => !IsTransition(c) && c.AlgorithmType != "conn"));
    }

    /// <summary>Whether a connector runs from a node the long way round back to it (cycle3's one arrow, from its first point's
    /// right to its left).</summary>
    static bool Loops(LayoutNode connector)
    {
        static string? First(string? points) => points?.Split([',', ' '], StringSplitOptions.RemoveEmptyEntries).FirstOrDefault(p => p is not ("auto" or "radial"));
        return connector.Param("connRout") == "longCurve" && First(connector.Param("begPts")) is { } from && First(connector.Param("endPts")) is { } to && from != to
            && connector.Constraints.Any(c => (string?)c.Attribute("type") == "diam");
    }

    static bool Draws(LayoutNode node) => (string?)node.Shape?.Attribute("type") is { } type && type != "none";

    /// <summary>How far a node's outline lies from its center in direction (ux, uy): an ellipse's or its box's edge.</summary>
    static double Edge(LayoutNode node, double ux, double uy)
    {
        var (a, b) = (Math.Abs(node.W) / 2, Math.Abs(node.H) / 2);
        if (a <= 0 || b <= 0)
            return 0;
        if ((string?)node.Shape?.Attribute("type") is "ellipse" or "donut" or "flowChartConnector" or "pie" or "chord" or "blockArc")
            return 1 / Math.Sqrt(ux * ux / (a * a) + uy * uy / (b * b));
        return Math.Min(Math.Abs(ux) > 1e-12 ? a / Math.Abs(ux) : double.MaxValue, Math.Abs(uy) > 1e-12 ? b / Math.Abs(uy) : double.MaxValue);
    }

    /// <summary>
    /// A connector between the nodes it joins, along the line between their centers: from the first's outline to the
    /// second's (connDist), begPad and endPad short of them (2D: 0.22 and 0.25 of the distance unless constrained,
    /// measured with cycle2; 1D: none), as thick as its place among its siblings or its constraints make it, turned
    /// along the line.
    /// </summary>
    static void Connector(LayoutNode connector, Pins pins)
    {
        var (start, end) = Ends(connector);
        if (start != null && start == end && connector.Param("connRout") is "curve" or "longCurve" && connector.Parent is { AlgorithmType: "cycle" } ring)
        {
            Ring(connector, start, ring, pins);
            return;
        }
        if (start == null || end == null || start == end)
            return;
        if (connector.Param("connRout") is "curve" or "longCurve" && connector.Values.ContainsKey("arcR") && Value(connector, "arcR") > 0)
        {
            Arc(connector, start, end, pins);
            return;
        }
        // A curved connector with a diameter: along the circle of that size through its ends, the short way round
        // clockwise (measured: cycle8's arrows between the points beside its wedges).
        // A negative diameter runs the other way round, counterclockwise (measured: gear1's second arrow, drawn as a left
        // circular arrow).
        // Between the points begPts and endPts name, else the centers; a diameter of the distance between them
        // (connDist) follows it (measured: hProcess4's arrows, 1.15 of the distance, from below a title to below the
        // next).
        var (px, py) = (start.X + start.W / 2, start.Y + start.H / 2);
        var (qx, qy) = (end.X + end.W / 2, end.Y + end.H / 2);
        if (connector.Param("connRout") is "curve" or "longCurve")
        {
            static string? First(string? points) => points?.Split([',', ' '], StringSplitOptions.RemoveEmptyEntries).FirstOrDefault(p => p is not ("auto" or "radial"));
            if (First(connector.Param("begPts")) is { } leaving)
                (px, py) = Point(start, leaving);
            if (First(connector.Param("endPts")) is { } arriving)
                (qx, qy) = Point(end, arriving);
            if (Finite(connector, "diam") is null or 0
                && connector.Constraints.LastOrDefault(c => (string?)c.Attribute("type") == "diam") is { } rule && (string?)rule.Attribute("refType") == "connDist")
            {
                var between = Math.Sqrt((qx - px) * (qx - px) + (qy - py) * (qy - py));
                connector.Values["connDist"] = between;
                connector.Values["diam"] = (Number((string?)rule.Attribute("fact")) ?? 1) * between / Math.Max(connector.Scale, 1e-9);
            }
        }
        if (connector.Param("connRout") is "curve" or "longCurve" && Finite(connector, "diam") is { } signed && Math.Abs(signed) > 0)
        {
            var diameter = Math.Abs(signed);
            var turning = signed < 0 ? -1 : 1;
            var radius = diameter / 2 * connector.Scale;
            var chord = Math.Sqrt((qx - px) * (qx - px) + (qy - py) * (qy - py));
            if (chord > 1e-9)
            {
                var (cux, cuy) = ((qx - px) / chord, (qy - py) / chord);
                var rise = Math.Sqrt(Math.Max(0, radius * radius - chord * chord / 4));
                var (mx, my) = ((px + qx) / 2, (py + qy) / 2);
                (double X, double Y) center = (mx - cuy * rise, my + cux * rise);
                double Sweep((double X, double Y) c) =>
                    ((Math.Atan2(qy - c.Y, qx - c.X) - Math.Atan2(py - c.Y, px - c.X)) * 180 / Math.PI * turning % 360 + 360) % 360;
                if (Sweep(center) > 180)
                    center = (mx + cuy * rise, my - cux * rise);
                (connector.Values["arcX"], connector.Values["arcY"], connector.Values["arcR"]) = (center.X, center.Y, Math.Max(radius, chord / 2));
                connector.Values["arcDir"] = turning;
                Arc(connector, start, end, pins);
                return;
            }
        }
        if (connector.Param("connRout") == "bend")
        {
            Elbow(connector, start, end, pins);
            return;
        }
        var (ax, ay) = (start.X + start.W / 2, start.Y + start.H / 2);
        var (bx, by) = (end.X + end.W / 2, end.Y + end.H / 2);
        // Radial points in a cycle: where its circle leaves the first node and reaches the second (measured: cycle2's
        // arrows between two circles, over and under the middle).
        var radial = connector.Param("begPts") == "radial" && connector.Param("endPts") == "radial"
            && connector.Values.ContainsKey("arcR") && Value(connector, "arcR") > 0;
        if (radial)
        {
            var (ox, oy, r) = (Value(connector, "arcX"), Value(connector, "arcY"), Value(connector, "arcR"));
            var way = Value(connector, "arcDir") < 0 ? -1 : 1;
            (ax, ay) = OnCircle(ox, oy, r, Leave(start, ox, oy, r, Math.Atan2(ay - oy, ax - ox) * 180 / Math.PI, way));
            (bx, by) = OnCircle(ox, oy, r, Leave(end, ox, oy, r, Math.Atan2(by - oy, bx - ox) * 180 / Math.PI, -way));
        }
        // Between the connection points begPts and endPts name, the nearest pair (measured: hierarchy5's lines from a
        // node's right middle to its children's left middles).
        static List<string> Named(string? points) =>
            points?.Split([',', ' '], StringSplitOptions.RemoveEmptyEntries).Where(p => p is not ("auto" or "radial" or "ctr")).ToList() ?? [];
        var (begins, ends) = (Named(connector.Param("begPts")), Named(connector.Param("endPts")));
        // One end named, the other automatic: that end at the middle of its node's side nearest to the named point
        // (measured: SubStepProcess's lines from a step's circle to the left or right middle of its sub-steps' rows).
        List<string> sides = ["tCtr", "midL", "midR", "bCtr"];
        if (!radial && begins.Count > 0 && ends.Count == 0 && connector.Param("endPts") is null or "auto")
            ends = sides;
        else if (!radial && ends.Count > 0 && begins.Count == 0 && connector.Param("begPts") is null or "auto")
            begins = sides;
        var named = !radial && begins.Count > 0 && ends.Count > 0;
        if (named)
        {
            var pair = begins.SelectMany(n => ends.Select(m => (P: Point(start, n), Q: Point(end, m))))
                .MinBy(pq => (pq.Q.X - pq.P.X) * (pq.Q.X - pq.P.X) + (pq.Q.Y - pq.P.Y) * (pq.Q.Y - pq.P.Y));
            ((ax, ay), (bx, by)) = (pair.P, pair.Q);
        }
        var (dx, dy) = (bx - ax, by - ay);
        var length = Math.Sqrt(dx * dx + dy * dy);
        if (length < 1e-9)
            return;
        var (ux, uy) = (dx / length, dy / length);
        // From the nodes' outlines, or from a center the points name (begPts, endPts ctr; measured: radial4's arrows
        // from the middle circle to its nodes' centers), or from the radial or named points.
        var (ta, tb) = radial || named ? (0, 0) : (connector.Param("begPts") == "ctr" ? 0 : Edge(start, ux, uy), connector.Param("endPts") == "ctr" ? 0 : Edge(end, -ux, -uy));
        var distance = Math.Max(0, length - ta - tb);
        // The distance its pads and length refer to: its own, or the one an equ constraint gives it.
        var reference = connector.Values.TryGetValue("connDistEqu", out var equal) ? equal : distance;
        connector.Values["connDist"] = reference;
        var oneD = connector.Param("dim") == "1D";
        var (begPad, endPad) = Pads(connector, reference, oneD ? (0.0, 0.0) : (0.22 * reference, 0.25 * reference));
        var span = Math.Max(0, reference - begPad - endPad);
        // As high as given, else a line without height (dim 1D, measured: RadialCluster's lines) or 0.62 of its length.
        var thickness = connector.H > 0 ? connector.H : (Finite(connector, "h") ?? (oneD ? 0 : span * 0.62)) * connector.Scale;
        // An arrow as high as its head where the head's height is given (measured: lProcess1's arrows, hArH half their
        // connector's height).
        if (Finite(connector, "hArH") is > 0 and var head && Finite(connector, "h") is > 0 and var full)
            thickness *= head / full;
        // A connector without arrowheads draws its stem alone, stemThick of its height, else 0.6 of it unless a line
        // (measured: NumberedDotsVertical's lines between the circles, 0.3 of the connector's height; bProcess4's bars
        // 0.6; radial1's lines, dim 1D, as high as given).
        if (connector.Param("begSty") != "arr" && connector.Param("endSty") is { } endStyle && endStyle is not ("arr" or "auto")
            && Finite(connector, "h") is > 0 and var height && (Finite(connector, "stemThick") ?? (oneD ? null : 0.6 * height)) is { } stem)
            thickness *= stem / height;
        // Centered between its pads (measured: bProcess2's triangles, shorter than their gaps).
        var from = ta + (distance + begPad - endPad) / 2;
        var (cx, cy) = (ax + ux * from, ay + uy * from);
        PlaceConnector(connector, cx - span / 2, cy - thickness / 2, span, thickness, pins);
        var angle = Math.Atan2(uy, ux) * 180 / Math.PI;
        connector.Rotation = Math.Abs(angle) < 1e-9 ? 0 : (angle % 360 + 360) % 360;
    }

    /// <summary>
    /// A connector's pads (begPad, endPad) by its own constraints, which refer to the distance between its ends
    /// (connDist) or its own size (measured: lProcess1's arrows between items, padded by a quarter of their width at each
    /// end), else as given.
    /// </summary>
    static (double Begin, double End) Pads(LayoutNode connector, double distance, (double Begin, double End) given)
    {
        var (begPad, endPad) = given;
        foreach (var constraint in connector.Constraints)
        {
            var type = (string?)constraint.Attribute("type");
            if (type is not ("begPad" or "endPad"))
                continue;
            var fact = Number((string?)constraint.Attribute("fact")) ?? 1;
            var value = (string?)constraint.Attribute("refType") switch
            {
                "connDist" => distance * fact,
                "w" when Finite(connector, "w") is { } cw => cw * connector.Scale * fact,
                "h" when Finite(connector, "h") is { } ch => ch * connector.Scale * fact,
                _ => Number((string?)constraint.Attribute("val")) ?? 0,
            };
            if (type == "begPad")
                begPad = value;
            else
                endPad = value;
        }
        return (begPad, endPad);
    }

    /// <summary>A connection point of a node's box (tL, tCtr, tR, midL, ctr, midR, bL, bCtr, bR).</summary>
    static (double X, double Y) Point(LayoutNode node, string name) => name switch
    {
        "tL" => (node.X, node.Y),
        "tCtr" => (node.X + node.W / 2, node.Y),
        "tR" => (node.X + node.W, node.Y),
        "midL" => (node.X, node.Y + node.H / 2),
        "midR" => (node.X + node.W, node.Y + node.H / 2),
        "bL" => (node.X, node.Y + node.H),
        "bCtr" => (node.X + node.W / 2, node.Y + node.H),
        "bR" => (node.X + node.W, node.Y + node.H),
        _ => (node.X + node.W / 2, node.Y + node.H / 2),
    };

    /// <summary>The width of the box of an elbow line that runs straight (millimeters): 7.2 points.</summary>
    const double Thin = 2.54;

    /// <summary>Scales the points of an elbow line with its box, which stays 7.2 points wide where the line runs straight.</summary>
    static void ScaleElbow(LayoutNode node, double factor)
    {
        if (!node.Values.ContainsKey("elbowX4"))
            return;
        for (var i = 1; i <= 4; i++)
        {
            node.Values[$"elbowX{i}"] *= factor;
            node.Values[$"elbowY{i}"] *= factor;
        }
        double Spread(string axis) => Enumerable.Range(1, 4).Max(i => node.Values[axis + i]) - Enumerable.Range(1, 4).Min(i => node.Values[axis + i]);
        if (Spread("elbowX") < 1e-6)
        {
            (node.X, node.W) = (node.X + node.W / 2 - Thin / 2, Thin);
            for (var i = 1; i <= 4; i++)
                node.Values[$"elbowX{i}"] = Thin / 2;
        }
        else if (Spread("elbowY") < 1e-6)
        {
            (node.Y, node.H) = (node.Y + node.H / 2 - Thin / 2, Thin);
            for (var i = 1; i <= 4; i++)
                node.Values[$"elbowY{i}"] = Thin / 2;
        }
    }

    /// <summary>
    /// A bent connector (connRout bend): from one of the first node's begPts points to one of the second's endPts points
    /// (the nearest pair; by default the facing sides' centers), leaving and arriving straight: across bendDist before
    /// the end when both run the same way (half the way by default; measured with hierarchy1), with a single corner when
    /// one runs down and the other across (an organization chart's assistant). A line without width gets a box of 7.2 pt.
    /// </summary>
    static void Elbow(LayoutNode connector, LayoutNode start, LayoutNode end, Pins pins)
    {
        var (sx, sy) = (start.X + start.W / 2, start.Y + start.H / 2);
        var (ex, ey) = (end.X + end.W / 2, end.Y + end.H / 2);
        var down = Math.Abs(ey - sy) >= Math.Abs(ex - sx);
        IEnumerable<string> Names(string? points, string fallback)
        {
            var names = points?.Split([',', ' '], StringSplitOptions.RemoveEmptyEntries).Select(p => p.Trim()).Where(p => p != "auto").ToList() ?? [];
            return names.Count > 0 ? names : [fallback];
        }
        var begins = Names(connector.Param("begPts"), down ? (ey > sy ? "bCtr" : "tCtr") : (ex > sx ? "midR" : "midL"));
        var ends = Names(connector.Param("endPts"), down ? (ey > sy ? "tCtr" : "bCtr") : (ex > sx ? "midL" : "midR"));
        var (from, to) = begins.SelectMany(b => ends.Select(e => (B: b, E: e)))
            .MinBy(pair =>
            {
                var (p, q) = (Point(start, pair.B), Point(end, pair.E));
                return Math.Abs(q.X - p.X) + Math.Abs(q.Y - p.Y);
            });
        var a = Point(start, from);
        var b = Point(end, to);
        static bool Vertical(string point) => point is "tCtr" or "bCtr" or "tL" or "tR" or "bL" or "bR";
        var points = new List<(double X, double Y)> { a };
        if (Vertical(from) && Vertical(to))
        {
            var bend = Finite(connector, "bendDist") is { } d ? b.Y - Math.Sign(b.Y - a.Y) * d : (a.Y + b.Y) / 2;
            points.Add((a.X, bend));
            points.Add((b.X, bend));
        }
        else if (!Vertical(from) && !Vertical(to))
        {
            var bend = Finite(connector, "bendDist") is { } d ? b.X - Math.Sign(b.X - a.X) * d : (a.X + b.X) / 2;
            points.Add((bend, a.Y));
            points.Add((bend, b.Y));
        }
        else
            points.Add(Vertical(from) ? (a.X, b.Y) : (b.X, a.Y));
        points.Add(b);
        var (minX, minY) = (points.Min(p => p.X), points.Min(p => p.Y));
        var (w, h) = (points.Max(p => p.X) - minX, points.Max(p => p.Y) - minY);
        if (w < 1e-6)
            (minX, w) = (minX - Thin / 2, Thin);
        if (h < 1e-6)
            (minY, h) = (minY - Thin / 2, Thin);
        PlaceConnector(connector, minX, minY, w, h, pins);
        connector.Rotation = 0;
        while (points.Count < 4)
            points.Insert(points.Count - 1, points[^1]);
        for (var i = 0; i < 4; i++)
        {
            connector.Values[$"elbowX{i + 1}"] = points[i].X - minX;
            connector.Values[$"elbowY{i + 1}"] = points[i].Y - minY;
        }
    }

    /// <summary>The point of a circle at a DrawingML angle (degrees clockwise from the x axis).</summary>
    static (double X, double Y) OnCircle(double cx, double cy, double r, double degrees) =>
        (cx + r * Math.Cos(degrees * Math.PI / 180), cy + r * Math.Sin(degrees * Math.PI / 180));

    static bool Inside(LayoutNode node, (double X, double Y) p)
    {
        var (a, b) = (node.W / 2, node.H / 2);
        var (dx, dy) = (p.X - (node.X + a), p.Y - (node.Y + b));
        if (a <= 0 || b <= 0)
            return false;
        if ((string?)node.Shape?.Attribute("type") is "ellipse" or "donut" or "flowChartConnector")
            return dx * dx / (a * a) + dy * dy / (b * b) <= 1;
        return Math.Abs(dx) <= a && Math.Abs(dy) <= b;
    }

    /// <summary>Where the circle leaves a node going round from its center's angle (degrees, the given way round).</summary>
    static double Leave(LayoutNode node, double cx, double cy, double r, double from, int way)
    {
        var (low, high) = (0.0, 180.0);
        if (Inside(node, OnCircle(cx, cy, r, from + way * high)))
            return from;
        for (var i = 0; i < 40; i++)
        {
            var middle = (low + high) / 2;
            if (Inside(node, OnCircle(cx, cy, r, from + way * middle)))
                low = middle;
            else
                high = middle;
        }
        return from + way * low;
    }

    /// <summary>
    /// A curved connector of a cycle (connRout curve): an arc along the cycle's circle from where it leaves its first
    /// node to where it reaches the next (begPad, endPad), drawn as a circular arrow 0.6 of its thickness wide with a
    /// head 1.4 of it wide and 0.5 of it long, its box the circle 0.65 of its thickness beyond the cycle's (measured with
    /// cycle1 at 2 to 7 nodes).
    /// </summary>
    static void Arc(LayoutNode connector, LayoutNode start, LayoutNode end, Pins pins)
    {
        var (cx, cy, r) = (Value(connector, "arcX"), Value(connector, "arcY"), Value(connector, "arcR"));
        var way = Value(connector, "arcDir") < 0 ? -1 : 1;
        double AngleOf(LayoutNode n) => Math.Atan2(n.Y + n.H / 2 - cy, n.X + n.W / 2 - cx) * 180 / Math.PI;
        var thickness = Value(connector, "h") * connector.Scale;
        var begin = Leave(start, cx, cy, r, AngleOf(start), way);
        var finish = Leave(end, cx, cy, r, AngleOf(end), -way);
        var sweep = ((finish - begin) * way % 360 + 360) % 360;
        // The pads along the arc, of the straight distance between where it leaves and reaches its nodes (measured:
        // cycle5's arrows a fifth of it short of their nodes at each end).
        var chord = 2 * r * Math.Sin(sweep * Math.PI / 360);
        connector.Values["connDist"] = chord;
        var (begPad, endPad) = Pads(connector, chord, (0, 0));
        if (r > 0 && (begPad + endPad) / r * 180 / Math.PI < sweep)
        {
            begin += way * begPad / r * 180 / Math.PI;
            sweep -= (begPad + endPad) / r * 180 / Math.PI;
        }
        var head = r > 0 ? 0.5 * thickness / r * 180 / Math.PI : 0;
        // A line's box is the circle's (dim 1D, measured: cycle5's), an arrow's reaches beyond it, a band without heads
        // half its width (measured: VerticalCurvedList's, 0.6 of its thickness wide).
        // In a cycle the band lies a quarter of its width further in (measured: radial6's ring, its outer edge 0.15 of
        // the connector's height beyond the nodes' centers).
        var reach = connector.Param("dim") == "1D" ? r : r + (ArcHeads(connector) ? 0.65 : connector.Parent?.AlgorithmType == "cycle" ? 0.15 : 0.3) * thickness;
        PlaceConnector(connector, cx - reach, cy - reach, 2 * reach, 2 * reach, pins);
        connector.Rotation = 0;
        connector.Values["arcStart"] = begin;
        connector.Values["arcSweep"] = sweep;
        connector.Values["arcHead"] = Math.Min(head, sweep);
        connector.Values["arcThickness"] = thickness;
    }

    /// <summary>
    /// A curved connector from a node back to itself in a cycle: when connRout is longCurve with distinct named
    /// endpoints (cycle3's midR → midL), follows the long arc of diameter fact × cycle diameter through those endpoints
    /// padded by begPad/endPad and sized by stemThick/wArH/hArH (measured across cycle3 at 2 to 8 nodes, within 0.4 %);
    /// otherwise draws the whole circle through the node's center short by 0.09° at each end (radial6 with one node).
    /// </summary>
    static void Ring(LayoutNode connector, LayoutNode node, LayoutNode ring, Pins pins)
    {
        var (cx, cy) = (ring.X + ring.W / 2, ring.Y + ring.H / 2);
        var (nx, ny) = (node.X + node.W / 2, node.Y + node.H / 2);
        var cycleR = connector.Values.TryGetValue("arcR", out var ar) && ar > 1e-9 ? ar : Math.Sqrt((nx - cx) * (nx - cx) + (ny - cy) * (ny - cy));
        if (cycleR < 1e-9)
            return;
        static string? FirstPoint(string? points) => points?.Split([',', ' '], StringSplitOptions.RemoveEmptyEntries).FirstOrDefault(p => p is not ("auto" or "radial"));
        var begPt = FirstPoint(connector.Param("begPts"));
        var endPt = FirstPoint(connector.Param("endPts"));
        if (connector.Param("connRout") == "longCurve" && begPt != null && endPt != null && begPt != endPt
            && connector.Constraints.Any(c => (string?)c.Attribute("type") == "diam"))
        {
            var (px, py) = Point(node, begPt);
            var (qx, qy) = Point(node, endPt);
            var chord = Math.Sqrt((qx - px) * (qx - px) + (qy - py) * (qy - py));
            if (chord > 1e-9)
            {
                var diamFactor = 1.0;
                if (connector.Constraints.LastOrDefault(c => (string?)c.Attribute("type") == "diam") is { } diamRule)
                    diamFactor = Math.Abs(Number((string?)diamRule.Attribute("fact")) ?? 1.0);
                var cycleDiam = 2 * cycleR;
                var r = Math.Max(chord / 2, diamFactor * cycleR);
                var way = connector.Values.TryGetValue("arcDir", out var dir) && dir < 0 ? -1 : 1;
                var rise = Math.Sqrt(Math.Max(0, r * r - chord * chord / 4));
                var (mx, my) = ((px + qx) / 2, (py + qy) / 2);
                var (cux, cuy) = ((qx - px) / chord, (qy - py) / chord);
                // Place center on the side of the chord that lies toward the cycle's center so the long arc wraps the cycle.
                var c1 = (X: mx - cuy * rise, Y: my + cux * rise);
                var c2 = (X: mx + cuy * rise, Y: my - cux * rise);
                var ox = connector.Values.TryGetValue("arcX", out var ax) ? ax : cx;
                var oy = connector.Values.TryGetValue("arcY", out var ay) ? ay : cy;
                var center = (c1.X - ox) * (c1.X - ox) + (c1.Y - oy) * (c1.Y - oy) <= (c2.X - ox) * (c2.X - ox) + (c2.Y - oy) * (c2.Y - oy) ? c1 : c2;
                var startAngle = Math.Atan2(py - center.Y, px - center.X) * 180 / Math.PI;
                var endAngle = Math.Atan2(qy - center.Y, qx - center.X) * 180 / Math.PI;
                var sweep = ((endAngle - startAngle) * way % 360 + 360) % 360;
                if (sweep < 180)
                    sweep = 360 - sweep;
                connector.Values["connDist"] = chord;
                var (begPad, endPad) = Pads(connector, chord, (0, 0));
                if (r > 0 && (begPad + endPad) / r * 180 / Math.PI < sweep)
                {
                    startAngle += way * begPad / r * 180 / Math.PI;
                    sweep -= (begPad + endPad) / r * 180 / Math.PI;
                }
                double RatioOfDiam(string name, double fallback)
                {
                    var own = connector.Constraints.LastOrDefault(c => (string?)c.Attribute("type") == name);
                    if (own != null && Number((string?)own.Attribute("fact")) is { } f)
                        return Math.Abs(f) * cycleDiam;
                    var parentRule = ring.Constraints.LastOrDefault(c => (string?)c.Attribute("type") == name && ((string?)c.Attribute("ptType") == "sibTrans" || (string?)c.Attribute("forName") == connector.Name));
                    if (parentRule != null && Number((string?)parentRule.Attribute("fact")) is { } pf)
                        return Math.Abs(pf) * cycleDiam;
                    return fallback;
                }
                var stemThick = RatioOfDiam("stemThick", 0.065 * cycleDiam);
                var headLen = RatioOfDiam("wArH", 0.05 * cycleDiam);
                // Its head reaches hArH less half the stem to either side, and the circle of the ends runs halfway between
                // the head's and the stem's edges (measured with stems of 0.05 to 0.065 of the ring), as an arc's does.
                var wing = Math.Max(RatioOfDiam("hArH", 0.1 * cycleDiam) - stemThick / 2, stemThick / 2);
                var reach = connector.Param("dim") == "1D" ? r : r + (wing + stemThick) / 2;
                PlaceConnector(connector, center.X - reach, center.Y - reach, 2 * reach, 2 * reach, pins);
                connector.Rotation = 0;
                (connector.Values["arcX"], connector.Values["arcY"], connector.Values["arcR"], connector.Values["arcDir"]) = (center.X, center.Y, r, way);
                connector.Values["arcStart"] = startAngle;
                connector.Values["arcSweep"] = sweep;
                connector.Values["arcHead"] = r > 0 ? Math.Min(headLen / r * 180 / Math.PI, sweep) : 0;
                connector.Values["arcThickness"] = stemThick;
                connector.Values["arcStem"] = stemThick;
                connector.Values["arcWing"] = wing;
                return;
            }
        }
        var r0 = Math.Sqrt((nx - cx) * (nx - cx) + (ny - cy) * (ny - cy));
        if (r0 < 1e-9)
            return;
        var way0 = Finite(connector, "diam") is < 0 ? -1 : 1;
        const double Gap = 0.0909;
        var angle = Math.Atan2(ny - cy, nx - cx) * 180 / Math.PI;
        var thickness = Value(connector, "h") * connector.Scale;
        var reach0 = connector.Param("dim") == "1D" ? r0 : r0 + (ArcHeads(connector) ? 0.65 : 0.15) * thickness;
        PlaceConnector(connector, cx - reach0, cy - reach0, 2 * reach0, 2 * reach0, pins);
        connector.Rotation = 0;
        (connector.Values["arcX"], connector.Values["arcY"], connector.Values["arcR"], connector.Values["arcDir"]) = (cx, cy, r0, way0);
        connector.Values["arcStart"] = angle + way0 * Gap;
        connector.Values["arcSweep"] = 360 - 2 * Gap;
        connector.Values["arcHead"] = r0 > 0 ? Math.Min(0.5 * thickness / r0 * 180 / Math.PI, 360 - 2 * Gap) : 0;
        connector.Values["arcThickness"] = thickness;
    }

    /// <summary>Whether a curved connector draws arrowheads (begSty, endSty arr; the end's by default).</summary>
    static bool ArcHeads(LayoutNode connector) =>
        connector.Param("begSty") == "arr" || connector.Param("endSty") is null or "arr" or "auto";

    /// <summary>Gives a connector its box and its children theirs in it.</summary>
    static void PlaceConnector(LayoutNode connector, double x, double y, double w, double h, Pins pins)
    {
        (connector.X, connector.Y, connector.W, connector.H) = (x, y, w, h);
        foreach (var child in connector.Children)
        {
            var (cx, cy, cw, ch) = ChildRect(child, w, h);
            Place(child, x + cx, y + cy, cw, ch, pins);
        }
    }
}
