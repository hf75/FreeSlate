using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Adjustments: the numbers the yellow handles of a shape stand for.</summary>
sealed class AdjustmentsObject(ShapeSet shapes) : SheetPart(shapes.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<AdjustmentsObject>("Adjustments", t =>
    {
        t.Get("Count As Long", o => o.Shapes.Drawings is not [var first, ..] ? 0 : first.Kind == DrawingKind.Model3D ? throw ExcelErrors.Invalid() : first.Adjustments.Count);
        t.Property("Item(Index As Long) As Single", (o, a) =>
        {
            // One behind the last is error 5, one before the first the number of the system's (measured).
            var numbers = o.Shapes.Drawings[0].Adjustments;
            var place = a[0].ToInt32() is >= 1 and var given ? given : throw DrawingErrors.Bad();
            return place <= numbers.Count ? (float)numbers[place - 1] : throw ExcelErrors.Invalid();
        }, (o, a, value) =>
        {
            foreach (var drawing in o.Shapes.Drawings)
            {
                var place = a[0].ToInt32() is >= 1 and var given ? given : throw DrawingErrors.Bad();
                if (place > drawing.Adjustments.Count)
                    throw ExcelErrors.Invalid();
                drawing.Adjust(place - 1, value.ToDouble());
            }
        });
        t.Default("Item");
        t.Inherits(Shared);
    });

    ShapeSet Shapes => shapes;

    public override VbaType Type => Described;

    public override VbaObject? Parent => shapes;
}

/// <summary>ShapeNodes: the points of an outline of its own.</summary>
sealed class ShapeNodesObject(ShapeSet shape, SheetDrawing drawing) : SheetPart(drawing.Home)
{
    public static readonly VbaType Described = VbaType.Of<ShapeNodesObject>("ShapeNodes", t =>
    {
        t.Get("Count As Long", o => o.Drawing.NodeCount);
        t.Method("Item(Index) As ShapeNode", (o, a) => new ShapeNodeObject(o, ArgumentReading.Place(a[0], o.Drawing.NodeCount) is >= 0 and var place ? place : throw DrawingErrors.Bad()));
        t.Default("Item");
        t.Each(o => Enumerable.Range(0, o.Drawing.NodeCount).Select(i => (VbaValue)new ShapeNodeObject(o, i)));
        t.Method("Delete(Index As Long)", (o, a) => o.Change(nodes => OutlineEdits.Delete(nodes, Place(a[0], nodes))));
        t.Method("Insert(Index As Long, SegmentType As MsoSegmentType, EditingType As MsoEditingType, X1 As Single, Y1 As Single, [X2 As Single = 0], [Y2 As Single = 0], [X3 As Single = 0], [Y3 As Single = 0])", (o, a) => o.Change(nodes =>
            OutlineEdits.Add(nodes, Place(a[0], nodes) + 1, Curves(a[1]), Corner(a[2]), a.Number(3, 0), a.Number(4, 0), a.Number(5, 0), a.Number(6, 0), a.Number(7, 0), a.Number(8, 0))));
        t.Method("SetPosition(Index As Long, X1 As Single, Y1 As Single)", (o, a) => o.Change(nodes =>
        {
            var place = Place(a[0], nodes);
            nodes[place] = nodes[place] with { X = a[1].ToDouble(), Y = a[2].ToDouble() };
        }));
        t.Method("SetSegmentType(Index As Long, SegmentType As MsoSegmentType)", (o, a) => o.Change(nodes => OutlineEdits.Bend(nodes, Place(a[0], nodes), Curves(a[1]))));
        t.Method("SetEditingType(Index As Long, EditingType As MsoEditingType)", (o, a) => o.Change(nodes =>
        {
            var place = Place(a[0], nodes);
            nodes[place] = nodes[place] with { Corner = a[1].ToInt32() is >= 0 and <= 3 and var kind ? kind == 1 : throw DrawingErrors.Bad() };
        }));
        t.Inherits(Shared);
    });

    internal static bool Curves(VbaValue value) => value.ToInt32() switch { 0 => false, 1 => true, _ => throw DrawingErrors.Bad() };

    internal static bool Corner(VbaValue value) => value.ToInt32() switch { 0 => false, 1 => true, _ => throw DrawingErrors.Bad() };

    static int Place(VbaValue index, List<OutlineNode> nodes) => index.ToInt32() is >= 1 and var place && place <= nodes.Count ? place - 1 : throw DrawingErrors.Bad();

    public SheetDrawing Drawing => shape.Drawings.Contains(drawing) ? drawing : throw ExcelErrors.Deleted();

    /// <summary>Changes the points; a preset shape has an outline of its own from then on (measured).</summary>
    void Change(Action<List<OutlineNode>> change)
    {
        var nodes = Drawing.DrawnNodes(out var closed);
        if (nodes.Count == 0)
            throw DrawingErrors.Bad();
        change(nodes);
        if (nodes.Count < 2)
            throw DrawingErrors.Bad();
        Drawing.Reshape(nodes, closed);
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => shape;
}

/// <summary>ShapeNode: one point of an outline.</summary>
sealed class ShapeNodeObject(ShapeNodesObject nodes, int place) : SheetPart(nodes.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ShapeNodeObject>("ShapeNode", t =>
    {
        t.Get("EditingType As MsoEditingType", o => o.Node.Corner ? 1 : 0);
        t.Get("SegmentType As MsoSegmentType", o => o.Curves ? 1 : 0);
        t.Get("Points", o =>
        {
            var node = o.Node;
            return new VbaArray(VbaKind.Variant, (1, 1), (1, 2)) { [1, 1] = (float)node.X, [1, 2] = (float)node.Y };
        });
        t.Inherits(Shared);
    });

    OutlineNode Node => nodes.Drawing.DrawnNodes(out _) is var all && place < all.Count ? all[place] : throw DrawingErrors.Bad();

    /// <summary>The point a curve begins at counts to it (measured).</summary>
    bool Curves => nodes.Drawing.DrawnNodes(out _) is var all && place < all.Count ? all[place].Curves || place + 1 < all.Count && all[place + 1].Curves && (place == 0 || all[place - 1].Curves || !all[place].Curves && place == 0) : throw DrawingErrors.Bad();

    public override VbaType Type => Described;

    public override VbaObject? Parent => nodes;
}

/// <summary>FreeformBuilder: an outline that is drawn point by point.</summary>
sealed class FreeformBuilderObject(Worksheet sheet, bool corner, double left, double top) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<FreeformBuilderObject>("FreeformBuilder", t =>
    {
        t.Method("AddNodes(SegmentType As MsoSegmentType, EditingType As MsoEditingType, X1 As Single, Y1 As Single, [X2], [Y2], [X3], [Y3])", (o, a) =>
        {
            if (o.nodes.Count > 100_000)
                throw DrawingErrors.Bad();
            var (curves, isCorner) = (ShapeNodesObject.Curves(a[0]), ShapeNodesObject.Corner(a[1]));
            // A line takes both ways of editing, though it has no use for them (measured).
            if (curves && isCorner && !(a.Has(4) && a.Has(5) && a.Has(6) && a.Has(7)))
                throw DrawingErrors.Bad();
            OutlineEdits.Add(o.nodes, o.nodes.Count, curves, curves && isCorner, a[2].ToDouble(), a[3].ToDouble(), a.Number(4, 0), a.Number(5, 0), a.Number(6, 0), a.Number(7, 0));
        });
        t.Method("ConvertToShape As Shape", o =>
        {
            if (o.nodes.Count < 2)
                throw DrawingErrors.Bad();
            var nodes = o.nodes.ToList();
            var closed = OutlineEdits.Closes(nodes);
            return new ShapeObject(o.Sheet.AddOutline(nodes, closed));
        });
        t.Inherits(Shared);
    });

    readonly List<OutlineNode> nodes = [new OutlineNode(left, top, false, corner)];

    public override VbaType Type => Described;
}

/// <summary>What is done to the points of an outline.</summary>
static class OutlineEdits
{
    /// <summary>Whether an outline ends where it began; a line back to its first point is not kept then, as the end of the outline draws it (measured).</summary>
    public static bool Closes(List<OutlineNode> nodes)
    {
        if (nodes.Count < 3 || Math.Abs(nodes[0].X - nodes[^1].X) + Math.Abs(nodes[0].Y - nodes[^1].Y) > 1e-6)
            return false;
        if (!nodes[^1].Curves)
            nodes.RemoveAt(nodes.Count - 1);
        return true;
    }

    /// <summary>
    /// Adds a point: the end of a line, the three of a curve, or the end of a curve whose other two are found from the points around it, a sixth of the way from the one before to the one behind away
    /// (as Excel's numbers come out).
    /// </summary>
    public static void Add(List<OutlineNode> nodes, int at, bool curves, bool corner, double x1, double y1, double x2, double y2, double x3, double y3)
    {
        if (!curves)
        {
            nodes.Insert(at, new OutlineNode(x1, y1, false, true));
            return;
        }
        if (corner)
        {
            nodes.InsertRange(at, [new OutlineNode(x1, y1, true, true), new OutlineNode(x2, y2, true, true), new OutlineNode(x3, y3, true, true)]);
            return;
        }
        var from = nodes[at - 1];
        var before = at >= 2 ? Anchor(nodes, at - 1) : from;
        var next = at < nodes.Count ? nodes[at] : new OutlineNode(x1, y1, false, false);
        nodes.InsertRange(at,
        [
            new OutlineNode(from.X + (x1 - before.X) / 6, from.Y + (y1 - before.Y) / 6, true, false), new OutlineNode(x1 - (next.X - from.X) / 6, y1 - (next.Y - from.Y) / 6, true, false), new OutlineNode(x1, y1, true, false),
        ]);
    }

    /// <summary>The end of the line or curve before the one that ends at a point.</summary>
    static OutlineNode Anchor(List<OutlineNode> nodes, int at) => nodes[at].Curves && at >= 3 ? nodes[at - 3] : nodes[Math.Max(0, at - 1)];

    public static void Delete(List<OutlineNode> nodes, int place)
    {
        if (!nodes[place].Curves)
        {
            nodes.RemoveAt(place);
            if (place == 0 && nodes.Count > 2 && nodes[0].Curves)
                nodes.RemoveRange(0, 2);
            if (nodes.Count > 0)
                nodes[0] = nodes[0] with { Curves = place != 0 && nodes[0].Curves };
            return;
        }
        // A curve goes with all its points.
        var start = place;
        while (start > 0 && (place - start) < 2 && nodes[start - 1].Curves && Ordinal(nodes, start) != 0)
            start--;
        nodes.RemoveRange(start, Math.Min(3, nodes.Count - start));
    }

    /// <summary>The place of a curve's point among its three.</summary>
    static int Ordinal(List<OutlineNode> nodes, int place)
    {
        var count = 0;
        for (var i = 0; i < place; i++)
        {
            if (nodes[i].Curves)
                count++;
        }
        return count % 3;
    }

    /// <summary>Makes a curve of the line behind a point, whose other two points lie at the thirds of it, or a line of the curve.</summary>
    public static void Bend(List<OutlineNode> nodes, int place, bool curves)
    {
        // The line that ends at the point; the first one has none before it (measured: the second point of three bends the first line).
        var end = place == 0 ? 1 : place;
        if (end >= nodes.Count || nodes[end].Curves == curves)
            return;
        if (curves)
        {
            var (a, b) = (nodes[end - 1], nodes[end]);
            nodes[end] = b with { Curves = true };
            nodes.InsertRange(end, [new OutlineNode(a.X + (b.X - a.X) / 3, a.Y + (b.Y - a.Y) / 3, true, true), new OutlineNode(a.X + (b.X - a.X) * 2 / 3, a.Y + (b.Y - a.Y) * 2 / 3, true, true)]);
        }
        else
        {
            var start = end - Ordinal(nodes, end);
            if (start + 2 >= nodes.Count)
                return;
            nodes[start + 2] = nodes[start + 2] with { Curves = false };
            nodes.RemoveRange(start, 2);
        }
    }
}

/// <summary>ConnectorFormat: what a connector hangs on.</summary>
sealed class ConnectorObject(ShapeSet shape) : SheetPart(shape.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ConnectorObject>("ConnectorFormat", t =>
    {
        foreach (var (name, begins) in new[] { ("Begin", true), ("End", false) })
        {
            t.Method(name + "Connect(ConnectedShape As Shape, ConnectionSite As Long)", (o, a) => o.Connect(begins, a));
            t.Method(name + "Disconnect", o => o.Drawing.Tie(begins, null, 0));
            t.Get(name + "Connected As MsoTriState", o => o.Drawing.Tied(begins) != null ? -1 : 0);
            t.Get(name + "ConnectedShape As Shape", o => o.Held(begins) is { } held ? new ShapeObject(held) : throw ExcelErrors.Failed());
            t.Get(name + "ConnectionSite As Long", o => o.Drawing.Tied(begins) is { } tied ? tied.Site + 1 : -1);
        }
        t.Property("Type As MsoConnectorType", o => KindOf(o.Drawing), (o, value) =>
        {
            var kind = value.ToInt32() is >= 1 and <= 3 and var number ? number : throw DrawingErrors.Bad();
            o.Drawing.Reshape(Worksheet.Connectors[kind - 1]);
        });
        t.Inherits(Shared);
    });

    /// <summary>The connector; what is none has no such parts (measured: -2147024809 for a rectangle's).</summary>
    SheetDrawing Drawing => shape.One is { Kind: DrawingKind.Connector } connector ? connector : throw DrawingErrors.Bad();

    static int KindOf(SheetDrawing drawing) => drawing.Preset switch
    {
        { } bent when bent.StartsWith("bent", StringComparison.Ordinal) => 2, { } curved when curved.StartsWith("curved", StringComparison.Ordinal) => 3, _ => 1,
    };

    SheetDrawing? Held(bool begins) => Drawing.Tied(begins) is { } tied ? drawingsOf(Drawing.Home).FirstOrDefault(d => d.Number == tied.Number) : null;

    static IEnumerable<SheetDrawing> drawingsOf(Worksheet sheet) => sheet.Drawings.SelectMany(d => d.Kind == DrawingKind.Group ? d.AllMembers.Prepend(d) : [d]);

    void Connect(bool begins, VbaArguments a)
    {
        var to = a.Object<ShapeObject>(0)?.Drawing ?? throw ExcelErrors.Mismatch();
        var site = a[1].ToInt32();
        if (site < 1 || site > to.Sites().Count)
            throw DrawingErrors.Bad();
        Drawing.Tie(begins, to, site - 1);
        Route(Drawing);
    }

    /// <summary>
    /// Leads a bent or curved connector from one place to another so that it leaves both shapes straight away: its box is turned by the way it leaves the first one (measured with rectangles and ellipses,
    /// whose places look up, left, down and right; how far it goes around a shape in its way is Excel's own reckoning and not done).
    /// </summary>
    static void Route(SheetDrawing connector)
    {
        if (KindOf(connector) == 1 || connector.Tied(true) is not { } begin || connector.Tied(false) is not { } end)
            return;
        var all = drawingsOf(connector.Home).ToList();
        if (all.Find(d => d.Number == begin.Number)?.Sites() is not { } from || all.Find(d => d.Number == end.Number)?.Sites() is not { } to || begin.Site >= from.Count || end.Site >= to.Count)
            return;
        var (a, b) = (from[begin.Site], to[end.Site]);
        connector.Lead((a.X, a.Y), (b.X, b.Y), Way(a.Way), Way(b.Way));

        static int Way(double degrees) => (int)Math.Round((degrees % 360 + 360) % 360 / 90) % 4;
    }

    /// <summary>Takes the connectors that hang on a shape along when it was moved, turned or got another size (measured).</summary>
    public static void Follow(SheetDrawing shape)
    {
        if (!shape.HasTies)
            return;
        var tied = drawingsOf(shape.Home).Where(d => d.Kind == DrawingKind.Connector && (d.Tied(true)?.Number == shape.Number || d.Tied(false)?.Number == shape.Number)).ToList();
        if (tied.Count == 0)
            return;
        var all = drawingsOf(shape.Home).ToList();
        foreach (var connector in tied)
        {
            foreach (var begins in new[] { true, false })
            {
                if (connector.Tied(begins) is { } tie && all.Find(d => d.Number == tie.Number) is { } held)
                    connector.Tie(begins, held, tie.Site);
            }
            Route(connector);
        }
    }

    /// <summary>What RerouteConnections does: a connector goes to the nearest places of its shapes, and so do all that hang on another shape.</summary>
    public static void RerouteAll(SheetDrawing drawing)
    {
        if (drawing.Kind == DrawingKind.Connector)
        {
            Reroute(drawing);
            return;
        }
        foreach (var connector in drawingsOf(drawing.Home).Where(d => d.Kind == DrawingKind.Connector && d.Tied(true) != null && d.Tied(false) != null).ToList())
        {
            if (connector.Tied(true)!.Value.Number == drawing.Number || connector.Tied(false)!.Value.Number == drawing.Number)
                Reroute(connector);
        }
    }

    /// <summary>Hangs a connector on the places of its two shapes that lie nearest to each other.</summary>
    public static void Reroute(SheetDrawing connector)
    {
        if (connector.Kind != DrawingKind.Connector || connector.Tied(true) is not { } begin || connector.Tied(false) is not { } end)
            throw DrawingErrors.Bad();
        var all = drawingsOf(connector.Home).ToList();
        if (all.Find(d => d.Number == begin.Number) is not { } from || all.Find(d => d.Number == end.Number) is not { } to)
            throw DrawingErrors.Bad();
        var (starts, ends) = (from.Sites(), to.Sites());
        var best = (Length: double.MaxValue, Start: 0, End: 0);
        for (var i = 0; i < starts.Count; i++)
        {
            for (var k = 0; k < ends.Count; k++)
            {
                var length = Math.Pow(starts[i].X - ends[k].X, 2) + Math.Pow(starts[i].Y - ends[k].Y, 2);
                if (length < best.Length - 1e-9)
                    best = (length, i, k);
            }
        }
        if (starts.Count == 0 || ends.Count == 0)
            return;
        connector.Tie(true, from, best.Start);
        connector.Tie(false, to, best.End);
        Route(connector);
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => shape;
}
