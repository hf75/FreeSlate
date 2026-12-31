using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate;

// Connectors (catalog: drawing.connectors): lines whose ends hang on shapes.
public sealed partial class SlideShape
{
    /// <summary>The places of the object a connector hangs on, on the slide in points, counted from 0 as files count them: of a rectangle above, left, below, right.</summary>
    public IReadOnlyList<(double Left, double Top)> Sites => Kind is SlideShapeKind.Connector or SlideShapeKind.Group ? [] : [.. deck.SitesOf(Slide, Element).Select(s => (s.X, s.Y))];

    /// <summary>The two ends of a line or connector on the slide, in points.</summary>
    /// <exception cref="InvalidOperationException">It is neither.</exception>
    public ((double Left, double Top) Begin, (double Left, double Top) End) Ends => Kind == SlideShapeKind.Connector ? deck.EndsOf(Slide, Element) : throw new InvalidOperationException("Only lines and connectors have ends.");

    /// <summary>What the beginning of a connector hangs on, and at which of its places; null where it is loose.</summary>
    public (SlideShape Shape, int Site)? Begin => Tied(true);

    /// <summary>The same of its end.</summary>
    public (SlideShape Shape, int Site)? End => Tied(false);

    (SlideShape, int)? Tied(bool begins)
    {
        var end = Joint?.Element(Ns.A + (begins ? "stCxn" : "endCxn"));
        return end.Long("id") is >= 0 and <= uint.MaxValue and var id && deck.Find(Slide, (uint)id) != null ? (new SlideShape(deck, Slide, (uint)id), (int)Math.Clamp(end.Long("idx") ?? 0, 0, int.MaxValue)) : null;
    }

    XElement? Joint => Element is { } element && element.Name.LocalName == "cxnSp" ? element.Element(Ns.P + "nvCxnSpPr")?.Element(Ns.P + "cNvCxnSpPr") : null;

    /// <summary>
    /// Hangs an end of a line or connector on a shape, which it follows from then on; a bent or curved one leaves the shapes straight away.
    /// </summary>
    /// <param name="shape">The shape's id.</param>
    /// <param name="site">The place of the shape, counted from 0 (see <see cref="Sites"/>).</param>
    /// <param name="begins">Whether it is the beginning, or the end.</param>
    /// <exception cref="InvalidOperationException">It is no line, or the shape is one, or has no such place.</exception>
    public void Connect(uint shape, int site, bool begins) => Change(() =>
    {
        var to = deck.Shape(Slide, shape);
        if (Joint is not { } joint || to.Kind == SlideShapeKind.Connector)
            throw new InvalidOperationException("Only a line can hang on a shape that is none.");
        var sites = to.Sites;
        if (site < 0 || site >= sites.Count)
            throw new InvalidOperationException($"The shape has {sites.Count} places for connectors, counted from 0.");
        var name = begins ? "stCxn" : "endCxn";
        joint.Elements(Ns.A + name).Remove();
        var made = new XElement(Ns.A + name, new XAttribute("id", shape), new XAttribute("idx", site.ToString(CultureInfo.InvariantCulture)));
        if (begins && joint.Element(Ns.A + "endCxn") is { } other)
            other.AddBeforeSelf(made);
        else if ((joint.Element(Ns.A + "stCxn") ?? joint.Element(Ns.A + "cxnSpLocks")) is { } before)
            before.AddAfterSelf(made);
        else
            joint.AddFirst(made);
        deck.Route(Slide, Element);
    });

    /// <summary>Lets an end of a connector go; the line stays as it is.</summary>
    public void Disconnect(bool begins) => Change(() => Joint?.Elements(Ns.A + (begins ? "stCxn" : "endCxn")).Remove());

    /// <summary>Hangs a connector on those places of its two shapes that lie nearest to each other.</summary>
    /// <exception cref="InvalidOperationException">It is no connector with both ends held.</exception>
    public void Reroute() => Change(() =>
    {
        if (Begin is not var (from, _) || End is not var (to, _))
            throw new InvalidOperationException("Only a connector that hangs on two shapes finds the shortest way.");
        var (starts, ends) = (from.Sites, to.Sites);
        var best = (Length: double.MaxValue, Start: 0, End: 0);
        for (var i = 0; i < starts.Count; i++)
        {
            for (var k = 0; k < ends.Count; k++)
            {
                var length = Math.Pow(starts[i].Left - ends[k].Left, 2) + Math.Pow(starts[i].Top - ends[k].Top, 2);
                if (length < best.Length - 1e-9)
                    best = (length, i, k);
            }
        }
        if (starts.Count == 0 || ends.Count == 0)
            return;
        Connect(from.Id, best.Start, true);
        Connect(to.Id, best.End, false);
    });
}
