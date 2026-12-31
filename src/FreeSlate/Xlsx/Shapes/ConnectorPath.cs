using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>
/// The way a bent or curved connector takes from one shape to another, so that it leaves both straight away. Its outline begins to the right, so its box is turned by the first way, and the second one
/// says in how many bends it gets there. Measured with a rectangle and an ellipse for all sixteen pairs, in Excel (questions/vba/vbaexcel3/08-outlines) and PowerPoint, which do the same.
/// </summary>
static class ConnectorPath
{
    static readonly XNamespace A = Dml.A;

    /// <param name="from">Where it begins, in points.</param>
    /// <param name="to">Where it ends.</param>
    /// <param name="way">Which way it leaves the first shape: to the right (0), down (1), left (2) or up (3).</param>
    /// <param name="arrival">The same of the second.</param>
    /// <param name="curved">Whether it is a curve, not a bent line.</param>
    /// <returns>The preset outline, the numbers it is adjusted by as parts of its box, and the box, turned and mirrored.</returns>
    public static (string Preset, List<double> Parts, ObjectFrame Frame) Of((double X, double Y) from, (double X, double Y) to, int way, int arrival, bool curved)
    {
        // How far it goes out before it turns.
        const double Out = 18;
        // Seen in the turned box, where the way out is to the right.
        var turned = way * Math.PI / 2;
        var (dx, dy) = (to.X - from.X, to.Y - from.Y);
        var (along, across) = (dx * Math.Cos(turned) + dy * Math.Sin(turned), dy * Math.Cos(turned) - dx * Math.Sin(turned));
        var bends = curved ? "curvedConnector" : "bentConnector";
        var parts = new List<double>();
        var apart = (arrival - way + 4) % 4;
        double Part(double distance, double whole) => Math.Abs(whole) < 1e-6 ? 0.5 : distance / whole;
        if (apart is 1 or 3)
        {
            // The end is reached from above or below.
            var side = apart == 1 ? 1 : -1;
            if (along > 0 && side * across < 0)
                bends += "2";
            else
            {
                bends += "4";
                parts.Add(along > 0 ? 0.5 : Part(Out, along));
                parts.Add(Part(across + side * Out, across));
            }
        }
        else if (apart == 0)
        {
            bends += "3";
            parts.Add(Part(Math.Max(0, along) + Out, along));
        }
        else if (along > 0)
        {
            bends += "3";
            parts.Add(0.5);
        }
        else
        {
            bends += "5";
            parts.AddRange([Part(Out, along), 0.5, Part(along - Out, along)]);
        }
        var (width, height) = (Math.Abs(along), Math.Abs(across));
        var middle = (X: (from.X + to.X) / 2, Y: (from.Y + to.Y) / 2);
        var (flipsAcross, flipsDown) = (along < 0, across < 0);
        // A turned box is always written mirrored, where need be turned the other way about (measured).
        if (way != 0 && !flipsAcross)
            (way, flipsAcross, flipsDown) = ((way + 2) % 4, true, !flipsDown);
        return (bends, parts, new ObjectFrame(middle.X - width / 2, middle.Y - height / 2, width, height, way * 90, flipsAcross, flipsDown));
    }

    /// <summary>Gives a connector's outline such a preset and its numbers.</summary>
    public static void Write(XElement geometry, string preset, IReadOnlyList<double> parts)
    {
        geometry.SetAttributeValue("prst", preset);
        geometry.Element(A + "avLst")?.Remove();
        geometry.AddFirst(new XElement(A + "avLst", parts.Select((part, i) =>
            new XElement(A + "gd", new XAttribute("name", $"adj{i + 1}"), new XAttribute("fmla", "val " + ((long)Math.Round(Math.Clamp(part, -1e4, 1e4) * 100000)).ToString(CultureInfo.InvariantCulture))))));
    }
}
