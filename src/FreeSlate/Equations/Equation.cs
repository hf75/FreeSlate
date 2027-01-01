using System.Collections.Concurrent;
using System.Xml.Linq;
using FreeSlate.Rendering;
using FreeSlate.Text;

namespace FreeSlate.Equations;

/// <summary>A laid-out equation standing in a line of text, or a line or a piece of one (catalog: text.math).</summary>
/// <param name="width">How wide it stands in the line where that is not its own width.</param>
public sealed class Equation(MathItem item, double? width = null) : IInlineObject
{
    /// <summary>The size of its letters, for the mark of its paragraph on a slide.</summary>
    public double Size { get; init; }
    public double Width => width ?? item.Width;
    public string? Align { get; init; }
    public double Trailing { get; init; }
    public bool Ends { get; init; }
    public object? Whole { get; init; }
    public double Ascent => item.Ascent;
    public double Descent => item.Descent;

    /// <summary>The equation's scene items in points with its origin at (x, y) on the baseline, and the characters it shows.</summary>
    /// <param name="asText">Whether glyphs of plain characters are drawn as text in the math font (MathCanvas).</param>
    /// <param name="pixels">The pixels it is drawn on, where its signs and lines stand on them.</param>
    public (List<SceneItem> Items, string Text) Draw(double x, double y, Html.GlyphCache glyphs, bool asText = false, MathPixels? pixels = null)
    {
        var canvas = new MathCanvas(glyphs) { AsText = asText, Pixels = pixels };
        item.Draw(canvas, x, y);
        return (canvas.Items, canvas.Text);
    }

    public static readonly XNamespace A14 = "http://schemas.microsoft.com/office/drawing/2010/main";

    static readonly string[] MathFamilies = ["Cambria Math", "STIX Two Math", "Latin Modern Math", "XITS Math", "DejaVu Math TeX Gyre", "Libertinus Math"];
    static readonly ConcurrentDictionary<FontResolver, (FontData Font, MathTable Table)?> MathFonts = new();

    /// <summary>
    /// The math font PowerPoint uses (Cambria Math, or its metric twin where the machine lacks it, see Fonts.MetricTwins), else
    /// another installed font with a MATH table, or null.
    /// </summary>
    public static (FontData Font, MathTable Table)? MathFont(FontResolver fonts) => MathFonts.GetOrAdd(fonts, resolver =>
    {
        foreach (var family in MathFamilies)
        {
            if (resolver.TryResolveFamily(family, false, false) is { } resolved && MathTable.Of(resolved.Data) is { } table)
                return (resolved.Data, table);
        }
        return null;
    });

    /// <summary>Whether equations can be drawn here (a math font is available).</summary>
    public static bool Available => MathFont(FontResolver.Default) != null;

    /// <summary>
    /// The equation of a14:m elements standing one after the other, which PowerPoint sets as one: the lines of a display equation, each a line of
    /// its own, where it stands alone in its line, else the pieces of an inline one (see <see cref="MathLayout.Pieces"/>). PowerPoint goes by where
    /// it stands, not by whether it is an m:oMathPara (measured): one with text beside it, were it a space, is an inline one, one alone a display
    /// equation, aligned by m:jc and not by its paragraph. Its lines begin at the same place, the widest in the middle, unless m:jc says left,
    /// center or right; one wider than the room begins at its left edge.
    /// </summary>
    /// <param name="room">How wide a line of it may be.</param>
    public static List<Equation> Read(IReadOnlyList<XElement> elements, FontResolver fonts, Func<XElement?, MathRunStyle> runStyle, bool alone, double room = double.PositiveInfinity)
    {
        if (MathFont(fonts) is not var (font, table))
            return [];
        var layout = new MathLayout(font, table, runStyle);
        var (oMath, oMathPara) = (MathLayout.M + "oMath", MathLayout.M + "oMathPara");
        // The equations of an m:oMathPara are lines of their own; the first of an element goes on with the last of the one before it.
        var equations = new List<XElement>();
        foreach (var element in elements)
        {
            var goesOn = equations.Count > 0;
            foreach (var content in element.Elements().SelectMany(e => e.Name == oMathPara ? e.Elements(oMath) : e.Name == oMath ? [e] : []))
            {
                if (goesOn || equations.Count > 0 && !alone)
                    equations[^1] = new XElement(oMath, equations[^1].Elements(), content.Elements());
                else
                    equations.Add(content);
                goesOn = false;
            }
        }
        if (!alone)
            return equations.SelectMany(layout.Pieces).ToList();
        var lines = equations.SelectMany(equation => layout.DisplayLines(equation, room).Select(line => (Line: line, Size: layout.Size(equation)))).ToList();
        var jc = (string?)elements.Elements(oMathPara).Elements(MathLayout.M + "oMathParaPr").Elements(MathLayout.M + "jc").FirstOrDefault()?.Attribute(MathLayout.M + "val");
        var align = jc switch { "left" => "l", "right" => "r", _ => "ctr" };
        var widest = lines.Count > 0 ? lines.Max(line => line.Line.Width) : 0;
        return lines.Select(line => new Equation(line.Line, jc is "left" or "center" or "right" ? null : widest) { Size = line.Size, Align = align }).ToList();
    }
}
