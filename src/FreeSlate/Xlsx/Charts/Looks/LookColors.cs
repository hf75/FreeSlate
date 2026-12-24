using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Charts.Looks;

/// <summary>
/// The color schemes of charts by their numbers (measured): 10 takes the six accents of the theme in turn, 11 to 13 three of them, 14 to 19 one accent from dark to light and 21 to 26 from light to dark,
/// 20 greys; 1 to 9 are the colors of the styles of 2007: greys, the accents, one accent each, and the greys of the last eight.
/// </summary>
static class LookColors
{
    static readonly XNamespace A = ChartMarkup.A;

    public const int Usual = 10;

    public static bool Has(int scheme) => scheme is >= 1 and <= 26;

    /// <summary>The greys, as tints of the theme's dark color in percent.</summary>
    static readonly double[] Greys = [88.5, 55, 75, 98.5, 30, 60, 80], First = [88, 55, 78, 92, 70, 30], Last = [5, 55, 78, 15, 70, 30];

    /// <summary>What is done to the colors in each further round through them, in percent: the lightness times, and plus.</summary>
    static readonly (int Times, int Plus)[] Rounds = [(100, 0), (60, 0), (80, 20), (80, 0), (60, 40), (50, 0), (70, 30), (70, 0), (50, 50)];

    /// <summary>The accents a scheme takes in turn.</summary>
    static int[] Accents(int scheme) => scheme switch { 11 => [1, 3, 5], 12 => [2, 4, 6], 13 => [6, 5, 4], _ => [1, 2, 3, 4, 5, 6] };

    /// <summary>The one accent a scheme goes through from dark to light, or the other way; 0 for others.</summary>
    static int Single(int scheme) => scheme switch { >= 3 and <= 8 => scheme - 2, >= 14 and <= 19 => scheme - 13, >= 21 and <= 26 => scheme - 20, _ => 0 };

    /// <summary>Whether the color of a place depends on how many there are.</summary>
    public static bool Spreads(int scheme) => Single(scheme) > 0;

    static XElement Element(string name, double percent) => new(A + name, new XAttribute("val", ((long)Math.Round(percent * 1000)).ToString(CultureInfo.InvariantCulture)));

    static XElement Scheme(string name, params XElement[] changes) => new(A + "schemeClr", new XAttribute("val", name), changes);

    static string Accent(int number) => "accent" + number.ToString(CultureInfo.InvariantCulture);

    /// <summary>The color of a place: that of a series, or of a point where each has a color of its own.</summary>
    /// <param name="scheme">The number of the scheme.</param>
    /// <param name="index">The place, from 0.</param>
    /// <param name="count">How many places there are.</param>
    public static XElement At(int scheme, int index, int count)
    {
        index = Math.Max(0, index);
        if (Single(scheme) is > 0 and var one)
        {
            // Spread evenly about the accent itself: from a shade of 30 percent to a tint of as much, whole percents alone.
            count = Math.Max(count, index + 1);
            var place = scheme > 20 ? count - 1 - index : index;
            var off = -70 + 140.0 / (count + 1) * (place + 1);
            return Math.Abs(off) < 1e-9 ? Scheme(Accent(one)) : Scheme(Accent(one), off < 0 ? Element("shade", Math.Floor(100 + off + 1e-9)) : Element("tint", Math.Ceiling(100 - off - 1e-9)));
        }
        switch (scheme)
        {
            case 1:
                return Scheme("dk1", Element("tint", First[index % First.Length]));
            case 9:
                return Scheme("dk1", Element("tint", Last[index % Last.Length]));
            case 20:
                return Scheme("dk1", Element("tint", Greys[index % Greys.Length]));
            default:
                var accents = Accents(scheme);
                return Changed(Accent(accents[index % accents.Length]), Rounds[index / accents.Length % Rounds.Length]);
        }
    }

    static XElement Changed(string name, (int Times, int Plus) round) =>
        round.Times == 100 ? Scheme(name) : round.Plus == 0 ? Scheme(name, Element("lumMod", round.Times)) : Scheme(name, Element("lumMod", round.Times), Element("lumOff", round.Plus));

    /// <summary>The color of pieces that belong to no series: the first one of a scheme.</summary>
    public static XElement Alone(int scheme) => Single(scheme) is > 0 and var one ? Scheme(Accent(one)) : At(scheme, 0, 1);

    /// <summary>The scheme the series of a chart without a part for its colors have by its style of 2007.</summary>
    public static int After(int style) => style is 2 or < 1 or > 48 ? Usual : (style - 1) % 8 is 0 && style > 40 ? 9 : (style - 1) % 8 + 1;

    /// <summary>The scheme of today that stands for one of 2007: a chart goes on in it when it gets a style of today (measured).</summary>
    public static int Today(int scheme) => scheme switch { 1 or 9 => 20, 2 => Usual, >= 3 and <= 8 => scheme + 11, _ => scheme };

    /// <summary>The style of 2007 whose colors are most like those of a scheme: a chart says it for programs that know no others.</summary>
    public static int Before(int scheme) => scheme switch { 1 or 9 or 20 => 1, >= 3 and <= 8 => scheme, >= 14 and <= 19 => scheme - 11, >= 21 and <= 26 => scheme - 18, _ => 2 };

    /// <summary>The part beside a chart that names its colors.</summary>
    public static string Part(int scheme)
    {
        var (method, colors) = scheme switch
        {
            1 => ("acrossLinear", First.Select(g => Scheme("dk1", Element("tint", g)))),
            9 => ("acrossLinear", Last.Select(g => Scheme("dk1", Element("tint", g)))),
            2 => ("acrossLinear", Accents(scheme).Select(n => Scheme(Accent(n)))),
            20 => ("cycle", [Scheme("dk1")]),
            _ when Single(scheme) is > 0 and var one => (scheme > 20 ? "withinLinearReversed" : "withinLinear", [Scheme(Accent(one))]),
            _ => ("cycle", Accents(scheme).Select(n => Scheme(Accent(n)))),
        };
        var text = new StringBuilder($"<cs:colorStyle xmlns:cs=\"{ExtendedMarkup.StyleNamespace}\" xmlns:a=\"{ChartMarkup.A}\" meth=\"{method}\" id=\"{scheme.ToString(CultureInfo.InvariantCulture)}\">");
        foreach (var color in colors)
            text.Append(Said(color));
        if (method == "cycle")
        {
            // Each round through the colors changes them all in one way.
            var rounds = scheme == 20 ? Greys.Select(g => new[] { Element("tint", g) }) : Rounds.Select(r => Changed("accent1", r).Elements().ToArray());
            foreach (var changes in rounds)
                text.Append("<cs:variation>").AppendJoin("", changes.Select(Said)).Append("</cs:variation>");
        }
        return text.Append("</cs:colorStyle>").ToString();
    }

    /// <summary>A color as text, by the prefix the part has for its namespace.</summary>
    static string Said(XElement element)
    {
        var inside = string.Concat(element.Elements().Select(Said));
        var start = $"<a:{element.Name.LocalName} val=\"{(string?)element.Attribute("val")}\"";
        return inside.Length == 0 ? start + "/>" : $"{start}>{inside}</a:{element.Name.LocalName}>";
    }
}
