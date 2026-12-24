using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Charts.Looks;

/// <summary>The fill, the line, the effects and the edges a piece of a chart has: each said for itself, null for what is not said.</summary>
sealed class PieceShape
{
    public XElement? Fill, Line, Effects, Scene, Form;

    /// <summary>The fill and the effects that are those of the workbook's theme: the second or the third; 0 for ones of the look's own.</summary>
    public int ThemeFill, ThemeEffects;

    /// <summary>The color of the edges of a solid piece, where it is not that of its line.</summary>
    public XElement? Edge;
}

/// <summary>
/// The looks in the table of styles, made DrawingML. The table tells a look in a few words: a fill (none, a color, grad[…], patt[…]), a line (ln(1.5 color sysDot round)), effects
/// (fx[shadow(…)]) and the light and the edges of solid pieces. fill2, fill3, fx2 and fx3 stand for what the theme of the workbook has as its second and third.
/// </summary>
static class LookWords
{
    static readonly XNamespace A = ChartMarkup.A;

    static readonly string[] names = ["black", "zero", "first", "ph", "tx1", "tx2", "bg1", "bg2", "dk1", "dk2", "lt1", "lt2"];

    /// <summary>The words of a look: what brackets hold is one word with what stands before them.</summary>
    static List<string> Words(string look)
    {
        var words = new List<string>();
        var (from, depth) = (0, 0);
        for (var i = 0; i <= look.Length; i++)
        {
            if (i == look.Length || look[i] == ' ' && depth == 0)
            {
                if (i > from)
                    words.Add(look[from..i]);
                from = i + 1;
            }
            else
                depth += look[i] is '(' or '[' ? 1 : look[i] is ')' or ']' ? -1 : 0;
        }
        return words;
    }

    /// <summary>What stands in the brackets of a word: ln(0.75 ph) gives "0.75 ph".</summary>
    static string Inside(string word) => word[(word.IndexOfAny(['(', '[']) + 1)..^1];

    static XElement Element(string name, string value) => new(A + name, new XAttribute("val", value));

    static string Whole(double value) => ((long)Math.Round(value)).ToString(CultureInfo.InvariantCulture);

    static double Number(string text) => double.Parse(text, CultureInfo.InvariantCulture);

    /// <summary>
    /// A color: its name in the theme, ph for that of the place, first for the first one of the chart whatever the place, black, zero for one of nothing at all, or #RRGGBB, and what is done to it, in percent:
    /// * and + the lightness times and plus, @ the opacity, s and t shaded and tinted, S the saturation.
    /// </summary>
    static XElement Color(string word)
    {
        var name = word[0] == '#' ? word[..7] : names.First(n => word.StartsWith(n, StringComparison.Ordinal));
        var color = name switch
        {
            "black" => Element("prstClr", "black"),
            "zero" => new XElement(A + "scrgbClr", new XAttribute("r", "0"), new XAttribute("g", "0"), new XAttribute("b", "0")),
            "ph" => Element("schemeClr", "phClr"),
            "first" => Element("schemeClr", "first"),
            _ => name[0] == '#' ? Element("srgbClr", name[1..]) : Element("schemeClr", name),
        };
        for (var i = name.Length; i < word.Length;)
        {
            var end = i + 1;
            while (end < word.Length && (char.IsAsciiDigit(word[end]) || word[end] == '.'))
                end++;
            var change = word[i] switch { '*' => "lumMod", '+' => "lumOff", '@' => "alpha", 's' => "shade", 't' => "tint", 'S' => "satMod", _ => throw new FormatException($"'{word}' is no color.") };
            color.Add(Element(change, Whole(Number(word[(i + 1)..end]) * 1000)));
            i = end;
        }
        return color;
    }

    static bool IsColor(string word) => word[0] == '#' || names.Any(n => word.StartsWith(n, StringComparison.Ordinal) && (word.Length == n.Length || word[n.Length] is '*' or '+' or '@' or 's' or 't' or 'S'));

    /// <summary>A fill; null for a word that is none.</summary>
    static XElement? Fill(string word)
    {
        if (word == "none")
            return new XElement(A + "noFill");
        if (IsColor(word))
            return new XElement(A + "solidFill", Color(word));
        if (word.StartsWith("patt[", StringComparison.Ordinal))
        {
            // ltUpDiag color on color
            var parts = Inside(word).Split(' ');
            return new XElement(A + "pattFill", new XAttribute("prst", parts[0]), new XElement(A + "fgClr", Color(parts[1])), new XElement(A + "bgClr", Color(parts[3])));
        }
        if (!word.StartsWith("grad[", StringComparison.Ordinal))
            return null;
        var made = new XElement(A + "gradFill");
        var stops = new XElement(A + "gsLst");
        made.Add(stops);
        foreach (var part in Words(Inside(word)))
        {
            if (part.IndexOf(':', StringComparison.Ordinal) is > 0 and var at)
                stops.Add(new XElement(A + "gs", new XAttribute("pos", Whole(Number(part[..at]) * 1000)), Color(part[(at + 1)..])));
            else if (part == "tile")
                made.Add(new XElement(A + "tileRect"));
            else if (part == "flip")
                made.SetAttributeValue("flip", "none");
            else if (part == "rot")
                made.SetAttributeValue("rotWithShape", "1");
            else if (part.StartsWith("lin", StringComparison.Ordinal))
                made.Add(new XElement(A + "lin", new XAttribute("ang", Whole(Number(part[3..].TrimEnd('s')) * 60000)), new XAttribute("scaled", part[^1] == 's' ? "1" : "0")));
            else
            {
                // circle(l50,t50,r50,b50): a gradient about a point.
                var around = Inside(part).Split(',').Select(s => new XAttribute(s[..1], Whole(Number(s[1..]) * 1000)));
                made.Add(new XElement(A + "path", new XAttribute("path", "circle"), new XElement(A + "fillToRect", around)));
            }
        }
        return made;
    }

    /// <summary>A line: its width in points, its fill, its dashes, its corners; ctr for one drawn over the edge, soft for round ends, square for ends that reach out, dbl for two beside one another.</summary>
    static XElement Line(string word)
    {
        var parts = Words(Inside(word));
        if (parts.Count == 0)
            return new XElement(A + "ln", new XElement(A + "noFill"));
        var line = new XElement(A + "ln", parts.Where(p => char.IsAsciiDigit(p[0])).Select(p => new XAttribute("w", Whole(Number(p) * 12700))),
            parts.Contains("soft") ? new XAttribute("cap", "rnd") : parts.Contains("square") ? new XAttribute("cap", "sq") : parts.Contains("ctr") || parts.Contains("flat") ? new XAttribute("cap", "flat") : null,
            parts.Contains("dbl") ? new XAttribute("cmpd", "dbl") : parts.Contains("ctr") ? new XAttribute("cmpd", "sng") : null, parts.Contains("ctr") ? new XAttribute("algn", "ctr") : null);
        XElement? dash = null, join = null;
        foreach (var part in parts.Where(p => !char.IsAsciiDigit(p[0]) && p is not ("soft" or "square" or "ctr" or "flat" or "dbl")))
        {
            if (Fill(part) is { } fill)
                line.Add(fill);
            else if (part is "round" or "bevel" or "miter")
                join = part == "miter" ? new XElement(A + part, new XAttribute("lim", "800000")) : new XElement(A + part);
            else
                dash = Element("prstDash", part);
        }
        line.Add(dash, join);
        return line;
    }

    static XElement Effects(string word)
    {
        var list = new XElement(A + "effectLst");
        foreach (var one in Words(Inside(word)))
        {
            var effect = new XElement(A + one[..one.IndexOf('(', StringComparison.Ordinal)] switch { "shadow" => "outerShdw", "inner" => "innerShdw", var name => name });
            foreach (var part in Words(Inside(one)))
            {
                if (part == "still")
                    effect.SetAttributeValue("rotWithShape", "0");
                else if (part.IndexOf('=', StringComparison.Ordinal) is > 0 and var at)
                    effect.SetAttributeValue(part[..at] == "blur" ? "blurRad" : part[..at], part[(at + 1)..]);
                else
                    effect.Add(Color(part));
            }
            list.Add(effect);
        }
        return list;
    }

    /// <summary>What a look says of a shape.</summary>
    public static PieceShape Shape(string look)
    {
        var shape = new PieceShape();
        foreach (var word in Words(look))
        {
            var name = word.IndexOfAny(['(', '[']) is > 0 and var at ? word[..at] : word;
            switch (name)
            {
                case "fill2" or "fill3":
                    shape.ThemeFill = name[^1] - '0';
                    break;
                case "fx2" or "fx3":
                    shape.ThemeEffects = name[^1] - '0';
                    break;
                case "ln":
                    shape.Line = Line(word);
                    break;
                case "fx":
                    shape.Effects = Effects(word);
                    break;
                case "light":
                    shape.Scene = new XElement(A + "scene3d", new XElement(A + "camera", new XAttribute("prst", "orthographicFront")), new XElement(A + "lightRig", new XAttribute("rig", Inside(word)), new XAttribute("dir", "t")));
                    break;
                case "stuff":
                    (shape.Form ??= new XElement(A + "sp3d")).SetAttributeValue("prstMaterial", Inside(word));
                    break;
                case "top" or "under":
                    // An edge: its width and height, and its form.
                    var edge = Inside(word).Split(' ');
                    (shape.Form ??= new XElement(A + "sp3d")).Add(new XElement(A + (name == "top" ? "bevelT" : "bevelB"), new XAttribute("w", edge[0]), new XAttribute("h", edge[1]), edge.Length > 2 ? new XAttribute("prst", edge[2]) : null));
                    break;
                case "edge":
                    shape.Edge = Color(Inside(word));
                    break;
                default:
                    shape.Fill = Fill(word) ?? throw new FormatException($"'{word}' is no look.");
                    break;
            }
        }
        return shape;
    }

    /// <summary>
    /// The letters a look tells of (a:defRPr): their size, b for bold, caps, sp and the room between them, a color or a fill, major for the font of the theme's titles, face(…) for one by its name. What stands
    /// on its side (up) and what is cut off where its box ends (clip) is said of the text's body.
    /// </summary>
    public static (XElement Letters, bool Upright, bool Clipped) Letters(string look)
    {
        var letters = new XElement(A + "defRPr");
        var (upright, clipped, face, font) = (false, false, (string?)null, "mn");
        XElement? fill = null, effects = null;
        var said = new Dictionary<string, string> { ["b"] = "0", ["i"] = "0", ["u"] = "none", ["strike"] = "noStrike", ["kern"] = "1200", ["baseline"] = "0" };
        foreach (var word in Words(look))
        {
            if (char.IsAsciiDigit(word[0]))
                said["sz"] = Whole(Number(word) * 100);
            else if (word is "b" or "i")
                said[word] = "1";
            else if (word is "caps" or "nocaps")
                said["cap"] = word == "caps" ? "all" : "none";
            else if (word.StartsWith("sp", StringComparison.Ordinal))
                said["spc"] = word[2..];
            else if (word == "even")
                said["normalizeH"] = "0";
            else if (word == "major")
                font = "mj";
            else if (word.StartsWith("face(", StringComparison.Ordinal))
                face = Inside(word);
            else if (word == "up")
                upright = true;
            else if (word == "clip")
                clipped = true;
            else if (word.StartsWith("fx[", StringComparison.Ordinal))
                effects = Effects(word);
            else
                fill = Fill(word) ?? throw new FormatException($"'{word}' says nothing of letters.");
        }
        foreach (var name in Order)
        {
            if (said.TryGetValue(name, out var value))
                letters.SetAttributeValue(name, value);
        }
        letters.Add(fill, effects, new XElement(A + "latin", new XAttribute("typeface", face ?? $"+{font}-lt")), new XElement(A + "ea", new XAttribute("typeface", $"+{font}-ea")), new XElement(A + "cs", new XAttribute("typeface", $"+{font}-cs")));
        return (letters, upright, clipped);
    }

    /// <summary>The settings of letters a style tells of, in the order the file has them.</summary>
    public static readonly string[] Order = ["sz", "b", "i", "u", "strike", "kern", "cap", "spc", "normalizeH", "baseline"];
}
