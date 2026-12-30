using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Drawing;

/// <summary>A line end decoration (a:headEnd, a:tailEnd): type none, triangle, stealth, diamond, oval or arrow; sizes sm, med, lg.</summary>
public sealed record LineEnd(string Type, string Width, string Length)
{
    /// <summary>The outline and the width the file itself says of it, which DrawingML has no words for; null for one of DrawingML's own.</summary>
    public LineMarker? Marker { get; init; }

    /// <summary>What is kept beside a marker, so that it no longer counts once the line has another end.</summary>
    internal string Kind => $"{Type} {Width} {Length}";
}

/// <summary>What stands at the end of a line, by its own outline and size, as OpenDocument files say it (draw:marker).</summary>
/// <param name="Path">The outline in shares of its width, as SVG writes paths (M, L, C and Z): its point is at 0 0, and the line leads down from there.</param>
/// <param name="Length">How long it is, in shares of its width.</param>
/// <param name="Width">How wide it is, in EMU, whatever the width of the line.</param>
/// <param name="Centered">Whether its middle, not its point, lies on the end of the line.</param>
public sealed record LineMarker(string Path, double Length, double Width, bool Centered)
{
    /// <summary>The extension of a line (a:ln) that holds its markers: an element of the engine's own, "start" or "end", for each.</summary>
    const string Extension = "{2D7C9B50-5B1E-4C39-9F0A-61C4E0D2A7B3}";

    /// <summary>The extension with the markers of a line's ends (a:headEnd and a:tailEnd); null for a line without any.</summary>
    internal static XElement? Kept(params (string Which, XElement? End, LineMarker? Marker)[] ends)
    {
        var said = ends.Where(e => e is { End: not null, Marker: not null }).Select(e => new XElement(Docx.Wml.Own + e.Which, new XAttribute(XNamespace.Xmlns + "fs", Docx.Wml.Own.NamespaceName),
            new XAttribute("of", Read(e.End!).Kind), new XAttribute("d", e.Marker!.Path), new XAttribute("length", e.Marker.Length), new XAttribute("w", Math.Round(e.Marker.Width)),
            e.Marker.Centered ? new XAttribute("center", 1) : null)).ToList();
        return said.Count > 0 ? new XElement(Ns.A + "extLst", new XElement(Ns.A + "ext", new XAttribute("uri", Extension), said)) : null;
    }

    static LineEnd Read(XElement end) => new(end.Str("type") ?? "none", end.Str("w") ?? "med", end.Str("len") ?? "med");

    /// <summary>An end of a line (a:ln) with its marker, where the line keeps one that is still that of this end.</summary>
    internal static LineEnd Read(XElement line, XElement end, string which)
    {
        var read = Read(end);
        var kept = line.Element(Ns.A + "extLst")?.Elements(Ns.A + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == Extension)?.Element(Docx.Wml.Own + which);
        double? Number(string name) => double.TryParse((string?)kept!.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? value : null;
        return kept != null && (string?)kept.Attribute("of") == read.Kind && (string?)kept.Attribute("d") is { Length: > 0 } path && Number("length") is >= 0 and { } length && Number("w") is > 0 and { } width
            ? read with { Marker = new LineMarker(path, length, width, kept.Attribute("center") != null) } : read;
    }

    /// <summary>A path of the letters M, L, C and Z with its points put elsewhere.</summary>
    internal static string Mapped(string path, Func<double, double, (double X, double Y)> map, Func<double, string> number)
    {
        var (result, at) = (new System.Text.StringBuilder(), 0);
        double? x = null;
        while (at < path.Length)
        {
            var from = at;
            if (char.IsAsciiLetter(path[at]))
                result.Append(path[at++]);
            else if (path[at] is ' ' or ',')
                at++;
            else
            {
                while (at < path.Length && !char.IsAsciiLetter(path[at]) && path[at] is not (' ' or ','))
                    at++;
                if (!double.TryParse(path.AsSpan(from, at - from), NumberStyles.Float, CultureInfo.InvariantCulture, out var value))
                    return "";
                if (x is not { } across)
                {
                    x = value;
                    continue;
                }
                var (px, py) = map(across, value);
                if (result.Length > 0 && !char.IsAsciiLetter(result[^1]))
                    result.Append(' ');
                result.Append(number(px)).Append(' ').Append(number(py));
                x = null;
            }
        }
        return result.ToString();
    }
}

/// <summary>A resolved outline (a:ln, ECMA-376 Part 1, §20.1.2.2.24).</summary>
public sealed record Outline(double WidthEmu, Fill Fill, string Dash, string Cap, string Join, double MiterLimit, string Compound,
    LineEnd? Head = null, LineEnd? Tail = null)
{
    public bool Visible => Fill is not NoFill;

    /// <summary>Whether it has no width and is drawn as thin as the device draws any line, however large the page is shown: so LibreOffice draws one.</summary>
    public bool Hair { get; init; }

    /// <summary>
    /// A custom dash pattern (a:custDash, Dash "custom"): dash and space lengths in multiples of the line width, from
    /// the a:ds pairs (d and sp in thousandths of a percent of the width).
    /// </summary>
    public IReadOnlyList<double>? CustomDash { get; init; }
}

public static class OutlineReader
{
    /// <summary>
    /// Merges outline definitions: <paramref name="layers"/> are ordered from lowest priority (the theme line style
    /// referenced by lnRef) to highest (the shape's own a:ln); attributes and child groups of later layers win.
    /// </summary>
    public static Outline? Merge(IEnumerable<(XElement Line, ColorContext Colors)> layers, Func<string, string?>? images = null)
    {
        double? width = null;
        Fill? fill = null;
        string? dash = null, cap = null, join = null, compound = null;
        List<double>? custom = null;
        LineEnd? head = null, tail = null;
        double miter = 8;
        var any = false;

        foreach (var (line, colors) in layers)
        {
            any = true;
            if (line.Long("w") is { } w) width = w;
            if (line.Str("cap") is { } c) cap = c;
            if (line.Str("cmpd") is { } cm) compound = cm;
            if (FillReader.FindFill(line) is { } f) fill = FillReader.Read(f, colors, images);
            if (line.Element(Ns.A + "prstDash") is { } pd) dash = pd.Str("val") ?? "solid";
            else if (line.Element(Ns.A + "custDash") is { } cd)
            {
                custom = cd.Elements(Ns.A + "ds").SelectMany(ds => new[] { (ds.Long("d") ?? 0) / 100000.0, (ds.Long("sp") ?? 0) / 100000.0 }).ToList();
                dash = custom.Count > 0 && custom.Any(v => v > 0) ? "custom" : "solid";
            }
            if (line.Element(Ns.A + "headEnd") is { } h) head = LineMarker.Read(line, h, "start");
            if (line.Element(Ns.A + "tailEnd") is { } t) tail = LineMarker.Read(line, t, "end");
            if (line.Element(Ns.A + "round") != null) join = "round";
            else if (line.Element(Ns.A + "bevel") != null) join = "bevel";
            else if (line.Element(Ns.A + "miter") is { } m)
            {
                join = "miter";
                if (m.Long("lim") is { } lim) miter = lim / 100000.0;
            }
        }

        if (!any)
            return null;
        return new Outline(width ?? 9525, fill ?? Fill.None, dash ?? "solid", cap ?? "flat", join ?? "round", miter, compound ?? "sng", head, tail)
        {
            CustomDash = dash == "custom" ? custom : null,
        };
    }
}
