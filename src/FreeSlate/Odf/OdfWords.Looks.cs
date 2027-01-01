using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>What letters and paragraphs look like: OpenDocument's properties as Word's (w:rPr, w:pPr).</summary>
sealed partial class OdfWords
{
    static XName Fo(string name) => OdfNs.Fo + name;
    static XName Style(string name) => OdfNs.Style + name;
    static XName Text(string name) => OdfNs.Text + name;

    static string Whole(double value) => ((long)Math.Round(value, MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture);

    static string Twips(double points) => Whole(Math.Clamp(points, -31000, 31000) * 20);

    static XAttribute Val(string value) => new(W + "val", value);

    static XElement Said(string name, string value) => new(W + name, Val(value));

    /// <summary>A property that is on or off (w:b, w:keepNext).</summary>
    static XElement Flag(string name, bool on) => new(W + name, on ? null : Val("0"));

    static bool Bold(string? weight) => weight == "bold" || OdfUnits.Number(weight) is >= 600;

    /// <summary>A line round or beside something, as fo:border says it: its width with all of its lines in points, its kind and color.</summary>
    internal readonly record struct Edge(double Width, string Kind, string Color, double Inner = 0, double Gap = 0, double Outer = 0)
    {
        /// <summary>Word's own kind of line in a file of ours, and its width in eighths of a point.</summary>
        public (string Kind, string Size)? Own { get; init; }

        /// <summary>The line of one side; null for none.</summary>
        /// <param name="lines">The widths of a double line: the inner one, what lies between, the outer one.</param>
        public static Edge? Of(string? border, string? lines = null)
        {
            if (border is null or "none" or "hidden" or "")
                return null;
            double? width = null;
            var (kind, color) = ("solid", "000000");
            foreach (var word in border.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                if (OdfUnits.Color(word) is { } said)
                    color = said;
                else if (OdfUnits.Points(word) is { } points)
                    width = points;
                else if (word is "thin" or "medium" or "thick")
                    width = word switch { "thin" => 0.75, "medium" => 1.5, _ => 3 };
                else if (word is "none" or "hidden")
                    return null;
                else if (word != "transparent")
                    kind = word;
            }
            if (width is not > 0)
                return null;
            var parts = lines?.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(p => OdfUnits.Points(p) ?? 0).ToArray();
            return parts is [var inner, var gap, var outer] && kind.StartsWith("double", StringComparison.Ordinal) ? new Edge(Math.Max(width.Value, inner + gap + outer), kind, color, inner, gap, outer) : new Edge(width.Value, kind, color);
        }

        /// <summary>The line as the outline of a shape (a:ln).</summary>
        public XElement Line() => new(A + "ln", new XAttribute("w", OdfUnits.Emu(Width)), Kind.StartsWith("double", StringComparison.Ordinal) ? new XAttribute("cmpd", Outer > Inner * 1.5 && Inner > 0 ? "thickThin" : Inner > Outer * 1.5 && Outer > 0 ? "thinThick" : "dbl") : null,
            new XElement(A + "solidFill", OdfPaint.Color(Color)), Kind switch { "dotted" => "sysDot", "dashed" => "dash", "fine-dashed" => "sysDash", "dash-dot" => "dashDot", "dash-dot-dot" => "lgDashDotDot", _ => null } is { } dash ? new XElement(A + "prstDash", new XAttribute("val", dash)) : null, new XElement(A + "miter", new XAttribute("lim", 800000)));

        /// <summary>The line as a border of Word's.</summary>
        /// <param name="space">How far it stands off the text, in points; null where the border has no word for it.</param>
        public XElement Word(string name, double? space, bool shadow = false)
        {
            var both = Kind.StartsWith("double", StringComparison.Ordinal);
            var line = both ? Outer > 0 && Inner > 0 ? Math.Max(Inner, Outer) : Width / 3 : Width;
            var said = Kind switch
            {
                "dotted" => "dotted",
                "dashed" => "dashed",
                "fine-dashed" => "dashSmallGap",
                "dash-dot" => "dotDash",
                "dash-dot-dot" => "dotDotDash",
                "groove" => "threeDEngrave",
                "ridge" => "threeDEmboss",
                "inset" => "inset",
                "outset" => "outset",
                _ when both => Outer > Inner * 1.5 && Inner > 0 ? "thickThin" + Between() : Inner > Outer * 1.5 && Outer > 0 ? "thinThick" + Between() : "double",
                _ => "single",
            };
            var result = new XElement(W + name, Val(Own?.Kind ?? said), new XAttribute(W + "sz", Own?.Size ?? Whole(Math.Clamp(line * 8, 2, 96))), new XAttribute(W + "space", Whole(Math.Clamp(space ?? 0, 0, 31))),
                new XAttribute(W + "color", Color), shadow ? new XAttribute(W + "shadow", 1) : null);
            // What Word rounds (see Wml.Own).
            if (space is { } far && Math.Abs(far - Math.Clamp(Math.Round(far), 0, 31)) > 0.004)
                result.SetAttributeValue(Docx.Wml.Own + "space", Exact(far));
            if (Own == null && both)
            {
                var (inner, gap, outer) = Inner > 0 && Outer > 0 ? (Inner, Gap, Outer) : (Width / 3, Width / 3, Width / 3);
                result.SetAttributeValue(Docx.Wml.Own + "lines", string.Join(' ', (name is "top" or "left" ? new[] { outer, gap, inner } : [inner, gap, outer]).Select(Exact)));
            }
            else if (Own == null && said is not ("threeDEngrave" or "threeDEmboss") && Math.Abs(line * 8 - Math.Clamp(Math.Round(line * 8), 2, 96)) > 0.03)
                result.SetAttributeValue(Docx.Wml.Own + "lines", Exact(line));
            return result;
        }

        string Between() => Gap >= Math.Max(Inner, Outer) * 0.9 ? "LargeGap" : Gap > Math.Min(Inner, Outer) * 1.5 ? "MediumGap" : "SmallGap";
    }

    static string Exact(double points) => Math.Round(points, 4).ToString(CultureInfo.InvariantCulture);

    /// <summary>The shadow of a box, as far down as across (the mean of both, measured with LibreOffice); null where it has none.</summary>
    static (double X, double Y, string Color)? Cast(OdfLook look) => Cast(look[Style("shadow")]);

    static (double X, double Y, string Color)? Cast(string? said)
    {
        if (said is null or "none")
            return null;
        var (color, reach) = ("808080", new List<double>());
        foreach (var word in said.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (OdfUnits.Color(word) is { } own)
                color = own;
            else if (OdfUnits.Points(word) is { } points)
                reach.Add(points);
        }
        if (reach is not [var x, var y, ..] || x == 0 && y == 0)
            return null;
        var far = (Math.Abs(x) + Math.Abs(y)) / 2;
        return (x < 0 ? -far : far, y < 0 ? -far : far, color);
    }

    static readonly string[] LetterSides = ["left", "top", "right", "bottom"];

    /// <summary>
    /// The box around letters, each of whose sides has its line and its distance to the letters where it has a line, and its shadow (see
    /// <see cref="Docx.Wml.Own"/>); lengths are in whole twips (measured with LibreOffice).
    /// </summary>
    static XElement LetterBox(OdfLook t)
    {
        string? Of(string name, string side) => t[OdfNs.Loext + (name + "-" + side)] ?? t[Fo(name + "-" + side)];
        static double Twips(double points) => Math.Round(points * 20) / 20;
        var edges = LetterSides.Select(side => Edge.Of(Of("border", side), t[OdfNs.Loext + ("border-line-width-" + side)] ?? t[Style("border-line-width-" + side)])).ToArray();
        var spaces = LetterSides.Select(side => Math.Max(0, OdfUnits.Points(Of("padding", side)) ?? 0)).ToArray();
        var first = Array.FindIndex(edges, e => e != null);
        var none = new XElement(W + "bdr", Val("none"), new XAttribute(W + "sz", 0), new XAttribute(W + "space", 0), new XAttribute(W + "color", "auto"));
        var cast = Cast(t[OdfNs.Loext + "shadow"] ?? t[Style("shadow")]);
        if (first < 0 && cast == null)
            return none;
        var result = first < 0 ? none : edges[first]!.Value.Word("bdr", spaces[first], cast != null);
        result.SetAttributeValue(Docx.Wml.Own + "rooms", string.Join(' ', edges.Select((e, i) => Exact(e is { } edge ? Twips(edge.Width) + Twips(spaces[i]) : 0))));
        if (cast is { } shadow)
            result.SetAttributeValue(Docx.Wml.Own + "shadow", Exact(Twips(shadow.X)) + " " + Exact(shadow.Y < 0 ? -Math.Abs(Twips(shadow.X)) : Math.Abs(Twips(shadow.X))) + " " + shadow.Color);
        if (edges.Any(e => e != edges[0]) || spaces.Any(s => s != spaces[0]))
        {
            for (var i = 0; i < edges.Length; i++)
            {
                if (edges[i]?.Word("bdr", spaces[i]) is { } line)
                    result.Add(new XElement(Docx.Wml.Own + LetterSides[i], line.Attributes()));
            }
        }
        return result;
    }

    static Edge? EdgeOf(OdfLook look, string side) =>
        Kept(Edge.Of(look[Fo("border-" + side)], look[Style("border-line-width-" + side)]), look[Fo("border-" + side)], look[W + ("border-" + side)]);

    /// <summary>A line with the kind and width it had in Word, which this engine wrote beside it, as long as the file still says the line it wrote.</summary>
    static Edge? Kept(Edge? edge, string? said, string? kept) =>
        edge is { } line && kept?.Split('|', 2) is [var own, var was] && was == said && own.Split(' ') is [var kind, var size] && kind.All(char.IsAsciiLetterOrDigit) && size.All(char.IsAsciiDigit)
            ? line with { Own = (kind, size) } : edge;

    static double Padding(OdfLook look, string side) => Math.Max(0, OdfUnits.Points(look[Fo("padding-" + side)]) ?? 0);

    static XElement Shading(string color) => new(W + "shd", Val("clear"), new XAttribute(W + "color", "auto"), new XAttribute(W + "fill", color));

    /// <summary>The color a fill comes down to where only one can be had: a gradient's middle.</summary>
    string? Ground(OdfLook look)
    {
        // Without its picture a filling shows its color in LibreOffice.
        string? Missing() => (byOffice || document.Ours ? null : OdfUnits.Color(look[OdfNs.Draw + "fill-color"])) ?? OdfUnits.Color(look[Fo("background-color")]) ?? (byOffice || document.Ours ? null : document.Usual.Fill);
        switch (look[OdfNs.Draw + "fill"])
        {
            case "solid" when OdfUnits.Percent(look[OdfNs.Draw + "opacity"]) is not < 0.05:
                return OdfUnits.Color(look[OdfNs.Draw + "fill-color"]) ?? OdfUnits.Color(look[Fo("background-color")]);
            case "gradient" when styles.Paint("gradient", look[OdfNs.Draw + "fill-gradient-name"]) is { } gradient:
                var (start, end) = (OdfUnits.Color((string?)gradient.Attribute(OdfNs.Draw + "start-color")), OdfUnits.Color((string?)gradient.Attribute(OdfNs.Draw + "end-color")));
                if (start == null || end == null)
                    return start ?? end;
                int Part(string color, int at) => int.Parse(color.AsSpan(at, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                return string.Concat(new[] { 0, 2, 4 }.Select(at => ((Part(start, at) + Part(end, at)) / 2).ToString("X2", CultureInfo.InvariantCulture)));
            case "none":
                return null;
            case "bitmap" when styles.Paint("fill-image", look[OdfNs.Draw + "fill-image-name"]) is { } image && look[OdfNs.Style + "repeat"] is null or "repeat" or "stretch":
                return Average(image) ?? Missing();
            case "bitmap" when styles.Paint("fill-image", look[OdfNs.Draw + "fill-image-name"]) == null:
                return Missing();
            default:
                return OdfUnits.Color(look[Fo("background-color")]) ?? (look.Child(Style("background-image")) is { } tile && (string?)tile.Attribute(Style("repeat")) != "no-repeat" ? Average(tile) : null);
        }
    }

    /// <summary>Whether a picture stands behind a paragraph that is shown once and so gives it no color.</summary>
    bool Once(OdfLook look) => !byOffice && !document.Ours && (look[OdfNs.Draw + "fill"] is { } kind ? kind == "bitmap" && look[Style("repeat")] == "no-repeat"
        : (string?)look.Child(Style("background-image"))?.Attribute(Style("repeat")) == "no-repeat");

    /// <summary>
    /// The shading of a paragraph: the color its ground comes to, all Word has, and in the engine's own words what it is really filled with where that is a
    /// gradient, a hatch or a picture (see <see cref="Docx.Shading.Ground"/>).
    /// </summary>
    XElement Grounded(OdfLook look)
    {
        var mean = Ground(look);
        // What is seen through lets the white of the page into the color the letters go by (measured with LibreOffice).
        if (mean != null && !byOffice && !document.Ours && look[OdfNs.Draw + "fill"] is "solid" or "gradient" && OdfUnits.Percent(look[OdfNs.Draw + "opacity"]) is >= 0 and < 1 and var seen)
        {
            mean = string.Concat(new[] { 0, 2, 4 }.Select(at => int.Parse(mean.AsSpan(at, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture))
                .Select(part => ((int)Math.Round(part * seen + 255 * (1 - seen))).ToString("X2", CultureInfo.InvariantCulture)));
        }
        var shading = Shading(mean ?? "auto");
        if (byOffice || document.Ours || !(look[OdfNs.Draw + "fill"] is "gradient" or "hatch" or "bitmap" || look[OdfNs.Draw + "fill"] == null && look.Child(Style("background-image")) is { HasAttributes: true }))
            return shading;
        // Its size is not known yet: nothing it is made of goes by that but the place of a picture that is shown once.
        const double Size = 1000;
        var fill = Backing(look, Size, Size, new OdfPaint(document, bytes => parts.Picture(Main, OdfPictures.Shown(bytes))));
        if (fill.Name.LocalName is not ("gradFill" or "pattFill" or "blipFill"))
            return shading;
        var ground = new XElement(Docx.Wml.Own + "ground", fill);
        if (fill.Element(A + "stretch")?.Element(A + "fillRect") is { HasAttributes: true } once)
        {
            double Share(string side) => OdfUnits.Number((string?)once.Attribute(side)) / 100000 ?? 0;
            var (left, top, right, bottom) = (Share("l"), Share("t"), Share("r"), Share("b"));
            static double Side(double near, double far) => Math.Abs(near + far) < 1e-6 ? 0.5 : Math.Round(near / (near + far), 3);
            ground.SetAttributeValue(Docx.Wml.Own + "once", string.Join(' ', new[] { (1 - left - right) * Size, (1 - top - bottom) * Size, Side(left, right), Side(top, bottom) }.Select(v => Exact(v))));
            once.RemoveAttributes();
        }
        // Word looks for the pictures parts name even where it leaves out what names them, and opens no document where one is not found.
        foreach (var named in ground.Descendants().Attributes(R + "embed").ToList())
        {
            named.Parent!.SetAttributeValue(Docx.Wml.Own + "embed", named.Value);
            named.Remove();
        }
        shading.Add(ground);
        return shading;
    }

    readonly Dictionary<string, string?> tones = [];

    /// <summary>The color a picture has on the whole: Word has no pictures behind paragraphs, cells and sections.</summary>
    string? Average(XElement picture)
    {
        var key = (string?)picture.Attribute(OdfNs.XLink + "href") ?? "";
        if (key.Length > 0 && tones.TryGetValue(key, out var known))
            return known;
        return tones[key] = document.Bytes(picture) is { } bytes ? OdfPixels.Mean(bytes) : null;
    }

    /// <summary>A gradient whose colors run as those of a picture do, across or down, whichever tells more of it; a:gradFill, a:solidFill for one of a single color.</summary>
    XElement? Blend(XElement picture)
    {
        const int Steps = 9;
        if (document.Bytes(picture) is not { } bytes || Metafiles.PicturePixels.Decode(bytes) is not var (width, height, pixels) || width * height == 0)
            return null;
        static double Far(string a, string b) => Enumerable.Range(0, 3).Sum(c => Math.Abs(Convert.ToInt32(a.Substring(2 * c, 2), 16) - Convert.ToInt32(b.Substring(2 * c, 2), 16)));
        List<string> Run(bool down) => Enumerable.Range(0, Steps).Select(n =>
        {
            var (from, to) = ((down ? height : width) * n / Steps, Math.Max((down ? height : width) * (n + 1) / Steps, (down ? height : width) * n / Steps + 1));
            return down ? OdfPixels.Mean(pixels, width, 0, Math.Min(from, height - 1), width, Math.Min(to, height)) : OdfPixels.Mean(pixels, width, Math.Min(from, width - 1), 0, Math.Min(to, width), height);
        }).ToList();
        static double Changes(List<string> run) => run.Zip(run.Skip(1), Far).Sum();
        var (across, down) = (Run(false), Run(true));
        var best = Changes(across) >= Changes(down) ? across : down;
        return Changes(best) < 12
            ? new XElement(A + "solidFill", OdfPaint.Color(best[Steps / 2]))
            : new XElement(A + "gradFill", new XAttribute("rotWithShape", 1), new XElement(A + "gsLst", best.Select((color, n) => new XElement(A + "gs", new XAttribute("pos", 100_000 * n / (Steps - 1)), OdfPaint.Color(color)))),
                new XElement(A + "lin", new XAttribute("ang", best == across ? 0 : 5_400_000), new XAttribute("scaled", 0)));
    }

    // Letters.

    /// <summary>The order Word keeps the properties of letters in.</summary>
    static readonly string[] LetterOrder =
    [
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "vanish", "color", "spacing", "w", "kern", "position", "sz", "szCs",
        "highlight", "u", "effect", "bdr", "shd", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "textFill",
    ];

    static bool On(XElement? flag) => flag != null && (string?)flag.Attribute(W + "val") is not ("0" or "false");

    /// <summary>
    /// How far a text is raised, as a share of its size, and how large it then is; whether Word has it as super- or subscript, and whether
    /// it goes as far as its line reaches, whatever that is. Null for text on the line.
    /// </summary>
    static (double Rise, double Size, bool Usual, bool Reaches)? Raised(string? position)
    {
        var said = position?.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (said is not { Length: > 0 })
            return null;
        var size = said.Length > 1 ? OdfUnits.Percent(said[1]) ?? 0.58 : 0.58;
        // Raised by itself a text ends where the letters around it do, above or below.
        if (said[0] is "super" or "sub")
            return size is >= 0.5 and <= 0.7 ? (said[0] == "super" ? 0.33 : -0.33, size, true, true) : (said[0] == "super" ? 0.89 * (1 - size) : -0.22 * (1 - size), size, false, true);
        var rise = OdfUnits.Percent(said[0]) ?? 0;
        return Math.Abs(rise) < 0.005 && size > 0.995 ? null : (rise, size, Math.Abs(rise) is >= 0.2 and <= 0.4 && size is >= 0.5 and <= 0.7, false);
    }

    /// <param name="place">"underline", or "overline" for the line above the letters.</param>
    static string Underline(OdfLook look, string place = "underline")
    {
        XName Of(string what) => Style("text-" + place + "-" + what);
        var (style, type) = (look[Of("style")], look[Of("type")]);
        if (style is null or "none" && type is null or "none")
            return "none";
        var heavy = look[Of("width")] is "bold" or "thick" or "medium" || OdfUnits.Points(look[Of("width")]) is > 1.5;
        var both = type == "double";
        return style switch
        {
            "dotted" => heavy ? "dottedHeavy" : "dotted",
            "dash" => heavy ? "dashedHeavy" : "dash",
            "long-dash" => heavy ? "dashLongHeavy" : "dashLong",
            "dot-dash" => heavy ? "dashDotHeavy" : "dotDash",
            "dot-dot-dash" => heavy ? "dashDotDotHeavy" : "dotDotDash",
            "wave" or "small-wave" => both ? "wavyDouble" : heavy ? "wavyHeavy" : "wave",
            _ => both ? "double" : heavy ? "thick" : look[Of("mode")] == "skip-white-space" ? "words" : "single",
        };
    }

    /// <summary>A look's properties of letters as Word's: every one said, or only those the look says itself.</summary>
    /// <param name="script">"" for the Latin side of the look, "-asian" or "-complex" for letters of those scripts, which may have a size and weight of their own.</param>
    XElement Letters(OdfLook t, string script = "", bool partial = false)
    {
        var result = new XElement(W + "rPr");
        bool Says(params ReadOnlySpan<XName> names)
        {
            foreach (var name in names)
            {
                if (t[name] != null)
                    return true;
            }
            return !partial;
        }
        XName Scripted(string property, string side) => side.Length == 0 ? Fo(property) : Style(property + side);

        var (latin, asian, complex) = (styles.Family(t), styles.Family(t, "-asian"), styles.Family(t, "-complex"));
        // Digits of a run from right to left have a font of their own in Word; this engine's files say it.
        if (document.Ours && t[W + "rtl"] is { Length: > 1 } plain)
            latin = plain;
        if (!partial)
        {
            latin ??= "Times New Roman";
            (asian, complex) = (asian ?? latin, complex ?? latin);
        }
        // Blanks and signs that go with letters of Asia have their font.
        var hint = document.Ours ? t[W + "hint"] : script == "-asian" && !byOffice ? "eastAsia" : null;
        if ((latin ?? asian ?? complex ?? hint) != null)
        {
            result.Add(new XElement(W + "rFonts", hint != null ? new XAttribute(W + "hint", hint) : null, latin != null ? new XAttribute(W + "ascii", latin) : null, asian != null ? new XAttribute(W + "eastAsia", asian) : null, latin != null ? new XAttribute(W + "hAnsi", latin) : null,
                complex != null ? new XAttribute(W + "cs", complex) : null));
        }
        var side = script == "-asian" ? script : "";
        if (Says(Scripted("font-weight", side)))
            result.Add(Flag("b", Bold(t[Scripted("font-weight", side)])));
        if (Says(Style("font-weight-complex")))
            result.Add(Flag("bCs", Bold(t[Style("font-weight-complex")])));
        if (Says(Scripted("font-style", side)))
            result.Add(Flag("i", t[Scripted("font-style", side)] is "italic" or "oblique"));
        if (Says(Style("font-style-complex")))
            result.Add(Flag("iCs", t[Style("font-style-complex")] is "italic" or "oblique"));
        if (Says(Fo("text-transform")))
            result.Add(Flag("caps", t[Fo("text-transform")] == "uppercase"));
        if (Says(Fo("font-variant")))
            result.Add(Flag("smallCaps", t[Fo("font-variant")] == "small-caps"));
        if (Says(Style("text-line-through-style"), Style("text-line-through-type")))
        {
            var struck = t[Style("text-line-through-style")] is { } through ? through != "none" : t[Style("text-line-through-type")] is "single" or "double";
            var twice = struck && t[Style("text-line-through-type")] == "double";
            result.Add(Flag("strike", struck && !twice), Flag("dstrike", twice));
        }
        if (Says(Style("text-outline")))
            result.Add(Flag("outline", t[Style("text-outline")] == "true"));
        if (Says(Fo("text-shadow")))
            result.Add(Flag("shadow", t[Fo("text-shadow")] is not (null or "none" or "")));
        if (Says(Style("font-relief")))
            result.Add(Flag("emboss", t[Style("font-relief")] == "embossed"), Flag("imprint", t[Style("font-relief")] == "engraved"));
        if (Says(Text("display")))
            result.Add(Flag("vanish", t[Text("display")] is "none"));
        if (Says(Fo("color"), Style("use-window-font-color")))
        {
            var color = t[Style("use-window-font-color")] == "true" ? null : OdfUnits.Color(t[Fo("color")]);
            result.Add(Said("color", color ?? "auto"));
            // What is seen through stands beside it, in the words of Word 2010.
            if (color != null && OdfUnits.Percent(t[OdfNs.Loext + "opacity"]) is < 0.995 and var opacity)
            {
                var w14 = Docx.Wml.W14;
                result.Add(new XElement(w14 + "textFill", new XElement(w14 + "solidFill", new XElement(w14 + "srgbClr", new XAttribute(w14 + "val", color), new XElement(w14 + "alpha", new XAttribute(w14 + "val", Whole((1 - opacity) * 100000)))))));
            }
        }
        if (Says(Fo("letter-spacing")))
            result.Add(Said("spacing", Twips(OdfUnits.Points(t[Fo("letter-spacing")]) ?? 0)));
        if (Says(Style("text-scale")))
            result.Add(Said("w", Whole(Math.Clamp(OdfUnits.Percent(t[Style("text-scale")]) ?? 1, 0.01, 6) * 100)));
        if (Says(Style("letter-kerning")))
            result.Add(Said("kern", t[Style("letter-kerning")] == "true" || t[Style("letter-kerning")] == null && kerned ? "2" : "0"));

        var size = OdfUnits.Points(t[Scripted("font-size", side)]) ?? OdfUnits.Points(t[Fo("font-size")]);
        var raised = Raised(t[Style("text-position")]);
        // Other heights than Word's own two need the size they are a share of.
        var free = raised is { Usual: false };
        // How exactly the letters stand and how large they are Word has no words for (see Wml.Own).
        var exact = !byOffice && !document.Ours;
        if (!partial || free && size != null)
        {
            var position = Said("position", Whole(free ? raised!.Value.Rise * (size ?? 12) * 2 : 0));
            if (exact && free)
                position.Add(new XAttribute(Docx.Wml.Own + "of", Exact(size ?? 12)), raised!.Value.Reaches ? null : new XAttribute(Docx.Wml.Own + "rise", Exact(raised.Value.Rise * 100)));
            result.Add(position);
        }
        XElement Sized(string name, double points)
        {
            var twips = free ? Math.Floor(points * raised!.Value.Size * 20 + 1e-6) : Math.Round(points * 20, MidpointRounding.AwayFromZero);
            var said = Said(name, Whole(Math.Clamp(free ? points * raised!.Value.Size * 2 : points * 2, 1, 3276)));
            if (exact && twips % 10 != 0)
                said.Add(new XAttribute(Docx.Wml.Own + "points", Exact(twips / 20)));
            return said;
        }
        if (Says(Scripted("font-size", side)) && (size != null || !partial))
            result.Add(Sized("sz", size ?? 12));
        if (Says(Style("font-size-complex")))
            result.Add(Sized("szCs", OdfUnits.Points(t[Style("font-size-complex")]) ?? size ?? 12));
        if (Says(Style("text-underline-style"), Style("text-underline-type")))
            result.Add(new XElement(W + "u", Val(Underline(t)), OdfUnits.Color(t[Style("text-underline-color")]) is { } line ? new XAttribute(W + "color", line) : null));
        // Word has no line above letters.
        if (t[Style("text-overline-style")] != null || t[Style("text-overline-type")] != null)
            result.Add(new XElement(Docx.Wml.Own + "overline", Val(Underline(t, "overline")), OdfUnits.Color(t[Style("text-overline-color")]) is { } over ? new XAttribute(W + "color", over) : null));
        if (Says(Style("text-blinking")))
            result.Add(Said("effect", t[Style("text-blinking")] == "true" ? "blinkBackground" : "none"));
        var border = t[OdfNs.Loext + "border-top"] ?? t[Fo("border-top")];
        if (!byOffice && !document.Ours && (!partial || LetterSides.Any(side => (t[OdfNs.Loext + ("border-" + side)] ?? t[Fo("border-" + side)]) != null) || (t[OdfNs.Loext + "shadow"] ?? t[Style("shadow")]) != null))
            result.Add(LetterBox(t));
        else if (border != null || !partial)
        {
            result.Add(Kept(Edge.Of(border), border, t[W + "border-top"]) is { } edge ? edge.Word("bdr", OdfUnits.Points(t[OdfNs.Loext + "padding-left"] ?? t[Fo("padding-left")]) ?? 0, (t[OdfNs.Loext + "shadow"] ?? "none") != "none")
                : new XElement(W + "bdr", Val("none"), new XAttribute(W + "sz", 0), new XAttribute(W + "space", 0), new XAttribute(W + "color", "auto")));
        }
        if (Says(Fo("background-color")))
        {
            // Our own files tell a highlighter's color from shading.
            var ground = OdfUnits.Color(t[Fo("background-color")]);
            var marked = document.Ours && t[W + "highlight"] is { } said && ground != null && Docx.Layout.WordFonts.Highlight(said) is { } color && color == FreeSlate.Drawing.RgbColor.FromHex(ground) ? said : null;
            if (marked != null || document.Ours && !partial)
                result.Add(Said("highlight", marked ?? "none"));
            if (marked == null || !partial)
                result.Add(Shading(marked == null ? ground ?? "auto" : "auto"));
        }
        if (Says(Style("text-position")))
        {
            var align = Said("vertAlign", raised is { Usual: true } high ? high.Rise > 0 ? "superscript" : "subscript" : "baseline");
            if (exact && raised is { Usual: true } stands)
                align.Add(new XAttribute(Docx.Wml.Own + "size", Exact(stands.Size * 100)), stands.Reaches ? null : new XAttribute(Docx.Wml.Own + "rise", Exact(stands.Rise * 100)));
            result.Add(align);
        }
        if (Says(Style("text-emphasize")))
        {
            result.Add(Said("em", t[Style("text-emphasize")] is { } mark && mark != "none"
                ? mark.Contains("below", StringComparison.Ordinal) ? "underDot" : mark.StartsWith("accent", StringComparison.Ordinal) ? "comma" : mark.StartsWith("circle", StringComparison.Ordinal) ? "circle" : "dot" : "none"));
        }
        string? Language(string which)
        {
            var (language, country) = which.Length == 0 ? (t[Fo("language")], t[Fo("country")]) : (t[Style("language" + which)], t[Style("country" + which)]);
            var written = which.Length == 0 ? t[Fo("script")] : t[Style("script" + which)];
            return language is null ? null : language is "none" or "zxx" ? "x-none" : language + (written is { Length: 4 } ? "-" + written : "") + (country is { Length: > 0 } and not "none" ? "-" + country : "");
        }
        var (own, east, right) = (Language(""), Language("-asian"), Language("-complex"));
        if ((own ?? east ?? right) != null)
            result.Add(new XElement(W + "lang", own != null ? Val(own) : null, east != null ? new XAttribute(W + "eastAsia", east) : null, right != null ? new XAttribute(W + "bidi", right) : null));
        if (Says(Style("text-combine")) && t[Style("text-combine")] is { } combined && (combined == "lines" || !partial && combined != "none"))
        {
            var (open, close) = (t[Style("text-combine-start-char")], t[Style("text-combine-end-char")]);
            result.Add(new XElement(W + "eastAsianLayout", new XAttribute(W + "id", 1), combined == "lines" ? new XAttribute(W + "combine", 1) : new XAttribute(W + "vert", 1),
                combined == "lines" && (open ?? close) is { Length: > 0 } ? new XAttribute(W + "combineBrackets", open switch { "[" => "square", "<" => "angle", "{" => "curly", _ => "round" }) : null,
                combined != "lines" ? new XAttribute(W + "vertCompress", 1) : null));
        }
        // Letters turned a quarter: up at 90 degrees, down at every other angle but none (measured with LibreOffice).
        else if (!byOffice && !document.Ours && OdfUnits.Degrees(t[Style("text-rotation-angle")], 1) is { } angle && (angle != 0 || partial))
            result.Add(new XElement(W + "eastAsianLayout", new XAttribute(W + "id", 1), new XAttribute(W + "vert", angle != 0 ? 1 : 0), new XAttribute(Docx.Wml.Own + "turn", angle == 90 ? "up" : "down")));
        // The looks of Word's newer letters stand in our own files in its words.
        if (document.Ours)
        {
            foreach (var word in t.Children.Where(c => c.Name.Namespace == Docx.Wml.W14))
            {
                result.Elements(word.Name).Remove();
                result.Add(new XElement(word));
            }
        }
        return result;
    }

    static void Order(XElement properties, string[] order)
    {
        var elements = properties.Elements().ToList();
        properties.RemoveNodes();
        // What Word 2010 brought stands behind all else.
        properties.Add(elements.OrderBy(e => e.Name.Namespace == Docx.Wml.W14 ? order.Length : Array.IndexOf(order, e.Name.LocalName)));
    }

    /// <summary>What a character style makes of the letters of a paragraph's style, as Word reckons it.</summary>
    static XElement Upon(XElement paragraph, XElement character)
    {
        var result = new XElement(paragraph);
        foreach (var said in character.Elements())
        {
            var known = result.Element(said.Name);
            if (known == null)
                result.Add(new XElement(said));
            else if (Toggles.Contains(said.Name.LocalName))
                known.ReplaceWith(Flag(said.Name.LocalName, On(known) != On(said)));
            else if (said.Name.LocalName is "rFonts" or "lang")
            {
                foreach (var attribute in said.Attributes())
                    known.SetAttributeValue(attribute.Name, attribute.Value);
            }
            else
                known.ReplaceWith(new XElement(said));
        }
        return result;
    }

    /// <summary>What properties say beyond what is known without them.</summary>
    static XElement Less(XElement all, XElement? known)
    {
        if (known == null)
            return all;
        // Letters below that are seen through stay so where nothing says that these are not.
        var fill = Docx.Wml.W14 + "textFill";
        if (known.Element(fill) != null && all.Element(fill) == null && (string?)all.Element(W + "color")?.Attribute(W + "val") is { } solid)
            all.Add(new XElement(fill, new XElement(Docx.Wml.W14 + "solidFill", new XElement(Docx.Wml.W14 + "srgbClr", new XAttribute(Docx.Wml.W14 + "val", solid == "auto" ? "000000" : solid)))));
        foreach (var child in all.Elements().ToList())
        {
            if (known.Element(child.Name) is not { } same)
                continue;
            if (XNode.DeepEquals(same, child))
                child.Remove();
            else if (child.Name.LocalName is "rFonts" or "lang")
            {
                foreach (var attribute in child.Attributes().ToList())
                {
                    if ((string?)same.Attribute(attribute.Name) == attribute.Value)
                        attribute.Remove();
                }
                if (!child.HasAttributes)
                    child.Remove();
            }
        }
        return all;
    }

    // Paragraphs.

    static readonly string[] ParagraphOrder =
    [
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
        "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
        "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
    ];

    /// <summary>Whether tab stops hold past the margins, but for those of the text's sections.</summary>
    bool PastMargin => !byOffice && !document.Ours && document.Setting("TabOverMargin") == "true";

    /// <summary>Whether tab stops count from the paragraph's indent, as OpenOffice has them, rather than from the edge of the text.</summary>
    readonly bool tabsFromIndent;

    /// <summary>Whether what is hidden gives its line height all the same.</summary>
    readonly bool hiddenCounts;

    /// <summary>Whether the lines beside a paragraph stand outside of its indents, as Word has them, instead of taking of its width.</summary>
    readonly bool linesOutside;

    /// <summary>What the lines beside a paragraph, their distance and its shadow take of its width.</summary>
    double Beside(OdfLook p, string side)
    {
        if (linesOutside)
            return 0;
        var cast = Cast(p)?.X ?? 0;
        return (EdgeOf(p, side)?.Width ?? 0) + (EdgeOf(p, side) != null || p[Fo("padding-" + side)] != null && (!byOffice || Lined(p)) ? Padding(p, side) : 0) + Math.Max(0, side == "left" ? -cast : cast);
    }

    /// <summary>
    /// Where the lines of a paragraph begin and end, in points from the edges of the text, and how far its first line begins from there.
    /// </summary>
    readonly record struct Edges(double Left, double Right, double First)
    {
        /// <summary>What its tab stops count from, its own ones and those that follow at equal distances; null where the file's settings say it.</summary>
        public double? Stops { get; init; }

        /// <summary>Where the inside of the box around the paragraph begins, and how wide the box of its label is, where its indents do not say it.</summary>
        public double? Inside { get; init; }
        public double? Label { get; init; }

        /// <summary>Where the tab stop of the paragraph's list stands, and where it stands for this paragraph, where that is another place.</summary>
        public (double From, double To)? Stop { get; init; }

        public static implicit operator Edges((double Left, double Right, double First) said) => new(said.Left, said.Right, said.First);
    }

    /// <summary>A paragraph's indents in points: of its text, with what a line beside it takes.</summary>
    Edges Indents(OdfLook p) =>
        Within(p, OdfUnits.Points(p[Fo("margin-left")]) ?? 0, OdfUnits.Points(p[Fo("margin-right")]) ?? 0, OdfUnits.Points(p[Fo("text-indent")]) ?? 0);

    /// <summary>Where the text of a paragraph begins and ends that has its margins there.</summary>
    Edges Within(OdfLook p, double left, double right, double first)
    {
        var (before, after) = (Beside(p, "left"), Beside(p, "right"));
        // In older files the lines begin where their indents say, whatever the border and its distance take, only not left of these (measured
        // with LibreOffice: boxes with ten indents, with lines on all sides, at one alone and with none).
        if (formerIndents && before > 0 && !document.Ours)
        {
            var inside = left + before + Math.Min(0, first);
            var lines = Math.Max(inside, left);
            return new(lines, right + after, Math.Max(inside, left + first) - lines) { Stops = tabsFromIndent ? left : null };
        }
        // The border and its distance stand between the indent and the text, whatever the first line's indent is; tab stops count from the
        // indent without them, a hanging first line's among them (measured with LibreOffice: 48 paragraphs with borders and 36 with stops).
        return new(left + before, right + after, first) { Stops = before > 0 && tabsFromIndent && !document.Ours ? left : null };
    }

    static bool Lined(OdfLook p) => EdgeOf(p, "left") != null || EdgeOf(p, "right") != null || EdgeOf(p, "top") != null || EdgeOf(p, "bottom") != null;

    /// <summary>Whether a paragraph stands in a box: lines, a ground, a shadow or only room around it.</summary>
    bool Boxed(OdfLook p) => Lined(p) || Ground(p) != null || Once(p) || Cast(p) != null || !byOffice && !document.Ours && !linesOutside && (Padding(p, "left") > 0 || Padding(p, "right") > 0);

    static XElement Indent(Edges indents) => new(W + "ind", new XAttribute(W + "left", Twips(indents.Left)), new XAttribute(W + "right", Twips(indents.Right)),
        indents.First < 0 ? new XAttribute(W + "hanging", Twips(-indents.First)) : new XAttribute(W + "firstLine", Twips(indents.First)),
        indents.Stops is { } stops ? new XAttribute(Docx.Wml.Own + "stops", Twips(stops)) : null,
        indents.Inside is { } inside ? new XAttribute(Docx.Wml.Own + "inside", Twips(inside)) : null,
        indents.Label is { } label ? new XAttribute(Docx.Wml.Own + "label", Twips(label)) : null);

    /// <summary>What stands above a paragraph, in points; in our own files what it has beyond that where a page begins with it.</summary>
    double Above(OdfLook p) => document.Ours && OdfUnits.Whole(p[W + "before"]) is { } own ? own / 20.0 : OdfUnits.Points(p[Fo("margin-top")]) ?? 0;

    /// <summary>What stands below it; in our own files also where that is said as the room of the shape it ends (<see cref="OdtWriter"/>).</summary>
    double Under(OdfLook p) => document.Ours && OdfUnits.Whole(p[W + "after"]) is { } own ? own / 20.0 : OdfUnits.Points(p[Fo("margin-bottom")]) ?? 0;

    /// <summary>A look's properties of paragraphs as Word's, every one said.</summary>
    /// <param name="indents">The indents to take in place of the look's own: those of a paragraph in a list.</param>
    /// <param name="drawn">
    /// Whether it stands in a shape drawn in a text, whose tab stops LibreOffice reads and writes in another unit: a stop is as many
    /// twentieths of a point away as the file says hundredths of a millimeter (measured).
    /// </param>
    XElement Paragraph(OdfLook p, OdfLook t, Edges? indents = null, bool drawn = false)
    {
        var result = new XElement(W + "pPr");
        result.Add(Flag("keepNext", p[Fo("keep-with-next")] == "always"));
        result.Add(Flag("keepLines", p[Fo("keep-together")] == "always"));
        result.Add(Flag("pageBreakBefore", p[Fo("break-before")] == "page"));
        result.Add(Flag("widowControl", OdfUnits.Whole(p[Fo("widows")]) is > 0 || OdfUnits.Whole(p[Fo("orphans")]) is > 0));
        var uncounted = Flag("suppressLineNumbers", p[Text("number-lines")] == "false");
        if (OdfUnits.Whole(p[Text("line-number")]) is > 0 and var from)
            uncounted.SetAttributeValue(Docx.Wml.Own + "from", from);
        result.Add(uncounted);
        var borders = new XElement(W + "pBdr");
        var shadow = p[Style("shadow")] is not (null or "none");
        // What stands above and below the letters without any line counts only beside what stands left or right of them (measured with LibreOffice).
        var aside = document.Ours || Padding(p, "left") > 0 || Padding(p, "right") > 0;
        foreach (var side in new[] { "top", "left", "bottom", "right" })
            borders.Add(EdgeOf(p, side) is { } edge ? edge.Word(side, Padding(p, side), shadow) : new XElement(W + side, Val("nil"), !byOffice && (Lined(p) || aside && !linesOutside) && Padding(p, side) is > 0 and var kept ? new XAttribute(Docx.Wml.Own + "space", Exact(kept)) : null));
        if (!byOffice && Cast(p) is { } cast)
            borders.SetAttributeValue(Docx.Wml.Own + "shadow", Exact(cast.X) + " " + Exact(cast.Y) + " " + cast.Color);
        var between = document.Ours ? Story.SharedLines(p[W + "pBdr"], "pBdr")?.Element(W + "between") : null;
        borders.Add(between);
        if (!byOffice && between == null && p[Style("join-border")] == "false" && Lined(p))
            borders.SetAttributeValue(Docx.Wml.Own + "alone", 1);
        result.Add(borders);
        result.Add(Grounded(p));

        var edges = indents ?? Indents(p);
        var stops = edges.Stops ?? (tabsFromIndent ? edges.Left : 0);
        var tabs = new XElement(W + "tabs");
        if (edges.Stop is var (listed, moved))
            tabs.Add(new XElement(W + "tab", Val("clear"), new XAttribute(W + "pos", Twips(listed))), new XElement(W + "tab", Val("num"), new XAttribute(W + "pos", Twips(moved))));
        // A paragraph of a drawn shape that says nothing of stops has one a centimetre behind its margin in LibreOffice.
        if (drawn && p.Child(Style("tab-stops")) == null)
            tabs.Add(new XElement(W + "tab", Val("left"), new XAttribute(W + "pos", Twips(72 / 2.54 + stops))));
        foreach (var stop in p.Child(Style("tab-stops"))?.Elements(Style("tab-stop")) ?? [])
        {
            if (OdfUnits.Points((string?)stop.Attribute(Style("position"))) is not { } position)
                continue;
            var leader = (string?)stop.Attribute(Style("leader-style")) ?? "none";
            var sign = (string?)stop.Attribute(Style("leader-text")) ?? (string?)stop.Attribute(Style("leader-char"));
            tabs.Add(new XElement(W + "tab", Val((string?)stop.Attribute(Style("type")) switch { "center" => "center", "right" => "right", "char" => "decimal", _ => "left" }),
                leader != "none" || sign is { Length: > 0 } and not " " ? new XAttribute(W + "leader", sign switch { "-" => "hyphen", "_" => "underscore", "·" or "•" => "middleDot", "." or "…" => "dot", _ => leader is "solid" ? "underscore" : leader is "dash" ? "hyphen" : "dot" }) : null,
                new XAttribute(W + "pos", Twips((drawn ? position * 2540 / 1440 : position) + stops)),
                !byOffice && (string?)stop.Attribute(Style("type")) == "char" && (string?)stop.Attribute(Style("char")) is [var symbol, ..] ? new XAttribute(Docx.Wml.Own + "char", symbol.ToString()) : null));
        }
        result.Add(tabs);
        if (byOffice || Hyphenating)
            result.Add(Flag("suppressAutoHyphens", !byOffice && t[Fo("hyphenate")] != "true"));
        result.Add(Flag("kinsoku", p[Style("line-break")] != "normal"));
        result.Add(Flag("overflowPunct", p[Style("punctuation-wrap")] != "simple"));
        var spaced = p[Style("text-autospace")] != "none";
        result.Add(Flag("autoSpaceDE", spaced), Flag("autoSpaceDN", spaced));
        var rtl = p[Style("writing-mode")] is "rl-tb" or "rl" || p[Style("writing-mode")] is null or "page" && backwards;
        result.Add(Flag("bidi", rtl));
        result.Add(Flag("snapToGrid", p[Style("snap-to-layout-grid")] != "false"));

        var spacing = new XElement(W + "spacing", new XAttribute(W + "before", Twips(Math.Clamp(Above(p), 0, 1584))),
            new XAttribute(W + "after", Twips(Math.Clamp(Under(p), 0, 1584))));
        foreach (var name in document.Ours ? new[] { "beforeAutospacing", "afterAutospacing" } : [])
        {
            if (p[W + name] is ("0" or "1") and var own)
                spacing.Add(new XAttribute(W + name, own));
        }
        var (height, least) = (p[Fo("line-height")], OdfUnits.Points(p[Style("line-height-at-least")]));
        var lead = height == null || height == "normal" ? OdfUnits.Points(p[Style("line-spacing")]) ?? 0 : 0;
        var (line, rule) = OdfUnits.Percent(height) is { } share ? (share * 240, "auto") : OdfUnits.Points(height) is > 0 and var exact ? (exact * 20, "exact") : least is > 0 ? (least.Value * 20, "atLeast")
            : lead > 0 ? (240 * (1 + lead / (1.17 * (OdfUnits.Points(t[Fo("font-size")]) ?? 12))), "auto")
            // At least nothing is single spacing but on a text grid.
            : least == 0 && height == null && !byOffice && !document.Ours ? (1, "atLeast") : (240, "auto");
        if (!byOffice && !document.Ours)
        {
            // What Word has no words for (see Wml.Own).
            if (rule == "auto" && lead <= 0 && Math.Abs(line - Math.Round(line)) > 0.001)
                result.SetAttributeValue(Docx.Wml.Own + "share", Math.Round(line / 2.4, 4).ToString(CultureInfo.InvariantCulture));
            if (lead > 0 && rule == "auto")
                result.SetAttributeValue(Docx.Wml.Own + "leading", Twips(lead));
            if (p[Style("register-true")] == "true")
                result.SetAttributeValue(Docx.Wml.Own + "register", 1);
            if (p[Fo("text-align")] == "justify" && Giving(p) is { } elastic)
                result.SetAttributeValue(Docx.Wml.Own + "elasticity", elastic);
            if (!document.Ours && t[Fo("hyphenate")] == "true" && Hyphens(p, t) is var hyphens && hyphens != Docx.HyphenRules.Usual)
                result.SetAttributeValue(Docx.Wml.Own + "hyphens", hyphens.ToString());
            if (t[Fo("hyphenate")] == "true" && p[Fo("hyphenation-keep")] == "page")
            {
                var kept = p[OdfNs.Loext + "hyphenation-keep-type"] is ("page" or "spread") and var type ? type : "column";
                result.SetAttributeValue(Docx.Wml.Own + "hyphenKeep", p[OdfNs.Loext + "hyphenation-keep-line"] == "true" ? kept + " word" : kept);
            }
        }
        spacing.Add(new XAttribute(W + "line", Whole(Math.Clamp(line, 1, 31680))), new XAttribute(W + "lineRule", rule));
        result.Add(spacing);
        result.Add(Indent(p[Style("auto-text-indent")] == "true" && indents == null ? edges with { First = OdfUnits.Points(t[Fo("font-size")]) ?? 12 } : edges));
        result.Add(Flag("contextualSpacing", (p[Style("contextual-spacing")] ?? p[OdfNs.Loext + "contextual-spacing"]) == "true"));
        // Word's left and right are the beginning and the end of the lines, wherever those are; so are start and end, while left and right are the page's (measured with LibreOffice).
        result.Add(Said("jc", p[Fo("text-align")] switch
        {
            "center" => "center",
            "end" => rtl && document.StartIsLeft ? "left" : "right",
            "start" => rtl && document.StartIsLeft ? "right" : "left",
            null => "left",
            "right" => rtl ? "left" : "right",
            "left" => rtl ? "right" : "left",
            "justify" => p[Fo("text-align-last")] == "justify" ? "distribute" : "both",
            _ => "left",
        }));
        result.Add(Said("textAlignment", p[Style("vertical-align")] switch { "top" => "top", "middle" => "center", "bottom" => "bottom", "baseline" => "baseline", _ => "auto" }));
        return result;
    }

    /// <summary>
    /// How far the lines of a justified paragraph give way (loext:word-spacing, -letter-spacing and -text-scale with their limits),
    /// as <see cref="Docx.Elasticity"/> reads it; null where nothing is said of it.
    /// </summary>
    static string? Giving(OdfLook p)
    {
        double? Share(string name) => OdfUnits.Percent(p[OdfNs.Loext + name]);
        var word = Share("word-spacing") ?? 1;
        var limits = new Docx.Elasticity(Math.Clamp(Math.Min(word, Share("word-spacing-minimum") ?? 1), 0.1, 1), Math.Clamp(word, 1, 10), Math.Clamp(Share("letter-spacing-minimum") ?? 0, -1, 0),
            Math.Clamp(Share("letter-spacing-maximum") ?? 0, 0, 5), Math.Clamp(Share("text-scale-minimum") ?? 1, 0.1, 1), Math.Clamp(Share("text-scale-maximum") ?? 1, 1, 10),
            Math.Clamp(Share("word-spacing-maximum") ?? 1, 1, 100));
        return limits == Docx.Elasticity.None ? null : limits.ToString();
    }

    /// <summary>Which words a paragraph breaks, and where (measured with LibreOffice: fifteen words, each limit by itself).</summary>
    static Docx.HyphenRules Hyphens(OdfLook p, OdfLook t)
    {
        int Count(string? said, int usually) => OdfUnits.Whole(said) is >= 1 and < 100 and var number ? number : usually;
        var usual = Docx.HyphenRules.Usual;
        return new(Count(t[OdfNs.Loext + "hyphenation-word-char-count"], usual.Letters), Count(t[Fo("hyphenation-remain-char-count")], usual.Before), Count(t[Fo("hyphenation-push-char-count")], usual.After),
            (OdfUnits.Whole(t[OdfNs.Loext + "hyphenation-zone"]) is > 0 and < 100_000 and var zone ? zone : 0) / 20.0, Count(p[Fo("hyphenation-ladder-count")], usual.Ladder),
            t[OdfNs.Loext + "hyphenation-no-caps"] != "true", t[OdfNs.Loext + "hyphenation-no-last-word"] != "true");
    }

    /// <summary>What the attributes of our own on a paragraph's properties say where they say nothing.</summary>
    static string Unsaid(string name) => name switch
    {
        "elasticity" => Docx.Elasticity.None.ToString(),
        "hyphens" => Docx.HyphenRules.Usual.ToString(),
        "hyphenKeep" => "",
        _ => "0",
    };

    /// <summary>What a paragraph's properties say beyond what is known without them; tab stops that are known and not wanted are taken away.</summary>
    static XElement LessParagraph(XElement all, XElement? known)
    {
        foreach (var said in known?.Attributes().ToList() ?? [])
        {
            if (all.Attribute(said.Name) is not { } own)
                all.SetAttributeValue(said.Name, Unsaid(said.Name.LocalName));
            else if (own.Value == said.Value)
                own.Remove();
        }
        if (known != null && all.Element(W + "tabs") is { } tabs && known.Element(W + "tabs") is { } before)
        {
            foreach (var stop in before.Elements())
            {
                var same = tabs.Elements().FirstOrDefault(t => (string?)t.Attribute(W + "pos") == (string?)stop.Attribute(W + "pos"));
                if (same == null)
                    tabs.Add(new XElement(W + "tab", Val("clear"), new XAttribute(stop.Attribute(W + "pos")!)));
                else if (XNode.DeepEquals(same, stop))
                    same.Remove();
            }
            if (!tabs.HasElements)
                tabs.Remove();
        }
        else if (known == null && all.Element(W + "tabs") is { HasElements: false } none)
            none.Remove();
        foreach (var child in all.Elements().ToList())
        {
            if (child.Name.LocalName != "tabs" && known?.Element(child.Name) is { } same && XNode.DeepEquals(same, child))
                child.Remove();
        }
        return all;
    }
}
