using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>
/// Formulas between MathML, which OpenDocument keeps them in, and the markup of Office's equations (m:oMath). Both ways take
/// the forms Office and LibreOffice write, and what else the presentation elements of MathML mean.
/// </summary>
sealed partial class OdfMath
{
    public static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    static readonly XNamespace L = OdfNs.Math;

    /// <summary>Signs that take the expression after them, with limits above and below or beside.</summary>
    const string Sums = "∑∏∐⋀⋁⋂⋃⨀⨁⨂⨄⨆", Integrals = "∫∬∭⨌∮∯∰∱∲∳";

    const string Openers = "([{⟨⌊⌈⟦⟪〈❲⦃", Closers = ")]}⟩⌋⌉⟧⟫〉❳⦄", Both = "|‖∣∥";

    static readonly HashSet<string> Functions = new(StringComparer.Ordinal)
    {
        "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "arccot", "sinh", "cosh", "tanh", "coth", "sech", "csch", "arsinh", "arcosh", "artanh", "arcoth", "log", "ln", "lg", "exp",
        "lim", "max", "min", "sup", "inf", "det", "gcd", "arg", "deg", "dim", "hom", "ker", "Pr", "liminf", "limsup", "sgn", "abs", "fact",
    };

    /// <summary>The marks over a letter as files write them, and the accents Office has for them.</summary>
    static readonly Dictionary<char, char> Accents = new()
    {
        ['^'] = '\u0302', ['ˆ'] = '\u0302', ['\u0302'] = '\u0302', ['~'] = '\u0303', ['˜'] = '\u0303', ['∼'] = '\u0303', ['\u0303'] = '\u0303', ['-'] = '\u0305', ['¯'] = '\u0305', ['‾'] = '\u0305', ['−'] = '\u0305', ['\u0304'] = '\u0304', ['\u0305'] = '\u0305',
        ['→'] = '\u20D7', ['⃗'] = '\u20D7', ['←'] = '\u20D6', ['\u20D6'] = '\u20D6', ['↔'] = '\u20E1', ['\u20E1'] = '\u20E1', ['⇀'] = '\u20D1', ['↼'] = '\u20D0', ['\u20D1'] = '\u20D1', ['\u20D0'] = '\u20D0',
        ['.'] = '\u0307', ['˙'] = '\u0307', ['\u0307'] = '\u0307', ['¨'] = '\u0308', ['\u0308'] = '\u0308', ['⃛'] = '\u20DB', ['…'] = '\u20DB', ['ˇ'] = '\u030C', ['\u030C'] = '\u030C', ['˘'] = '\u0306', ['\u0306'] = '\u0306',
        ['´'] = '\u0301', ['\u0301'] = '\u0301', ['`'] = '\u0300', ['\u0300'] = '\u0300', ['°'] = '\u030A', ['˚'] = '\u030A', ['\u030A'] = '\u030A',
    };

    /// <summary>The characters OpenOffice once kept signs in, by what its own notation beside them says: the Greek letters stand in their order.</summary>
    static readonly Dictionary<char, char> Old = new[] { ('\uE083', '+'), ('\uE085', '>'), ('\uE09E', '('), ('\uE09F', ')') }
        .Concat("ΓΔΘΛΞΠΣΥΦΨΩαβγδεζηθικλμνξοπρστυφχψω".Select((letter, i) => ((char)('\uE0AC' + i), letter))).ToDictionary(p => p.Item1, p => p.Item2);

    /// <summary>How letters are to look that an element says it for all within it.</summary>
    readonly record struct Look(string? Variant, string? Color);

    /// <summary>What a run is to look like in the program's own words, by the color it says.</summary>
    readonly Func<string?, XElement?> run;

    /// <summary>Whether letters are written as the mathematical ones they are shown as, as PowerPoint wants them.</summary>
    readonly bool letters;

    OdfMath(Func<string?, XElement?> run, bool letters) => (this.run, this.letters) = (run, letters);

    // ---------------------------------------------------------------- reading

    /// <summary>A formula of MathML as an equation of Office; null for one with nothing in it.</summary>
    public static XElement? Read(XElement math, Func<string?, XElement?> run, bool letters)
    {
        var made = new OdfMath(run, letters).Row(Inner(math), default).ToList();
        return made.Count == 0 ? null : new XElement(M + "oMath", new XAttribute(XNamespace.Xmlns + "m", M), made);
    }

    static string Name(XElement element) => element.Name.LocalName;
    static string? Said(XElement element, string name) => element.Attributes().FirstOrDefault(a => a.Name.LocalName == name)?.Value;
    static List<XElement> Inner(XElement element) => [.. element.Elements().Where(e => Name(e) is not ("annotation" or "annotation-xml"))];

    /// <summary>The letters of a token, without the blanks around them.</summary>
    static string Letters(XElement token)
    {
        var said = string.Join(' ', token.Value.Split((char[])[' ', '\t', '\n', '\r'], StringSplitOptions.RemoveEmptyEntries));
        return said.Any(c => c is >= '\uE000' and < '\uF900') ? string.Concat(said.Select(c => Old.TryGetValue(c, out var known) ? known : c)) : said;
    }

    static bool Is(XElement element, string signs) => Name(element) == "mo" && Letters(element) is { Length: 1 } sign && signs.Contains(sign[0], StringComparison.Ordinal);

    /// <summary>An element without the rows, styles and the like that hold it alone.</summary>
    static XElement Bare(XElement element)
    {
        while (Name(element) is "mrow" or "mstyle" or "semantics" or "mpadded" or "math" && Inner(element) is [var only])
            element = only;
        return element;
    }

    /// <summary>The sign of a sum, integral or the like an element is or carries limits at; null for others.</summary>
    static XElement? Sign(XElement element)
    {
        var bare = Bare(element);
        if (Name(bare) is "msub" or "msup" or "msubsup" or "munder" or "mover" or "munderover")
            return Inner(bare) is [var first, ..] && Bare(first) is var sign && Is(sign, Sums + Integrals) ? sign : null;
        return Is(bare, Sums + Integrals) ? bare : null;
    }

    /// <summary>Whether an element is a function's name, alone or with limits: "sin", "lim" over n → ∞.</summary>
    static bool Function(XElement element)
    {
        var bare = Bare(element);
        if (Name(bare) is "msub" or "msup" or "msubsup" or "munder" or "mover" or "munderover")
            return Inner(bare) is [var first, ..] && Function(first);
        return Name(bare) is "mi" or "mo" or "mtext" && Functions.Contains(Letters(bare));
    }

    static bool Applied(XElement element) => Name(element) == "mo" && Letters(element) == "\u2061";
    static bool Unseen(XElement element) => Name(element) == "mo" && Letters(element) is "" or "\u2061" or "\u2062" or "\u2063" or "\u2064" && Said(element, "fence") != "true";

    static bool Open(XElement element) => Name(element) == "mo" && Said(element, "stretchy") != "false" && (Said(element, "form") == "prefix" && Said(element, "fence") == "true" || Said(element, "form") == null && Is(element, Openers + Both));
    static bool Close(XElement element) => Name(element) == "mo" && Said(element, "stretchy") != "false" && (Said(element, "form") == "postfix" && Said(element, "fence") == "true" || Said(element, "form") == null && Is(element, Closers + Both));

    IEnumerable<XElement> Row(List<XElement> row, Look look)
    {
        for (var i = 0; i < row.Count; i++)
        {
            var element = row[i];
            if (Open(element) && Closing(row, i) is > 0 and var end)
            {
                yield return Fenced(Letters(element), Letters(row[end]), row.GetRange(i + 1, end - i - 1), look);
                i = end;
                continue;
            }
            var next = i + 1 < row.Count && !Close(row[i + 1]) ? row[i + 1] : null;
            if (Sign(element) is { } sign)
            {
                if (next != null)
                    i++;
                foreach (var made in Nary(Bare(element), sign, next, look))
                    yield return made;
                continue;
            }
            if (Function(element))
            {
                var applied = next != null && Applied(next);
                if (applied)
                    next = i + 2 < row.Count ? row[i + 2] : null;
                if (next != null && (applied || Name(next) != "mo"))
                {
                    i += applied ? 2 : 1;
                    yield return new XElement(M + "func", new XElement(M + "fName", One(element, look)), new XElement(M + "e", One(next, look)));
                    continue;
                }
            }
            foreach (var made in One(element, look))
                yield return made;
        }
    }

    /// <summary>Where the bracket is that closes the one at a place; -1 where none does.</summary>
    static int Closing(List<XElement> row, int at)
    {
        var (open, deep) = (Letters(row[at]), 0);
        var same = open.Length == 1 && Both.Contains(open[0], StringComparison.Ordinal);
        for (var i = at + 1; i < row.Count; i++)
        {
            // A stroke closes only one like it: elsewhere it stands between the brackets.
            if (Close(row[i]) && (same ? Letters(row[i]) == open : !Is(row[i], Both)))
            {
                if (deep-- == 0)
                    return i;
            }
            else if (Open(row[i]) && !same && !Is(row[i], Both))
                deep++;
        }
        return -1;
    }

    XElement Fenced(string open, string close, List<XElement> inner, Look look)
    {
        // Parts between separators are parts of the brackets.
        var parts = new List<List<XElement>> { new() };
        string? between = null;
        foreach (var element in inner)
        {
            if (Name(element) == "mo" && Said(element, "separator") == "true" && (between ??= Letters(element)) == Letters(element))
                parts.Add([]);
            else
                parts[^1].Add(element);
        }
        return Delimited(open, close, between, parts.Select(p => Row(p, look)));
    }

    static XElement Delimited(string open, string close, string? between, IEnumerable<IEnumerable<XElement>> parts)
    {
        var said = new XElement(M + "dPr", open != "(" ? Value("begChr", open) : null, between != null && between != "|" ? Value("sepChr", between) : null, close != ")" ? Value("endChr", close) : null);
        return new XElement(M + "d", said.HasElements ? said : null, parts.Select(p => new XElement(M + "e", p)));
    }

    static XElement Value(string name, object value) => new(M + name, new XAttribute(M + "val", value));

    XElement Part(string name, XElement? element, Look look) => new(M + name, element == null ? null : Name(element) is "mrow" ? Row(Inner(element), look) : One(element, look));

    IEnumerable<XElement> Nary(XElement element, XElement sign, XElement? operand, Look look)
    {
        var chr = Letters(sign);
        var parts = Name(element) == "mo" ? [] : Inner(element);
        XElement? At(int index) => index < parts.Count && !(Name(parts[index]) == "mrow" && !parts[index].HasElements) ? parts[index] : null;
        var (below, above) = Name(element) switch { "msub" or "munder" => (At(1), null), "msup" or "mover" => (null, At(1)), "msubsup" or "munderover" => (At(1), At(2)), _ => (null, (XElement?)null) };
        var beside = Name(element) is "msub" or "msup" or "msubsup" || Name(element) == "mo" && Integrals.Contains(chr, StringComparison.Ordinal);
        if (operand == null)
        {
            // Nothing follows: an equation of Office would leave a dotted box for it.
            var bare = Text(chr, look with { Variant = "normal" });
            yield return below == null && above == null ? bare
                : beside ? above == null ? new XElement(M + "sSub", new XElement(M + "e", bare), Part("sub", below, look)) : below == null ? new XElement(M + "sSup", new XElement(M + "e", bare), Part("sup", above, look)) : new XElement(M + "sSubSup", new XElement(M + "e", bare), Part("sub", below, look), Part("sup", above, look))
                : Limited(bare, below, above, look);
            yield break;
        }
        yield return new XElement(M + "nary",
            new XElement(M + "naryPr", chr != "∫" ? Value("chr", chr) : null, Value("limLoc", beside ? "subSup" : "undOvr"), Said(sign, "stretchy") == "true" ? Value("grow", "1") : null, below == null ? Value("subHide", "1") : null, above == null ? Value("supHide", "1") : null),
            Part("sub", below, look), Part("sup", above, look), Part("e", operand, look));
    }

    XElement Limited(XElement bare, XElement? below, XElement? above, Look look)
    {
        if (below != null)
            bare = new XElement(M + "limLow", new XElement(M + "e", bare), Part("lim", below, look));
        return above != null ? new XElement(M + "limUpp", new XElement(M + "e", bare), Part("lim", above, look)) : bare;
    }

    /// <summary>One element with what is within it.</summary>
    List<XElement> One(XElement element, Look look)
    {
        var inner = Inner(element);
        XElement? At(int index) => index < inner.Count ? inner[index] : null;
        switch (Name(element))
        {
            case "mi" or "mn" or "mo" or "mtext" or "ms":
                return Token(element, look);
            case "mspace":
                return Blank(Said(element, "width")) is { Length: > 0 } blank ? [Text(blank, look with { Variant = "normal" })] : [];
            case "mfrac":
                var type = Said(element, "bevelled") == "true" ? "skw" : Said(element, "linethickness") is { } thick && OdfUnits.Number(new string([.. thick.TakeWhile(c => char.IsAsciiDigit(c) || c is '.')])) == 0 ? "noBar" : null;
                return [new XElement(M + "f", type != null ? new XElement(M + "fPr", Value("type", type)) : null, Part("num", At(0), look), Part("den", At(1), look))];
            case "msqrt":
                return [new XElement(M + "rad", new XElement(M + "radPr", Value("degHide", "1")), new XElement(M + "deg"), new XElement(M + "e", Row(inner, look)))];
            case "mroot":
                return [new XElement(M + "rad", Part("deg", At(1), look), Part("e", At(0), look))];
            case "msub" or "msup" or "msubsup":
                var kind = Name(element) switch { "msub" => "sSub", "msup" => "sSup", _ => "sSubSup" };
                var leading = At(0) is { } first && !(Name(first) == "mrow" && !first.HasElements) ? Part("e", first, look) : new XElement(M + "e", Text("\u200B", look with { Variant = "normal" }));
                return [new XElement(M + kind, leading, kind != "sSup" ? Part("sub", At(1), look) : null, kind != "sSub" ? Part("sup", At(kind == "sSup" ? 1 : 2), look) : null)];
            case "munder" or "mover" or "munderover":
                return [Marked(element, inner, look)];
            case "mmultiscripts":
                return [Scripts(inner, look)];
            case "mfenced":
                return [Listed(element, inner, look)];
            case "menclose":
                return [Enclosed(Said(element, "notation") ?? "longdiv", inner, look)];
            case "mtable":
                return [Table(element, inner, look)];
            case "mpadded" when inner.Count > 0 && new[] { ("width", "zeroWid"), ("height", "zeroAsc"), ("depth", "zeroDesc") } is var sides && sides.All(s => Said(element, s.Item1) is null or "0"):
                // As Office writes a box, and an expression that takes no room to one side.
                var none = sides.Where(s => Said(element, s.Item1) != null).Select(s => Value(s.Item2, "1")).ToList();
                return [none.Count == 0 ? new XElement(M + "box", new XElement(M + "e", Row(inner, look)))
                    : new XElement(M + "phant", new XElement(M + "phantPr", Value("show", "1"), none), new XElement(M + "e", Row(inner, look)))];
            case "mphantom":
                return [new XElement(M + "phant", new XElement(M + "phantPr", Value("show", "0")), new XElement(M + "e", Row(inner, look)))];
            case "maction" or "semantics":
                return At(0) is { } shown ? One(shown, look) : [];
            case "none" or "mprescripts" or "maligngroup" or "malignmark" or "annotation" or "annotation-xml":
                return [];
            default:
                var (variant, color) = (Variant(element), Said(element, "mathcolor") ?? Said(element, "color"));
                return [.. Row(inner, new Look(variant ?? look.Variant, OdfUnits.Color(color) ?? Named(color) ?? look.Color))];
        }
    }

    static string? Variant(XElement element) => Said(element, "mathvariant") ?? (Said(element, "fontstyle"), Said(element, "fontweight")) switch
    {
        ("italic", "bold") => "bold-italic", ("italic", _) => "italic", (_, "bold") => "bold", ("normal", _) => "normal", _ => null,
    };

    static string? Named(string? color) => color switch
    {
        "black" => "000000", "white" => "FFFFFF", "red" => "FF0000", "green" => "008000", "lime" => "00FF00", "blue" => "0000FF", "navy" => "000080", "teal" => "008080", "cyan" or "aqua" => "00FFFF", "magenta" or "fuchsia" => "FF00FF", "purple" => "800080",
        "yellow" => "FFFF00", "gray" or "grey" => "808080", "silver" => "C0C0C0", "maroon" => "800000", "olive" => "808000", "orange" => "FFA500", _ => null,
    };

    List<XElement> Token(XElement token, Look look)
    {
        var said = Letters(token);
        if (said.Length == 0 || Unseen(token))
            return [];
        look = new Look(Variant(token) ?? look.Variant, OdfUnits.Color(Said(token, "mathcolor") ?? Said(token, "color")) ?? Named(Said(token, "mathcolor") ?? Said(token, "color")) ?? look.Color);
        return Name(token) switch
        {
            "mtext" => [Text(token.Value.Trim('\n', '\r', '\t') is { Length: > 0 } words ? words : said, look, plain: true)],
            "ms" => [Text($"{Said(token, "lquote") ?? "\""}{said}{Said(token, "rquote") ?? "\""}", look, plain: true)],
            // A name of one letter leans, a longer one stands upright, unless it says otherwise.
            "mi" => [Text(said, look with { Variant = look.Variant ?? (new StringInfo(said).LengthInTextElements == 1 ? "italic" : "normal") })],
            "mo" => [Text(said == "-" ? "−" : said, look with { Variant = look.Variant is "bold" or "bold-italic" ? "bold" : "normal" })],
            _ => [Text(said, look with { Variant = look.Variant ?? "normal" })],
        };
    }

    /// <summary>A run of characters: letters by their style, all else as it is.</summary>
    XElement Text(string said, Look look, bool plain = false)
    {
        var (style, script) = look.Variant switch
        {
            "bold" => ("b", null), "italic" => ("i", null), "bold-italic" => ("bi", null), "double-struck" => ("p", "double-struck"), "script" => ("p", "script"), "bold-script" => ("b", "script"), "fraktur" => ("p", "fraktur"), "bold-fraktur" => ("b", "fraktur"),
            "sans-serif" => ("p", "sans-serif"), "bold-sans-serif" => ("b", "sans-serif"), "sans-serif-italic" => ("i", "sans-serif"), "sans-serif-bold-italic" => ("bi", "sans-serif"), "monospace" => ("p", "monospace"), "normal" => ("p", null), _ => ("i", (string?)null),
        };
        var leans = said.Any(char.IsLetter);
        XElement? properties = null;
        if (plain)
            properties = new XElement(M + "rPr", new XElement(M + "nor"));
        else if (letters && style is "i" or "b" or "bi" && script == null && leans)
            said = Mathematical(said, style);
        else if (script != null || style != "i" && leans || style == "b")
            properties = new XElement(M + "rPr", script != null ? Value("scr", script) : null, Value("sty", style));
        return new XElement(M + "r", properties, run(look.Color), new XElement(M + "t", said.Length > 0 && (said[0] == ' ' || said[^1] == ' ') ? new XAttribute(XNamespace.Xml + "space", "preserve") : null, said));
    }

    /// <summary>Letters as the mathematical ones Unicode has for a style: 𝑥 for an italic x.</summary>
    static string Mathematical(string said, string style)
    {
        var result = new StringBuilder();
        foreach (var rune in said.EnumerateRunes())
            result.Append(char.ConvertFromUtf32(Mathematical(rune.Value, style)));
        return result.ToString();
    }

    static int Mathematical(int letter, string style)
    {
        var (upper, lower, greek, small, digit) = style switch { "b" => (0x1D400, 0x1D41A, 0x1D6A8, 0x1D6C2, 0x1D7CE), "bi" => (0x1D468, 0x1D482, 0x1D71C, 0x1D736, 0x1D7CE), _ => (0x1D434, 0x1D44E, 0x1D6E2, 0x1D6FC, '0') };
        return letter switch
        {
            'h' when style == "i" => 0x210E,
            >= 'A' and <= 'Z' => upper + letter - 'A',
            >= 'a' and <= 'z' => lower + letter - 'a',
            >= '0' and <= '9' => digit + letter - '0',
            >= 0x391 and <= 0x3A9 and not 0x3A2 => greek + letter - 0x391,
            >= 0x3B1 and <= 0x3C9 => small + letter - 0x3B1,
            0x2202 => small + 0x19, 0x3F5 => small + 0x1A, 0x3D1 => small + 0x1B, 0x3F0 => small + 0x1C, 0x3D5 => small + 0x1D, 0x3F1 => small + 0x1E, 0x3D6 => small + 0x1F,
            _ => letter,
        };
    }

    /// <summary>How wide the writer says a blank is that is typed into an equation.</summary>
    const string Typed = "0.22em";

    /// <summary>Blanks as wide as a space says, in eighteenths of the font's size.</summary>
    static string Blank(string? width)
    {
        if (width is null or Typed)
            return width == null ? "" : " ";
        var ems = width switch
        {
            "veryverythinmathspace" => 1 / 18.0, "verythinmathspace" => 2 / 18.0, "thinmathspace" => 3 / 18.0, "mediummathspace" => 4 / 18.0, "thickmathspace" => 5 / 18.0, "verythickmathspace" => 6 / 18.0, "veryverythickmathspace" => 7 / 18.0,
            _ when width.EndsWith("em", StringComparison.Ordinal) => OdfUnits.Number(width[..^2]) ?? 0, _ when width.EndsWith("ex", StringComparison.Ordinal) => (OdfUnits.Number(width[..^2]) ?? 0) / 2, _ => (OdfUnits.Points(width) ?? 0) / 12,
        };
        var result = new StringBuilder();
        for (; ems >= 0.95 && result.Length < 40; ems--)
            result.Append('\u2003');
        foreach (var (share, blank) in new[] { (0.45, '\u2002'), (0.26, '\u2004'), (0.2, '\u2005'), (0.1, '\u2009'), (0.03, '\u200A') })
        {
            if (ems >= share)
            {
                result.Append(blank);
                ems -= share switch { 0.45 => 0.5, 0.26 => 1 / 3.0, 0.2 => 0.25, 0.1 => 1 / 6.0, _ => 1 / 18.0 };
            }
        }
        return result.ToString();
    }

    /// <summary>An expression with something above or below it: an accent, a bar, a brace or a limit.</summary>
    XElement Marked(XElement element, List<XElement> inner, Look look)
    {
        var body = inner.Count > 0 ? inner[0] : null;
        var (below, above) = Name(element) switch { "munder" => (inner.ElementAtOrDefault(1), null), "mover" => (null, inner.ElementAtOrDefault(1)), _ => (inner.ElementAtOrDefault(1), inner.ElementAtOrDefault(2)) };
        if ((below == null || above == null) && (below ?? above) is { } mark && Bare(mark) is var sign && Name(sign) is "mo" or "mi" or "mtext" && Letters(sign) is { Length: 1 } drawn)
        {
            var (over, chr) = (above != null, drawn[0]);
            if (chr is '⏞' or '⏟' or '︷' or '︸' or '⏜' or '⏝' or '⎴' or '⎵' || Said(sign, "stretchy") == "true" && chr is '→' or '←' or '↔' or '⇒' or '⇐' or '⇔' && Said(element, "accent") != "true")
                return new XElement(M + "groupChr", new XElement(M + "groupChrPr", Value("chr", chr switch { '︷' => '⏞', '︸' => '⏟', _ => chr }), Value("pos", over ? "top" : "bot"), Value("vertJc", over ? "bot" : "top")), Part("e", body, look));
            if (over ? chr is '¯' or '‾' or '\u0305' && (Said(element, "accent") == "false" || Said(sign, "stretchy") == "true") : chr is '_' or '¯' or '\u0332' or '\u0331' or '̲' or '‾' or '−')
                return new XElement(M + "bar", new XElement(M + "barPr", Value("pos", over ? "top" : "bot")), Part("e", body, look));
            if (over && Said(element, "accent") != "false" && Accents.TryGetValue(chr, out var accent) && (Name(sign) == "mo" || Said(element, "accent") == "true"))
                return new XElement(M + "acc", new XElement(M + "accPr", Value("chr", accent)), Part("e", body, look));
        }
        var made = body == null ? [] : One(body, look);
        return Limited(made is [var single] ? single : new XElement(M + "box", new XElement(M + "e", made)), below, above, look);
    }

    XElement Scripts(List<XElement> inner, Look look)
    {
        var split = inner.FindIndex(e => Name(e) == "mprescripts");
        var (after, before) = (split < 0 ? inner.Skip(1).ToList() : inner.Skip(1).Take(split - 1).ToList(), split < 0 ? [] : inner.Skip(split + 1).ToList());
        XElement? At(List<XElement> list, int index) => index < list.Count && Name(list[index]) != "none" && !(Name(list[index]) == "mrow" && !list[index].HasElements) ? list[index] : null;
        var made = inner.Count > 0 ? One(inner[0], look) : [];
        for (var i = 0; i < after.Count; i += 2)
        {
            var (below, above) = (At(after, i), At(after, i + 1));
            if (below != null || above != null)
                made = [new XElement(M + (above == null ? "sSub" : below == null ? "sSup" : "sSubSup"), new XElement(M + "e", made), below != null ? Part("sub", below, look) : null, above != null ? Part("sup", above, look) : null)];
        }
        for (var i = 0; i < before.Count; i += 2)
            made = [new XElement(M + "sPre", Part("sub", At(before, i) ?? new XElement(L + "mo", "\u200B"), look), Part("sup", At(before, i + 1) ?? new XElement(L + "mo", "\u200B"), look), new XElement(M + "e", made))];
        return made is [var single] ? single : new XElement(M + "box", new XElement(M + "e", made));
    }

    XElement Listed(XElement fenced, List<XElement> inner, Look look)
    {
        string Bracket(string name, string otherwise) => Said(fenced, name) is { } said ? string.Concat(said.Trim().Select(c => Old.TryGetValue(c, out var known) ? known : c)) : otherwise;
        var separators = string.Concat((Said(fenced, "separators") ?? ",").Where(c => !char.IsWhiteSpace(c)));
        // Parts that commas part stand in one, as Office's brackets have only one sign between all.
        var made = new List<XElement>();
        for (var i = 0; i < inner.Count; i++)
        {
            if (i > 0 && separators.Length > 0)
                made.Add(Text(separators[Math.Min(i - 1, separators.Length - 1)].ToString(), look with { Variant = "normal" }));
            made.AddRange(One(inner[i], look));
        }
        return Delimited(Bracket("open", "("), Bracket("close", ")"), null, [made]);
    }

    XElement Enclosed(string notation, List<XElement> inner, Look look)
    {
        var said = notation.Split((char[])[' ', '\t', '\n', '\r'], StringSplitOptions.RemoveEmptyEntries).ToHashSet(StringComparer.Ordinal);
        var body = new XElement(M + "e", Row(inner, look));
        if (said.SetEquals(["radical"]))
            return new XElement(M + "rad", new XElement(M + "radPr", Value("degHide", "1")), new XElement(M + "deg"), body);
        if (said.SetEquals(["top"]) || said.SetEquals(["bottom"]))
            return new XElement(M + "bar", new XElement(M + "barPr", Value("pos", said.Contains("top") ? "top" : "bot")), body);
        var all = said.Contains("box") || said.Contains("roundedbox") || said.Contains("circle");
        XElement? Side(string side, string name) => all || said.Contains(side) ? null : Value(name, "1");
        XElement? Strike(string strike, string name) => said.Contains(strike) ? Value(name, "1") : null;
        return new XElement(M + "borderBox", new XElement(M + "borderBoxPr", Side("top", "hideTop"), Side("bottom", "hideBot"), said.Contains("longdiv") || said.Contains("actuarial") && !all ? null : Side("left", "hideLeft"), Side("right", "hideRight"),
            Strike("horizontalstrike", "strikeH"), Strike("verticalstrike", "strikeV"), Strike("updiagonalstrike", "strikeBLTR"), Strike("downdiagonalstrike", "strikeTLBR")), body);
    }

    XElement Table(XElement table, List<XElement> rows, Look look)
    {
        var cells = rows.Where(r => Name(r) is "mtr" or "mlabeledtr").Select(r => Inner(r).Where(c => Name(c) == "mtd").Skip(Name(r) == "mlabeledtr" ? 1 : 0).ToList()).ToList();
        var wide = cells.Count == 0 ? 0 : cells.Max(r => r.Count);
        // Office writes rows of equations as a table without room between its columns: there they are lined up.
        if (Said(table, "columnspacing") is { } spacing && spacing.Trim() is "0em" or "0" or "0pt")
            return new XElement(M + "eqArr", cells.Select(r => new XElement(M + "e", r.SelectMany((c, i) => i == 0 ? Row(Inner(c), look) : Row(Inner(c), look).Prepend(Text("&", look with { Variant = "normal" }))))));
        string Aligned(int column)
        {
            var all = Said(table, "columnalign")?.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            var said = cells.Select(r => r.ElementAtOrDefault(column)).Where(c => c != null).Select(c => Said(c!, "columnalign") ?? (c!.Parent != null ? Said(c.Parent, "columnalign") : null)).Distinct().ToList();
            return (said is [{ } one] ? one : all is { Length: > 0 } ? all[Math.Min(column, all.Length - 1)] : null) is ("left" or "right") and var side ? side : "center";
        }
        var columns = Enumerable.Range(0, wide).Select(Aligned).Aggregate(new List<(string Side, int Count)>(), (list, side) =>
        {
            if (list.Count > 0 && list[^1].Side == side)
                list[^1] = (side, list[^1].Count + 1);
            else
                list.Add((side, 1));
            return list;
        });
        return new XElement(M + "m", new XElement(M + "mPr", new XElement(M + "mcs", columns.Select(c => new XElement(M + "mc", new XElement(M + "mcPr", Value("count", c.Count), Value("mcJc", c.Side)))))),
            cells.Select(r => new XElement(M + "mr", Enumerable.Range(0, wide).Select(i => new XElement(M + "e", i < r.Count ? Row(Inner(r[i]), look) : Text("\u200B", look with { Variant = "normal" }))))));
    }
}
