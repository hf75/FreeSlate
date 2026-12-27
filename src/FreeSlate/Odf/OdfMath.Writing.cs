using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Odf;

// Office's equations as MathML: the elements Office itself writes them with, brackets and signs with what LibreOffice needs said.
sealed partial class OdfMath
{
    /// <summary>The marks MathML has over a letter, by the accents of Office.</summary>
    static readonly Dictionary<char, char> Marks = new()
    {
        ['\u0302'] = '^', ['\u0303'] = '~', ['\u0307'] = '.', ['\u20D7'] = '→', ['\u20D6'] = '←', ['\u20E1'] = '↔', ['\u20D1'] = '⇀', ['\u20D0'] = '↼', ['\u0305'] = '¯', ['\u033F'] = '═', ['\u030C'] = 'ˇ',
        ['\u0306'] = '˘', ['\u0308'] = '¨', ['\u20DB'] = '⃛', ['\u0301'] = '´', ['\u0300'] = '`', ['\u030A'] = '˚',
    };

    /// <summary>The letters Unicode keeps apart from its mathematical alphabets, with the look they have there.</summary>
    static readonly Dictionary<int, (char Letter, string Variant)> Apart = new()
    {
        [0x210E] = ('h', "italic"), [0x212C] = ('B', "script"), [0x2130] = ('E', "script"), [0x2131] = ('F', "script"), [0x210B] = ('H', "script"), [0x2110] = ('I', "script"), [0x2112] = ('L', "script"),
        [0x2133] = ('M', "script"), [0x211B] = ('R', "script"), [0x212F] = ('e', "script"), [0x210A] = ('g', "script"), [0x2134] = ('o', "script"), [0x212D] = ('C', "fraktur"), [0x210C] = ('H', "fraktur"),
        [0x2111] = ('I', "fraktur"), [0x211C] = ('R', "fraktur"), [0x2128] = ('Z', "fraktur"), [0x2102] = ('C', "double-struck"), [0x210D] = ('H', "double-struck"), [0x2115] = ('N', "double-struck"),
        [0x2119] = ('P', "double-struck"), [0x211A] = ('Q', "double-struck"), [0x211D] = ('R', "double-struck"), [0x2124] = ('Z', "double-struck"),
    };

    static readonly string[] Alphabets =
        ["bold", "italic", "bold-italic", "script", "bold-script", "fraktur", "double-struck", "bold-fraktur", "sans-serif", "bold-sans-serif", "sans-serif-italic", "sans-serif-bold-italic", "monospace"];

    static readonly string[] GreekAlphabets = ["bold", "italic", "bold-italic", "bold-sans-serif", "sans-serif-bold-italic"];
    static readonly string[] Figures = ["bold", "double-struck", "sans-serif", "bold-sans-serif", "monospace"];

    /// <summary>
    /// Equations of Office (m:oMath) as one formula of MathML, each in a line of its own where there are several.
    /// </summary>
    /// <param name="color">The color ("RRGGBB") a run is to have where it is another than the text's around it.</param>
    public static XElement Write(IReadOnlyList<XElement> equations, Func<XElement, string?>? color = null)
    {
        var writing = new Writing(color ?? (_ => null));
        var made = equations.Select(e => writing.Row(e)).ToList();
        return new XElement(L + "math", new XAttribute("xmlns", L.NamespaceName), new XAttribute("display", "block"),
            made.Count == 1 ? made[0] : new XElement(L + "mtable", new XAttribute("columnalign", "left"), made.Select(m => new XElement(L + "mtr", new XElement(L + "mtd", m)))));
    }

    /// <summary>A letter without its mathematical alphabet, and the look that stood for.</summary>
    static (Rune Letter, string? Variant) Plain(Rune rune)
    {
        var code = rune.Value;
        if (Apart.TryGetValue(code, out var apart))
            return (new Rune(apart.Letter), apart.Variant);
        switch (code)
        {
            case >= 0x1D400 and < 0x1D6A4:
                var at = code - 0x1D400;
                return (new Rune((at % 52 < 26 ? 'A' : 'a' - 26) + at % 52), Alphabets[at / 52]);
            case >= 0x1D6A8 and < 0x1D7CA:
                var letter = (code - 0x1D6A8) % 58;
                int[] rest = [0x2202, 0x3F5, 0x3D1, 0x3F0, 0x3D5, 0x3F1, 0x3D6];
                return (new Rune(letter < 25 ? letter == 17 ? 0x3F4 : 0x391 + letter : letter == 25 ? 0x2207 : letter < 51 ? 0x3B1 + letter - 26 : rest[letter - 51]), GreekAlphabets[(code - 0x1D6A8) / 58]);
            case >= 0x1D7CE and < 0x1D800:
                return (new Rune('0' + (code - 0x1D7CE) % 10), Figures[(code - 0x1D7CE) / 10]);
            default:
                return (rune, null);
        }
    }

    sealed class Writing(Func<XElement, string?> color)
    {
        static string? Value(XElement? properties, string name) => properties?.Element(M + name) is { } said ? (string?)said.Attribute(M + "val") ?? (string?)said.Attribute("val") : null;

        static bool Set(XElement? properties, string name) => properties?.Element(M + name) is { } said && ((string?)said.Attribute(M + "val") ?? "1") is not ("0" or "off" or "false");

        static XElement Sign(string sign, params object?[] attributes) => new(L + "mo", attributes, sign);

        /// <summary>What stands in a part, as one element.</summary>
        public XElement Row(XElement? part)
        {
            var made = part == null ? [] : Parts(part);
            return made is [var only] ? only : new XElement(L + "mrow", made);
        }

        List<XElement> Parts(XElement part) => [.. part.Elements().SelectMany(One)];

        IEnumerable<XElement> One(XElement element)
        {
            if (element.Name.Namespace != M)
                // Changes and marks of a document stand around parts of an equation.
                return element.Name.LocalName is "ins" or "moveTo" or "smartTag" or "sdt" or "sdtContent" or "hyperlink" ? element.Elements().SelectMany(One) : [];
            var properties = element.Element(element.Name + "Pr");
            XElement? Part(string name) => element.Element(M + name);
            switch (element.Name.LocalName)
            {
                case "r":
                    return Run(element);
                case "f":
                    var (num, den) = (Row(Part("num")), Row(Part("den")));
                    return Value(properties, "type") switch
                    {
                        "lin" => [new XElement(L + "mrow", num, Sign("/"), den)],
                        "skw" => [new XElement(L + "mfrac", new XAttribute("bevelled", "true"), num, den)],
                        "noBar" => [new XElement(L + "mfrac", new XAttribute("linethickness", "0"), num, den)],
                        _ => [new XElement(L + "mfrac", num, den)],
                    };
                case "rad":
                    return Set(properties, "degHide") || Part("deg") is not { HasElements: true } degree
                        ? [new XElement(L + "msqrt", Part("e") is { } under ? Parts(under) : null)]
                        : [new XElement(L + "mroot", Row(Part("e")), Row(degree))];
                case "sSub":
                    return [new XElement(L + "msub", Row(Part("e")), Row(Part("sub")))];
                case "sSup":
                    return [new XElement(L + "msup", Row(Part("e")), Row(Part("sup")))];
                case "sSubSup":
                    return [new XElement(L + "msubsup", Row(Part("e")), Row(Part("sub")), Row(Part("sup")))];
                case "sPre":
                    return [new XElement(L + "mmultiscripts", Row(Part("e")), new XElement(L + "mprescripts"), Row(Part("sub")), Row(Part("sup")))];
                case "limLow":
                    return [new XElement(L + "munder", Row(Part("e")), Row(Part("lim")))];
                case "limUpp":
                    return [new XElement(L + "mover", Row(Part("e")), Row(Part("lim")))];
                case "nary":
                    return [Sum(element, properties)];
                case "d":
                    return [Fenced(element, properties)];
                case "func":
                    return [new XElement(L + "mrow", new XAttribute("intent", ":function"), Called(Part("fName")) ?? Row(Part("fName")), Sign("\u2061"), Row(Part("e")))];
                case "m":
                    return [Matrix(element, properties)];
                case "eqArr":
                    return [Lines(element)];
                case "acc":
                    var accent = Value(properties, "chr") is { Length: > 0 } said ? said[0] : '\u0302';
                    return [new XElement(L + "mover", new XAttribute("accent", "true"), Row(Part("e")), Sign((Marks.TryGetValue(accent, out var mark) ? mark : accent).ToString(), new XAttribute("stretchy", "false")))];
                case "bar":
                    return Value(properties, "pos") == "top"
                        ? [new XElement(L + "mover", new XAttribute("accent", "false"), Row(Part("e")), Sign("¯", new XAttribute("stretchy", "true")))]
                        : [new XElement(L + "munder", new XAttribute("accentunder", "false"), Row(Part("e")), Sign("_", new XAttribute("stretchy", "true")))];
                case "groupChr":
                    var sign = Sign(properties?.Element(M + "chr") == null ? "⏟" : Value(properties, "chr") ?? "", new XAttribute("stretchy", "true"));
                    return Value(properties, "pos") == "top"
                        ? [new XElement(L + "mover", new XAttribute("accent", "false"), Row(Part("e")), sign)]
                        : [new XElement(L + "munder", new XAttribute("accentunder", "false"), Row(Part("e")), sign)];
                case "borderBox":
                    return [new XElement(L + "menclose", new XAttribute("notation", Sides(properties)), Part("e") is { } framed ? Parts(framed) : null)];
                case "box":
                    return [new XElement(L + "mpadded", Part("e") is { } boxed ? Parts(boxed) : null)];
                case "phant":
                    var held = Part("e") is { } unseen ? Parts(unseen) : [];
                    if (properties?.Element(M + "show") != null && !Set(properties, "show"))
                        return [new XElement(L + "mphantom", held)];
                    // Shown, but taking no room in some way.
                    XAttribute? None(string side, string name) => Set(properties, side) ? new XAttribute(name, "0") : null;
                    return [new XElement(L + "mpadded", None("zeroWid", "width"), None("zeroAsc", "height"), None("zeroDesc", "depth"), held)];
                case "oMath":
                    return Parts(element);
                default:
                    return element.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal) ? [] : Parts(element);
            }
        }

        /// <summary>A function's name of slanted letters as the one name it is; null for any other, which its run gives.</summary>
        XElement? Called(XElement? name)
        {
            if (name?.Elements().ToList() is not [var only] || only.Name != M + "r" || only.Element(M + "t")?.Value is not { Length: > 1 } said || Set(only.Element(M + "rPr"), "nor"))
                return null;
            var letters = said.EnumerateRunes().Select(Plain).ToList();
            var slanted = Value(only.Element(M + "rPr"), "sty") is null or "i" && Value(only.Element(M + "rPr"), "scr") is null or "roman";
            return letters.TrueForAll(l => Rune.IsLetter(l.Letter) && (l.Variant ?? (slanted ? "italic" : null)) == "italic")
                ? new XElement(L + "mi", new XAttribute("mathvariant", "italic"), color(only) is { } rgb ? new XAttribute("mathcolor", "#" + rgb) : null, string.Concat(letters.Select(l => l.Letter.ToString()))) : null;
        }

        static string Sides(XElement? properties)
        {
            var said = new List<string>();
            var (top, bottom, left, right) = (!Set(properties, "hideTop"), !Set(properties, "hideBot"), !Set(properties, "hideLeft"), !Set(properties, "hideRight"));
            if (top && bottom && left && right)
                said.Add("box");
            else
                said.AddRange(new[] { (top, "top"), (bottom, "bottom"), (left, "left"), (right, "right") }.Where(s => s.Item1).Select(s => s.Item2));
            said.AddRange(new[] { ("strikeH", "horizontalstrike"), ("strikeV", "verticalstrike"), ("strikeBLTR", "updiagonalstrike"), ("strikeTLBR", "downdiagonalstrike") }.Where(s => Set(properties, s.Item1)).Select(s => s.Item2));
            return string.Join(' ', said);
        }

        XElement Sum(XElement nary, XElement? properties)
        {
            var chr = properties?.Element(M + "chr") == null ? "∫" : Value(properties, "chr") ?? "";
            var sign = Sign(chr, new XAttribute("stretchy", Set(properties, "grow") ? "true" : "false"));
            var (below, above) = (Set(properties, "subHide") ? null : Row(nary.Element(M + "sub")), Set(properties, "supHide") ? null : Row(nary.Element(M + "sup")));
            var beside = Value(properties, "limLoc") is { } place ? place == "subSup" : Integrals.Contains(chr, StringComparison.Ordinal);
            var signs = (below, above) switch
            {
                (null, null) => sign,
                (_, null) => new XElement(L + (beside ? "msub" : "munder"), sign, below),
                (null, _) => new XElement(L + (beside ? "msup" : "mover"), sign, above),
                _ => new XElement(L + (beside ? "msubsup" : "munderover"), sign, below, above),
            };
            return new XElement(L + "mrow", below == null && above == null ? null : new XAttribute("intent", ":nary"), signs, Row(nary.Element(M + "e")));
        }

        XElement Fenced(XElement brackets, XElement? properties)
        {
            string Bracket(string name, string otherwise) => properties?.Element(M + name) == null ? otherwise : Value(properties, name) ?? "";
            var (open, between, close) = (Bracket("begChr", "("), Bracket("sepChr", "|"), Bracket("endChr", ")"));
            var grow = properties?.Element(M + "grow") == null || Set(properties, "grow") ? "true" : "false";
            var result = new XElement(L + "mrow", new XAttribute("intent", ":fenced"));
            result.Add(Sign(open, new XAttribute("fence", "true"), new XAttribute("form", "prefix"), new XAttribute("stretchy", grow)));
            var first = true;
            foreach (var part in brackets.Elements(M + "e"))
            {
                if (!first)
                    result.Add(Sign(between, new XAttribute("separator", "true"), new XAttribute("stretchy", grow)));
                first = false;
                result.Add(Row(part));
            }
            result.Add(Sign(close, new XAttribute("fence", "true"), new XAttribute("form", "postfix"), new XAttribute("stretchy", grow)));
            return result;
        }

        XElement Matrix(XElement matrix, XElement? properties)
        {
            var sides = new List<string>();
            foreach (var column in properties?.Element(M + "mcs")?.Elements(M + "mc").Select(c => c.Element(M + "mcPr")) ?? [])
            {
                for (var i = Math.Clamp(OdfUnits.Whole(Value(column, "count")) ?? 1, 1, 64); i > 0; i--)
                    sides.Add(Value(column, "mcJc") is ("left" or "right") and var side ? side : "center");
            }
            return new XElement(L + "mtable", sides.Any(s => s != "center") ? new XAttribute("columnalign", string.Join(' ', sides)) : null,
                matrix.Elements(M + "mr").Select(r => new XElement(L + "mtr", r.Elements(M + "e").Select(e => new XElement(L + "mtd", Parts(e))))));
        }

        /// <summary>Equations below one another, parted where their "&amp;" line them up.</summary>
        XElement Lines(XElement array)
        {
            var rows = new List<List<XElement>>();
            foreach (var line in array.Elements(M + "e"))
            {
                var cells = new List<XElement> { new(L + "mtd") };
                foreach (var part in line.Elements())
                {
                    if (part.Name == M + "r" && part.Element(M + "t") is { } text && text.Value.Contains('&', StringComparison.Ordinal))
                    {
                        var pieces = text.Value.Split('&');
                        for (var i = 0; i < pieces.Length; i++)
                        {
                            if (i > 0)
                                cells.Add(new XElement(L + "mtd"));
                            if (pieces[i].Length > 0)
                            {
                                var piece = new XElement(part);
                                piece.Element(M + "t")!.Value = pieces[i];
                                cells[^1].Add(Run(piece));
                            }
                        }
                    }
                    else
                        cells[^1].Add(One(part));
                }
                rows.Add(cells);
            }
            var wide = rows.Count == 0 ? 0 : rows.Max(r => r.Count);
            return new XElement(L + "mtable", new XAttribute("columnspacing", "0em"), new XAttribute("columnalign", wide <= 1 ? "left" : string.Join(' ', Enumerable.Range(0, wide).Select(i => i % 2 == 0 ? "right" : "left"))),
                rows.Select(r => new XElement(L + "mtr", r)));
        }

        /// <summary>The letters, numbers and signs of a run, each in the element MathML has for it.</summary>
        IEnumerable<XElement> Run(XElement run)
        {
            var said = string.Concat(run.Elements().Where(e => e.Name.LocalName is "t" or "br").Select(e => e.Name.LocalName == "t" ? e.Value : "\n"));
            if (said.Length == 0)
                yield break;
            var properties = run.Element(M + "rPr");
            var paint = color(run) is { } rgb ? new XAttribute("mathcolor", "#" + rgb) : null;
            if (Set(properties, "nor"))
            {
                yield return new XElement(L + "mtext", paint, said.Replace(' ', '\u00A0'));
                yield break;
            }
            var (style, script) = (Value(properties, "sty") ?? "i", Value(properties, "scr") ?? "roman");
            var usual = (script, style) switch
            {
                ("roman", "p") => "normal", ("roman", "b") => "bold", ("roman", "bi") => "bold-italic", ("roman", _) => "italic", ("script", "b" or "bi") => "bold-script", ("script", _) => "script",
                ("fraktur", "b" or "bi") => "bold-fraktur", ("fraktur", _) => "fraktur", ("double-struck", _) => "double-struck", ("sans-serif", "b") => "bold-sans-serif", ("sans-serif", "bi") => "sans-serif-bold-italic",
                ("sans-serif", "i") when properties?.Element(M + "sty") != null => "sans-serif-italic", ("sans-serif", _) => "sans-serif", ("monospace", _) => "monospace", _ => "italic",
            };
            var letters = said.EnumerateRunes().Select(Plain).Select(p => (p.Letter, Variant: p.Variant ?? usual)).ToList();
            for (var i = 0; i < letters.Count; i++)
            {
                var (letter, variant) = letters[i];
                XAttribute? Variant(string without) => variant == without ? null : new XAttribute("mathvariant", variant);
                if (Rune.IsDigit(letter))
                {
                    var number = new StringBuilder(letter.ToString());
                    bool More(int at) => at < letters.Count && Rune.IsDigit(letters[at].Letter) && letters[at].Variant == variant;
                    while (More(i + 1) || i + 1 < letters.Count && letters[i + 1].Letter.Value is '.' or ',' && More(i + 2))
                        number.Append(letters[++i].Letter.ToString());
                    yield return new XElement(L + "mn", variant is "italic" or "normal" ? null : Variant(variant == "bold-italic" ? "" : "normal"), paint, number.ToString());
                }
                else if (Rune.IsLetter(letter) || letter.Value is 0x2202 or 0x2207 or 0x221E or 0x2032 or 0x2033)
                {
                    var name = letter.ToString();
                    // Upright letters beside each other are a name: sin, max.
                    if (variant == "normal" && Rune.IsLetter(letter))
                    {
                        while (i + 1 < letters.Count && letters[i + 1].Variant == "normal" && Rune.IsLetter(letters[i + 1].Letter))
                            name += letters[++i].Letter.ToString();
                    }
                    // Marks that stand over the letter before them belong to it.
                    while (i + 1 < letters.Count && Rune.GetUnicodeCategory(letters[i + 1].Letter) is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark)
                        name += letters[++i].Letter.ToString();
                    var single = new StringInfo(name).LengthInTextElements == 1;
                    yield return new XElement(L + "mi", !Rune.IsLetter(letter) && letter.Value is not (0x2202 or 0x2207) ? null : Variant(single ? "italic" : "normal"), paint, name);
                }
                else if (Rune.IsWhiteSpace(letter) || letter.Value is 0x2061 or 0x2062 or 0x2063 or 0x2064 or 0x200B)
                {
                    if (Width(letter.Value) is { } width)
                        yield return new XElement(L + "mspace", new XAttribute("width", width));
                }
                else
                    yield return new XElement(L + "mo", variant is "bold" or "bold-italic" ? new XAttribute("mathvariant", "bold") : null, paint, Stretches(letter.Value) ? new XAttribute("stretchy", "false") : null, letter.ToString());
            }
        }

        /// <summary>Whether a sign grows with what stands beside it unless it is told not to.</summary>
        static bool Stretches(int sign) => sign < 0x10000 && ((Openers + Closers + Both).Contains((char)sign, StringComparison.Ordinal) || sign is >= 0x2190 and <= 0x21FF or >= 0x27F0 and <= 0x27FF or >= 0x222B and <= 0x2233 or '∑' or '∏' or '∐');

        static string? Width(int blank) => blank switch
        {
            0x2003 => "1em", 0x2002 => "0.5em", 0x2004 => "0.333em", 0x2005 => "0.25em", 0x2006 => "0.167em", 0x2009 => "0.167em", 0x200A => "0.056em", 0x205F => "0.222em", ' ' or 0xA0 or '\t' => Typed, 0x3000 => "1em", _ => null,
        };
    }
}
