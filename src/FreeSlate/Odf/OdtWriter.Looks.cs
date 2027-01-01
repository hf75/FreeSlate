using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Docx.Layout;
using FreeSlate.Drawing;

namespace FreeSlate.Odf;

// How letters and paragraphs look: what Word's formats come to, said in OpenDocument's words.
sealed partial class OdtWriter
{
    static XName Fo(string name) => OdfNs.Fo + name;
    static XName Style(string name) => OdfNs.Style + name;
    static XName Text(string name) => OdfNs.Text + name;
    static XName Loext(string name) => OdfNs.Loext + name;

    static string Points(double points) => OdfUnits.PointText(points);

    static string Hex(RgbColor color) => "#" + color.ToHex().TrimStart('#').ToLowerInvariant();

    // Letters.

    /// <summary>All that is to be said of letters of a format.</summary>
    OdfSaid Letters(RunFormat format)
    {
        var said = new OdfSaid();
        // Word sets text it reads from right to left, and what it is told to take for complex, in the complex font, size and weight throughout.
        var complex = format.RightToLeft == true || format.UseComplexScript == true;
        var (size, sizeComplex) = (Math.Clamp(format.Size ?? 10, 0.5, 1638), Math.Clamp(format.SizeComplex ?? (format.RightToLeft == true ? 10 : format.Size) ?? 10, 0.5, 1638));
        // Letters raised otherwise than Word's are said as a share of those around them.
        var around = format.Lift is { Size: > 0 } of ? Math.Round(size / of.Size, 2) : 1;
        (size, sizeComplex) = (format.Lift?.Size ?? size, sizeComplex / Math.Max(0.01, around));
        foreach (var (side, slot) in new[] { ("", WordSlot.Ascii), ("-asian", WordSlot.EastAsia), ("-complex", WordSlot.ComplexScript) })
        {
            var other = slot == WordSlot.ComplexScript || complex && side.Length == 0;
            var family = fonts.Family(format, other ? WordSlot.ComplexScript : slot);
            said.Say("font" + side, new XAttribute(Style("font-name" + side), Face(family)));
            var named = side.Length == 0 ? Fo("font-size") : Style("font-size" + side);
            said.Say("size" + side, new XAttribute(named, Points(other ? sizeComplex : size)));
            said.Say("weight" + side, new XAttribute(side.Length == 0 ? Fo("font-weight") : Style("font-weight" + side), (other ? format.BoldComplex : format.Bold) == true ? "bold" : "normal"));
            said.Say("slant" + side, new XAttribute(side.Length == 0 ? Fo("font-style") : Style("font-style" + side), (other ? format.ItalicComplex : format.Italic) == true ? "italic" : "normal"));
            var language = side switch { "" => format.Language, "-asian" => format.LanguageEastAsia, _ => format.LanguageBidi };
            if (language != null)
                said.Say("language" + side, Language(language, side));
        }
        if (format.Hint is "eastAsia" or "cs")
            said.Say("hint", new XAttribute(W + "hint", format.Hint));
        said.Say("caps", new XAttribute(Fo("text-transform"), format.Caps == true ? "uppercase" : "none"));
        said.Say("small caps", new XAttribute(Fo("font-variant"), format.SmallCaps == true && format.Caps != true ? "small-caps" : "normal"));
        var strike = format.DoubleStrike == true ? "double" : format.Strike == true ? "single" : null;
        said.Say("strike", new XAttribute(Style("text-line-through-style"), strike != null ? "solid" : "none"), new XAttribute(Style("text-line-through-type"), strike ?? "none"));
        said.Say("outline", new XAttribute(Style("text-outline"), format.Outline == true ? "true" : "false"));
        said.Say("shadow", new XAttribute(Fo("text-shadow"), format.Shadow == true ? "1pt 1pt" : "none"));
        said.Say("relief", new XAttribute(Style("font-relief"), format.Emboss == true ? "embossed" : format.Imprint == true ? "engraved" : "none"));
        said.Say("hidden", new XAttribute(OdfNs.Text + "display", format.Vanish == true ? "none" : "true"));
        said.Say("color", Color(format));
        said.Say("spacing", new XAttribute(Fo("letter-spacing"), format.Spacing is { } spacing && Math.Abs(spacing) > 0.01 ? Points(spacing) : "normal"));
        said.Say("scale", new XAttribute(Style("text-scale"), OdfUnits.PercentText((format.Scale ?? 100) / 100)));
        said.Say("kerning", new XAttribute(Style("letter-kerning"), format.Kern is > 0 and var from && size >= from ? "true" : "false"));
        // What an OpenDocument text said of raised letters is said as it was.
        static string Raised(bool up, double? rise, double share) => (rise is { } part ? OdfUnits.PercentText(part) : up ? "super" : "sub") + " " + OdfUnits.PercentText(share);
        said.Say("position", new XAttribute(Style("text-position"), format.VerticalAlign switch
        {
            "superscript" => format.Script is { } script ? Raised(true, script.Rise, script.Size) : "super 58%",
            "subscript" => format.Script is { } script ? Raised(false, script.Rise, script.Size) : "sub 58%",
            _ when format.Lift is { } lift => Raised(format.Position >= 0, lift.Rise, around),
            _ => format.Position is { } raised && Math.Abs(raised) > 0.01 ? OdfUnits.PercentText(raised / (complex ? sizeComplex : size)) + " 100%" : "0% 100%",
        }));
        var line = Underline(format.Underline);
        said.Say("underline", new XAttribute(Style("text-underline-style"), line.Style), new XAttribute(Style("text-underline-type"), line.Type), new XAttribute(Style("text-underline-width"), line.Width),
            new XAttribute(Style("text-underline-mode"), line.Words ? "skip-white-space" : "continuous"),
            new XAttribute(Style("text-underline-color"), Shading.Value(format.UnderlineColor) is { } drawn ? Hex(drawn) : "font-color"));
        var over = Underline(format.Overline);
        said.Say("overline", new XAttribute(Style("text-overline-style"), over.Style), new XAttribute(Style("text-overline-type"), over.Type), new XAttribute(Style("text-overline-width"), over.Width),
            new XAttribute(Style("text-overline-mode"), over.Words ? "skip-white-space" : "continuous"),
            new XAttribute(Style("text-overline-color"), Shading.Value(format.OverlineColor) is { } ruled ? Hex(ruled) : "font-color"));
        // A text from an OpenDocument file has a line of its own at each side of the box, and a shadow of its own.
        if (format.Border is { Box: { } box } boxed && (boxed.Visible || box.Shadow != null || box.Lines is not (null, null, null, null)))
        {
            said.Say("border", [.. Edges(side => side switch { "left" => box.Lines.Left, "top" => box.Lines.Top, "right" => box.Lines.Right, _ => box.Lines.Bottom }, "")
                .Select(OfLetters), new XAttribute(Loext("shadow"), box.Shadow is { } cast ? $"{Hex(cast.Color)} {Points(cast.X)} {Points(cast.Y)}" : "none")]);
        }
        else if (format.Border is { Visible: true } border)
            said.Say("border", [.. Edges(_ => border, "").Select(OfLetters), border.Shadow ? new XAttribute(Loext("shadow"), $"#000000 {Points(border.Total)} {Points(border.Total)}") : null]);
        else
            said.Say("border", new XAttribute(Loext("border"), "none"), new XAttribute(Loext("shadow"), "none"));
        var ground = WordFonts.Highlight(format.Highlight) ?? Shading.Color(format.ShadingPattern, format.ShadingColor, format.ShadingFill);
        // A highlighter's color is Word's own word, which goes with the letters where shading does not: before a paragraph to its label.
        said.Say("ground", new XAttribute(Fo("background-color"), format.ShadingPattern == null && format.Highlight == null || ground == null ? "transparent" : Hex(ground.Value)),
            WordFonts.Highlight(format.Highlight) != null ? new XAttribute(W + "highlight", format.Highlight!) : null);
        said.Say("emphasis", new XAttribute(Style("text-emphasize"), format.Emphasis switch { "dot" => "dot above", "comma" => "accent above", "circle" => "circle above", "underDot" => "dot below", _ => "none" }));
        var (opens, closes) = format.CombineBrackets switch { "round" => ("(", ")"), "square" => ("[", "]"), "angle" => ("<", ">"), "curly" => ("{", "}"), _ => ("", "") };
        said.Say("combine", format.CombineLines == true
            ? [new XAttribute(Style("text-combine"), "lines"), opens.Length > 0 ? new XAttribute(Style("text-combine-start-char"), opens) : null, closes.Length > 0 ? new XAttribute(Style("text-combine-end-char"), closes) : null]
            : [new XAttribute(Style("text-combine"), "none")]);
        // What only Word's newer letters have is kept for this engine's own reading; other programs pass over it.
        foreach (var (part, effect) in new[] { ("glow", format.Glow), ("text shadow", format.TextShadow), ("reflection", format.Reflection), ("text outline", format.TextOutline), ("text fill", format.TextFill), ("solid", format.Props3D), ("scene", format.Scene3D) })
        {
            if (effect != null)
                said.Say(part, new XElement(effect));
        }
        foreach (var (part, value) in new[] { ("ligatures", format.Ligatures), ("numForm", format.NumberForm), ("numSpacing", format.NumberSpacing) })
        {
            if (value != null)
                said.Say(part, new XElement(W14 + part, new XAttribute(W14 + "val", value)));
        }
        return said;
    }

    /// <summary>
    /// What a run says of its direction where its letters and those beside it do not tell it (see <see cref="OdfText.Turned"/>), and of the
    /// digits in one from right to left: they have the font of its Latin letters unless it is Hebrew (measured with Word). It is for this
    /// engine's own reading: other programs go by the letters alone.
    /// </summary>
    /// <param name="turned">Whether another run of the paragraph runs from right to left.</param>
    OdfSaid Turned(OdfSaid said, RunFormat format, XElement run, bool backwards, Func<XElement, bool> turned)
    {
        static string Words(XElement? run) => run == null ? "" : string.Concat(run.Elements(W + "t").Select(t => t.Value));
        var text = Words(run);
        if (text.Length == 0)
            return said;
        var turns = format.RightToLeft == true;
        var own = turns && format.LanguageBidi?.Split('-')[0].ToLowerInvariant() is not ("he" or "iw")
            && text.Any(c => FreeSlate.Text.Bidi.Classify(c) is FreeSlate.Text.Bidi.Type.EN or FreeSlate.Text.Bidi.Type.ET or FreeSlate.Text.Bidi.Type.AN)
            && fonts.Family(format, WordSlot.Ascii) is var plain && plain != fonts.Family(format, WordSlot.ComplexScript) ? plain : null;
        // Runs that look alike become one, so that the nearest letters beside it may count too; blanks alone run with what stands before them.
        IEnumerable<XElement> Beside(bool back)
        {
            for (var node = back ? run.PreviousNode : run.NextNode; node != null; node = back ? node.PreviousNode : node.NextNode)
            {
                if (node is XElement other && other.Name == W + "r" && Words(other).Length > 0)
                    yield return other;
            }
        }
        string Nearest(bool back)
        {
            var found = "";
            foreach (var words in Beside(back).Select(Words))
            {
                found = back ? words + found : found + words;
                if (words.EnumerateRunes().Any(r => OdfText.WayOf(r) != null))
                    break;
            }
            return found;
        }
        var (before, after) = (Nearest(true), Nearest(false));
        bool Told(string before, string after)
        {
            var ways = OdfText.Turned(before + text + after, backwards);
            for (var i = 0; i < text.Length; i++)
            {
                if (ways[before.Length + i] != turns)
                    return false;
            }
            return true;
        }
        bool Follows() => (Beside(true).FirstOrDefault() is { } behind ? turned(behind) : backwards) == turns;
        // Blanks behind other blanks or at the paragraph's beginning are elements of their own in the file: these run with what stands before them.
        var blank = string.IsNullOrWhiteSpace(text);
        var apart = blank || text[0] == ' ' && (text[1] == ' ' || Beside(true).FirstOrDefault() is not { } last || Words(last).EndsWith(' '));
        if (own == null && (!apart || Follows()) && (blank || Told("", "")) && Told(before, "") && Told("", after) && Told(before, after))
            return said;
        var name = own ?? (turns ? "1" : "0");
        if (!directions.TryGetValue((said, name), out var result))
        {
            var more = new OdfSaid();
            more.Say("rtl", new XAttribute(W + "rtl", name));
            directions[(said, name)] = result = said.With(more);
        }
        return result;
    }

    readonly Dictionary<(OdfSaid, string), OdfSaid> directions = [];

    /// <summary>The color of letters; that of the window's text, black on light ground and white on dark, where the file leaves it to the program.</summary>
    IEnumerable<XObject> Color(RunFormat format)
    {
        // The fill of Word's newer letters stands over their plain color.
        if (TextEffects.Fill(format) is { } fill)
        {
            if (fill.Name.LocalName == "noFill")
                return [new XAttribute(Fo("color"), "#000000"), new XAttribute(Loext("opacity"), "0%")];
            if (fill.Name.LocalName == "solidFill" && drawings.Colors.ResolveChild(fill) is { } solid)
                return [new XAttribute(Fo("color"), Hex(solid)), new XAttribute(Loext("opacity"), OdfUnits.PercentText(solid.A))];
        }
        if (Plain(format) is { } color)
            return [new XAttribute(Fo("color"), Hex(color)), new XAttribute(Loext("opacity"), "100%")];
        // Wholly opaque, the color that a program chooses itself would be white in LibreOffice, which keeps the choice in the opacity.
        return [new XAttribute(Fo("color"), "#000000"), new XAttribute(Style("use-window-font-color"), "true"), new XAttribute(Loext("opacity"), "0%")];
    }

    RgbColor? Plain(RunFormat format)
    {
        if (format.ThemeColor != null && context.SchemeColor(format.ThemeColor) is { } scheme)
            return DocumentContext.Tinted(scheme, format.ThemeTint, format.ThemeShade);
        return format.Color is null or "auto" ? null : Shading.Value(format.Color);
    }

    /// <summary>The name of a font as the document declares it, with what its table of fonts says of it.</summary>
    string Face(string family)
    {
        if (declared.Add(family))
        {
            var known = table.GetValueOrDefault(family);
            string? Said(string name) => known?.Child(name).Val();
            XObject?[] told = known == null ? [] :
            [
                Said("family") is { } generic ? new XAttribute(Style("font-family-generic"), generic is "roman" or "swiss" or "modern" or "script" or "decorative" ? generic : "system") : null,
                Said("pitch") is "fixed" or "variable" ? new XAttribute(Style("font-pitch"), Said("pitch")!) : null,
                symbolic.Contains(family) ? new XAttribute(Style("font-charset"), "x-symbol") : null,
                Said("panose1") is { Length: 20 } panose && panose.All(char.IsAsciiHexDigit) ? new XAttribute(OdfNs.Svg + "panose-1", string.Join(' ', Convert.FromHexString(panose))) : null,
                Said("altName") is { Length: > 0 } other ? new XAttribute(W + "altName", other) : null, Said("charset") is { } charset ? new XAttribute(W + "charset", charset) : null,
                .. new[] { "usb0", "csb0" }.Select(n => known.Child("sig").Attr(n) is { } bits ? new XAttribute(W + n, bits) : null),
            ];
            // The old Courier of Windows, letters of dots alone, stands in for nothing in Word (see FontTable), in LibreOffice another font would for it.
            output.Face(family, known == null ? Kind(family) : told, OdfStyles.Families(Said("altName") ?? "").Where(name => !name.Equals("Courier", StringComparison.OrdinalIgnoreCase)));
        }
        return family;
    }

    /// <summary>
    /// What a font that the document's table of fonts does not name says of itself: where a computer lacks it, LibreOffice goes by that, and takes a much wider one
    /// for a font a file says nothing of (measured).
    /// </summary>
    IEnumerable<XAttribute> Kind(string family)
    {
        if (FontTable.Available(context.Fonts, family, bold: false, italic: false)?.Data is not { } font || !(font.FixedPitch || font.Serif || font.SansSerif))
            yield break;
        yield return new XAttribute(Style("font-family-generic"), font.FixedPitch ? "modern" : font.Serif ? "roman" : "swiss");
        yield return new XAttribute(Style("font-pitch"), font.FixedPitch ? "fixed" : "variable");
        // Word does not know it from the document, and this engine shall not when it reads the file again.
        yield return new XAttribute(W + "unlisted", 1);
    }

    static IEnumerable<XAttribute> Language(string tag, string side)
    {
        var parts = tag.Split('-');
        var none = tag.Length == 0 || parts[0].Equals("x", StringComparison.OrdinalIgnoreCase);
        var (language, country) = (side.Length == 0 ? Fo("language") : Style("language" + side), side.Length == 0 ? Fo("country") : Style("country" + side));
        yield return new XAttribute(language, none ? "zxx" : parts[0].ToLowerInvariant());
        yield return new XAttribute(country, none ? "none" : parts.Skip(1).FirstOrDefault(p => p.Length == 2 || p.Length == 3 && char.IsAsciiDigit(p[0]))?.ToUpperInvariant() ?? "none");
        if (!none && parts.Skip(1).FirstOrDefault(p => p.Length == 4) is { } script)
            yield return new XAttribute(side.Length == 0 ? Fo("script") : Style("script" + side), char.ToUpperInvariant(script[0]) + script[1..].ToLowerInvariant());
    }

    static (string Style, string Type, string Width, bool Words) Underline(string? kind) => kind switch
    {
        null or "none" => ("none", "none", "auto", false),
        "words" => ("solid", "single", "auto", true),
        "double" => ("solid", "double", "auto", false),
        "thick" => ("solid", "single", "bold", false),
        "dotted" => ("dotted", "single", "auto", false), "dottedHeavy" => ("dotted", "single", "bold", false),
        "dash" => ("dash", "single", "auto", false), "dashedHeavy" => ("dash", "single", "bold", false),
        "dashLong" => ("long-dash", "single", "auto", false), "dashLongHeavy" => ("long-dash", "single", "bold", false),
        "dotDash" => ("dot-dash", "single", "auto", false), "dashDotHeavy" => ("dot-dash", "single", "bold", false),
        "dotDotDash" => ("dot-dot-dash", "single", "auto", false), "dashDotDotHeavy" => ("dot-dot-dash", "single", "bold", false),
        "wave" => ("wave", "single", "auto", false), "wavyHeavy" => ("wave", "single", "bold", false), "wavyDouble" => ("wave", "double", "auto", false),
        _ => ("solid", "single", "auto", false),
    };

    /// <summary>What a style of letters says itself, whatever paragraph its letters stand in, by what it makes of two that have nothing in common.</summary>
    OdfSaid LettersOf(string styleId)
    {
        var levels = styles.Chain(styleId).Select(s =>
        {
            var level = new RunFormat();
            level.Apply(s.RunProperties);
            // Word takes no highlight from a style of letters.
            level.Highlight = null;
            return level;
        }).ToList();
        OdfSaid On(RunFormat ground) => Letters(RunFormat.Combine(ground, levels, null));
        var (plain, odd) = (Letters(styles.DefaultRun), Letters(Odd));
        var (upon, strange) = (On(styles.DefaultRun), On(Odd));
        return upon.Where(part => !strange.Alike(odd, part) || !upon.Alike(plain, part));
    }

    /// <summary>Letters no document has.</summary>
    static readonly RunFormat Odd = new()
    {
        Ascii = "\u2042a", HAnsi = "\u2042a", EastAsia = "\u2042e", ComplexScript = "\u2042c", Size = 1111, SizeComplex = 1112, Color = "010203", Underline = "wavyDouble", UnderlineColor = "030201", Overline = "wavyDouble", OverlineColor = "030201", VerticalAlign = "baseline",
        Position = 1113, Spacing = 111, Kern = 1114, Scale = 599, Language = "qaa", LanguageEastAsia = "qab", LanguageBidi = "qac", ShadingPattern = "clear", ShadingFill = "010204", Emphasis = "underDot",
        CombineLines = true, CombineBrackets = "curly", Border = new BorderLine("single", 9, RgbColor.Black, 9), DoubleStrike = false,
    };

    /// <summary>Letters with all that can be switched on and off.</summary>
    static readonly RunFormat Loud = new()
    {
        Bold = true, BoldComplex = true, Italic = true, ItalicComplex = true, Caps = true, Strike = true, Outline = true, Shadow = true, Emboss = true, Vanish = true, Highlight = "yellow",
    };

    // Lines.

    /// <summary>A line on a side as OpenDocument draws it.</summary>
    /// <param name="Said">Its width, kind and color; "none" for no line.</param>
    /// <param name="Widths">The strokes and the gap of a double line.</param>
    readonly record struct Edge(string Said, string? Widths, double Width)
    {
        public static readonly Edge None = new("none", null, 0);

        public static Edge Of(BorderLine? line, string side = "top", bool cell = false)
        {
            if (line is not { Visible: true })
                return None;
            var color = Hex(line.ColorOf(side, cell));
            Edge Plain(string kind) => new($"{Points(line.Width)} {kind} {color}", null, line.Width);
            Edge Double(double inner, double gap, double outer) => new($"{Points(inner + gap + outer)} double {color}", $"{Points(inner)} {Points(gap)} {Points(outer)}", inner + gap + outer);
            if (line.Strokes is { } said)
                return side is "top" or "left" ? Double(said.Second, said.Gap, said.First) : Double(said.First, said.Gap, said.Second);
            // Of a line of two strokes the inner one lies beside the text: "thin thick" is Word's word for them from the outside in.
            return line.Style switch
            {
                "dotted" => Plain("dotted"),
                "dashed" => Plain("dashed"),
                "dashSmallGap" => Plain("fine-dashed"),
                "dotDash" or "dashDotStroked" => Plain("dash-dot"),
                "dotDotDash" => Plain("dash-dot-dot"),
                "threeDEngrave" => Plain("groove"),
                "threeDEmboss" => Plain("ridge"),
                "double" => Double(line.Width, line.Width, line.Width),
                "triple" => Double(line.Width, line.Width * 3, line.Width),
                "doubleWave" => Double(line.Width, line.Width, line.Width),
                "thinThickSmallGap" => Double(line.Width, 0.75, 0.75),
                "thickThinSmallGap" => Double(0.75, 0.75, line.Width),
                "thinThickMediumGap" => Double(line.Width, line.Width / 2, line.Width / 2),
                "thickThinMediumGap" => Double(line.Width / 2, line.Width / 2, line.Width),
                "thinThickLargeGap" => Double(1.5, line.Width, 0.75),
                "thickThinLargeGap" => Double(0.75, line.Width, 1.5),
                "thinThickThinSmallGap" or "thinThickThinMediumGap" or "thinThickThinLargeGap" => Double(line.Width, 0.75, 0.75),
                "outset" when cell => Plain("outset"),
                "inset" when cell => Plain("inset"),
                _ => Plain("solid"),
            };
        }
    }

    static readonly string[] Sides = ["top", "left", "bottom", "right"];

    /// <summary>What is said of the lines around letters, in the words LibreOffice has for it; what this engine keeps of Word's lines stays as it is.</summary>
    static XAttribute OfLetters(XAttribute said) => said.Name.Namespace == W ? said : new(Loext(said.Name.LocalName), said.Value);

    /// <summary>The lines of the four sides and the distances of the text to them: once for all where they are alike.</summary>
    static List<XAttribute> Edges(Func<string, BorderLine?> line, string whose, bool cell = false, Func<string, double>? padding = null)
    {
        var edges = Sides.Select(s => (Side: s, Edge: Edge.Of(line(s), s, cell), Padding: padding?.Invoke(s) ?? line(s)?.Space ?? 0)).ToList();
        var result = new List<XAttribute>();
        void Add(XName name, Func<int, string?> said)
        {
            var values = Enumerable.Range(0, 4).Select(said).ToList();
            if (values.All(v => v == values[0]))
            {
                if (values[0] != null)
                    result.Add(new XAttribute(name, values[0]!));
                return;
            }
            for (var i = 0; i < 4; i++)
            {
                if (values[i] != null)
                    result.Add(new XAttribute(name.Namespace + (name.LocalName + "-" + edges[i].Side), values[i]!));
            }
        }
        Add(Fo("border" + whose), i => edges[i].Edge.Said);
        Add(Style("border-line-width" + whose), i => edges[i].Edge.Widths);
        Add(Fo("padding" + whose), i => OdfUnits.PointText(edges[i].Padding));
        // Word has more kinds of lines than there are words for: this engine reads again what they were.
        foreach (var (side, edge, _) in edges)
        {
            if (whose.Length == 0 && line(side) is { Visible: true, Style: not ("single" or "dotted" or "dashed" or "dashSmallGap" or "dotDash" or "dotDotDash" or "threeDEngrave" or "threeDEmboss" or "double") } own
                && !(cell && own.Style is "inset" or "outset"))
                result.Add(new XAttribute(W + ("border-" + side), own.Style + " " + ((int)Math.Round(own.Width * 8)).ToString(CultureInfo.InvariantCulture) + "|" + edge.Said));
        }
        return result;
    }

    // Paragraphs.

    /// <summary>The part of a look that says where a paragraph's lines begin.</summary>
    const string Indent = "indent";

    static void SayIndents(OdfSaid said, double left, double first) => said.Say(Indent, new XAttribute(Fo("margin-left"), Points(left)), new XAttribute(Fo("text-indent"), Points(first)), new XAttribute(Style("auto-text-indent"), "false"));

    /// <summary>Whether any paragraph leaves it to the program how far it stands from the next: kept for this engine's own reading.</summary>
    bool Automatic => automatic ??= new[] { context.Document.Root, context.Related("styles")?.Root }.Any(r => r?.Descendants(W + "spacing").Any(s => (s.Attr("beforeAutospacing") ?? s.Attr("afterAutospacing")) is not (null or "0" or "off" or "false")) == true);
    bool? automatic;

    /// <summary>Whether any paragraph wants a line between itself and the next one like it. OpenDocument has no word for that: other programs show each such paragraph in a box of its own.</summary>
    bool Divides => divides ??= new[] { context.Document.Root, context.Related("styles")?.Root }.Any(r => r?.Descendants(W + "between").Any() == true);
    bool? divides;

    /// <summary>All that is to be said of a paragraph of a format.</summary>
    /// <param name="first">Whether it is the first of its text: a distance above it that Word sets by itself is none there.</param>
    OdfSaid Lines(ParagraphFormat format, bool first = false)
    {
        var said = new OdfSaid();
        var borders = format.Borders;
        BorderLine? Whole(string side) => BorderLine.Read(side switch { "left" => borders.Child("left") ?? borders.Child("start"), "right" => borders.Child("right") ?? borders.Child("end"), _ => borders.Child(side) });
        BorderLine? Line(string side) => Whole(side) is { Visible: true } line ? line : null;
        // The shadow a text from an OpenDocument file had there: how far across and down, and its color.
        var cast = ((string?)borders?.Attribute(Wml.Own + "shadow"))?.Split(' ') is [var across, var down, var tint] ? (Across: OdfUnits.Number(across) ?? 0, Down: OdfUnits.Number(down) ?? 0, Color: tint) : ((double Across, double Down, string Color)?)null;
        // OpenDocument's margins reach to the outside of the lines round a paragraph, Word's indents to its text.
        double Beside(string side) => (Line(side) is { } line ? Edge.Of(line, side).Width + line.Space : Whole(side)?.Kept ?? 0) + (cast is { } shadow ? Math.Max(0, side == "left" ? -shadow.Across : shadow.Across) : 0);
        SayIndents(said, (format.Left ?? 0) - Beside("left"), format.FirstLine ?? 0);
        said.Say("right", new XAttribute(Fo("margin-right"), Points((format.Right ?? 0) - Beside("right"))));
        var automatic = !context.Profile.AddsSpacing;
        said.Say("above", new XAttribute(Fo("margin-top"), Points(format.BeforeAuto == true && automatic ? first ? 0 : 14 : Math.Max(0, format.Before ?? 0))));
        said.Say("below", new XAttribute(Fo("margin-bottom"), Points(format.AfterAuto == true && automatic ? 14 : Math.Max(0, format.After ?? 0))));
        if (Automatic)
            said.Say("automatic", new XAttribute(W + "beforeAutospacing", format.BeforeAuto == true ? 1 : 0), new XAttribute(W + "afterAutospacing", format.AfterAuto == true ? 1 : 0));
        var line = format.Line is > 0 and var given ? given : 240;
        // At least nothing is as high as the letters are.
        said.Say("height", (format.Line == 0 && format.LineRule == "atLeast" ? "auto" : format.LineRule) switch
        {
            "exact" => new XAttribute(Fo("line-height"), Points(line / 20)),
            "atLeast" => new XAttribute(Style("line-height-at-least"), Points(line / 20)),
            _ => new XAttribute(Fo("line-height"), OdfUnits.PercentText(line / 240)),
        });
        var backwards = format.Bidi == true;
        // Word's left and right are the beginning and the end of the lines. Programs differ in what they take "start" for in lines from right to left.
        said.Say("align", new XAttribute(Fo("text-align"), format.Justification switch
        {
            "center" => "center",
            "right" or "end" => backwards ? "left" : "end",
            "both" or "distribute" or "lowKashida" or "mediumKashida" or "highKashida" or "thaiDistribute" => "justify",
            _ => backwards ? "right" : "start",
        }), new XAttribute(Fo("text-align-last"), format.Justification is "distribute" or "thaiDistribute" ? "justify" : "start"), new XAttribute(Style("justify-single-word"), format.Justification == "distribute" ? "true" : "false"));
        said.Say("whole", new XAttribute(Fo("keep-together"), format.KeepLines == true ? "always" : "auto"));
        said.Say("next", new XAttribute(Fo("keep-with-next"), format.KeepNext == true ? "always" : "auto"));
        var guarded = format.WidowControl != false ? "2" : "0";
        said.Say("widows", new XAttribute(Fo("orphans"), guarded), new XAttribute(Fo("widows"), guarded));
        said.Say("break", new XAttribute(Fo("break-before"), format.PageBreakBefore == true ? "page" : "auto"));
        var between = BorderLine.Read(borders.Child("between")) is { Visible: true } divided ? divided : null;
        said.Say("borders", (IEnumerable<XObject?>)[.. Edges(Line, "", padding: s => Line(s)?.Space ?? Whole(s)?.Kept ?? 0),
            new XAttribute(Style("shadow"), cast is { } own ? $"#{own.Color} {Points(own.Across)} {Points(own.Down)}" : Sides.Any(s => Line(s) is { Shadow: true }) ? "#000000 1.5pt 1.5pt" : "none"),
            Divides ? between != null ? Flow.Kept(new() { ["between"] = between }) : new XAttribute(W + "pBdr", "none") : null,
            new XAttribute(Style("join-border"), between != null || borders?.Attribute(Wml.Own + "alone") != null ? "false" : "true")]);
        said.Say("ground", new XAttribute(Fo("background-color"), format.Shading != null && Shading.Color(format.Shading) is { } shade ? Hex(shade) : "transparent"));
        said.Say("tabs", Stops(format.Tabs));
        said.Say("numbered lines", new XAttribute(Text("number-lines"), format.SuppressLineNumbers == true ? "false" : "true"), new XAttribute(Text("line-number"), format.LineNumber ?? 0));
        said.Say("direction", new XAttribute(Style("writing-mode"), backwards ? "rl-tb" : "lr-tb"));
        said.Say("stand", new XAttribute(Style("vertical-align"), format.TextAlignment switch { "top" => "top", "center" => "middle", "bottom" => "bottom", "baseline" => "baseline", _ => "auto" }));
        said.Say("grid", new XAttribute(Style("snap-to-layout-grid"), format.SnapToGrid == false ? "false" : "true"));
        said.Say("autospace", new XAttribute(Style("text-autospace"), format.AutoSpaceDE == false && format.AutoSpaceDN == false ? "none" : "ideograph-alpha"));
        said.Say("hanging signs", new XAttribute(Style("punctuation-wrap"), format.OverflowPunctuation == false ? "simple" : "hanging"));
        said.Say("line breaks", new XAttribute(Style("line-break"), format.Kinsoku == false ? "normal" : "strict"));
        said.Say("contextual", new XAttribute(Style("contextual-spacing"), format.ContextualSpacing == true ? "true" : "false"));
        return said;
    }

    XElement Stops(List<TabStop>? stops) => new(Style("tab-stops"), stops?.Where(s => s.Align is not ("bar" or "clear" or "num")).OrderBy(s => s.Position).Select(s =>
    {
        var (sign, kind) = s.Leader switch { "dot" => (".", "dotted"), "hyphen" => ("-", "dash"), "underscore" or "heavy" => ("_", "solid"), "middleDot" => ("·", "dotted"), _ => (null, null) };
        var type = s.Align switch { "center" => "center", "right" or "end" => "right", "decimal" => "char", _ => null };
        return new XElement(Style("tab-stop"), type != null ? new XAttribute(Style("type"), type) : null, type == "char" ? new XAttribute(Style("char"), context.DecimalSymbol) : null, new XAttribute(Style("position"), Points(s.Position)),
            kind != null ? new XAttribute(Style("leader-style"), kind) : null, sign != null ? new XAttribute(Style("leader-text"), sign) : null);
    }));
}
