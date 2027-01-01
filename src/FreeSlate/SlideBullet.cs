using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Text;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate;

/// <summary>What stands before a paragraph of a slide.</summary>
public enum SlideBulletKind
{
    None,
    /// <summary>A sign, the same before each paragraph.</summary>
    Sign,
    /// <summary>A number or letter, which counts on from paragraph to paragraph of its level.</summary>
    Number,
    Picture,
}

/// <summary>A bullet or number before a paragraph of a slide (catalog: text.bullets), as PowerPoint's Bullets and Numbering has them.</summary>
public sealed record SlideBullet
{
    /// <summary>No bullet and no number.</summary>
    public static readonly SlideBullet None = new();

    public SlideBulletKind Kind { get; init; }

    /// <summary>The sign of one of the kind <see cref="SlideBulletKind.Sign"/>: one character of its font.</summary>
    public string Sign { get; init; } = "•";

    /// <summary>How numbers are written, by the names of files (ST_TextAutonumberScheme): "arabicPeriod" is 1., "arabicParenR" 1), "alphaLcParenR" a), "alphaUcPeriod" A., "romanUcPeriod" I., "romanLcPeriod" i.</summary>
    public string Scheme { get; init; } = "arabicPeriod";

    /// <summary>The number the first paragraph gets, 1 to 32767.</summary>
    public int Start { get; init; } = 1;

    /// <summary>The picture of one of the kind <see cref="SlideBulletKind.Picture"/>.</summary>
    public byte[]? Picture { get; init; }

    /// <summary>The font of the sign or number, "Wingdings" for one; null for that of the letters, or what the place of the text says.</summary>
    public string? Font { get; init; }

    /// <summary>Its color; null for that of the letters, or what the place of the text says.</summary>
    public StyleColor? Color { get; init; }

    /// <summary>Its size as part of the letters', 0.25 to 4; null for theirs, or what the place of the text says.</summary>
    public double? Size { get; init; }

    /// <summary>A sign before each paragraph.</summary>
    public static SlideBullet Of(string sign = "•", string? font = "Arial") => new() { Kind = SlideBulletKind.Sign, Sign = sign, Font = font };

    /// <summary>Numbers that count the paragraphs.</summary>
    /// <param name="scheme">See <see cref="Scheme"/>.</param>
    public static SlideBullet Numbers(string scheme = "arabicPeriod", int start = 1) => new() { Kind = SlideBulletKind.Number, Scheme = scheme, Start = start, Font = "+mj-lt" };

    public static SlideBullet Of(byte[] picture) => new() { Kind = SlideBulletKind.Picture, Picture = picture };

    /// <summary>The names of the schemes numbers are written in (ECMA-376 Part 1, 20.1.10.61).</summary>
    static readonly HashSet<string> Schemes =
    [
        "alphaLcParenBoth", "alphaUcParenBoth", "alphaLcParenR", "alphaUcParenR", "alphaLcPeriod", "alphaUcPeriod", "arabicParenBoth", "arabicParenR", "arabicPeriod", "arabicPlain", "romanLcParenBoth", "romanUcParenBoth",
        "romanLcParenR", "romanUcParenR", "romanLcPeriod", "romanUcPeriod", "circleNumDbPlain", "circleNumWdBlackPlain", "circleNumWdWhitePlain", "arabicDbPeriod", "arabicDbPlain", "ea1ChsPeriod", "ea1ChsPlain", "ea1ChtPeriod",
        "ea1ChtPlain", "ea1JpnChsDbPeriod", "ea1JpnKorPlain", "ea1JpnKorPeriod", "arabic1Minus", "arabic2Minus", "hebrew2Minus", "thaiAlphaPeriod", "thaiAlphaParenR", "thaiAlphaParenBoth", "thaiNumPeriod", "thaiNumParenR",
        "thaiNumParenBoth", "hindiAlphaPeriod", "hindiNumPeriod", "hindiNumParenR", "hindiAlpha1Period",
    ];

    internal void Check()
    {
        if (Kind == SlideBulletKind.Sign && (Sign.Length == 0 || Sign[0] < ' '))
            throw new ArgumentException("A bullet is a sign.", nameof(Sign));
        if (Kind == SlideBulletKind.Number && !Schemes.Contains(Scheme))
            throw new ArgumentException($"No numbers are called {Scheme}.", nameof(Scheme));
        if (Kind == SlideBulletKind.Number && Start is < 1 or > 32767)
            throw new ArgumentOutOfRangeException(nameof(Start), Start, "Numbers begin at 1 to 32767.");
        if (Kind == SlideBulletKind.Picture && Picture == null)
            throw new ArgumentException("There is no picture.", nameof(Picture));
        if (Size is not (null or >= 0.25 and <= 4))
            throw new ArgumentOutOfRangeException(nameof(Size), Size, "A bullet is a quarter of the letters' size to four times as large.");
    }

    /// <summary>How far the text stands from its bullet, in points, for letters of a size (measured with PowerPoint 365's object model at 46 sizes from 8 to 200 points).</summary>
    internal double Step(double size)
    {
        var place = size switch { <= 12 => 0, <= 18 => 1, < 26 => 2, < 36 => 3, <= 44 => 4, < 57 => 5, <= 72 => 6, _ => 7 };
        double[] steps = Kind != SlideBulletKind.Number ? [13.5, 22.5, 27, 36, 45, 54, 67.5, 90]
            : Scheme.StartsWith("roman", StringComparison.Ordinal) || Scheme == "ea1JpnChsDbPeriod" ? [22.5, 31.5, 40.5, 45, 67.5, 81, 90, 108] : [18, 27, 36, 40.5, 58.5, 72, 90, 108];
        return steps[place];
    }
}

// What paragraphs and letters look like after all they inherit, and the bullets before them.
public sealed partial class PresentationDocument
{
    /// <summary>The texts of a shape or a cell with all they stand on, while a change runs as it leaves them; null for what holds none.</summary>
    /// <param name="holder">The element of the shape or the cell.</param>
    internal TextRenderer.Looks? LooksOf(uint slide, XElement holder) => new SlideRenderer(At(slide), paint).TextOf(holder, PartOf(slide));

    /// <summary>A paragraph with the looks of its text and its slide.</summary>
    (uint Slide, string Part, XElement Element, TextRenderer.Looks Looks) Paragraph(int paragraph)
    {
        var (slide, body, index) = Find(paragraph);
        var text = Bodies(TreeOf(RootOf(slide.Part))).ElementAt(body).Body;
        return (slide.Id, slide.Part, text.Elements(Ns.A + "p").ElementAt(index), LooksOf(slide.Id, text.Parent!)!);
    }

    /// <summary>What a paragraph's letters look like at a place, after all they inherit: size, font, color and the rest, as PowerPoint's buttons show them. The place is an offset in its text, its end for the letters typed there.</summary>
    public TextFormatting FormatAt(int paragraph, int offset)
    {
        var (_, _, element, looks) = Paragraph(paragraph);
        var length = SlideText.Of(element).Length;
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(offset, length);
        var look = looks.Paragraph(element);
        // At the end stand the letters before it; an empty paragraph has its mark alone.
        var letters = length == 0 ? look.End : look.Run(SlideEdits.LettersAt(element, Math.Min(offset, length - 1)));
        static string Hex(Drawing.RgbColor color) => color.ToHex().TrimStart('#').ToUpperInvariant();
        double Number(string name) => double.TryParse(letters.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0;
        return new TextFormatting
        {
            Bold = letters.Flag("b"), Italic = letters.Flag("i"), Underline = letters.Underline ?? "none", Size = letters.Size, Font = letters.Family(FontSlot.Latin), Color = Hex(letters.Color),
            Highlight = letters.Highlight is { } highlight ? Hex(highlight) : "none", Strike = letters.Attribute("strike") is "sngStrike" or "dblStrike",
            VerticalAlign = Number("baseline") switch { > 0 => "superscript", < 0 => "subscript", _ => "baseline" }, Capitals = letters.Attribute("cap") ?? "none", Spacing = Number("spc") / 100,
            Language = letters.Flag("noProof") ? "none" : letters.Attribute("lang"),
        };
    }

    /// <summary>The form of a paragraph after all it inherits: alignment, indents, spaces, lines and the level of the outline. Spaces that are parts of a line's height are given in points for its first letters.</summary>
    public ParagraphFormatting FormatOf(int paragraph)
    {
        var (_, _, element, looks) = Paragraph(paragraph);
        var look = looks.Paragraph(element);
        var (size, lines) = (look.First.Size, look.Space("lnSpc"));
        return new ParagraphFormatting
        {
            Alignment = look.Attribute("algn") switch { "ctr" => "center", "r" => "right", "just" => "both", "dist" => "distribute", null or "l" => "left", var other => other },
            Left = look.Length("marL"), Right = look.Length("marR"), FirstLine = look.Length("indent"), Before = Math.Round(look.Space("spcBef").Points(size), 2), After = Math.Round(look.Space("spcAft").Points(size), 2),
            Lines = lines.Percent ? lines.Value : lines == ParagraphSpace.None ? 1 : null, LinesExactly = !lines.Percent && lines != ParagraphSpace.None ? lines.Value : null, ListLevel = look.Level,
            Tabs = [.. (look.Element("tabLst")?.Elements(Ns.A + "tab") ?? []).Select(t => new TextTab((t.Long("pos") ?? 0) / Units.EmuPerPoint, t.Str("algn") switch { "ctr" => "center", "r" => "right", "dec" => "decimal", _ => "left" })).OrderBy(t => t.Position)],
            DefaultTab = look.Attribute("defTabSz") == null ? 72 : look.Length("defTabSz"),
        };
    }

    /// <summary>The bullet or number a paragraph shows, its own or that of its place.</summary>
    public SlideBullet BulletOf(int paragraph)
    {
        var (_, part, element, looks) = Paragraph(paragraph);
        return Said(looks.Paragraph(element), part);
    }

    SlideBullet Said(TextRenderer.ParagraphLook look, string part)
    {
        if (look.Label is not { } label)
            return SlideBullet.None;
        var size = look.Element("buSzTx", "buSzPct", "buSzPts");
        return new SlideBullet
        {
            Kind = label.Name.LocalName switch { "buAutoNum" => SlideBulletKind.Number, "buBlip" => SlideBulletKind.Picture, _ => SlideBulletKind.Sign },
            Sign = label.Str("char") ?? "•", Scheme = label.Str("type") ?? "arabicPeriod", Start = label.Int("startAt") ?? 1,
            Picture = (string?)label.Element(Ns.A + "blip")?.Attribute(Ns.R + "embed") is { } picture ? PartNamed(context.Holder(label) ?? part, picture) : null,
            Font = look.Element("buFontTx", "buFont") is { Name.LocalName: "buFont" } font ? font.Str("typeface") : null,
            Color = look.Element("buClrTx", "buClr") is { Name.LocalName: "buClr" } color ? ShapeColors.Read(color) : null,
            Size = size?.Name.LocalName switch { "buSzPct" => Dml.Number(size, "val", 100000) / 100000, "buSzPts" => Math.Round(Dml.Number(size, "val", 1800) / 100 / look.First.Size, 4), _ => null },
        };
    }

    /// <summary>
    /// Gives a paragraph a bullet or a number, or takes it away (<see cref="SlideBullet.None"/>); null gives it that of its place again. The text moves as in PowerPoint: one that had no bullet stands a step right of it,
    /// as wide as suits its letters, one that loses it stands where the bullet was.
    /// </summary>
    public void SetBullet(int paragraph, SlideBullet? bullet)
    {
        bullet?.Check();
        if (PatternOf(paragraph) is var (page, shape, level))
        {
            Level(page.Id, shape, [level], bullet);
            return;
        }
        var slide = Find(paragraph).Slide;
        Edited(edit =>
        {
            edit.Root(slide.Part);
            var (_, part, element, looks) = Paragraph(paragraph);
            Bulleted(edit, part, element, looks, bullet);
            Fit(edit, slide.Id, element.Ancestors().First(e => e.Name.LocalName is "sp" or "graphicFrame"));
        });
    }

    internal void Bulleted(Edit edit, string part, XElement paragraph, TextRenderer.Looks looks, SlideBullet? wanted)
    {
        var look = looks.Paragraph(paragraph);
        var properties = paragraph.Element(Ns.A + "pPr");
        if (properties == null)
            paragraph.AddFirst(properties = new XElement(Ns.A + "pPr"));
        Bulleted(edit, part, properties, look, looks.Level(look.Level), wanted);
        if (!properties.HasAttributes && !properties.HasElements)
            properties.Remove();
    }

    /// <summary>Gives the properties of a paragraph, or of a level, a bullet.</summary>
    /// <param name="usual">What the paragraph looks like where it says nothing itself, which is then left unsaid; null for a level, which says all of it.</param>
    void Bulleted(Edit edit, string part, XElement properties, TextRenderer.ParagraphLook look, TextRenderer.ParagraphLook? usual, SlideBullet? wanted)
    {
        var had = look.Label;
        // Where the text begins that has no bullet.
        var (left, indent) = (look.Length("marL"), look.Length("indent"));
        var start = Math.Max(0, had != null ? left + indent : left);
        var was = had == null ? null : Said(look, part);
        properties.Elements().Where(e => e.Name.LocalName.StartsWith("bu", StringComparison.Ordinal)).Remove();
        if (wanted == null)
        {
            properties.SetAttributeValue("marL", null);
            properties.SetAttributeValue("indent", null);
        }
        else
        {
            var inherited = usual == null ? null : Said(usual, part);
            void Say(XElement element) => Dml.Put(properties, element, SlideEdits.ParagraphOrder);
            if (wanted.Kind == SlideBulletKind.None)
            {
                if (usual == null || usual.Label != null)
                    Say(new XElement(Ns.A + "buNone"));
            }
            else
            {
                if (wanted.Color is { } color && color != inherited?.Color)
                    Say(new XElement(Ns.A + "buClr", ShapeColors.Color(color)));
                if (wanted.Size is { } size && size != inherited?.Size)
                    Say(new XElement(Ns.A + "buSzPct", new XAttribute("val", Dml.Text(size * 100000))));
                if (wanted.Font is { } font && font != inherited?.Font)
                    Say(new XElement(Ns.A + "buFont", new XAttribute("typeface", font)));
                switch (wanted.Kind)
                {
                    case SlideBulletKind.Sign when inherited?.Kind != SlideBulletKind.Sign || inherited.Sign != wanted.Sign || wanted.Font != null && wanted.Font != inherited.Font:
                        Say(new XElement(Ns.A + "buChar", new XAttribute("char", wanted.Sign)));
                        break;
                    case SlideBulletKind.Number when inherited?.Kind != SlideBulletKind.Number || (inherited.Scheme, inherited.Start) != (wanted.Scheme, wanted.Start):
                        Say(new XElement(Ns.A + "buAutoNum", new XAttribute("type", wanted.Scheme), wanted.Start == 1 ? null : new XAttribute("startAt", wanted.Start)));
                        break;
                    case SlideBulletKind.Picture:
                        Say(new XElement(Ns.A + "buBlip", new XElement(Ns.A + "blip", new XAttribute(Ns.R + "embed", edit.Picture(part, wanted.Picture!)))));
                        break;
                }
            }
            // A sign in place of another stands where that stood.
            if (wanted.Kind == SlideBulletKind.None && had != null)
                (left, indent) = (start, 0);
            else if (wanted.Kind != SlideBulletKind.None && (was == null || was.Step(18) != wanted.Step(18)))
                (left, indent) = (start + wanted.Step(look.First.Size), -wanted.Step(look.First.Size));
            foreach (var (name, value) in new[] { ("marL", left), ("indent", indent) })
                properties.SetAttributeValue(name, usual != null && Math.Abs(value - usual.Length(name)) < 0.005 ? null : Dml.Text(value * Units.EmuPerPoint));
        }
    }

    /// <summary>Gives a paragraph a form; one that goes to another level takes an indent of its own along by as much as the levels of its place differ (measured).</summary>
    internal static void Form(XElement paragraph, ParagraphFormatting format, TextRenderer.Looks? looks)
    {
        var properties = paragraph.Element(Ns.A + "pPr");
        var (from, own) = (properties.Int("lvl") ?? 0, properties.Long("marL"));
        SlideEdits.Format(paragraph, format);
        if (format.ListLevel is not { } level || level == from || own == null || format.Left != null || looks == null)
            return;
        var left = own.Value / Units.EmuPerPoint + looks.Level(level).Length("marL") - looks.Level(Math.Clamp(from, 0, 8)).Length("marL");
        paragraph.Element(Ns.A + "pPr")!.SetAttributeValue("marL", Math.Abs(left - looks.Level(level).Length("marL")) < 0.005 && properties!.Attribute("indent") == null ? null : Dml.Text(Math.Max(0, left) * Units.EmuPerPoint));
    }
}

public sealed partial class SlideShape
{
    /// <summary>Gives all paragraphs of the shape's text a bullet or a number, or takes them away (see <see cref="PresentationDocument.SetBullet"/>); those without text have none, as in PowerPoint.</summary>
    public void SetBullets(SlideBullet? bullet)
    {
        bullet?.Check();
        if (deck.IsPattern(Slide, Element))
        {
            deck.Level(Slide, Id, PresentationDocument.LevelsOf(Element), bullet);
            return;
        }
        deck.Edited(edit =>
        {
            if (Element.Element(Ns.P + "txBody") is not { } body || deck.LooksOf(Slide, Element) is not { } looks)
                throw new InvalidOperationException("The object holds no text.");
            foreach (var paragraph in body.Elements(Ns.A + "p").ToList())
                deck.Bulleted(edit, deck.PartOf(Slide), paragraph, looks, bullet);
            deck.Fit(edit, Slide, Element);
        });
    }
}
