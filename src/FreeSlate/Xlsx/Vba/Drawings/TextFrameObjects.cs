using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What both kinds of frames have: the texts, and what is said of them as a whole.</summary>
abstract class FramePart(VbaObject owner, Workbook book, Func<IReadOnlyList<DrawingText>> texts) : BookPart(book)
{
    protected static readonly XNamespace A = Dml.A;

    /// <summary>The ways a text runs, by their numbers for macros (MsoTextOrientation), from 1 on.</summary>
    internal static readonly string[] Ways = ["horz", "vert270", "vert", "eaVert", "mongolianVert", "wordArtVert"];

    public override VbaObject? Parent => owner;

    /// <summary>The texts there are; lines, charts and pictures have none, of which nothing can be told or said (measured).</summary>
    public IReadOnlyList<DrawingText> Texts => texts() is { Count: > 0 } all ? all : throw DrawingErrors.Bad();

    public bool HasNone => texts().Count == 0;

    /// <summary>Whether it is the frame of a shape in a diagram that shows the words of no point: the text of that is there only by name (measured).</summary>
    public bool IsWordless { get; init; }

    /// <summary>Whether it is a text in a diagram, whose layout sees to the size of its letters, its columns and its turn.</summary>
    protected bool IsArranged => Texts.Any(t => t.Arranged);

    protected VbaValue Told(Func<DrawingText, VbaValue> read, VbaValue mixed) => LookPart.Common(Texts, read, mixed);

    protected VbaValue Choice(Func<DrawingText, int> read) => Told(t => read(t), LookPart.MixedChoice);

    protected VbaValue Tri(Func<DrawingText, bool> read) => Told(t => read(t) ? -1 : 0, LookPart.MixedChoice);

    protected void Each(Action<DrawingText> change)
    {
        foreach (var text in Texts)
            change(text);
    }

    protected void Say(string name, string? value) => Each(t => t.AlterFrame(f => f.SetAttributeValue(name, value)));

    protected static string? Said(DrawingText text, string name) => (string?)text.Frame?.Attribute(name);

    protected static bool Flagged(DrawingText text, string name) => Said(text, name) is "1" or "true";

    /// <summary>The distances of the text from the edges, and the way it runs.</summary>
    protected static void DescribeFrame<T>(VbaTypeBuilder<T> t) where T : FramePart
    {
        foreach (var (name, attribute, usual) in new[] { ("MarginLeft", "lIns", 91440.0), ("MarginTop", "tIns", 45720), ("MarginRight", "rIns", 91440), ("MarginBottom", "bIns", 45720) })
        {
            t.Property(name + " As Single", o => o.Told(text => (float)(Dml.Number(text.Frame, attribute, usual) / 12700), LookPart.MixedNumber), (o, value) =>
            {
                var points = value.ToDouble() is >= 0 and <= 1584 and var given ? given : throw DrawingErrors.Bad();
                o.Say(attribute, Dml.Text(points * 12700));
            });
        }
        t.Property("Orientation As MsoTextOrientation", o => o.Choice(text => Math.Max(0, Array.IndexOf(Ways, Said(text, "vert") ?? "horz")) + 1), (o, value) =>
        {
            var way = Ways[value.ToInt32() is >= 1 and <= 6 and var number ? number - 1 : throw DrawingErrors.Bad()];
            o.Say("vert", way == "horz" ? null : way);
        });
    }

    /// <summary>What becomes of the size of the shape or of the letters where the text is too large: 0 nothing, 1 the shape fits it, 2 the letters shrink.</summary>
    protected static int Fits(DrawingText text) => text.Frame?.Elements().Select(e => e.Name.LocalName).FirstOrDefault(n => n is "noAutofit" or "normAutofit" or "spAutoFit") switch { "spAutoFit" => 1, "normAutofit" => 2, _ => 0 };

    protected static void Fit(DrawingText text, int way) => text.AlterFrame(frame =>
    {
        frame.Elements().Where(e => e.Name.LocalName is "noAutofit" or "normAutofit" or "spAutoFit").Remove();
        if (way != 0)
            Dml.Put(frame, new XElement(A + (way == 1 ? "spAutoFit" : "normAutofit")), Dml.BodyOrder);
    });
}

/// <summary>TextFrame2: the text of shapes as all programs of Office have it.</summary>
sealed class TextFrame2Object(VbaObject owner, Workbook book, Func<IReadOnlyList<DrawingText>> texts) : FramePart(owner, book, texts)
{
    /// <summary>The ways letters are bent, by their numbers for macros (MsoWarpFormat), from 1 on (ECMA-376 Part 1, 20.1.10.76).</summary>
    static readonly string[] Warps =
    [
        "textStop", "textTriangle", "textTriangleInverted", "textChevron", "textChevronInverted", "textRingInside", "textRingOutside", "textArchUpPour", "textArchDownPour", "textCirclePour", "textButtonPour", "textCurveUp",
        "textCurveDown", "textCanUp", "textCanDown", "textWave1", "textWave2", "textDoubleWave1", "textWave4", "textInflate", "textDeflate", "textInflateBottom", "textDeflateBottom", "textInflateTop", "textDeflateTop",
        "textDeflateInflate", "textDeflateInflateDeflate", "textFadeRight", "textFadeLeft", "textFadeUp", "textFadeDown", "textSlantUp", "textSlantDown", "textCascadeUp", "textCascadeDown", "textPlain",
    ];

    /// <summary>The ways a text follows (MsoPathFormat), from 1 on.</summary>
    static readonly string[] Paths = ["textArchUp", "textArchDown", "textCircle", "textButton"];

    public static readonly VbaType Described = VbaType.Of<TextFrame2Object>("TextFrame2", t =>
    {
        DescribeFrame(t);
        t.Get("HasText As MsoTriState", o => o.HasNone ? 0 : o.Tri(text => text.Length > 0));
        t.Get("TextRange As TextRange2", o => new TextRange2Object(o, o.Book, o.IsWordless ? [] : [.. o.Texts.Select(text => new TextSpan(text))]));
        t.Method("DeleteText", o => o.Each(text => text.Replace(0, text.Length, "")));
        t.Property("HorizontalAnchor As MsoHorizontalAnchor", o => o.Choice(text => Flagged(text, "anchorCtr") ? 2 : 1), (o, value) =>
            o.Say("anchorCtr", value.ToInt32() switch { 1 => null, 2 => "1", _ => throw DrawingErrors.Bad() }));
        t.Property("VerticalAnchor As MsoVerticalAnchor", o => o.Choice(text => Said(text, "anchor") switch { "ctr" => 3, "b" => 4, _ => 1 }), (o, value) =>
            o.Say("anchor", value.ToInt32() switch { 1 or 2 or 5 => "t", 3 => "ctr", 4 => "b", _ => throw DrawingErrors.Bad() }));
        // Lines in a diagram always wrap: nothing comes of it there (measured).
        t.Property("WordWrap As MsoTriState", o => o.Tri(text => Said(text, "wrap") != "none"), (o, value) =>
        {
            if (o.IsWordless || !o.IsArranged)
                o.Say("wrap", LookPart.Flag(value) ? null : "none");
        });
        t.Property("AutoSize As MsoAutoSize", o => o.Choice(Fits), (o, value) =>
        {
            var way = value.ToInt32() is >= 0 and <= 2 and var number && !o.IsArranged ? number : throw DrawingErrors.Bad();
            o.Each(text => Fit(text, way));
        });
        t.Property("NoTextRotation As MsoTriState", o => o.Tri(text => Flagged(text, "upright")), (o, value) => o.Say("upright", o.IsArranged ? throw DrawingErrors.Bad() : LookPart.Flag(value) ? "1" : null));
        t.Property("WarpFormat As MsoWarpFormat", o => o.Choice(text => Array.IndexOf(Warps, Warp(text)) + 1), (o, value) => o.Bend(value, Warps));
        t.Property("PathFormat As MsoPathFormat", o => o.Choice(text => Array.IndexOf(Paths, Warp(text)) + 1), (o, value) => o.Bend(value, Paths));
        t.Get("WordArtformat As MsoPresetTextEffect", _ => LookPart.MixedChoice);
        t.Let("WordArtformat As MsoPresetTextEffect", (_, _) => throw ExcelErrors.NotDone("the presets of WordArt"));
        t.Get("ThreeD As ThreeDFormat", o => new DepthObject(o, new LookPlaces(o.Book, _ => [.. o.Texts.Select(text => new FormatPlace(text.Book, () => text.Frame, () => text.Made.Element(A + "bodyPr") ?? Bodied(text.Made), text.Change, Dml.BodyOrder))])));
        t.Get("Column As TextColumn2", o => new TextColumn2Object(o, o.Book, () => o.Texts));
        t.Get("Ruler As Ruler2", o => new Ruler2Object(o));
        t.Inherits(Shared);
    });

    static XElement Bodied(XElement body)
    {
        var frame = new XElement(A + "bodyPr");
        body.AddFirst(frame);
        return frame;
    }

    static string? Warp(DrawingText text) => (string?)text.Frame?.Element(A + "prstTxWarp")?.Attribute("prst");

    /// <summary>Bends the letters; a number no way has bends them back (measured).</summary>
    void Bend(VbaValue value, string[] ways)
    {
        var number = value.ToInt32();
        Each(text => text.AlterFrame(frame =>
        {
            frame.Elements(A + "prstTxWarp").Remove();
            if (number >= 1 && number <= ways.Length)
                Dml.Put(frame, new XElement(A + "prstTxWarp", new XAttribute("prst", ways[number - 1]), new XElement(A + "avLst")), Dml.BodyOrder);
        }));
    }

    public override VbaType Type => Described;
}

/// <summary>TextColumn2: the columns a text stands in.</summary>
sealed class TextColumn2Object(VbaObject owner, Workbook book, Func<IReadOnlyList<DrawingText>> texts) : FramePart(owner, book, texts)
{
    public static readonly VbaType Described = VbaType.Of<TextColumn2Object>("TextColumn2", t =>
    {
        // A text that does not wrap stands in one column (measured).
        t.Property("Number As Long", o => o.Choice(text => Said(text, "wrap") == "none" ? 1 : (int)Dml.Number(text.Frame, "numCol", 1)), (o, value) =>
        {
            var number = value.ToInt32() is >= 1 and <= 16 and var given && !o.IsArranged ? given : throw DrawingErrors.Bad();
            o.Say("numCol", number == 1 ? null : Dml.Text(number));
        });
        t.Property("Spacing As Single", o => o.Told(text => (float)(Dml.Number(text.Frame, "spcCol", 0) / 12700), LookPart.MixedNumber), (o, value) =>
        {
            var points = value.ToDouble() is >= 0 and <= 1584 and var given ? given : throw DrawingErrors.Bad();
            if (!o.IsArranged)
                o.Say("spcCol", Dml.Text(points * 12700));
        });
        t.Property("TextDirection As MsoTextDirection", o => o.Choice(text => Flagged(text, "rtlCol") ? 2 : 1), (o, value) => o.Say("rtlCol", value.ToInt32() switch { 1 => "0", 2 => "1", _ => throw DrawingErrors.Bad() }));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>Ruler2: the tab stops and levels of a whole text.</summary>
sealed class Ruler2Object(TextFrame2Object frame) : BookPart(frame.Book)
{
    public static readonly VbaType Described = VbaType.Of<Ruler2Object>("Ruler2", t =>
    {
        t.Get("Levels As RulerLevels2", o => new RulerLevels2Object(o));
        t.Get("TabStops As TabStops2", o => new TabStops2Object(o, o.Book, () => [.. o.Frame.Texts.SelectMany(text => text.Paragraphs(0, text.Length).Select(p => new ParagraphPlace(text, p)))]));
        t.Inherits(Shared);
    });

    public TextFrame2Object Frame => frame;

    public override VbaType Type => Described;

    public override VbaObject? Parent => frame;
}

/// <summary>RulerLevels2: the nine levels of an outline.</summary>
sealed class RulerLevels2Object(Ruler2Object ruler) : BookPart(ruler.Book)
{
    public static readonly VbaType Described = VbaType.Of<RulerLevels2Object>("RulerLevels2", t =>
    {
        t.Get("Count As Long", _ => 9);
        t.Method("Item(Index) As RulerLevel2", (o, a) => ArgumentReading.Place(a[0], 9) is >= 0 and var at ? new RulerLevel2Object(o, at) : throw DrawingErrors.Bad());
        t.Default("Item");
        t.Each(o => Enumerable.Range(0, 9).Select(i => (VbaValue)new RulerLevel2Object(o, i)));
        t.Inherits(Shared);
    });

    public Ruler2Object Ruler => ruler;

    public override VbaType Type => Described;

    public override VbaObject? Parent => ruler;
}

/// <summary>RulerLevel2: how far the paragraphs of a level lie in, where they do not say it themselves.</summary>
sealed class RulerLevel2Object(RulerLevels2Object levels, int level) : BookPart(levels.Book)
{
    static readonly XNamespace A = Dml.A;

    public static readonly VbaType Described = VbaType.Of<RulerLevel2Object>("RulerLevel2", t =>
    {
        t.Property("FirstMargin As Single", o => (float)((o.Read("marL") ?? o.Usual) + (o.Read("indent") ?? 0)), (o, value) => o.Write("indent", value.ToDouble() - (o.Read("marL") ?? o.Usual)));
        t.Property("LeftMargin As Single", o => (float)(o.Read("marL") ?? o.Usual), (o, value) => o.Write("marL", value.ToDouble()));
        t.Inherits(Shared);
    });

    double Usual => level * 36;

    XName Name => A + $"lvl{level + 1}pPr";

    double? Read(string name) => levels.Ruler.Frame.Texts is [var text, ..] ? Dml.Number(text.Body?.Element(A + "lstStyle")?.Element(Name), name) / 12700 : null;

    void Write(string name, double points)
    {
        foreach (var text in levels.Ruler.Frame.Texts)
        {
            text.Change(() =>
            {
                var styles = text.Made.Element(A + "lstStyle");
                if (styles == null)
                {
                    styles = new XElement(A + "lstStyle");
                    if (text.Made.Element(A + "bodyPr") is { } frame)
                        frame.AddAfterSelf(styles);
                    else
                        text.Made.AddFirst(styles);
                }
                var one = styles.Element(Name);
                if (one == null)
                {
                    one = new XElement(Name);
                    // Before those of the levels behind it.
                    if (styles.Elements().FirstOrDefault(e => string.CompareOrdinal(e.Name.LocalName, Name.LocalName) > 0 && e.Name.LocalName.StartsWith("lvl", StringComparison.Ordinal)) is { } behind)
                        behind.AddBeforeSelf(one);
                    else
                        styles.Add(one);
                }
                one.SetAttributeValue(name, Dml.Text(points * 12700));
            });
        }
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => levels;
}

/// <summary>TextFrame: the text of a shape as Excel has had it since its first versions.</summary>
sealed partial class TextFrameObject(VbaObject owner, Workbook book, Func<IReadOnlyList<DrawingText>> texts) : FramePart(owner, book, texts)
{
    static readonly (string Name, int Number)[] Across = [("l", -4131), ("ctr", -4108), ("r", -4152), ("just", -4130), ("dist", -4117)], Down = [("t", -4160), ("ctr", -4108), ("b", -4107)];
    static readonly string[] Overflows = ["overflow", "clip", "ellipsis"];

    public static readonly VbaType Described = VbaType.Of<TextFrameObject>("TextFrame", t =>
    {
        DescribeFrame(t);
        t.Property("HorizontalAlignment As XlHAlign", o => o.Choice(text => Array.Find(Across, w => w.Name == ((string?)text.Paragraphs(0, 0).FirstOrDefault()?.Element(A + "pPr")?.Attribute("algn") ?? "l")) is { Name: not null } way ? way.Number : -4131), (o, value) =>
        {
            var number = value.ToInt32() == 1 ? -4131 : value.ToInt32();
            var way = Array.Find(Across, w => w.Number == number).Name ?? throw ExcelErrors.CannotSet("HorizontalAlignment", "TextFrame");
            o.Each(text => text.Change(() =>
            {
                foreach (var paragraph in text.Made.Elements(A + "p"))
                    DrawingText.MadeParagraph(paragraph).SetAttributeValue("algn", way);
            }));
        });
        // Lines spread over the height are none a shape has: that is passed over (measured).
        t.Property("VerticalAlignment As XlVAlign", o => o.Choice(text => Array.Find(Down, w => w.Name == (Said(text, "anchor") ?? "t")) is { Name: not null } way ? way.Number : -4160), (o, value) =>
        {
            if (Array.Find(Down, w => w.Number == value.ToInt32()).Name is { } way)
                o.Say("anchor", way);
            else if (value.ToInt32() is not (-4130 or -4117))
                throw ExcelErrors.CannotSet("VerticalAlignment", "TextFrame");
        });
        // A shape without a text cannot be as large as it (measured).
        t.Property("AutoSize As Boolean", o => o.Texts is [{ Length: > 0 } text, ..] ? Fits(text) == 1 : throw ExcelErrors.Failed(), (o, value) =>
        {
            var on = value.ToBoolean();
            if (o.Texts.Any(text => text.Length == 0))
                throw ExcelErrors.Failed();
            o.Each(text => Fit(text, on ? 1 : 0));
        });
        t.Property("AutoMargins As Boolean", _ => throw ExcelErrors.Failed(), (_, _) => throw ExcelErrors.Failed());
        t.Property("ReadingOrder As Long", o => o.Choice(text => (string?)text.Paragraphs(0, 0).FirstOrDefault()?.Element(A + "pPr")?.Attribute("rtl") switch { null => LookPart.MixedChoice, "1" or "true" => -5004, _ => -5003 }), (o, value) =>
        {
            var way = value.ToInt32() switch { -5004 => "1", -5003 => "0", -5002 => null, _ => throw ExcelErrors.CannotSet("ReadingOrder", "TextFrame") };
            o.Each(text => text.Change(() =>
            {
                foreach (var paragraph in text.Made.Elements(A + "p"))
                    DrawingText.MadeParagraph(paragraph).SetAttributeValue("rtl", way);
            }));
        });
        foreach (var (name, attribute, count) in new[] { ("VerticalOverflow As XlOartVerticalOverflow", "vertOverflow", 3), ("HorizontalOverflow As XlOartHorizontalOverflow", "horzOverflow", 2) })
        {
            t.Property(name, o => o.Choice(text => Math.Max(0, Array.IndexOf(Overflows, Said(text, attribute) ?? "overflow"))), (o, value) =>
            {
                var way = Overflows[value.ToInt32() is >= 0 and var number && number < count ? number : throw DrawingErrors.Bad()];
                o.Say(attribute, way);
            });
        }
        DescribeCharacters(t);
        t.Inherits(Shared);
    });

    static partial void DescribeCharacters(VbaTypeBuilder<TextFrameObject> t);

    /// <summary>That of a shape that shows a point of a diagram, and that of a diagram and of one of its GroupItems: they have margins and a way the text runs, all else is not to be had (measured).</summary>
    public static readonly VbaType OfPoint = Arranged(ExcelErrors.NoSuchMember, ExcelErrors.NoSuchMember), OfDiagram = Arranged(() => ExcelErrors.Failed(), DrawingErrors.Failed);

    static VbaType Arranged(Func<VbaException> lacks, Func<VbaException> flows) => VbaType.Of<TextFrameObject>("TextFrame", t =>
    {
        DescribeFrame(t);
        t.Fails("AutoMargins, AutoSize, ReadingOrder, HorizontalAlignment, VerticalAlignment, Characters", lacks);
        t.Fails("HorizontalOverflow, VerticalOverflow", flows);
        t.Inherits(Shared);
    });

    /// <summary>What it has, where that is not what the text of a shape on a sheet has.</summary>
    public VbaType? Kind { get; init; }

    public override VbaType Type => Kind ?? Described;
}
