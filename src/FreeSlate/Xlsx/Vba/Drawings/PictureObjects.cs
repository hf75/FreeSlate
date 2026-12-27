using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The colors of a picture as PictureFormat has them, of one on a sheet or one that fills a piece of a chart.</summary>
abstract class PictureColoring(Workbook book) : BookPart(book)
{
    static readonly XNamespace A = Dml.A;

    protected static void DescribeColors<T>(VbaTypeBuilder<T> t) where T : PictureColoring
    {
        // Half is the picture as it is; files say how far it is from there, to both sides.
        foreach (var (name, attribute) in new[] { ("Brightness", "bright"), ("Contrast", "contrast") })
        {
            t.Property(name + " As Single", o => (float)o.Lit(attribute), (o, value) => o.Light(attribute, value.ToDouble()));
            t.Method($"Increment{name}(Increment As Single)", (o, a) => o.Light(attribute, Math.Clamp(o.Lit(attribute) + a[0].ToDouble(), 0, 1)));
        }
        t.Property("ColorType As MsoPictureColorType", o => o.ColorType, (o, value) => o.SetColorType(value.ToInt32()));
        t.Property("TransparencyColor As Long", o => o.Clear is { } clear && Dml.Color(clear.Element(A + "clrFrom")) is { } color ? o.Colored(color) : LookPart.MixedColor, (o, value) =>
        {
            var color = value.ToInt32() is >= 0 and <= 0xFFFFFF and var number ? number : throw DrawingErrors.Bad();
            var hex = $"{color & 0xFF:X2}{color >> 8 & 0xFF:X2}{color >> 16:X2}";
            XElement Said() => new(A + "srgbClr", new XAttribute("val", hex));
            var clear = Said();
            clear.Add(new XElement(A + "alpha", new XAttribute("val", "0")));
            o.Effect("clrChange", new XElement(A + "clrChange", new XElement(A + "clrFrom", Said()), new XElement(A + "clrTo", clear)));
        });
        t.Property("TransparentBackground As MsoTriState", o => o.Clear != null || o.ClearAtFirst && !o.wasCleared ? -1 : 0, (o, value) =>
        {
            o.wasCleared = !LookPart.Flag(value);
            if (o.wasCleared)
                o.Effect("clrChange", null);
        });
    }

    bool wasCleared;

    /// <summary>Whether its ground counts as clear before anybody says so (measured of pictures on sheets).</summary>
    protected virtual bool ClearAtFirst => true;

    /// <summary>The picture in its file, null where the file has none.</summary>
    protected abstract XElement? Blip { get; }

    protected abstract void Alter(Action<XElement> change);

    /// <summary>Makes several changes one.</summary>
    protected abstract void Together(Action change);

    XElement? Clear => Blip?.Element(A + "clrChange");

    int Colored(XElement color) => DrawingColors.Value(Book.DrawingColors, color);

    /// <summary>Changes one of what is done to the picture's colors; these stand before the picture's extensions, in the order they were given.</summary>
    void Effect(string name, XElement? effect) => Alter(blip =>
    {
        blip.Elements(A + name).Remove();
        if (effect == null)
            return;
        if (blip.Element(A + "extLst") is { } extensions)
            extensions.AddBeforeSelf(effect);
        else
            blip.Add(effect);
    });

    double Lit(string attribute) => 0.5 + Dml.Number(Blip?.Element(A + "lum"), attribute, 0) / 200000;

    void Light(string attribute, double value)
    {
        if (value is not (>= 0 and <= 1))
            throw DrawingErrors.Bad();
        var light = Blip?.Element(A + "lum") is { } there ? new XElement(there) : new XElement(A + "lum");
        light.SetAttributeValue(attribute, Math.Abs(value - 0.5) < 1e-9 ? null : Dml.Text((value - 0.5) * 200000));
        Effect("lum", light.HasAttributes ? light : null);
    }

    int ColorType
    {
        get
        {
            var blip = Blip;
            return blip?.Element(A + "grayscl") != null ? 2 : blip?.Element(A + "biLevel") != null ? 3 : blip?.Element(A + "lum") is { } light && (string?)light.Attribute("bright") == "70000" && (string?)light.Attribute("contrast") == "-70000" ? 4 : 1;
        }
    }

    void SetColorType(int type)
    {
        if (type is < 1 or > 4)
            throw DrawingErrors.Bad();
        Together(() =>
        {
            Effect("grayscl", type == 2 ? new XElement(A + "grayscl") : null);
            Effect("biLevel", type == 3 ? new XElement(A + "biLevel", new XAttribute("thresh", "50000")) : null);
            Effect("lum", type == 4 ? new XElement(A + "lum", new XAttribute("bright", "70000"), new XAttribute("contrast", "-70000")) : null);
        });
    }

}

/// <summary>PictureFormat: how a picture is colored and cut off.</summary>
sealed class PictureFormatObject(ShapeSet shapes) : PictureColoring(shapes.Book)
{
    static readonly XNamespace A = Dml.A;

    public static readonly VbaType Described = VbaType.Of<PictureFormatObject>("PictureFormat", t =>
    {
        DescribeColors(t);
        foreach (var (name, side) in new[] { ("CropLeft", 0), ("CropTop", 1), ("CropRight", 2), ("CropBottom", 3) })
            t.Property(name + " As Single", o => (float)o.Cut(side), (o, value) => o.Crop(side, value.ToDouble()));
        t.Get("Crop As Crop", o => new CropObject(o));
        t.Inherits(Shared);
    });

    /// <summary>The picture; what is none has no such parts (measured: -2147024809 for a rectangle's).</summary>
    public SheetDrawing Drawing => shapes.Drawings is [{ Kind: DrawingKind.Picture } picture, ..] ? picture : throw DrawingErrors.Bad();

    static XElement? Pictured(XElement markup) => markup.Elements().FirstOrDefault(b => b.Name.LocalName == "blipFill")?.Element(A + "blip");

    protected override XElement? Blip => Pictured(Drawing.Markup);

    protected override void Alter(Action<XElement> change) => Drawing.Edit(e =>
    {
        if (Pictured(e) is { } blip)
            change(blip);
    });

    protected override void Together(Action change) => Drawing.Together(change);

    // ---- Cutting off: in points of the picture's own size (measured: a picture drawn twice as large loses twice as much of the sheet)

    (double Width, double Height) Own => ShapeObject.OriginalSize(Drawing) is { } size ? size : (Drawing.Width, Drawing.Height);

    double[] Parts => Drawing.Crop is var crop ? [crop.Left, crop.Top, crop.Right, crop.Bottom] : [];

    double Cut(int side) => Parts[side] * (side % 2 == 0 ? Own.Width : Own.Height);

    void Crop(int side, double points)
    {
        var drawing = Drawing;
        var across = side % 2 == 0;
        var own = across ? Own.Width : Own.Height;
        var parts = Parts;
        var seen = 1 - parts[side % 2] - parts[side % 2 + 2];
        var part = points / own;
        if (!double.IsFinite(part) || part + parts[(side + 2) % 4] >= 1 || Math.Abs(part) > 100 || seen <= 0)
            throw DrawingErrors.Bad();
        // The whole picture stays where it is and as large as it is: the frame around it moves.
        var whole = (across ? drawing.Width : drawing.Height) / seen;
        var moved = (part - parts[side]) * whole;
        parts[side] = part;
        var (left, top, width, height) = (drawing.Left, drawing.Top, drawing.Width, drawing.Height);
        drawing.Together(() =>
        {
            drawing.Crop = (parts[0], parts[1], parts[2], parts[3]);
            drawing.Place(Math.Max(0, side == 0 ? left + moved : left), Math.Max(0, side == 1 ? top + moved : top), across ? width - moved : width, across ? height : height - moved);
        });
    }

    /// <summary>Where the whole picture lies on the sheet, whatever of it is seen.</summary>
    public (double Left, double Top, double Width, double Height) Whole
    {
        get
        {
            var (drawing, parts) = (Drawing, Parts);
            var (width, height) = (drawing.Width / (1 - parts[0] - parts[2]), drawing.Height / (1 - parts[1] - parts[3]));
            return (drawing.Left - parts[0] * width, drawing.Top - parts[1] * height, width, height);
        }
    }

    /// <summary>Lays the frame and the whole picture somewhere.</summary>
    public void Lay((double Left, double Top, double Width, double Height) frame, (double Left, double Top, double Width, double Height) whole)
    {
        if (whole.Width <= 0 || whole.Height <= 0 || frame.Width <= 0 || frame.Height <= 0)
            throw DrawingErrors.Bad();
        var drawing = Drawing;
        drawing.Together(() =>
        {
            drawing.Crop = ((frame.Left - whole.Left) / whole.Width, (frame.Top - whole.Top) / whole.Height, (whole.Left + whole.Width - frame.Left - frame.Width) / whole.Width, (whole.Top + whole.Height - frame.Top - frame.Height) / whole.Height);
            drawing.Place(Math.Max(0, frame.Left), Math.Max(0, frame.Top), frame.Width, frame.Height);
        });
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => shapes;
}

/// <summary>Crop: the frame of a picture and the picture behind it, whose middle is told by how far it lies from the frame's.</summary>
sealed class CropObject(PictureFormatObject picture) : BookPart(picture.Book)
{
    public static readonly VbaType Described = VbaType.Of<CropObject>("Crop", t =>
    {
        t.Property("PictureOffsetX As Single", o => (float)(o.Whole.Left + o.Whole.Width / 2 - o.Frame.Left - o.Frame.Width / 2), (o, value) =>
            o.Lay(o.Frame, o.Whole with { Left = o.Frame.Left + o.Frame.Width / 2 + value.ToDouble() - o.Whole.Width / 2 }));
        t.Property("PictureOffsetY As Single", o => (float)(o.Whole.Top + o.Whole.Height / 2 - o.Frame.Top - o.Frame.Height / 2), (o, value) =>
            o.Lay(o.Frame, o.Whole with { Top = o.Frame.Top + o.Frame.Height / 2 + value.ToDouble() - o.Whole.Height / 2 }));
        t.Property("PictureWidth As Single", o => (float)o.Whole.Width, (o, value) => o.Lay(o.Frame, o.Whole with { Width = value.ToDouble(), Left = o.Whole.Left + (o.Whole.Width - value.ToDouble()) / 2 }));
        t.Property("PictureHeight As Single", o => (float)o.Whole.Height, (o, value) => o.Lay(o.Frame, o.Whole with { Height = value.ToDouble(), Top = o.Whole.Top + (o.Whole.Height - value.ToDouble()) / 2 }));
        t.Property("ShapeLeft As Single", o => (float)o.Frame.Left, (o, value) => o.Lay(o.Frame with { Left = value.ToDouble() }, o.Whole));
        t.Property("ShapeTop As Single", o => (float)o.Frame.Top, (o, value) => o.Lay(o.Frame with { Top = value.ToDouble() }, o.Whole));
        t.Property("ShapeWidth As Single", o => (float)o.Frame.Width, (o, value) => o.Lay(o.Frame with { Width = value.ToDouble() }, o.Whole));
        t.Property("ShapeHeight As Single", o => (float)o.Frame.Height, (o, value) => o.Lay(o.Frame with { Height = value.ToDouble() }, o.Whole));
        t.Default("PictureOffsetX");
        t.Inherits(Shared);
    });

    (double Left, double Top, double Width, double Height) Whole => picture.Whole;

    (double Left, double Top, double Width, double Height) Frame => (picture.Drawing.Left, picture.Drawing.Top, picture.Drawing.Width, picture.Drawing.Height);

    void Lay((double, double, double, double) frame, (double, double, double, double) whole) => picture.Lay(frame, whole);

    public override VbaType Type => Described;

    public override VbaObject? Parent => picture;
}

/// <summary>CalloutFormat: the line of a callout.</summary>
sealed class CalloutObject(ShapeSet shapes) : SheetPart(shapes.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<CalloutObject>("CalloutFormat", t =>
    {
        t.Property("Type As MsoCalloutType", o => o.Lines == 1 ? 1 : o.Lines + 1, (o, value) => o.Become(value.ToInt32() switch { 1 or 2 => 1, 3 => 2, 4 => 3, _ => throw DrawingErrors.Bad() }, o.Accent, o.Border));
        t.Property("Accent As MsoTriState", o => o.Accent ? -1 : 0, (o, value) => o.Become(o.Lines, LookPart.Flag(value), o.Border));
        t.Property("Border As MsoTriState", o => o.Border ? -1 : 0, (o, value) => o.Become(o.Lines, o.Accent, LookPart.Flag(value)));
        // What is measured of new callouts: the line stands at any angle and neither follows the text nor has a length of its own.
        t.Get("Angle As MsoCalloutAngleType", o => o.Lines == 3 ? 2 : 3);
        t.Get("AutoAttach As MsoTriState", _ => 0);
        t.Get("AutoLength As MsoTriState", _ => 0);
        t.Get("DropType As MsoCalloutDropType", _ => 1);
        t.Property("Gap As Single", o => (float)(-o.Drawing.Adjustments[1] * o.Drawing.Width), (o, value) => o.Adjust(1, -value.ToDouble() / o.Drawing.Width));
        t.Get("Drop As Single", o => (float)(o.Drawing.Adjustments[0] * o.Drawing.Height));
        t.Method("CustomDrop(Drop As Single)", (o, a) => o.Adjust(0, a[0].ToDouble() / o.Drawing.Height));
        t.Method("PresetDrop(DropType As MsoCalloutDropType)", (o, a) => o.Adjust(0, a[0].ToInt32() switch { 2 => 0, 3 => 0.5, 4 => 1, _ => throw DrawingErrors.Bad() }));
        t.Get("Length As Single", o =>
        {
            var (drawing, numbers) = (o.Drawing, o.Drawing.Adjustments);
            return (float)Math.Sqrt(Math.Pow((numbers[3] - numbers[1]) * drawing.Width, 2) + Math.Pow((numbers[2] - numbers[0]) * drawing.Height, 2));
        });
        t.Let("Angle As MsoCalloutAngleType", (_, _) => { });
        t.Let("AutoAttach As MsoTriState", (_, _) => { });
        t.Method("AutomaticLength", _ => { });
        t.Method("CustomLength(Length As Single)", (_, _) => { });
        t.Harmless("Angle, AutoAttach, AutomaticLength, CustomLength");
        t.Inherits(Shared);
    });

    /// <summary>The callout; what is none has no such parts (measured: -2147024809 for a rectangle's).</summary>
    SheetDrawing Drawing => shapes.Drawings is [{ } first, ..] && first.Preset is { } preset && preset.Contains("allout", StringComparison.Ordinal) && char.IsAsciiDigit(preset[^1]) ? first : throw DrawingErrors.Bad();

    /// <summary>How many pieces its line has.</summary>
    int Lines => Drawing.Preset![^1] - '0';

    bool Accent => Drawing.Preset!.StartsWith("accent", StringComparison.Ordinal);

    bool Border => Drawing.Preset!.Contains("order", StringComparison.Ordinal);

    void Become(int lines, bool accent, bool border) => ShapeObject.Reshape(Drawing, (accent, border) switch { (true, true) => "accentBorderCallout", (true, false) => "accentCallout", (false, true) => "borderCallout", _ => "callout" } + (char)('0' + lines));

    void Adjust(int place, double value)
    {
        if (!double.IsFinite(value) || Math.Abs(value) > 1000)
            throw DrawingErrors.Bad();
        Drawing.Adjust(place, value);
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => shapes;
}

/// <summary>TextEffectFormat: a text as WordArt.</summary>
sealed class TextEffectObject(VbaObject owner, Func<IReadOnlyList<DrawingText>> texts) : BookPart(((BookPart)owner).Book)
{
    /// <summary>The ways letters are bent by their numbers for macros (MsoPresetTextEffectShape), from 1 on; the first is none.</summary>
    static readonly string[] Bent =
    [
        "textPlain", "textStop", "textTriangle", "textTriangleInverted", "textChevron", "textChevronInverted", "textRingInside", "textRingOutside", "textArchUp", "textArchDown", "textCircle", "textButton",
        "textArchUpPour", "textArchDownPour", "textCirclePour", "textButtonPour", "textCurveUp", "textCurveDown", "textCanUp", "textCanDown", "textWave1", "textWave2", "textDoubleWave1", "textWave4", "textInflate",
        "textDeflate", "textInflateBottom", "textDeflateBottom", "textInflateTop", "textDeflateTop", "textDeflateInflate", "textDeflateInflateDeflate", "textFadeRight", "textFadeLeft", "textFadeUp", "textFadeDown",
        "textSlantUp", "textSlantDown", "textCascadeUp", "textCascadeDown",
    ];

    public static readonly VbaType Described = VbaType.Of<TextEffectObject>("TextEffectFormat", t =>
    {
        t.Property("Text As String", o => o.All.Call("Text"), (o, value) => o.All.Let("Text", value));
        foreach (var (signature, name) in new[] { ("FontName As String", "Name"), ("FontSize As Single", "Size"), ("FontBold As MsoTriState", "Bold"), ("FontItalic As MsoTriState", "Italic") })
            t.Property(signature, o => o.Letters.Call(name), (o, value) => o.Letters.Let(name, value));
        t.Property("Alignment As MsoTextEffectAlignment", o => o.Paragraphs.Call("Alignment").ToInt32() is >= 1 and <= 3 and var way ? way : 1, (o, value) =>
            o.Paragraphs.Let("Alignment", value.ToInt32() is >= 1 and <= 6 and var way ? Math.Min(way, 4) : throw DrawingErrors.Bad()));
        t.Property("PresetShape As MsoPresetTextEffectShape", o => Array.IndexOf(Bent, o.Warp) is >= 0 and var at ? at + 1 : throw DrawingErrors.Bad(), (o, value) =>
        {
            var warp = value.ToInt32() is >= 1 and var number && number <= Bent.Length ? Bent[number - 1] : throw DrawingErrors.Bad();
            foreach (var text in o.Texts)
            {
                text.AlterFrame(frame =>
                {
                    frame.Elements(Dml.A + "prstTxWarp").Remove();
                    Dml.Put(frame, new XElement(Dml.A + "prstTxWarp", new XAttribute("prst", warp), new XElement(Dml.A + "avLst")), Dml.BodyOrder);
                });
            }
        });
        // How far the letters stand from each other: 1 as they are, and a thousand points more for each one above (measured, though it cannot be meant so).
        t.Property("Tracking As Single", o => (float)(1 + o.Letters.Call("Spacing").ToDouble() / 1000), (o, value) => o.Letters.Let("Spacing", (float)((value.ToDouble() - 1) * 1000)));
        t.Get("PresetTextEffect As MsoPresetTextEffect", _ => LookPart.MixedChoice);
        t.Let("PresetTextEffect As MsoPresetTextEffect", (_, _) => throw ExcelErrors.NotDone("the presets of WordArt"));
        t.Get("KernedPairs As MsoTriState", _ => 0);
        t.Get("NormalizedHeight As MsoTriState", _ => 0);
        t.Get("RotatedChars As MsoTriState", _ => 0);
        t.Let("KernedPairs As MsoTriState", (_, _) => { });
        t.Let("NormalizedHeight As MsoTriState", (_, _) => { });
        t.Let("RotatedChars As MsoTriState", (_, _) => { });
        t.Harmless("KernedPairs, NormalizedHeight, RotatedChars");
        t.Method("ToggleVerticalText", o =>
        {
            foreach (var text in o.Texts)
                text.AlterFrame(frame => frame.SetAttributeValue("vert", (string?)frame.Attribute("vert") is "wordArtVert" ? null : "wordArtVert"));
        });
        t.Inherits(Shared);
    });

    IReadOnlyList<DrawingText> Texts => texts();

    TextRange2Object All => new(owner, Book, [.. texts().Select(text => new TextSpan(text))]);

    VbaObject Letters => All.Call("Font").AsObject!;

    VbaObject Paragraphs => All.Call("ParagraphFormat").AsObject!;

    string? Warp => texts() is [var first, ..] ? (string?)first.Frame?.Element(Dml.A + "prstTxWarp")?.Attribute("prst") : null;

    public override VbaType Type => Described;

    public override VbaObject? Parent => owner;
}
