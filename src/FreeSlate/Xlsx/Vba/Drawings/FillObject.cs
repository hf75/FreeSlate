using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>FillFormat: how something is filled.</summary>
sealed class FillObject(VbaObject owner, LookPlaces places) : LookPart(owner, places)
{
    static readonly string[] Alignments = ["tl", "t", "tr", "l", "ctr", "r", "bl", "b", "br"];

    public static readonly VbaType Described = VbaType.Of<FillObject>("FillFormat", t =>
    {
        t.Property("Visible As MsoTriState", o => o.Tri(p => o.Places.FillOf(p) != null || Fill(p).Visible), (o, value) =>
        {
            var on = Flag(value);
            o.Each(p => Fill(p).Visible = on);
        });
        t.Get("Type As MsoFillType", o => o.Choice(p => o.Places.FillOf(p) != null ? MixedChoice : (int)Fill(p).Kind));
        t.Property("ForeColor As ColorFormat", o => o.Fore, (o, value) => o.Fore.Take(value));
        t.Property("BackColor As ColorFormat", o => o.Back, (o, value) => o.Back.Take(value));
        t.Set("ForeColor As ColorFormat", (o, value) => o.Fore.Take(value));
        t.Set("BackColor As ColorFormat", (o, value) => o.Back.Take(value));
        t.Property("Transparency As Single", o => o.Number(p => o.Places.FillOf(p) != null ? null : Fill(p).Transparency), (o, value) =>
        {
            var part = Within(value, 0, 1);
            o.Each(p => Fill(p).Transparency = part);
        });
        t.Method("Solid", o => o.Each(p => Fill(p).MakeSolid()));
        t.Method("Background", o => o.Each(p => Fill(p).Set(new XElement(Dml.A + "noFill"))));
        t.Hide("Background");

        // Patterns.
        t.Get("Pattern As MsoPatternType", o => o.Choice(p => Fill(p).Pattern is > 0 and var number ? number : MixedChoice));
        t.Method("Patterned(Pattern As MsoPatternType)", (o, a) =>
        {
            var name = FillFormat.PatternName(a[0].ToInt32()) ?? throw DrawingErrors.Bad();
            o.Each(p => Fill(p).MakePattern(name));
        });

        // Gradients.
        t.Get("GradientColorType As MsoGradientColorType", o => o.Choice(p => Fill(p) is { Kind: FillSort.Gradient } fill ? fill.Preset > 0 ? 3 : fill.Degree != null && fill.GradientStops.Count == 2 ? 1 : 2 : MixedChoice));
        t.Get("GradientStyle As MsoGradientStyle", o => o.Choice(p => Fill(p).Way?.Style ?? MixedChoice));
        t.Get("GradientVariant As Long", o => o.Choice(p => Fill(p).Way?.Variant ?? 0));
        t.Get("GradientDegree As Single", o => o.Number(p => Fill(p).Preset == 0 && Fill(p).Degree is { } degree ? degree : throw DrawingErrors.Denied()));
        t.Get("PresetGradientType As MsoPresetGradientType", o => o.Choice(p => Fill(p).Preset is > 0 and var number ? number : MixedChoice));
        t.Property("GradientAngle As Single", o => o.Number(p => Fill(p).Angle ?? throw DrawingErrors.Failed()), (o, value) =>
        {
            var angle = Within(value, 0, 360);
            o.Each(p =>
            {
                if (Fill(p).Angle == null)
                    throw DrawingErrors.Failed();
                Fill(p).Angle = angle;
            });
        });
        t.Method("OneColorGradient(Style As MsoGradientStyle, Variant As Long, Degree As Single)", (o, a) =>
        {
            var (style, variant) = Way(a);
            var degree = Within(a[2], 0, 1);
            o.Each(p =>
            {
                // The second color is the first, tinted towards white above a half and shaded towards black below (measured: 0.2 of red is AA0000, a shade of 40 percent).
                var second = Fill(p).Fore.Element is { } fore ? new XElement(fore) : DrawingColors.Rgb(0xFFFFFF);
                DrawingColors.SetTint(second, degree * 2 - 1);
                Fill(p).MakeGradient(style, variant, second);
            });
        });
        t.Method("TwoColorGradient(Style As MsoGradientStyle, Variant As Long)", (o, a) =>
        {
            var (style, variant) = Way(a);
            o.Each(p => Fill(p).MakeGradient(style, variant));
        });
        t.Method("PresetGradient(Style As MsoGradientStyle, Variant As Long, PresetGradientType As MsoPresetGradientType)", (o, a) =>
        {
            var (style, variant) = Way(a);
            var number = Whole(a[2], 1, FillFormat.PresetCount);
            o.Each(p => Fill(p).MakePreset(style, variant, number));
        });
        t.Get("GradientStops As GradientStops", o => o.Places.Find(false) is [var place, ..] ? new GradientStopsObject(o, place) : throw DrawingErrors.Bad());

        // Pictures and textures.
        t.Get("TextureType As MsoTextureType", _ => MixedChoice);
        t.Get("PresetTexture As MsoPresetTexture", _ => MixedChoice);
        t.Get("TextureName As String", _ => throw DrawingErrors.Denied());
        t.Property("TextureTile As MsoTriState", o => o.Tri(p => Tile(p) != null || (Picture(p) ?? throw DrawingErrors.Bad()) == null), (o, value) =>
        {
            var on = Flag(value);
            o.Each(p => Fill(p).Alter(fill =>
            {
                if (fill.Name.LocalName != "blipFill")
                    throw DrawingErrors.Bad();
                fill.Elements().Where(e => e.Name.LocalName is "tile" or "stretch").Remove();
                fill.Add(on ? new XElement(Dml.A + "tile", new XAttribute("tx", "0"), new XAttribute("ty", "0"), new XAttribute("sx", "100000"), new XAttribute("sy", "100000"), new XAttribute("flip", "none"), new XAttribute("algn", "tl"))
                    : new XElement(Dml.A + "stretch", new XElement(Dml.A + "fillRect")));
            }));
        });
        foreach (var (name, attribute, unit, usual) in new[] { ("TextureOffsetX", "tx", 12700.0, 0.0), ("TextureOffsetY", "ty", 12700, 0), ("TextureHorizontalScale", "sx", 100000, 100000), ("TextureVerticalScale", "sy", 100000, 100000) })
        {
            t.Property(name + " As Single", o => o.Number(p => Dml.Number(Tile(p) ?? throw DrawingErrors.Bad(), attribute, usual) / unit),
                (o, value) => { var number = value.ToDouble(); o.AlterTile(tile => tile.SetAttributeValue(attribute, Dml.Text(number * unit))); });
        }
        t.Property("TextureAlignment As MsoTextureAlignment", o => o.Choice(p => Math.Max(0, Array.IndexOf(Alignments, (string?)(Tile(p) ?? throw DrawingErrors.Bad()).Attribute("algn") ?? "tl"))),
            (o, value) => { var name = Alignments[Whole(value, 0, Alignments.Length - 1)]; o.AlterTile(tile => tile.SetAttributeValue("algn", name)); });
        t.Property("RotateWithObject As MsoTriState", o => o.Tri(p => Fill(p).Turns), (o, value) =>
        {
            var on = Flag(value);
            o.Each(p => Fill(p).Turns = on);
        });
        t.Method("UserPicture(PictureFile As String)", (o, a) => { o.Paint(ShapesObject.Read(o.Excel, a, a[0].ToText()), false); });
        t.Method("UserTextured(TextureFile As String)", (o, a) => { o.Paint(ShapesObject.Read(o.Excel, a, a[0].ToText()), true); });
        t.Refused("PresetTextured", "the pictures of Office's textures do not belong to this engine");
        t.Refused("PictureEffects", "effects on pictures are kept, but not changed");
        t.Inherits(Shared);
    });


    static FillFormat Fill(FormatPlace place) => new(place);

    /// <summary>Fills everything with a picture, stretched or side by side.</summary>
    public void Paint(byte[] picture, bool tiled) => Each(p => Fill(p).MakePicture(picture, tiled));

    static XElement? Picture(FormatPlace place) => Fill(place).Said is { Name.LocalName: "blipFill" } fill ? fill : null;

    static XElement? Tile(FormatPlace place) => Picture(place)?.Element(Dml.A + "tile");

    void AlterTile(Action<XElement> change) => Each(p => Fill(p).Alter(fill => change(fill.Element(Dml.A + "tile") ?? throw DrawingErrors.Bad())));

    static (int Style, int Variant) Way(VbaArguments a) => a[0].ToInt32() is var style and (>= 1 and <= 5 or 7) ? (style, Whole(a[1], 1, 4)) : throw DrawingErrors.Bad();

    ColorObject Fore => new(this, Places, p => Fill(p).Fore, automatic: p => Places.FillOf(p) is { } usual ? (true, usual.Fill) : (false, null));

    ColorObject Back => new(this, Places, p => Fill(p).Back);

    public override VbaType Type => Described;
}

/// <summary>GradientStops: where the colors of a gradient are.</summary>
sealed class GradientStopsObject(FillObject fill, FormatPlace place) : BookPart(place.Book)
{
    public static readonly VbaType Described = VbaType.Of<GradientStopsObject>("GradientStops", t =>
    {
        t.Collection("GradientStop", o => o.Stops.Count, (o, index) => ArgumentReading.Place(index, o.Stops.Count) is >= 0 and var at ? new GradientStopObject(o, at) : throw DrawingErrors.Bad());
        t.Method("Insert(RGB As Long, Position As Single, [Transparency As Single = 0], [Index As Long = -1], [Brightness As Single = 0])", (o, a) => o.Insert(a));
        t.Method("Insert2(RGB As Long, Position As Single, [Transparency As Single = 0], [Index As Long = -1], [Brightness As Single = 0])", (o, a) => o.Insert(a));
        t.Method("Delete([Index As Long = -1])", (o, a) =>
        {
            var at = a.Whole(0, -1);
            // A gradient keeps two stops (measured).
            if (o.Stops.Count <= 2 || at != -1 && (at < 1 || at > o.Stops.Count))
                throw DrawingErrors.Bad();
            o.Fill.RemoveStop(at == -1 ? o.Stops.Count - 1 : at - 1);
        });
        t.Inherits(Shared);
    });

    public FillFormat Fill => new(place);

    /// <summary>Every fill gives the object; of one that is no gradient whatever is asked of it is an error (measured).</summary>
    internal override void Reach(VbaTypeMember member)
    {
        if (Fill.Kind != FillSort.Gradient)
            throw DrawingErrors.Bad();
    }

    IReadOnlyList<XElement> Stops => Fill.GradientStops;

    void Insert(VbaArguments a)
    {
        var color = DrawingColors.Rgb(a[0].ToInt32() & 0xFFFFFF);
        var position = a[1].ToDouble();
        if (position is < 0 or > 1)
            throw DrawingErrors.Bad();
        DrawingColors.SetBrightness(color, a.Number(4, 0));
        DrawingColors.SetAlpha(color, 1 - a.Number(2, 0));
        Fill.Insert(color, position, a.Whole(3, -1));
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => fill;
}

/// <summary>GradientStop: a color of a gradient and its place.</summary>
sealed class GradientStopObject(GradientStopsObject stops, int index) : BookPart(stops.Book)
{
    public static readonly VbaType Described = VbaType.Of<GradientStopObject>("GradientStop", t =>
    {
        t.Get("Color As ColorFormat", o => new ColorObject(o, new LookPlaces(o.Fill.Place), _ => o.Fill.StopColor(o.Index)));
        t.Property("Position As Single", o => (float)(Dml.Number(o.Stop, "pos", 0) / 100000), (o, value) =>
        {
            var position = value.ToDouble() is var number and >= 0 and <= 1 ? number : throw DrawingErrors.Bad();
            o.Fill.AlterStop(o.Index, stop => stop.SetAttributeValue("pos", Dml.Text(position * 100000)));
        });
        t.Property("Transparency As Single", o => (float)(1 - DrawingColors.Alpha(Dml.Color(o.Stop))), (o, value) =>
        {
            var part = value.ToDouble() is var number and >= 0 and <= 1 ? number : throw DrawingErrors.Bad();
            o.Fill.AlterStop(o.Index, stop =>
            {
                if (Dml.Color(stop) is { } color)
                    DrawingColors.SetAlpha(color, 1 - part);
            });
        });
        t.Inherits(Shared);
    });

    FillFormat Fill => stops.Fill;

    int Index => index;

    XElement Stop => Fill.GradientStops.ElementAtOrDefault(index) ?? throw DrawingErrors.Bad();

    public override VbaType Type => Described;

    public override VbaObject? Parent => stops;
}
