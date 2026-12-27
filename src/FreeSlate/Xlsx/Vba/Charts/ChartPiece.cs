using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A piece of a chart: its area, a title, an axis, a series. Each can be selected, and its chart is the active one then.</summary>
abstract partial class ChartPiece(ChartObject chart) : SheetPart(chart.Sheet), IDrawn
{
    /// <summary>The object of the chart it belongs to.</summary>
    public ChartObject Holder => chart;

    public Chart Chart => chart.Chart;

    public IReadOnlyList<SheetDrawing> Drawings => chart.Drawings;

    public override VbaObject? Parent => chart;

    /// <summary>The number of the piece and the two that say which one of its kind it is, as Select tells them (measured); null for what cannot be selected.</summary>
    internal virtual (int Element, int First, int Second)? Picked => null;

    /// <summary>What it is called; Excel's words for the pieces, those of the language macros are written in.</summary>
    protected virtual string Named => Type.Name;

    /// <summary>The looks that say its fill; none where it has none.</summary>
    protected virtual IReadOnlyList<ShapeLook> Fills => [];

    /// <summary>The looks of the signs at the points of a line: they take the fill and the line that are given to it, but tell theirs by themselves (measured).</summary>
    protected virtual IReadOnlyList<ShapeLook> Signs => [];

    /// <summary>The looks of what belongs to the piece and has one of its own, as single labels among those of a series: what is given to all is given to them, too, but the piece tells its own (measured).</summary>
    protected virtual IReadOnlyList<ShapeLook> Single => [];

    protected virtual IReadOnlyList<DrawingText> SingleTexts => [];

    /// <summary>Where the look is said that it has where it says nothing itself.</summary>
    protected virtual FormatPlace? Beneath => null;

    /// <summary>The texts whose letters are its own.</summary>
    protected virtual IReadOnlyList<DrawingText> Texts => [];

    /// <summary>The fill and the line it has where nothing is said of them.</summary>
    protected virtual XElement? UsualFill => null;

    protected virtual XElement? UsualLine => null;

    /// <summary>A color of the theme as a fill.</summary>
    protected static XElement Themed(string color) => new(Dml.A + "solidFill", new XElement(Dml.A + "schemeClr", new XAttribute("val", color)));

    protected static XElement ThemedLine(string color) => new(Dml.A + "ln", Themed(color));

    /// <summary>What Excel tells of the piece where nobody gave it a fill or a line.</summary>
    protected virtual AutomaticLook Automatic => default;

    internal AutomaticLook Untold => Automatic;

    /// <summary>The number of a color of the theme, with a tint in thousandths of a percent.</summary>
    protected int ColorOf(string name, int tint = 0) =>
        DrawingColors.Value(Book.DrawingColors, new XElement(Dml.A + "schemeClr", new XAttribute("val", name), tint > 0 ? new XElement(Dml.A + "tint", new XAttribute("val", tint)) : null));

    /// <summary>The style of the chart as one of the 48 of 2007; charts of today paint their pieces themselves.</summary>
    int OldStyle => Chart.StyleNumber is >= 1 and <= 48 and var number ? number : 2;

    /// <summary>The color the chart's style gives what is the index-th of so many, by the rules it is drawn with.</summary>
    protected XElement StyleColor(int index, int count) => Pptx.Charts.ChartRenderer.StyleColor(OldStyle, index, count);

    /// <summary>The number of that color as macros are told it: where the style shades it, that of the shade's beginning (measured: vbaexcel3/12, Styles).</summary>
    protected int Tone(int index, int count)
    {
        var (colors, color) = (Book.DrawingColors, StyleColor(index, count));
        if ((OldStyle - 1) / 8 is 2 or 3 or 5 && colors.Theme.FillStyle(3)?.Element(Dml.A + "gsLst")?.Elements(Dml.A + "gs").FirstOrDefault()?.Elements().FirstOrDefault() is { } begin)
            return DrawingColors.Value(colors.WithPlaceholder(colors.Resolve(color)), new XElement(begin));
        return DrawingColors.Value(colors, color);
    }

    /// <summary>Whether the chart's style stands on black.</summary>
    protected bool IsBlack => OldStyle > 40;

    /// <summary>The gray of the axes and of the frame.</summary>
    protected int Gray => ColorOf("tx1", 75000);

    /// <summary>What a piece is called in the language of the workbook's program: the words Excel's macros knew already before VBA (SELECT("Plot")). The German ones are measured.</summary>
    protected string In(string english, string german) => Book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? german : english;

    public LookPlaces FillPlaces => new(Book, changes => [.. (changes ? [.. Fills, .. Signs, .. Single] : Fills).Select(l => l.PlaceIn(Book, () => UsualFill, () => UsualLine))]) { Automatic = () => Automatic, Beneath = Beneath };

    public LookPlaces LinePlaces => FillPlaces;

    /// <summary>Where Border tells and changes the line: not at the signs of a line (measured).</summary>
    LookPlaces EdgePlaces => new(Book, changes => [.. (changes ? [.. Fills, .. Single] : Fills).Select(l => l.PlaceIn(Book, () => UsualFill, () => UsualLine))]) { Automatic = () => Automatic, Beneath = Beneath };

    public LookPlaces LetterPlaces => new(Book, changes => [.. (changes ? [.. Texts, .. SingleTexts] : Texts).SelectMany(t => t.Places(0, t.Length, changes))]);

    public IReadOnlyList<DrawingText> Words => Texts;

    /// <summary>What a type of pieces has of what all of them could have.</summary>
    [Flags]
    protected enum Has
    {
        Nothing = 0,
        Name = 1,
        Border = 2,
        Interior = 4,
        Font = 8,
        Shadow = 16,
        ClearFormats = 32,
        Delete = 64,
        /// <summary>SetProperty and GetProperty, which Excel has for settings to come.</summary>
        Properties = 128,
        Look = Name | Border | Interior,
    }

    /// <summary>Describes what the pieces have alike.</summary>
    protected static void DescribePiece<T>(VbaTypeBuilder<T> t, Has has) where T : ChartPiece
    {
        t.Get("Format As ChartFormat", o => new ChartFormatObject(o));
        t.Method("Select", async (o, _) =>
        {
            await o.Excel.SelectPieceAsync(o);
            return true;
        });
        if (has.HasFlag(Has.Name))
            t.Get("Name As String", o => o.Named);
        if (has.HasFlag(Has.Border))
            t.Get("Border As Border", o => new DrawnBorderObject(o, o.EdgePlaces, true));
        if (has.HasFlag(Has.Interior))
        {
            t.Get("Interior As Interior", o => new DrawnInteriorObject(o, o.FillPlaces));
            t.Get("Fill As ChartFillFormat", o => new ChartFillObject(o, o.FillPlaces));
        }
        if (has.HasFlag(Has.Font))
        {
            t.Get("Font As Font", o => new DrawnFontObject(o, o.LetterPlaces));
            t.Kept("AutoScaleFont", false);
        }
        if (has.HasFlag(Has.Shadow))
            t.Property("Shadow As Boolean", o => o.Fills is [var look, ..] && new EffectFormat(look.PlaceIn(o.Book)).HasShadow, (o, value) =>
            {
                var on = value.ToBoolean();
                foreach (var look in o.Fills)
                    new EffectFormat(look.PlaceIn(o.Book)).HasShadow = on;
            });
        if (has.HasFlag(Has.ClearFormats))
            t.Method("ClearFormats", o => o.Clear());
        if (has.HasFlag(Has.Delete))
            t.Method("Delete", o =>
            {
                o.Remove();
                o.Excel.Leave(o);
            });
        if (has.HasFlag(Has.Properties))
            NewerSettings.DescribeProperties(t);
    }

    /// <summary>The outlines the piece has: labels have one, and those of all their single ones with looks of their own.</summary>
    internal virtual IReadOnlyList<LabelForm> Forms => [];

    /// <summary>Takes the piece away.</summary>
    protected virtual void Remove() => throw ExcelErrors.MethodFailed("Delete", Type.Name);

    /// <summary>Takes away what was said of its looks: it has those the chart gives.</summary>
    protected virtual void Clear()
    {
        foreach (var look in Fills.Concat(Signs))
        {
            var place = look.PlaceIn(Book);
            place.Change(() => place.Properties?.Elements().Where(e => Dml.IsFill(e) || e.Name.LocalName is "ln" or "effectLst" or "effectDag" or "scene3d" or "sp3d").ToList().ForEach(e => e.Remove()));
        }
    }

    /// <summary>The part of the drawn chart the piece is: of an axis where one is named, or a point, a label, an entry by its number.</summary>
    protected ChartPart? Laid(ChartPartKind kind, ChartAxis? axis = null, ChartSeries? series = null, int number = -1) =>
        axis != null ? Chart.Layout.Parts.FirstOrDefault(p => p.Kind == kind && p.Axis?.Element == axis.Element)
        : Chart.Layout.Find(kind, series == null ? -1 : Chart.Series.TakeWhile(s => s.Element != series.Element).Count(), number);

    /// <summary>The place of a piece of a chart in points, from one in parts of the chart: Excel counts from a corner four points inside the chart's own (measured).</summary>
    protected const double Inset = 4;

    protected (double Left, double Top, double Width, double Height) InPoints(ChartPlace place, double width, double height) =>
        (place.Left * Wide - Inset, place.Top * High - Inset, (place.Width ?? width / Wide) * Wide, (place.Height ?? height / High) * High);

    /// <summary>Titles and legends keep six points from the edge of a chart, the plot area eleven from the edge and from them (measured: vbaexcel3/12, Places).</summary>
    protected const double Edge = 6, Gap = 11;

    /// <summary>The height of a line of letters.</summary>
    protected static double LineOf(double size) => 1.22 * size;

    /// <summary>The width of a text in points.</summary>
    protected double WidthOf(string text, string family, double size, bool bold = false) => Book.TextMeasurer.Font(family, size * 20, bold, false).Width(text) * 0.75 / 20;

    /// <summary>The size of the chart in points.</summary>
    protected double Wide => Math.Max(1, Chart.Drawing.Width);

    protected double High => Math.Max(1, Chart.Drawing.Height);

    /// <summary>A part of the width or the height, from 0 to 1.</summary>
    protected static double Part(double points, double whole) => Math.Clamp(points / whole, 0, 1);
}

/// <summary>ChartFormat: the looks of a piece of a chart, as shapes have them.</summary>
sealed class ChartFormatObject(ChartPiece piece) : BookPart(piece.Book)
{
    public static readonly VbaType Described = VbaType.Of<ChartFormatObject>("ChartFormat", t =>
    {
        t.Get("Fill As FillFormat", o => new FillObject(o, o.Piece.FillPlaces));
        t.Get("Line As LineFormat", o => new LineObject(o, o.Piece.LinePlaces));
        t.Get("Shadow As ShadowFormat", o => new ShadowObject(o, o.Piece.FillPlaces));
        t.Get("Glow As GlowFormat", o => new GlowObject(o, o.Piece.FillPlaces));
        t.Get("SoftEdge As SoftEdgeFormat", o => new SoftEdgeObject(o, o.Piece.FillPlaces));
        t.Get("ThreeD As ThreeDFormat", o => new DepthObject(o, o.Piece.FillPlaces));
        t.Get("TextFrame2 As TextFrame2", o => o.Piece.Words.Count > 0 ? new TextFrame2Object(o, o.Book, () => o.Piece.Words) : throw DrawingErrors.Bad());
        t.Get("PictureFormat As PictureFormat", o => new PieceFillObject(o, o.Piece.FillPlaces));
        t.Property("AutoShapeType As MsoAutoShapeType", o => o.Forms[0].Kind, (o, value) =>
        {
            foreach (var form in o.Forms)
                form.Become(value.ToInt32());
        });
        t.Get("Adjustments As Adjustments", o => new LabelAdjustmentsObject(o, o.Forms));
        t.Inherits(Shared);
    });

    ChartPiece Piece => piece;

    /// <summary>The outlines of labels; no other piece has any (measured: vbaexcel3/36, Forms).</summary>
    IReadOnlyList<LabelForm> Forms => piece.Forms is { Count: > 0 } forms ? forms : throw DrawingErrors.Failed();

    public override VbaObject? Parent => piece;

    public override VbaType Type => Described;
}

/// <summary>ChartFillFormat: the fill of a piece of a chart as macros of old ask for it.</summary>
sealed class ChartFillObject(VbaObject owner, LookPlaces places) : LookPart(owner, places)
{
    public static readonly VbaType Described = VbaType.Of<ChartFillObject>("ChartFillFormat", t =>
    {
        t.Property("Visible As MsoTriState", o => o.Fill.Call("Visible"), (o, value) => o.Fill.Let("Visible", value));
        t.Get("ForeColor As ChartColorFormat", o => new ChartColorObject(o, o.Places, p => new FillFormat(p).Fore));
        t.Get("BackColor As ChartColorFormat", o => new ChartColorObject(o, o.Places, p => new FillFormat(p).Back));
        foreach (var name in new[] { "GradientColorType As MsoGradientColorType", "GradientDegree As Single", "GradientStyle As MsoGradientStyle", "GradientVariant As Long", "Pattern As MsoPatternType",
            "PresetGradientType As MsoPresetGradientType", "PresetTexture As MsoPresetTexture", "TextureName As String", "TextureType As MsoTextureType", "Type As MsoFillType" })
        {
            t.Get(name, o => o.Fill.Call(name.Split(' ')[0]));
        }
        t.Method("Solid", o => o.Fill.Call("Solid"));
        t.Method("OneColorGradient(Style As MsoGradientStyle, Variant As Long, Degree As Single)", (o, a) => { o.Fill.Call("OneColorGradient", a[0], a[1], a[2]); });
        t.Method("TwoColorGradient(Style As MsoGradientStyle, Variant As Long)", (o, a) => { o.Fill.Call("TwoColorGradient", a[0], a[1]); });
        t.Method("PresetGradient(Style As MsoGradientStyle, Variant As Long, PresetGradientType As MsoPresetGradientType)", (o, a) => { o.Fill.Call("PresetGradient", a[0], a[1], a[2]); });
        t.Method("Patterned(Pattern As MsoPatternType)", (o, a) => { o.Fill.Call("Patterned", a[0]); });
        t.Method("PresetTextured(PresetTexture As MsoPresetTexture)", (o, a) => { o.Fill.Call("PresetTextured", a[0]); });
        t.Method("UserPicture([PictureFile], [PictureFormat], [PictureStackUnit], [PicturePlacement])", (o, a) => { o.Fill.Paint(ShapesObject.Read(o.Excel, a, a.Has(0) ? a[0].ToText() : throw ExcelErrors.Failed()), false); });
        t.Method("UserTextured(TextureFile As String)", (o, a) => { o.Fill.Paint(ShapesObject.Read(o.Excel, a, a[0].ToText()), true); });
        t.Inherits(Shared);
    });

    FillObject Fill => new(Owner, Places);

    public override VbaType Type => Described;
}

/// <summary>ChartColorFormat: a color of a fill as macros of old ask for it.</summary>
sealed class ChartColorObject(VbaObject owner, LookPlaces places, Func<FormatPlace, ColorSlot> slot) : LookPart(owner, places)
{
    public static readonly VbaType Described = VbaType.Of<ChartColorObject>("ChartColorFormat", t =>
    {
        t.Property("SchemeColor As Long", o => o.Color.Call("SchemeColor"), (o, value) => o.Color.Let("SchemeColor", value));
        t.Get("RGB As Long", o => o.Color.Call("RGB"));
        t.Get("_Default As Long", o => o.Color.Call("RGB"));
        t.Default("_Default");
        t.Get("Type As Long", o => o.Color.Call("Type"));
        t.Inherits(Shared);
    });

    ColorObject Color => new(this, Places, slot);

    public override VbaType Type => Described;
}

/// <summary>ChartArea: the chart as a whole.</summary>
sealed class ChartAreaObject(ChartObject chart) : ChartPiece(chart)
{
    internal override (int Element, int First, int Second)? Picked => ChartObject.WholeArea;

    public static readonly VbaType Described = VbaType.Of<ChartAreaObject>("ChartArea", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.ClearFormats);
        // The area of a chart among cells has the place of its frame, counted from a corner four points outside (decided after the places of the pieces, which begin four points inside the frame).
        t.Property("Left As Double", o => o.Holder.IsSheet ? -Inset : o.Chart.Drawing.Left, (o, value) => o.Move(left: value.ToDouble()));
        t.Property("Top As Double", o => o.Holder.IsSheet ? -Inset : o.Chart.Drawing.Top, (o, value) => o.Move(top: value.ToDouble()));
        t.Property("Width As Double", o => o.Chart.Drawing.Width - (o.Holder.IsSheet ? 0 : Rim), async (o, value) =>
        {
            o.Move(width: value.ToDouble() + (o.Holder.IsSheet ? 0 : Rim));
            await o.Excel.RaiseAsync(o.Holder, "Resize");
        });
        t.Property("Height As Double", o => o.Chart.Drawing.Height - (o.Holder.IsSheet ? 0 : Rim), async (o, value) =>
        {
            o.Move(height: value.ToDouble() + (o.Holder.IsSheet ? 0 : Rim));
            await o.Excel.RaiseAsync(o.Holder, "Resize");
        });
        t.Property("RoundedCorners As Boolean", o => o.Chart.RoundedCorners, (o, value) => o.Chart.RoundedCorners = value.ToBoolean());
        t.Method("Clear", o =>
        {
            o.Empty();
            o.Clear();
        });
        t.Method("ClearContents", o => o.Empty());
        t.Method("_ClearContents", o => o.Empty());
        t.Method("Copy", async (o, _) => await DrawingClips.CopyAsync(o.Excel, o.Holder.Drawings, false));
        t.Inherits(Shared);
    });

    protected override string Named => In("Chart", "Diagramm");

    protected override AutomaticLook Automatic => new(ColorOf(IsBlack ? "tx1" : "bg1"), Gray);

    protected override IReadOnlyList<ShapeLook> Fills => [Chart.Look];

    protected override IReadOnlyList<DrawingText> Texts => Chart.Text.TextsIn(Book);

    protected override XElement? UsualFill => Themed("bg1");

    protected override XElement? UsualLine => ThemedLine("tx1");

    void Move(double? left = null, double? top = null, double? width = null, double? height = null)
    {
        if (Holder.IsSheet)
            throw ExcelErrors.Failed("The area of a chart sheet stays as large as the sheet.");
        var drawing = Chart.Drawing;
        ShapeObject.Put(drawing, left ?? drawing.Left, top ?? drawing.Top, Math.Max(1, width ?? drawing.Width), Math.Max(1, height ?? drawing.Height));
    }

    /// <summary>How much smaller Excel tells the area than the frame it fills (measured: vbaexcel3/12, Places).</summary>
    const double Rim = 5;

    /// <summary>Takes the series, the titles and the legend away.</summary>
    void Empty()
    {
        var chart = Chart;
        while (chart.AllSeries is [var first, ..])
            first.Delete();
        chart.Title = null;
        chart.Legend = null;
    }

    public override VbaType Type => Described;
}

/// <summary>PlotArea: the part of a chart its series are drawn in.</summary>
sealed class PlotAreaObject(ChartObject chart) : ChartPiece(chart)
{
    internal override (int Element, int First, int Second)? Picked => (19, 0, 0);

    public static readonly VbaType Described = VbaType.Of<PlotAreaObject>("PlotArea", t =>
    {
        DescribePiece(t, Has.Look | Has.ClearFormats | Has.Properties);
        foreach (var (prefix, inside) in new[] { ("", false), ("Inside", true) })
        {
            t.Property(prefix + "Left As Double", o => o.Place(inside).Left, (o, value) => o.Move(inside, left: value.ToDouble()));
            t.Property(prefix + "Top As Double", o => o.Place(inside).Top, (o, value) => o.Move(inside, top: value.ToDouble()));
            t.Property(prefix + "Width As Double", o => o.Place(inside).Width, (o, value) => o.Move(inside, width: value.ToDouble()));
            t.Property(prefix + "Height As Double", o => o.Place(inside).Height, (o, value) => o.Move(inside, height: value.ToDouble()));
        }
        foreach (var name in new[] { "Left", "Top", "Width", "Height" })
            t.Get($"_Inside{name} As Double", o => o.Call("Inside" + name));
        t.Property("Position As XlChartElementPosition", o => o.Chart.PlotPlace == null ? -4105 : -4114, (o, value) =>
        {
            if (value.ToInt32() == -4105)
                o.Chart.PlotPlace = null;
            else if (o.Chart.PlotPlace == null)
                o.Move(false);
        });
        t.Inherits(Shared);
    });

    protected override string Named => In("Plot", "Zeichnung");

    protected override AutomaticLook Automatic => new(ColorOf("bg1"), null);

    protected override IReadOnlyList<ShapeLook> Fills => [Chart.PlotLook];

    /// <summary>The place in points as the chart is drawn, with the labels of the axes or without them.</summary>
    internal (double Left, double Top, double Width, double Height) Place(bool inside)
    {
        // A chart that draws nothing has a plot area all the same, as far from its edges as others.
        if (Laid(ChartPartKind.PlotArea) is not { } drawn)
            return (Gap - Inset, Gap - Inset, Math.Max(1, Wide - 2 * Gap), Math.Max(1, High - 2 * Gap));
        // Of a flat chart the plot area is drawn within the axes, of one in three dimensions with their labels.
        var isSolid = Chart.Groups.Count > 0 && IsSolid(Chart.Groups[0].Kind);
        var (left, top, right, bottom) = drawn.Told is { } told && inside == isSolid ? told : (drawn.Left, drawn.Top, drawn.Left + drawn.Width, drawn.Top + drawn.Height);
        return (left - Inset, top - Inset, Math.Max(1, right - left), Math.Max(1, bottom - top));
    }

    static bool IsSolid(ChartKind kind) => kind is >= ChartKind.Column3D and <= ChartKind.Column3DDeep or >= ChartKind.Bar3D and <= ChartKind.Bar3DPercent or ChartKind.Line3D or >= ChartKind.Area3D and <= ChartKind.Area3DPercent
        or >= ChartKind.Surface and <= ChartKind.ContourWireframe;

    bool IsRound => Chart.Groups.Count > 0 && Chart.Groups.All(g => g.Kind is >= ChartKind.Pie and <= ChartKind.DoughnutExploded);

    void Move(bool inside, double? left = null, double? top = null, double? width = null, double? height = null)
    {
        var before = Place(inside);
        // A round plot takes a side for both, each as far as the chart reaches, and stands in the middle of these; no plot is moved beyond the chart's edge (measured: vbaexcel3/12, Places).
        if (IsRound && (width ?? height) is { } side)
        {
            if (Chart.PlotPlace is { } given)
                before = before with { Left = given.Left * Wide - Inset, Top = given.Top * High - Inset };
            (width, height) = (Math.Min(side, Wide - Inset - before.Left), Math.Min(side, High - Inset - before.Top));
        }
        if (left is { } x)
            left = Math.Min(x, Math.Max(0, Wide - Inset - before.Width));
        if (top is { } y)
            top = Math.Min(y, Math.Max(0, High - Inset - before.Height));
        Chart.PlotPlace = new ChartPlace(Part((left ?? before.Left) + Inset, Wide), Part((top ?? before.Top) + Inset, High), Part(width ?? before.Width, Wide), Part(height ?? before.Height, High)) { Inside = inside };
    }

    public override VbaType Type => Described;
}

/// <summary>Walls and Floor: the sides of a chart in three dimensions.</summary>
sealed class ChartWallObject(ChartObject chart, string type, string name, Func<Chart, IReadOnlyList<ChartWall>> walls) : ChartPiece(chart)
{
    internal override (int Element, int First, int Second)? Picked => (type == "Floor" ? 23 : 5, 0, 0);

    public static readonly VbaType Walls = VbaType.Of<ChartWallObject>("Walls", t => Describe(t, 1)), Floor = VbaType.Of<ChartWallObject>("Floor", t => Describe(t, 1.0));

    static void Describe(VbaTypeBuilder<ChartWallObject> t, VbaValue laid)
    {
        DescribePiece(t, Has.Look | Has.ClearFormats);
        t.Property("Thickness As Long", o => o.Sides[0].Thickness, (o, value) =>
        {
            var percent = value.ToInt32() is >= 0 and <= 100 and var given ? given : throw ExcelErrors.CannotSet("Thickness", o.Type.Name);
            foreach (var wall in o.Sides)
                wall.Thickness = percent;
        });
        t.Kept("PictureType", laid);
        t.Kept("PictureUnit", 1);
        t.Method("Paste", o => o.PastePicture());
        t.Inherits(Shared);
    }

    IReadOnlyList<ChartWall> Sides => walls(Chart);

    /// <summary>A flat chart gives its walls, too, but what is asked of them is an error (measured).</summary>
    internal override void Reach(VbaTypeMember member)
    {
        if (!Holder.IsDeep && member.Name != "Format")
            throw ExcelErrors.CannotGet(member.Name, Type.Name);
    }

    protected override string Named => name switch { "Walls" => In("Walls", "Wände"), "SideWall" => In("Side Wall", "Seitenwand"), "BackWall" => In("Back Wall", "Rückwand"), _ => In("Floor", "Boden") };

    protected override AutomaticLook Automatic => new(LookPart.MixedChoice, null);

    protected override IReadOnlyList<ShapeLook> Fills => [.. Sides.Select(w => w.Look)];

    public override VbaType Type => type == "Floor" ? Floor : Walls;
}

/// <summary>Corners: those of the box a chart in three dimensions stands in, which one could turn it by.</summary>
sealed class CornersObject(ChartObject chart) : SheetPart(chart.Sheet)
{
    ChartObject Holder => chart;

    public static readonly VbaType Described = VbaType.Of<CornersObject>("Corners", t =>
    {
        t.Get("Name As String", _ => "Corners");
        t.Method("Select", o =>
        {
            if (!o.Holder.IsDeep)
                throw DrawingErrors.Failed();
        });
        t.Harmless("Select");
        t.Inherits(Shared);
    });

    public override VbaObject? Parent => chart;

    public override VbaType Type => Described;
}

/// <summary>DataTable: the table of its values beneath a chart.</summary>
sealed class DataTableObject(ChartObject chart) : ChartPiece(chart)
{
    internal override (int Element, int First, int Second)? Picked => (7, 0, 0);

    public static readonly VbaType Described = VbaType.Of<DataTableObject>("DataTable", t =>
    {
        DescribePiece(t, Has.Border | Has.Font | Has.Delete);
        t.Property("ShowLegendKey As Boolean", o => o.Table.LegendKeys, (o, value) => o.Change(o.Table with { LegendKeys = value.ToBoolean() }));
        t.Property("HasBorderHorizontal As Boolean", o => o.Table.HorizontalLines, (o, value) => o.Change(o.Table with { HorizontalLines = value.ToBoolean() }));
        t.Property("HasBorderVertical As Boolean", o => o.Table.VerticalLines, (o, value) => o.Change(o.Table with { VerticalLines = value.ToBoolean() }));
        t.Property("HasBorderOutline As Boolean", o => o.Table.Outline, (o, value) => o.Change(o.Table with { Outline = value.ToBoolean() }));
        t.Inherits(Shared);
    });

    ChartTable Table => Chart.DataTable ?? throw ExcelErrors.CannotGet("DataTable", "Chart");

    void Change(ChartTable table) => Chart.DataTable = table;

    protected override IReadOnlyList<ShapeLook> Fills => [Chart.DataTableLook];

    protected override AutomaticLook Automatic => new(null, Gray);

    protected override IReadOnlyList<DrawingText> Texts => [Chart.DataTableText.TextIn(Book, 10)];

    protected override void Remove() => Chart.DataTable = null;

    public override VbaType Type => Described;
}
