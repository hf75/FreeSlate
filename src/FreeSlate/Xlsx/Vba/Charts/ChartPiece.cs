using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A piece of a chart: its area, a title, an axis, a series. Each can be selected, and its chart is the active one then.</summary>
abstract class ChartPiece(ChartObject chart) : SheetPart(chart.Sheet), IDrawn
{
    /// <summary>The object of the chart it belongs to.</summary>
    public ChartObject Holder => chart;

    public Chart Chart => chart.Chart;

    public IReadOnlyList<SheetDrawing> Drawings => chart.Drawings;

    public override VbaObject? Parent => chart;

    /// <summary>What it is called; Excel's words for the pieces, those of the language macros are written in.</summary>
    protected virtual string Named => Type.Name;

    /// <summary>The looks that say its fill; none where it has none.</summary>
    protected virtual IReadOnlyList<ShapeLook> Fills => [];

    /// <summary>The looks that say its line: those of the fill, but for lines with markers.</summary>
    protected virtual IReadOnlyList<ShapeLook> Lines => Fills;

    /// <summary>The texts whose letters are its own.</summary>
    protected virtual IReadOnlyList<DrawingText> Texts => [];

    /// <summary>The fill and the line it has where nothing is said of them.</summary>
    protected virtual XElement? UsualFill => null;

    protected virtual XElement? UsualLine => null;

    /// <summary>A color of the theme as a fill.</summary>
    protected static XElement Themed(string color) => new(Dml.A + "solidFill", new XElement(Dml.A + "schemeClr", new XAttribute("val", color)));

    protected static XElement ThemedLine(string color) => new(Dml.A + "ln", Themed(color));

    public LookPlaces FillPlaces => new(Book, _ => [.. Fills.Select(l => l.PlaceIn(Book, () => UsualFill, () => UsualLine))]);

    public LookPlaces LinePlaces => new(Book, _ => [.. Lines.Select(l => l.PlaceIn(Book, () => UsualFill, () => UsualLine))]);

    public LookPlaces LetterPlaces => new(Book, changes => [.. Texts.SelectMany(t => t.Places(0, t.Length, changes))]);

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
        t.Method("Select", async (o, _) => await o.Excel.SelectPieceAsync(o));
        if (has.HasFlag(Has.Name))
            t.Get("Name As String", o => o.Named);
        if (has.HasFlag(Has.Border))
            t.Get("Border As Border", o => new DrawnBorderObject(o, o.LinePlaces, true));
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
            t.Refused("SetProperty, GetProperty", "names settings by texts Excel does not tell");
    }

    /// <summary>Takes the piece away.</summary>
    protected virtual void Remove() => throw ExcelErrors.MethodFailed("Delete", Type.Name);

    /// <summary>Takes away what was said of its looks: it has those the chart gives.</summary>
    protected virtual void Clear()
    {
        foreach (var look in Fills.Concat(Lines))
        {
            var place = look.PlaceIn(Book);
            place.Change(() => place.Properties?.Elements().Where(e => Dml.IsFill(e) || e.Name.LocalName is "ln" or "effectLst" or "effectDag" or "scene3d" or "sp3d").ToList().ForEach(e => e.Remove()));
        }
    }

    /// <summary>The place of a piece of a chart in points, from one in parts of the chart: Excel counts from a corner four points inside the chart's own (measured).</summary>
    protected const double Inset = 4;

    protected (double Left, double Top, double Width, double Height) InPoints(ChartPlace place, double width, double height) =>
        (place.Left * Wide - Inset, place.Top * High - Inset, (place.Width ?? width / Wide) * Wide, (place.Height ?? height / High) * High);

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
        t.Refused("PictureFormat", "is not done for the fills of charts");
        t.Refused("Adjustments, AutoShapeType", "belong to labels in the form of a shape, which are kept but not made here");
        t.Inherits(Shared);
    });

    ChartPiece Piece => piece;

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
    public static readonly VbaType Described = VbaType.Of<ChartAreaObject>("ChartArea", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.ClearFormats);
        // The area of a chart among cells has the place of its frame, counted from a corner four points outside (decided after the places of the pieces, which begin four points inside the frame).
        t.Property("Left As Double", o => o.Holder.IsSheet ? -Inset : o.Chart.Drawing.Left, (o, value) => o.Move(left: value.ToDouble()));
        t.Property("Top As Double", o => o.Holder.IsSheet ? -Inset : o.Chart.Drawing.Top, (o, value) => o.Move(top: value.ToDouble()));
        t.Property("Width As Double", o => o.Chart.Drawing.Width, (o, value) => o.Move(width: value.ToDouble()));
        t.Property("Height As Double", o => o.Chart.Drawing.Height, (o, value) => o.Move(height: value.ToDouble()));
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

    protected override string Named => "Chart Area";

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

    protected override string Named => "Plot Area";

    protected override IReadOnlyList<ShapeLook> Fills => [Chart.PlotLook];

    /// <summary>
    /// The place in points. Where the chart lays the area out itself it is reckoned from what stands around it: the title, the legend, the labels of the axes. Excel measures the letters for that, so its
    /// numbers lie some points beside these.
    /// </summary>
    (double Left, double Top, double Width, double Height) Place(bool inside)
    {
        var chart = Chart;
        var (labelsLeft, labelsBelow) = Labels();
        if (chart.PlotPlace is { } said)
        {
            var place = InPoints(said, Wide * 0.8, High * 0.7);
            return said.Inside == inside ? place
                : inside ? (place.Left + labelsLeft, place.Top, Math.Max(1, place.Width - labelsLeft), Math.Max(1, place.Height - labelsBelow))
                : (place.Left - labelsLeft, place.Top, place.Width + labelsLeft, place.Height + labelsBelow);
        }
        var (left, top, right, bottom) = (6.0, 6.0, Wide - 14, High - 14);
        if (chart.HasTitle && !chart.TitleOverlay)
            top += 28;
        if (chart.Legend is { } legend && !chart.LegendOverlay)
        {
            var (wide, high) = LegendObject.SizeOf(chart, Wide, High);
            switch (legend)
            {
                case LegendPosition.Bottom: bottom -= high + 6; break;
                case LegendPosition.Top: top += high + 6; break;
                case LegendPosition.Left: left += wide + 6; break;
                default: right -= wide + 6; break;
            }
        }
        if (!inside)
            return (left, top, Math.Max(1, right - left), Math.Max(1, bottom - top));
        return (left + labelsLeft, top + 4, Math.Max(1, right - left - labelsLeft), Math.Max(1, bottom - top - labelsBelow - 4));
    }

    /// <summary>The room the labels and titles of the axes take at the left and below.</summary>
    (double Left, double Below) Labels()
    {
        var chart = Chart;
        if (chart.Groups.All(g => g.Kind is >= ChartKind.Pie and <= ChartKind.DoughnutExploded))
            return (0, 0);
        var (left, below) = (0.0, 0.0);
        if (chart.ValueAxis is { Visible: true } values)
            left += (values.Labels == TickLabels.None ? 0 : 24) + (values.HasTitle ? 18 : 0);
        if (chart.CategoryAxis is { Visible: true } categories)
            below += (categories.Labels == TickLabels.None ? 0 : 18) + (categories.HasTitle ? 18 : 0);
        return chart.Groups.Any(g => g.Kind is >= ChartKind.Bar and <= ChartKind.Bar3DPercent) ? (below + 16, left - 6) : (left, below);
    }

    void Move(bool inside, double? left = null, double? top = null, double? width = null, double? height = null)
    {
        var before = Place(inside);
        Chart.PlotPlace = new ChartPlace(Part((left ?? before.Left) + Inset, Wide), Part((top ?? before.Top) + Inset, High), Part(width ?? before.Width, Wide), Part(height ?? before.Height, High)) { Inside = inside };
    }

    public override VbaType Type => Described;
}

/// <summary>Walls and Floor: the sides of a chart in three dimensions.</summary>
sealed class ChartWallObject(ChartObject chart, string type, Func<Chart, IReadOnlyList<ChartWall>> walls) : ChartPiece(chart)
{
    public static readonly VbaType Walls = VbaType.Of<ChartWallObject>("Walls", Describe), Floor = VbaType.Of<ChartWallObject>("Floor", Describe);

    static void Describe(VbaTypeBuilder<ChartWallObject> t)
    {
        DescribePiece(t, Has.Look | Has.ClearFormats);
        t.Property("Thickness As Long", o => o.Sides[0].Thickness, (o, value) =>
        {
            var percent = value.ToInt32() is >= 0 and <= 100 and var given ? given : throw ExcelErrors.CannotSet("Thickness", o.Type.Name);
            foreach (var wall in o.Sides)
                wall.Thickness = percent;
        });
        t.Kept("PictureType", -4142);
        t.Kept("PictureUnit", 1);
        t.Refused("Paste", "takes a picture from the clipboard");
        t.Inherits(Shared);
    }

    IReadOnlyList<ChartWall> Sides => walls(Chart);

    protected override IReadOnlyList<ShapeLook> Fills => [.. Sides.Select(w => w.Look)];

    public override VbaType Type => type == "Floor" ? Floor : Walls;
}

/// <summary>Corners: those of the box a chart in three dimensions stands in, which one could turn it by.</summary>
sealed class CornersObject(ChartObject chart) : SheetPart(chart.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<CornersObject>("Corners", t =>
    {
        t.Get("Name As String", _ => "Corners");
        t.Method("Select", _ => { });
        t.Harmless("Select");
        t.Inherits(Shared);
    });

    public override VbaObject? Parent => chart;

    public override VbaType Type => Described;
}

/// <summary>DataTable: the table of its values beneath a chart.</summary>
sealed class DataTableObject(ChartObject chart) : ChartPiece(chart)
{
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

    protected override IReadOnlyList<DrawingText> Texts => [Chart.DataTableText.TextIn(Book, 9)];

    protected override void Remove() => Chart.DataTable = null;

    public override VbaType Type => Described;
}
