using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Adjustments of labels in the form of a shape.</summary>
sealed class LabelAdjustmentsObject(ChartFormatObject format, IReadOnlyList<LabelForm> forms) : BookPart(format.Book)
{
    public static readonly VbaType Described = VbaType.Of<LabelAdjustmentsObject>("Adjustments", t =>
    {
        t.Get("Count As Long", o => o.Numbers.Count);
        t.Property("Item(Index As Long) As Single", (o, a) => (float)o.Numbers[Place(a, o.Numbers.Count)], (o, a, value) =>
        {
            foreach (var form in o.Forms)
                form.Adjust(Place(a, form.Adjustments.Count), value.ToDouble());
        });
        t.Default("Item");
        t.Inherits(Shared);
    });

    static int Place(VbaArguments a, int count) => a[0].ToInt32() is >= 1 and var place ? place <= count ? place - 1 : throw ExcelErrors.Invalid() : throw DrawingErrors.Bad();

    IReadOnlyList<LabelForm> Forms => forms;

    IReadOnlyList<double> Numbers => forms[0].Adjustments;

    public override VbaObject? Parent => format;

    public override VbaType Type => Described;
}

/// <summary>The outline of the labels of a series, or of one of them.</summary>
/// <param name="Series">The series.</param>
/// <param name="Point">The point whose label it is, -1 for all.</param>
readonly record struct LabelForm(ChartSeries Series, int Point)
{
    public IReadOnlyList<double> Adjustments => ShapeOutline.Adjustments(Series.LabelForm(Point));

    public void Adjust(int place, double value) => Series.AdjustLabel(Point, place, value);

    /// <summary>The number macros have for it, 0 for the plain box (measured: vbaexcel3/36, Forms).</summary>
    public int Kind => Series.LabelForm(Point) is { } form ? ShapeKinds.Of((string?)form.Attribute("prst"))?.Number ?? ShapeKinds.NotPrimitive : 0;

    public void Become(int number) => Series.LabelForm(Point, number switch
    {
        ShapeKinds.Mixed => throw ExcelErrors.Invalid(),
        ShapeKinds.NotPrimitive => throw new VbaException(-2147418113, "Catastrophic failure"),
        _ => ShapeKinds.Of(number)?.Preset ?? throw DrawingErrors.Bad(),
    });
}

/// <summary>PictureFormat of a piece of a chart that is filled with a picture; its members fail for others (measured: vbaexcel3/36, Pictures).</summary>
sealed class PieceFillObject(ChartFormatObject format, LookPlaces places) : PictureColoring(format.Book)
{
    static readonly XNamespace A = Dml.A;

    public static readonly VbaType Described = VbaType.Of<PieceFillObject>("PictureFormat", t =>
    {
        DescribeColors(t);
        // The picture fills the piece: nothing of it can be cut off.
        foreach (var side in new[] { "Left", "Top", "Right", "Bottom" })
            t.Property($"Crop{side} As Single", o => o.Blip != null ? 0f : throw DrawingErrors.Failed(), (o, _) => throw (o.Blip != null ? DrawingErrors.Bad() : DrawingErrors.Failed()));
        t.Fails("Crop", DrawingErrors.Failed);
        t.Inherits(Shared);
    });

    static XElement? Filled(FormatPlace place) => place.Properties?.Element(A + "blipFill")?.Element(A + "blip");

    protected override XElement? Blip => places.Find(false) is [var first, ..] && Filled(first) is { } blip ? blip : throw DrawingErrors.Failed();

    protected override void Alter(Action<XElement> change)
    {
        foreach (var place in places.Find(true))
        {
            place.Change(() =>
            {
                if (Filled(place) is { } blip)
                    change(blip);
            });
        }
    }

    protected override void Together(Action change) => change();

    protected override bool ClearAtFirst => false;

    public override VbaObject? Parent => format;

    public override VbaType Type => Described;
}
