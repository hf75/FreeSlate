using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The rectangles of a range, each as a range of its own.</summary>
sealed class AreasObject(RangeObject range) : BookPart(range.Book)
{
    public static readonly VbaType Described = VbaType.Of<AreasObject>("Areas", t =>
    {
        t.Collection("Range", o => o.Range.Areas.Count, (o, index) => ArgumentReading.Place(index.IsText ? index.ToInt32() : index, o.Range.Areas.Count) is var i and >= 0
            ? new RangeObject(o.Range.Sheet, o.Range.Areas[i]) : throw ExcelErrors.Failed());
        t.Inherits(Shared);
    });

    public RangeObject Range => range;

    public override VbaType Type => Described;

    public override VbaObject? Parent => range;
}
