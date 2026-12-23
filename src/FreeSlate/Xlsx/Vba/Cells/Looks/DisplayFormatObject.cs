using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What cells are shown with, once tables and conditional formats have had their say (Range.DisplayFormat): the same objects as of a range, only read.</summary>
sealed class DisplayFormatObject(RangeObject cells) : BookPart(cells.Book)
{
    public static readonly VbaType Described = VbaType.Of<DisplayFormatObject>("DisplayFormat", t =>
    {
        t.Get("Font As Font", o => new FontObject(o.Look));
        t.Get("Interior As Interior", o => new InteriorObject(o.Look));
        t.Get("Borders As Borders", o => new BordersObject(o.Look));
        t.Get("Characters([Start], [Length]) As Characters", (o, a) => o.cells.Characters(a));
        t.Get("Style", o => o.cells.Style);
        LookProperties.Describe(t, o => o.Look, readOnly: true);
        t.Get("MergeCells", o => o.cells.Merged);
        t.Inherits(Shared);
    });

    readonly RangeObject cells = cells;

    ShownLook Look => new(this, cells);

    public override VbaType Type => Described;

    public override VbaObject? Parent => cells;
}
