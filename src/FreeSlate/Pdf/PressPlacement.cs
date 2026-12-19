using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Production placement for a print sheet. The placement offsets
/// locate the upper left of the rotated anchor in sheet points. By default
/// the trim box determines position and the bleed box limits imaging.
/// Each edge may use another boundary in the original page's user space.</summary>
public sealed record PdfPressPlacement
{
    public PdfPageBox Anchor { get; init; }=PdfPageBox.TrimBox;
    public PdfPageBox Clip { get; init; }=PdfPageBox.BleedBox;
    public PdfPageBox? ClipLeft { get; init; }
    public PdfPageBox? ClipBottom { get; init; }
    public PdfPageBox? ClipRight { get; init; }
    public PdfPageBox? ClipTop { get; init; }
}

public sealed partial class PdfDocument
{
    PdfPage PressFrame(int number,PdfPressPlacement placement)
    {
        var source=SourcePage(number);
        if (source.Xfa!=null) throw new NotSupportedException("Imposition requires native PDF pages.");

        // Resolve every default against the original crop before the
        // positioning box becomes the origin of the placed page.
        var common=Boundary(source,placement.Clip).Bounds;
        PdfPageRectangle? Edge(PdfPageBox? box)=>box==null ? common : Boundary(source,box.Value).Bounds;
        var frame=FramedPage(number,placement.Anchor);
        if (Edge(placement.ClipLeft) is not { } left || Edge(placement.ClipBottom) is not { } lower ||
            Edge(placement.ClipRight) is not { } right || Edge(placement.ClipTop) is not { } upper)
            return frame with { PresentationClip=(0,0,0,0) };
        if (left.Left>=right.Right || lower.Bottom>=upper.Top)
            throw new ArgumentException("The selected press boundaries cross or leave no imaging area.",nameof(placement));

        // The image may extend beyond the anchor on any side. The sheet
        // renderer independently clips it to the physical placement cell.
        var map=new PdfPageCoordinates(frame.Transform,72);
        var (x0,y0)=map.ToDevice(left.Left,lower.Bottom);
        var (x1,y1)=map.ToDevice(right.Right,upper.Top);
        return frame with { PresentationClip=(Math.Min(x0,x1),Math.Min(y0,y1),Math.Max(x0,x1),Math.Max(y0,y1)) };
    }
}
