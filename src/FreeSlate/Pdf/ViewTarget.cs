using System.Text.Json;
using System.Text.Json.Serialization;

namespace FreeSlate;

[JsonSerializable(typeof(PdfViewTarget))]
internal partial class ViewTargetJson : JsonSerializerContext;

/// <summary>Page-space box in points, measured from the displayed top left.</summary>
public readonly record struct PdfViewBox(double Left,double Top,double Width,double Height)
{
    internal bool Valid => Width > 0 && Height > 0 && double.IsFinite(Left+Top+Width+Height);
}

/// <summary>Zoom and viewport origin relative to the displayed page in unscaled points.</summary>
public readonly record struct PdfViewport(double Zoom,double X,double Y);

/// <summary>ISO 32000, 12.3.2. A local destination after applying the
/// target page's crop, rotation and user unit. Geometry is in points.</summary>
public sealed record PdfViewTarget(int Page,string Mode,double? X = null,double? Y = null,
    double? Zoom = null,PdfViewBox? Rectangle = null)
{
    internal string ToJson() => JsonSerializer.Serialize(this,ViewTargetJson.Default.PdfViewTarget);
    internal static PdfViewTarget? Parse(string text) => JsonSerializer.Deserialize(text,ViewTargetJson.Default.PdfViewTarget);

    /// <summary>Viewport dimensions are CSS or device-independent pixels.
    /// The caller clamps scrolling to the actual scrollable document.</summary>
    public PdfViewport Resolve(double width,double height,PdfViewBox page,PdfViewBox? content,PdfViewport current)
    {
        if (!page.Valid || !double.IsFinite(width+height) || width <= 0 || height <= 0)
            throw new ArgumentOutOfRangeException(nameof(width));
        double w = width*.75, h = height*.75;
        var box = Mode switch
        {
            "FitR" when Rectangle is { Valid:true } rect => rect,
            "FitB" or "FitBH" or "FitBV" when content is { Valid:true } bounds => bounds,
            _ => page
        };
        bool full = Mode is "Fit" or "FitB" or "FitR";
        bool horizontal = Mode is "FitH" or "FitBH", vertical = Mode is "FitV" or "FitBV";
        double z = full ? Math.Min(w / box.Width,h / box.Height) :
            horizontal ? w / box.Width : vertical ? h / box.Height :
            Zoom is > 0 ? Zoom.Value : current.Zoom;
        // Limit the drawing scale before layout creates native coordinates.
        z = double.IsFinite(z) ? Math.Clamp(z,.05,64) : 1;
        double x = full || horizontal ? box.Left+(box.Width-w/z)*.5 : X ?? current.X;
        double y = full || vertical ? box.Top+(box.Height-h/z)*.5 : Y ?? current.Y;
        return new(z,x,y);
    }
}

public sealed partial class PdfDocument
{
    /// <summary>Map an explicit or a resolved named destination to display coordinates.
    /// An unchanged parameter stays null, including through quarter turns.</summary>
    public PdfViewTarget? ViewTarget(PdfDestination? destination)
    {
        if (destination is not { } target || target.Page <= 0 || target.Page > PageCount) return null;
        var page = Page(target.Page);
        var m = page.Transform;
        bool swap = page.Rotation is 90 or 270;
        string mode = (target.Mode,swap) switch
        {
            ("FitH",true) => "FitV", ("FitV",true) => "FitH",
            ("FitBH",true) => "FitBV", ("FitBV",true) => "FitBH",
            _ => target.Mode
        };
        double? x = swap ? target.Top*m.C+m.E : target.Left*m.A+m.E;
        double? y = swap ? target.Left*m.B+m.F : target.Top*m.D+m.F;
        if (x != null && !double.IsFinite(x.Value) || y != null && !double.IsFinite(y.Value)) return null;
        if (mode == "FitR")
        {
            double? r = swap ? target.Bottom*m.C+m.E : target.Right*m.A+m.E;
            double? b = swap ? target.Right*m.B+m.F : target.Bottom*m.D+m.F;
            if (x == null || y == null || r == null || b == null) return null;
            var rect = new PdfViewBox(Math.Min(x.Value,r.Value),Math.Min(y.Value,b.Value),
                Math.Abs(r.Value-x.Value),Math.Abs(b.Value-y.Value));
            return rect.Valid ? new(target.Page,mode,Rectangle:rect) : null;
        }
        if (DestinationLength(mode) == 0) return null;
        double? zoom = target.Zoom is > 0 and < double.PositiveInfinity ? target.Zoom : null;
        return new(target.Page,mode,x,y,zoom);
    }
}
