using FreeSlate.Html;

namespace FreeSlate;

/// <summary>ISO 32000, 8.3.2. Default user space and device pixels measured
/// from the visible page's top left. Coordinates are continuous and unclamped.</summary>
public sealed class PdfPageCoordinates
{
    readonly Matrix map;

    internal PdfPageCoordinates(Matrix transform, double dpi)
    {
        double scale = dpi / 72;
        map = Matrix.Scale(scale, scale).Then(transform);
        if (!double.IsFinite(map.E) || !double.IsFinite(map.F) || !(scale > 0) ||
            !double.IsFinite(Math.Abs(map.A) + Math.Abs(map.B)) || map.A == 0 && map.B == 0 ||
            !double.IsFinite(Math.Abs(map.C) + Math.Abs(map.D)) || map.C == 0 && map.D == 0)
            throw new ArgumentOutOfRangeException(nameof(dpi));
    }

    public (double X, double Y) ToDevice(double x, double y) =>
        (map.A * x + map.C * y + map.E, map.B * x + map.D * y + map.F);

    public (double X, double Y) ToUser(double x, double y)
    {
        // Page rotations are multiples of 90 degrees. Divide by the nonzero
        // coefficients individually so small UserUnit values stay invertible.
        x -= map.E;
        y -= map.F;
        return map.A == 0 ? (y / map.B, x / map.C) : (x / map.A, y / map.D);
    }
}

public sealed partial class PdfDocument
{
    /// <summary>Map the page's default user coordinates including CropBox, Rotate and UserUnit.</summary>
    public PdfPageCoordinates PageCoordinates(int number, double dpi = 72) => new(Page(number).Transform, dpi);
}
