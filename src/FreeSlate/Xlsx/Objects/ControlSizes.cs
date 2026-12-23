namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The size a new form control gets, as Excel 16 makes those of Shapes.AddFormControl (measured with 25 sizes of each
/// kind and 7 places between pixels).
/// </summary>
static class ControlSizes
{
    const long Pixel = 9525;

    /// <summary>
    /// The pixel an edge lies on: that before it, and where it lies less than a quarter of a pixel behind one the pixel
    /// before that (an edge at 10.5 points, 14 pixels, lies on the 13th).
    /// </summary>
    static long Edge(long emu) => Math.Max(0, (long)Math.Floor(emu / (double)Pixel - 0.25));

    /// <summary>The box of a new control for the one asked for, in EMU.</summary>
    public static (long X, long Y, long Width, long Height) Of(ControlKind kind, (long X, long Y, long Width, long Height) box)
    {
        var (x, y) = (Edge(box.X), Edge(box.Y));
        var (width, height) = (Math.Max(0, Edge(box.X + box.Width) - x), Math.Max(0, Edge(box.Y + box.Height) - y));
        switch (kind)
        {
            case ControlKind.CheckBox or ControlKind.OptionButton or ControlKind.GroupBox:
                (width, height) = (Math.Max(31, width), Math.Max(22, height));
                break;
            case ControlKind.ListBox:
                // Whole entries of 13 pixels and 4 for the frame, two at least; one narrower than 21 pixels becomes 33 wide.
                (width, height) = (width < 21 ? 33 : width, 13 * Math.Max(2, (long)Math.Floor((height - 4) / 13.0 + 0.5)) + 4);
                break;
        }
        return (x * Pixel, y * Pixel, width * Pixel, height * Pixel);
    }
}
