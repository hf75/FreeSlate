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
                (width, height) = (width < 21 ? 33 : width, Whole(height));
                break;
        }
        return (x * Pixel, y * Pixel, width * Pixel, height * Pixel);
    }

    static long Whole(long height) => Entry * Math.Max(2, (long)Math.Floor((height - 4) / (double)Entry + 0.5)) + 4;

    /// <summary>The pixels an entry of a list box is high at 100 percent.</summary>
    public const int Entry = 13;

    /// <summary>How many entries a list box shows that is so many pixels high.</summary>
    public static int Lines(double height) => Math.Max(1, (int)((height - 2) / Entry));

    /// <summary>The box of a control that is given another size: the least one of its kind, a list box as high as whole entries.</summary>
    public static (long X, long Y, long Width, long Height) Sized(ControlKind kind, (long X, long Y, long Width, long Height) box)
    {
        var (least, low) = kind switch
        {
            ControlKind.CheckBox or ControlKind.OptionButton => (32, 23), ControlKind.GroupBox => (32, 26), ControlKind.DropDown => (34, 21), ControlKind.ListBox => (34, 30), _ => (0, 0),
        };
        if (kind == ControlKind.ListBox)
            box.Height = Whole((long)Math.Floor(box.Height / (double)Pixel + 0.5)) * Pixel;
        return (box.X, box.Y, Math.Max(least * Pixel, box.Width), Math.Max(low * Pixel, box.Height));
    }
}
