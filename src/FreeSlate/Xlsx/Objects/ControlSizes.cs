namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The place and size a form control gets, as Excel 16 gives them (measured with 25 sizes of each kind, and with 43 places
/// and 57 sizes between pixels on a button and on a check box): Shapes.AddFormControl takes whole points, halves to the
/// even one (10.5 is 10, 31.5 is 32), and each edge lies on the pixel its place falls into. A control 10.6 points from the
/// edge and 40 high reaches from the 14th pixel to the 68th.
/// </summary>
static class ControlSizes
{
    const long Pixel = 9525;

    /// <summary>The pixel an edge falls into.</summary>
    static long Edge(long emu) => Math.Max(0, emu / Pixel);

    /// <summary>A length in whole points.</summary>
    static long Points(long emu) => (long)Math.Round(emu / 12700.0, MidpointRounding.ToEven) * 12700;

    /// <summary>The box of a new control for the one asked for, in EMU.</summary>
    public static (long X, long Y, long Width, long Height) Of(ControlKind kind, (long X, long Y, long Width, long Height) box)
    {
        var (left, top) = (Points(box.X), Points(box.Y));
        var (x, y) = (Edge(left), Edge(top));
        var (width, height) = (Math.Max(0, Edge(left + Points(box.Width)) - x), Math.Max(0, Edge(top + Points(box.Height)) - y));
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

    /// <summary>
    /// The box of a control that is given another place or size. A place is taken as it is; with another size both edges
    /// come to lie on the pixels they fall into (one at 100.1 points made 30.4 wide lies at 99.75 and is 30.75 wide). A
    /// control has at least the size of its kind, and a list box is as high as whole entries.
    /// </summary>
    public static (long X, long Y, long Width, long Height) Sized(ControlKind kind, (long X, long Y, long Width, long Height) box, (long X, long Y, long Width, long Height) before)
    {
        static (long, long) Edges(long at, long size) => (Edge(at) * Pixel, (Edge(at + size) - Edge(at)) * Pixel);
        if (box.Width != before.Width)
            (box.X, box.Width) = Edges(box.X, box.Width);
        if (box.Height != before.Height)
            (box.Y, box.Height) = Edges(box.Y, box.Height);
        var (least, low) = kind switch
        {
            ControlKind.CheckBox or ControlKind.OptionButton => (32, 23), ControlKind.GroupBox => (32, 26), ControlKind.DropDown => (34, 21), ControlKind.ListBox => (34, 30), _ => (0, 0),
        };
        if (kind == ControlKind.ListBox)
            box.Height = Whole((long)Math.Floor(box.Height / (double)Pixel + 0.5)) * Pixel;
        return (box.X, box.Y, Math.Max(least * Pixel, box.Width), Math.Max(low * Pixel, box.Height));
    }
}
