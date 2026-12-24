using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx;

// ActiveX controls put onto a sheet.
public sealed partial class Worksheet
{
    /// <summary>
    /// Puts an ActiveX control of Microsoft Forms on the sheet over all other objects (OLEObjects.Add with a class: "Forms.CommandButton.1"), at a place and in a size given
    /// in points. Its edges come to lie on whole pixels, and it moves with its cells. It has the font of the workbook's cells and shows its name where it has a caption; what
    /// else it is to be is set on it: <c>sheet.AddActiveX(VbaControlKind.CheckBox, 20, 20).LinkedCell = "B2"</c>. In a workbook with macros the procedures of the sheet's module
    /// hear it by its name (CommandButton1_Click).
    /// </summary>
    /// <param name="kind">One of those Excel's menu offers: a command button, a combo box, a check box, a list box, a text box, a scroll bar, a spin button, an option button, a label, an image or a toggle button.</param>
    /// <param name="left">How far it is from the sheet's left edge.</param>
    /// <param name="top">How far it is from the sheet's top.</param>
    /// <param name="width">Its width; null for the size a new control of the kind has.</param>
    /// <param name="height">Its height; null for the size a new control of the kind has.</param>
    /// <param name="name">Its name; null for its kind and the first number that is free (CommandButton1).</param>
    /// <exception cref="InvalidOperationException">It is no name for a control, or another object of the sheet has it; the sheet is protected or none of cells.</exception>
    public ActiveXControl AddActiveX(VbaControlKind kind, double left, double top, double? width = null, double? height = null, string? name = null)
    {
        if (!ActiveXMarkup.Fits(kind))
            throw new ArgumentOutOfRangeException(nameof(kind), kind, "This control stands in dialogs alone.");
        if (Kind is not (SheetKind.Worksheet or SheetKind.Macro))
            throw new InvalidOperationException("ActiveX controls stand on sheets of cells.");
        Drawable();
        if (name == null)
            name = ControlNames.Free(this, kind);
        else
            ControlNames.Check(this, name);
        var design = ActiveXMarkup.Design(this, kind, name);
        var (x, y, across, down) = Points(left, top, width ?? FormControl.Points(design.Extent.X), height ?? FormControl.Points(design.Extent.Y));
        const int Pixel = 9525;
        static long Whole(long emu) => (long)Math.Round(emu / (double)Pixel) * Pixel;
        (across, down) = (Math.Max(Pixel, Whole(across)), Math.Max(Pixel, Whole(down)));
        design.Extent = (FormControl.Measure(across / 12700.0), FormControl.Measure(down / 12700.0));
        return ActiveXMarkup.Add(this, design, name, (x / Pixel * Pixel, y / Pixel * Pixel, across, down)).ActiveX!;
    }
}
