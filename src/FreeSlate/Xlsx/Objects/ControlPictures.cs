using FreeSlate.Metafiles;
using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The pictures files keep of ActiveX controls, made of what the controls say of themselves. They are drawn as the controls of dialogs are, whose looks were
/// measured in Excel, and kept as enhanced metafiles, as Excel keeps them. What Excel itself would draw of a control on a sheet could not be asked: the Excel at
/// hand starts none.
/// </summary>
static class ControlPictures
{
    /// <summary>What a control stands in that only shows itself: no program hears of it, and nothing follows from what changes.</summary>
    sealed class Still(ICellBinder cells, BookFonts fonts) : IFormSite
    {
        public VbaMachine? Machine => null;

        public ICellBinder Cells => cells;

        public VbaObject? Outside => null;

        public BookFonts Fonts => fonts;

        public ValueTask RaiseAsync(FormControl control, string name, params VbaValue[] arguments) => default;

        public void Changed(FormControl control) { }
    }

    /// <summary>The picture of a control on a sheet.</summary>
    /// <param name="sheet">The sheet, whose cells a list may take its entries from.</param>
    /// <param name="design">What its file says of it.</param>
    /// <param name="width">Its width on the sheet, in points.</param>
    /// <param name="height">Its height.</param>
    /// <param name="rows">The cells its list comes from; empty for none.</param>
    public static byte[] Of(Worksheet sheet, VbaControl design, double width, double height, string rows)
    {
        var control = new FormControl(new Still(new ControlBinder(sheet), sheet.Workbook.Faces), design.Kind);
        control.Begin(design);
        (control.Width, control.Height) = (control.OwnWidth, control.OwnHeight) = (FormControl.Measure(width), FormControl.Measure(height));
        if (control.Rows is { } list && rows.Length > 0)
        {
            list.Source = rows;
            try
            {
                list.Read();
                list.Stand(design.Value as string ?? "");
            }
            catch (VbaException)
            {
                // What names no cells gives no entries.
            }
        }
        var scene = FormPainter.RenderAlone(control, 1);
        var image = MetafileWriter.Write(scene.Items, scene.Width, scene.Height);
        // The scene keeps the control's picture until it is written.
        GC.KeepAlive(scene);
        return image;
    }
}
