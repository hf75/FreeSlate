using System.Collections.Concurrent;
using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Vba.Forms;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What macros know of an ActiveX control on a sheet ("Sheet1.TextBox1"): the members of the control, and those Excel gives everything of another program.</summary>
static class SheetControlTypes
{
    static readonly ConcurrentDictionary<VbaControlKind, VbaType> known = new();

    internal static VbaType Of(VbaControlKind kind) => known.GetOrAdd(kind, Make);

    static VbaType Make(VbaControlKind kind)
    {
        var control = FormsLibrary.TypeOf(kind);
        var type = VbaType.Of<FormControl>(control.Name, t =>
        {
            t.Get("Object As Object", o => o);
            t.Property("LinkedCell As String", o => Ole(o).LinkedCell, (o, v) => Ole(o).LinkedCell = v);
            t.Property("ListFillRange As String", o => Ole(o).ListFillRange, (o, v) => Ole(o).ListFillRange = v);
            t.Property("Placement As Variant", o => Ole(o).Placement, (o, v) => Ole(o).Placement = v.ToInt32());
            t.Property("PrintObject As Boolean", o => Ole(o).Drawing.Prints, (o, v) => Ole(o).Drawing.Prints = v);
            t.Get("TopLeftCell As Object", o => Ole(o).Corner(false));
            t.Get("BottomRightCell As Object", o => Ole(o).Corner(true));
            t.Get("Index As Long", o => Ole(o).Index);
            t.Get("progID As String", o => Ole(o).ProgramId);
            t.Method("Activate", (o, _) => o.Dialog!.SetFocusAsync(o));
            t.Method("Delete", (o, _) => Ole(o).Delete());
            t.Method("BringToFront", (o, _) => Ole(o).Drawing.BringToFront());
            t.Method("SendToBack", (o, _) => Ole(o).Drawing.SendToBack());
            t.Inherits(control);
        });
        type.Library = FormsLibrary.Library;
        return type;
    }

    /// <summary>The object of the sheet a control is.</summary>
    static OleObject Ole(FormControl control) => ((WorksheetObject)control.Dialog!.Document!) is var home && home.Excel.FormOf(home.Sheet, control.Site.Machine)?.DrawingOf(control) is { } drawing
        ? new OleObject(drawing) : throw ExcelErrors.Deleted();

    /// <summary>The properties a control gives back to its file, by their names there, with what they are now.</summary>
    internal static IEnumerable<(string Name, object? Value)> Told(FormControl o)
    {
        if (o.Kind is VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.ToggleButton)
            yield return ("Value", o.State);
        else if (o.Edit != null)
            yield return ("Value", o.Edit.Text);
        else if (o.Rows != null)
            yield return ("Value", o.Value.IsNull ? null : o.Value.ToText());
        else if (o.Bar != null)
        {
            yield return ("Min", o.Bar.Min);
            yield return ("Max", o.Bar.Max);
            yield return ("SmallChange", o.Bar.SmallChange);
            yield return ("LargeChange", o.Bar.LargeChange);
            yield return ("Value", o.Bar.Value);
        }
        yield return ("Caption", o.Caption);
        yield return ("Accelerator", o.Accelerator);
        yield return ("BackColor", o.BackColor);
        yield return ("ForeColor", o.ForeColor);
        yield return ("BorderColor", o.BorderColor);
        yield return ("BorderStyle", o.BorderStyle);
        yield return ("SpecialEffect", o.SpecialEffect);
        yield return ("BackStyle", o.BackStyle);
        yield return ("TextAlign", o.TextAlign);
        yield return ("Enabled", o.IsEnabled);
        yield return ("Locked", o.IsLocked);
        yield return ("WordWrap", o.WordWrap);
        yield return ("AutoSize", o.AutoSize);
    }

    /// <summary>A control's font as its file has it.</summary>
    internal static VbaControlFont Told(VbaFont font, VbaControlFont before) => before with
    {
        Name = font.Name, Size = font.Size, Weight = font.Weight, Italic = font.IsItalic, Underline = font.IsUnderlined, Strikethrough = font.IsStruckThrough, Charset = font.Charset,
    };
}
