using System.Globalization;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx;

/// <summary>The ActiveX controls of Microsoft Forms, which Excel's ribbon offers beside the form controls.</summary>
public enum ActiveXKind
{
    /// <summary>A control of another program.</summary>
    Other,
    CommandButton, Label, TextBox, ListBox, ComboBox, CheckBox, OptionButton, ToggleButton, ScrollBar, SpinButton, Image, Frame,
}

/// <summary>
/// An ActiveX control on a sheet: a piece of another program, which only Windows can run. The sheet shows the picture the
/// file keeps of it, and Excel does the same where it does not start the control. What the file says of one of Microsoft
/// Forms is read here ([MS-OFORMS]): what it shows, what it is set to, the cell it is linked to. A control of another
/// program keeps that in a form of its own.
/// </summary>
public sealed class ActiveXControl
{
    readonly Guid type;
    readonly Dictionary<string, string> values = [];

    internal ActiveXControl(SheetDrawing drawing)
    {
        Drawing = drawing;
        var book = drawing.Sheet.Workbook;
        if (Kept.Link is { External: false } link && book.Package.Exists(link.Target))
            (type, values) = FormsProperties.Read(book, link.Target);
    }

    /// <summary>The control as an object of its sheet: its name, its place, whether it prints.</summary>
    public SheetDrawing Drawing { get; }

    KeptObject Kept => Drawing.Kept!;

    public ActiveXKind Kind => FormsProperties.KindOf(type);

    /// <summary>The class Windows knows the control by: {8BD21D40-EC42-11CE-9E0D-00AA006002F3} for a check box.</summary>
    public string ClassId => type.ToString("B").ToUpperInvariant();

    /// <summary>The id of the program that has the control: Forms.CheckBox.1; empty for one of another program, which only Windows can name by its class.</summary>
    public string ProgramId => Kind == ActiveXKind.Other ? "" : $"Forms.{Kind}.1";

    /// <summary>What the file says of the control by the names [MS-OFORMS] 2.5 gives its properties, numbers as decimals; what is as usual is not said.</summary>
    public IReadOnlyDictionary<string, string> Properties => values;

    /// <summary>The words on the control.</summary>
    public string Caption => values.GetValueOrDefault("Caption", "");

    /// <summary>
    /// What the control is set to: the text of a text box, the entry chosen in a list, 1 or 0 for what is on or off and
    /// another text for neither, where a scroll bar or a spin button stands.
    /// </summary>
    public string Value => Kind is ActiveXKind.ScrollBar or ActiveXKind.SpinButton ? Number("Position", 0).ToString(CultureInfo.InvariantCulture) : values.GetValueOrDefault("Value", "");

    /// <summary>The option buttons among which one is on have this in common; the sheet's name where nobody gave another.</summary>
    public string GroupName => values.GetValueOrDefault("GroupName", "");

    /// <summary>The least and the greatest number of a scroll bar or a spin button.</summary>
    public int Minimum => Number("Min", 0);

    public int Maximum => Number("Max", Kind == ActiveXKind.SpinButton ? 100 : short.MaxValue);

    /// <summary>How far a click on an arrow goes.</summary>
    public int SmallChange => Number("SmallChange", 1);

    /// <summary>How far a click beside the thumb goes.</summary>
    public int LargeChange => Number("LargeChange", 1);

    /// <summary>Whether it can be used: the second of the bits that say yes or no to many things.</summary>
    public bool Enabled => Kept.Enabled && (Number("VariousPropertyBits", 2) & 2) != 0;

    /// <summary>The cell that has the control's value; empty for none.</summary>
    public string LinkedCell => Cells("linkedCell", "FmlaLink");

    /// <summary>The cells a list has its entries from; empty for none.</summary>
    public string InputRange => Cells("listFillRange", "FmlaRange");

    string Cells(string name, string legacy) => ((Kept.Properties != null ? (string?)Kept.Properties.Attribute(name) : Kept.Shape?.Field(legacy)) ?? "").TrimStart('=');

    /// <summary>Files write a negative number as the one its bits are without a sign.</summary>
    int Number(string name, int usual) => long.TryParse(values.GetValueOrDefault(name), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var value) && value is >= int.MinValue and <= uint.MaxValue ? unchecked((int)value) : usual;
}

public sealed partial class SheetDrawing
{
    /// <summary>The ActiveX control an object is; null for others.</summary>
    public ActiveXControl? ActiveX => Kept is { Kind: KeptKind.ActiveX } ? new ActiveXControl(this) : null;
}
