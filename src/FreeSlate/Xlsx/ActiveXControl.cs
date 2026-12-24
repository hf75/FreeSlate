using System.Xml;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx;

/// <summary>
/// An ActiveX control on a sheet: a piece of another program, which only Windows can run. The sheet shows the picture the
/// file keeps of it, and Excel does the same where it does not start the control. What the file says of one of Microsoft
/// Forms ([MS-OFORMS]) is told and set by the names programs in VBA know its properties by: <c>control["BackColor"]</c>, as
/// for the controls of dialogs (<see cref="VbaControl"/>); the picture is made anew then. One nobody changes keeps the picture
/// Excel made of it. A control of another program keeps its properties in a form of its own, and always its picture.
/// </summary>
public sealed class ActiveXControl
{
    // The control as its parts had it, which tell by themselves when they are others.
    VbaControl? control;
    byte[]? had, hadData;

    internal ActiveXControl(SheetDrawing drawing) => Drawing = drawing;

    /// <summary>The control as an object of its sheet: its name, its place, whether it prints.</summary>
    public SheetDrawing Drawing { get; }

    KeptObject Kept => Drawing.Kept!;

    Workbook Book => Drawing.Sheet.Workbook;

    /// <summary>The part that says what the control is.</summary>
    string? Part => Kept.Link is { External: false } link && Book.Package.Exists(link.Target) ? link.Target : null;

    /// <summary>The bytes of the parts that say what the control is: others as soon as anything of it is changed. Null where there are none.</summary>
    internal (byte[] Own, byte[]? Data)? Bytes => Part is not { } part || Book.Package is not { } package ? null
        : (package.ReadBytes(part, keep: true), package.Relationships(part).FirstOrDefault(r => !r.External && package.Exists(r.Target)) is { } link ? package.ReadBytes(link.Target, keep: true) : null);

    /// <summary>What the file says of the control; null for one it says nothing of that can be read.</summary>
    internal VbaControl? Control
    {
        get
        {
            if (Bytes is not var (bytes, data) || Part is not { } part)
                return null;
            var package = Book.Package;
            if (ReferenceEquals(bytes, had) && ReferenceEquals(data, hadData))
                return control;
            (had, hadData, control) = (bytes, data, null);
            try
            {
                control = VbaControl.FromPart(package, part);
            }
            catch (Exception damaged) when (damaged is InvalidDataException or XmlException)
            {
            }
            return control;
        }
    }

    /// <summary>The objects of a sheet that are ActiveX controls, those in groups in the place of their group.</summary>
    internal static IEnumerable<SheetDrawing> On(Worksheet sheet) =>
        sheet.Drawings.SelectMany(d => d.Kind == DrawingKind.Group ? d.AllMembers : [d]).Where(d => d.Kept is { Kind: KeptKind.ActiveX });

    /// <summary>What the control of a part is.</summary>
    internal static VbaControlKind KindOf(OpcPackage package, string part)
    {
        try
        {
            return VbaControl.FromPart(package, part).Kind;
        }
        catch (Exception damaged) when (damaged is InvalidDataException or XmlException)
        {
            return VbaControlKind.Other;
        }
    }

    /// <summary>What the control is; Other for one of another program, and for one the file says nothing of that can be read.</summary>
    public VbaControlKind Kind => Control?.Kind ?? VbaControlKind.Other;

    /// <summary>The class Windows knows the control by: {8BD21D40-EC42-11CE-9E0D-00AA006002F3} for a check box; empty where the file does not say.</summary>
    public string ClassId => Control?.ClassId.ToString("B").ToUpperInvariant() ?? "";

    /// <summary>The id of the program that has the control: Forms.CheckBox.1; empty for one of another program, which only Windows can name by its class.</summary>
    public string ProgramId => Kind == VbaControlKind.Other ? "" : $"Forms.{Kind}.1";

    /// <summary>The names of the properties the control has, in alphabetical order.</summary>
    public IReadOnlyList<string> PropertyNames => Control?.PropertyNames ?? [];

    public bool HasProperty(string name) => Control?.HasProperty(name) == true;

    /// <summary>
    /// A property by its name in VBA: Caption, BackColor, GroupName, Min and Max of a scroll bar. The picture on the sheet
    /// is made anew. A value given goes to the linked cell too, and an option button turned on turns off
    /// those of the sheet with its GroupName (as Microsoft documents it; an Excel that starts no controls could not be asked).
    /// </summary>
    /// <exception cref="InvalidOperationException">The control has no such property, the property cannot have the value, or the sheet is protected.</exception>
    public object? this[string property]
    {
        get => (Control ?? throw Unknown())[property];
        set
        {
            ArgumentNullException.ThrowIfNull(property);
            var sheet = Drawing.Sheet;
            sheet.Drawable();
            var linked = property.Equals(nameof(Value), StringComparison.OrdinalIgnoreCase) && LinkedCell is { Length: > 0 } link ? ControlCells.Find(sheet, link) : null;
            if (linked is var (there, cells) && !there.CanEdit(cells.Row, cells.Column))
                throw new InvalidOperationException(Refusals.Protected);
            Put(property, value);
            if (linked is var (home, range))
                home[range.Row, range.Column] = Value switch { bool yes => yes, int number => number, string text => text, _ => CellValue.Empty };
            if (Kind != VbaControlKind.OptionButton || Value is not true || !property.Equals(nameof(Value), StringComparison.OrdinalIgnoreCase))
                return;
            foreach (var other in On(sheet).Select(d => d.ActiveX).OfType<ActiveXControl>())
            {
                if (other.Kept.Id != Kept.Id && other.Kind == VbaControlKind.OptionButton && other.Value is true && Equals(other["GroupName"], this["GroupName"]))
                    other.Value = false;
            }
        }
    }

    static InvalidOperationException Unknown() => new("The file does not say what the control is.");

    /// <summary>Gives a property a value.</summary>
    void Put(string property, object? value) => Change(control => control[property] = value);

    /// <summary>Changes the control, and gives its parts what they say of it then.</summary>
    internal void Change(Action<VbaControl> change)
    {
        var (changed, part, package) = (Control ?? throw Unknown(), Part!, Book.Package);
        // Whatever becomes of it, the next one who asks reads the parts again.
        had = null;
        change(changed);
        var document = package.ReadXml(part);
        var data = changed.ToPart(document.Root!, id => VbaControl.LinkedPart(package, part, id), picture => DrawingMarkup.AddPicture(package, part, picture));
        package.Replace(part, PackageParts.Bytes(document));
        if (data != null && document.Root!.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.NamespaceName == RangeEditor.RelationshipsNamespace) is { } id && package.Relationship(part, id.Value) is { External: false } link)
            package.Replace(link.Target, data);
        Draw();
        Drawing.Sheet.Touch();
    }

    /// <summary>Makes the picture of the control anew after what it says of itself now; that of another program's control stays.</summary>
    internal void Draw()
    {
        if (Control is not { Kind: not VbaControlKind.Other } design || Kept is not { } kept)
            return;
        EmbeddedMarkup.Show(kept, ControlPictures.Of(Drawing.Sheet, design, Drawing.Width, Drawing.Height, InputRange));
        kept.Write();
    }

    /// <summary>The control has another size on its sheet: its own is the same, and its picture is that of a control so large.</summary>
    internal void Sized()
    {
        if (Control is not { Kind: not VbaControlKind.Other } design)
            return;
        var size = (FormControl.Measure(Drawing.Width), FormControl.Measure(Drawing.Height));
        if (design.Extent != size)
            Change(control => control.Extent = size);
    }

    /// <summary>The words on the control; empty for one that has none.</summary>
    public string Caption
    {
        get => Control?.Caption ?? "";
        set => this[nameof(Caption)] = value;
    }

    /// <summary>
    /// What the control is set to: the text of a text box, the entry chosen in a list, true and false for what is on or off
    /// and null for neither, where a scroll bar or a spin button stands; null for a control without a value.
    /// </summary>
    public object? Value
    {
        get => Control?.Value;
        set => this[nameof(Value)] = value;
    }

    /// <summary>Whether it can be used: neither the sheet nor the control itself says no.</summary>
    public bool Enabled => Kept.Enabled && Control?.Enabled != false;

    /// <summary>The cell that has the control's value; empty for none.</summary>
    public string LinkedCell
    {
        get => Cells("linkedCell", "FmlaLink");
        set => Name("linkedCell", "FmlaLink", value);
    }

    /// <summary>The cells a list has its entries from; empty for none.</summary>
    public string InputRange
    {
        get => Cells("listFillRange", "FmlaRange");
        set => Name("listFillRange", "FmlaRange", value);
    }

    string Cells(string name, string legacy) => ((Kept.Properties != null ? (string?)Kept.Properties.Attribute(name) : Kept.Shape?.Field(legacy)) ?? "").TrimStart('=');

    void Name(string name, string legacy, string? cells)
    {
        var text = cells?.Trim().TrimStart('=') ?? "";
        if (text.Length > 0 && ControlCells.Find(Drawing.Sheet, text) == null)
            throw new InvalidOperationException($"{text} names no cells.");
        Drawing.Sheet.Drawable();
        Kept.Set(name, text.Length > 0 ? text : null, legacy, text.Length > 0 ? text : null);
        Kept.Write();
        // The entries of a list are seen.
        if (Kind is VbaControlKind.ListBox && legacy == "FmlaRange")
            Draw();
        Drawing.Sheet.Touch();
    }
}

public sealed partial class SheetDrawing
{
    /// <summary>The ActiveX control an object is; null for others.</summary>
    public ActiveXControl? ActiveX => Kept is { Kind: KeptKind.ActiveX } ? new ActiveXControl(this) : null;
}
