using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba;

/// <summary>What a control is.</summary>
public enum VbaControlKind
{
    /// <summary>The dialog itself.</summary>
    Form,
    Label,
    TextBox,
    ListBox,
    ComboBox,
    CheckBox,
    OptionButton,
    ToggleButton,
    CommandButton,

    /// <summary>A box with controls in it; option buttons in one are a group.</summary>
    Frame,

    /// <summary>A row of tabs that show nothing by themselves.</summary>
    TabStrip,

    /// <summary>Pages with controls, of which the tabs show one.</summary>
    MultiPage,

    /// <summary>One page of a multipage.</summary>
    Page,
    ScrollBar,
    SpinButton,
    Image,

    /// <summary>Excel's field for a range the user selects in a sheet.</summary>
    RefEdit,

    /// <summary>One of another library. The file keeps it as it is, and only its place and its name are told.</summary>
    Other,
}

/// <summary>
/// A control of a dialog, or the dialog itself (<see cref="VbaForm"/>), as it was designed. What the properties window of Office's editor
/// shows is told and set by the names and with the values a program in VBA knows: <c>control["TextAlign"] = 2</c>. Numbers of
/// choices are <see cref="int"/>, so are colors (0x00BBGGRR, or 0x8000000F for the 15th of the system's); places and sizes are <see cref="double"/>,
/// in points; a font is a <see cref="VbaControlFont"/>; a picture the bytes of its file.
/// </summary>
public partial class VbaControl
{
    readonly List<VbaControl> controls = [];

    internal VbaControl(VbaControlKind kind, VbaControl? parent)
    {
        (Kind, Parent) = (kind, parent);
        Data = new FormRecord(LayoutOf(kind));
        if (HoldsOthers(kind))
            Holder = kind == VbaControlKind.MultiPage ? new FormRecord(FormLayouts.Form) : Data;
        if (HasLook(kind))
            Look = new FormRecord(FormLayouts.TextLook);
    }

    public VbaControlKind Kind { get; }

    /// <summary>What holds the control: the dialog, a frame, a page, or a multipage; null for the dialog itself and a control taken out.</summary>
    public VbaControl? Parent { get; private set; }

    /// <summary>The dialog the control is in.</summary>
    public VbaForm? Form => this as VbaForm ?? Parent?.Form;

    /// <summary>The controls in this one: in a dialog, a frame or a page, the last one in front of the others; in a multipage its pages.</summary>
    public IReadOnlyList<VbaControl> Controls => controls;

    /// <summary>All controls in this one, also those in frames and pages, each before what it holds.</summary>
    public IEnumerable<VbaControl> All
    {
        get
        {
            foreach (var control in controls)
            {
                yield return control;
                foreach (var inner in control.All)
                    yield return inner;
            }
        }
    }

    /// <summary>The control of a name in this one, also one in a frame or on a page; null where there is none. Capitals do not count.</summary>
    public VbaControl? Find(string name) => All.FirstOrDefault(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// The name programs call the control by, for a dialog that of its module. The code that names it, and the procedures that run when something happens to
    /// it (<c>CommandButton1_Click</c>), are left as they are when it changes, as in Office's editor.
    /// </summary>
    /// <exception cref="InvalidOperationException">It is no name, or another control of the dialog has it.</exception>
    public string Name
    {
        get => this is VbaForm form ? form.Module?.Name ?? "" : Site!.Text("Name");
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (IsAlone)
                throw new InvalidOperationException("A control outside of a dialog is called what the sheet calls it.");
            if (this is VbaForm form)
                form.Module.Name = value;
            else if (value != Name)
            {
                Site!["Name"] = Checked(value, this, Kind, Parent);
                Form?.Counted();
            }
        }
    }

    /// <summary>What it is labelled with; empty for a control that has no such text.</summary>
    /// <exception cref="InvalidOperationException">Set for a control that has none.</exception>
    public string Caption
    {
        get => FormProperties.Find(this, nameof(Caption))?.Get(this) as string ?? "";
        set => this[nameof(Caption)] = value;
    }

    /// <summary>What it holds: the text of a text box or combo box, whether a check box is checked (null for neither), the number of a scroll bar, a spin button or the tab in front, what is chosen in a list; null for controls without a value.</summary>
    public object? Value
    {
        get => FormProperties.Find(this, nameof(Value))?.Get(this);
        set => this[nameof(Value)] = value;
    }

    /// <summary>
    /// Where it stands in what holds it, in points from the left. For a dialog the place on the screen, that of the inside of its window: Excel tells programs where the
    /// window itself begins, which is the width of the system's frame less.
    /// </summary>
    public double Left
    {
        get => this is VbaForm ? (double)this[nameof(Left)]! : FormProperties.Points(Site!.Pair("Position").X);
        set => Place(value, null);
    }

    /// <summary>Where it stands in what holds it, in points from the top.</summary>
    public double Top
    {
        get => this is VbaForm ? (double)this[nameof(Top)]! : FormProperties.Points(Site!.Pair("Position").Y);
        set => Place(null, value);
    }

    /// <summary>How wide it is, in points; for a dialog the inside of its window, whose frame depends on the system.</summary>
    public double Width
    {
        get => FormProperties.Points(Extent.X);
        set => Extent = (FormProperties.Length(value), Extent.Y);
    }

    /// <summary>How high it is, in points; for a dialog the inside of its window.</summary>
    public double Height
    {
        get => FormProperties.Points(Extent.Y);
        set => Extent = (Extent.X, FormProperties.Length(value));
    }

    void Place(double? left, double? top)
    {
        if (IsAlone)
            throw new InvalidOperationException("A control outside of a dialog stands where the sheet has it.");
        if (this is VbaForm)
            this[left != null ? nameof(Left) : nameof(Top)] = left ?? top;
        else
        {
            var (x, y) = Site!.Pair("Position");
            Site["Position"] = (left is { } a ? FormProperties.Measure(a) : x, top is { } b ? FormProperties.Measure(b) : y);
        }
    }

    /// <summary>Whether it is shown; for a page whether its tab is.</summary>
    public bool Visible
    {
        get => FormProperties.Find(this, nameof(Visible))?.Get(this) is not false;
        set => this[nameof(Visible)] = value;
    }

    /// <summary>Whether the user can use it.</summary>
    public bool Enabled
    {
        get => FormProperties.Find(this, nameof(Enabled))?.Get(this) is not false;
        set => this[nameof(Enabled)] = value;
    }

    /// <summary>Its place in the order in which the Tab key goes through the controls beside it, from 0; setting it moves the others.</summary>
    public int TabIndex
    {
        get => Site == null ? 0 : (int)Site.Number("TabIndex") is 0xFFFF ? -1 : (int)Site.Number("TabIndex");
        set => MoveTab(value);
    }

    /// <summary>The font of its texts; null for a control without any, and for a page.</summary>
    public VbaControlFont? Font
    {
        get => FormProperties.Find(this, nameof(Font))?.Get(this) as VbaControlFont;
        set => this[nameof(Font)] = value;
    }

    /// <summary>The tabs of a tab strip or a multipage; empty for other controls.</summary>
    public IReadOnlyList<VbaTab> Tabs => TabList;

    /// <summary>For a control of another library the class it is one of.</summary>
    public Guid ClassId { get; internal set; }

    /// <summary>The names of the properties the control has, in alphabetical order.</summary>
    public IReadOnlyList<string> PropertyNames => FormProperties.Names(this);

    /// <summary>Whether the control has a property. Capitals do not count.</summary>
    public bool HasProperty(string name) => FormProperties.Find(this, name) != null;

    /// <summary>A property by its name in VBA, the inherited ones of every control in a dialog among them (Left, Tag, ControlTipText).</summary>
    /// <exception cref="InvalidOperationException">The control has no such property, or the property cannot have the value.</exception>
    public object? this[string property]
    {
        get => Property(property).Get(this);
        set => Property(property).Set(this, value);
    }

    FormProperty Property(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return FormProperties.Find(this, name) ?? throw new InvalidOperationException($"A {Kind} has no property {name}.");
    }

    public override string ToString() => IsAlone ? Kind.ToString() : $"{Kind} {Name}";
}
