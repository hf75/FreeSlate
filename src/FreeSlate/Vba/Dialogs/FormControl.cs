using FreeSlate.Xlsx;
using System.Globalization;
using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

/// <summary>What a control asks of what it stands in: a dialog that runs, or a sheet.</summary>
interface IFormSite
{
    /// <summary>The machine whose programs hear of the control; null where none runs.</summary>
    VbaMachine? Machine { get; }

    /// <summary>Raises an event of a control: calls the procedure of the module ("TextBox1_Change") and those of variables that hold the control.</summary>
    ValueTask RaiseAsync(FormControl control, string name, params VbaValue[] arguments);

    /// <summary>Something that is seen of a control changed.</summary>
    void Changed(FormControl control);

    /// <summary>What a ControlSource or RowSource names; null where nothing can be named.</summary>
    ICellBinder? Cells { get; }

    /// <summary>The object of the program a control's Parent is where it stands in nothing else.</summary>
    VbaObject? Outside { get; }

    /// <summary>The fonts the control is drawn in.</summary>
    BookFonts Fonts { get; }
}

/// <summary>The cells a control is bound to: those of the workbook a program belongs to.</summary>
interface ICellBinder
{
    /// <summary>The value of the cell a text names; error 380 where it names none.</summary>
    VbaValue Read(string source);

    /// <summary>Gives the cell a value, and what follows from that: formulas are calculated, the sheet's procedures for the change run.</summary>
    ValueTask WriteAsync(string source, VbaValue value);

    /// <summary>The values of the cells a text names, in rows and columns, and how the cells show them; error 380 where it names none.</summary>
    (VbaValue Value, string Shown)[,] Rows(string source);

    /// <summary>The texts of the row above the cells a text names, for headings of columns.</summary>
    string[] Heads(string source);
}

/// <summary>
/// A control of a dialog that runs, the dialog itself, or a control on a sheet, as programs work with it: what it is, where it stands, what it shows, and
/// what it has to do when a program or the user changes it. What only some kinds have is in objects of its own: <see cref="Edit"/> of a text box and a
/// combo box, <see cref="Rows"/> of a list box and a combo box, <see cref="Bar"/> of scroll bars and spin buttons, <see cref="Tabs"/> of tab strips
/// and multipages, <see cref="View"/> of what holds controls.
/// <para>
/// Everything measured was measured with the dialogs of tests/corpus/xlsx/questions/vba/vbaforms in Excel 16.
/// </para>
/// </summary>
sealed partial class FormControl : VbaObject
{
    internal FormControl(IFormSite site, VbaControlKind kind, VbaType? type = null)
    {
        (Site, Kind) = (site, kind);
        Type = type ?? FormsLibrary.TypeOf(kind);
        // Measured: TypeName tells the font of a dialog and a frame as "Font", that of others as "IFont".
        Font = new VbaFont { Name = "Tahoma", Told = kind is VbaControlKind.Form or VbaControlKind.Frame ? null : "IFont" };
        Listen(Font);
        switch (kind)
        {
            case VbaControlKind.TextBox or VbaControlKind.RefEdit:
                Edit = new FormText(this);
                break;
            case VbaControlKind.ComboBox:
                (Edit, Rows) = (new FormText(this), new FormRows(this));
                break;
            case VbaControlKind.ListBox:
                Rows = new FormRows(this);
                break;
            case VbaControlKind.ScrollBar or VbaControlKind.SpinButton:
                Bar = new FormBar(this);
                break;
            case VbaControlKind.TabStrip or VbaControlKind.MultiPage:
                Tabs = new FormTabs(this);
                break;
            case VbaControlKind.Form or VbaControlKind.Frame or VbaControlKind.Page:
                View = new FormView(this);
                break;
        }
    }

    internal VbaControlKind Kind { get; }

    internal IFormSite Site { get; set; }

    /// <summary>The dialog it is in; null for a control on a sheet.</summary>
    internal Dialog? Dialog => Site as Dialog;

    /// <summary>The dialog, frame or page it stands in, the multipage of a page; null for a dialog, and for a control taken out of one.</summary>
    internal FormControl? Holder { get; private set; }

    /// <summary>The controls in it, the last one in front of the others; the pages of a multipage in the order of their tabs.</summary>
    internal List<FormControl> Controls { get; } = [];

    internal FormText? Edit { get; }
    internal FormRows? Rows { get; }
    internal FormBar? Bar { get; }
    internal FormTabs? Tabs { get; }
    internal FormView? View { get; }

    /// <summary>The tab of a page.</summary>
    internal FormTab? Tab { get; set; }

    public override VbaType Type { get; }

    internal override VbaObject? Inside(string name) => Tabs != null ? Controls.Find(c => c.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) : View != null ? Find(name) : null;

    public override string TypeName => Kind == VbaControlKind.Form ? "UserForm" : Type.Name;

    internal bool IsMade { get; set; }

    /// <summary>All controls in this one, each before what it holds.</summary>
    internal IEnumerable<FormControl> All
    {
        get
        {
            foreach (var control in Controls)
            {
                yield return control;
                foreach (var inner in control.All)
                    yield return inner;
            }
        }
    }

    /// <summary>
    /// What a holder's collection has: its controls and those of the frames and pages in it, the pages themselves not, in the order they came (measured: a
    /// dialog's Controls counts the controls inside of frames too).
    /// </summary>
    internal IEnumerable<FormControl> Named => All.Where(c => c.Kind != VbaControlKind.Page).OrderBy(c => c.Number);

    /// <summary>Counts the controls of a dialog in the order they came.</summary>
    internal int Number { get; set; }

    // ---------------------------------------------------------------- what the holder keeps for it

    internal string Name { get; set; } = "";

    internal string Tag { get; set; } = "";

    internal string Tip { get; set; } = "";

    internal int HelpTopic { get; set; }

    internal string CellSource { get; set; } = "";

    internal bool IsDefault { get; set; }

    internal bool IsCancel { get; set; }

    internal bool TabStop { get; set; } = true;

    /// <summary>The place in the order in which the Tab key goes, among those beside it.</summary>
    internal int TabIndex { get; private set; }

    /// <summary>Place and size in hundredths of a millimeter.</summary>
    internal int X, Y, Width, Height;

    /// <summary>
    /// The size a list box of whole rows and a control that sizes itself go by. A program may give them another, which they tell and, once the dialog is shown, have
    /// (measured: before that a change of the font goes back to the size they had).
    /// </summary>
    internal int OwnWidth, OwnHeight;

    /// <summary>Whether a list box took a height of whole rows: from then on it goes by that one, not by those a program sets before the dialog is shown (measured).</summary>
    internal bool IsFitted;

    /// <summary>The size it took then.</summary>
    internal (int Width, int Height) FittedSize;

    /// <summary>Place and size before the last change of its place.</summary>
    internal (int X, int Y, int Width, int Height) Before;

    internal bool IsVisible = true, IsEnabled = true;

    /// <summary>Whether it is shown where its holders are: a page only when its tab is in front.</summary>
    internal bool IsSeen => IsVisible && (Kind != VbaControlKind.Page || Holder?.Tabs is { } tabs && tabs.Front == Tab);

    /// <summary>Whether the user can come to it: it and all that holds it is shown and can be used.</summary>
    internal bool IsReachable
    {
        get
        {
            for (var c = this; c != null; c = c.Holder)
            {
                if (c.Kind != VbaControlKind.Form && !(c.IsSeen && c.IsEnabled))
                    return false;
            }
            return true;
        }
    }

    /// <summary>Whether the user can go to it with the keys and the mouse: a label and a picture cannot be.</summary>
    internal bool TakesFocus => Kind is not (VbaControlKind.Label or VbaControlKind.Image or VbaControlKind.Form or VbaControlKind.Page or VbaControlKind.Other);

    /// <summary>Whether it has a place in the order of the Tab key: a label has one for its letter.</summary>
    internal bool HasTabIndex => Kind is not (VbaControlKind.Image or VbaControlKind.Form);

    // ---------------------------------------------------------------- the tree

    /// <summary>Puts a control into this one, in front of the others and last in the order of the Tab key.</summary>
    internal void Put(FormControl control)
    {
        control.Holder = this;
        control.TabIndex = Controls.Count(c => c.HasTabIndex);
        Controls.Add(control);
        View?.Arranged();
    }

    internal void Take(FormControl control)
    {
        if (!Controls.Remove(control))
            return;
        foreach (var other in Controls)
        {
            if (other.TabIndex > control.TabIndex)
                other.TabIndex--;
        }
        control.Holder = null;
        if (Active == control)
            Active = null;
        View?.Arranged();
    }

    /// <summary>The controls in the order of the Tab key.</summary>
    internal IEnumerable<FormControl> Ordered => Controls.OrderBy(c => c.TabIndex).ThenBy(c => c.HasTabIndex ? 0 : 1);

    internal void MoveTab(int index)
    {
        if (index < 0)
            throw FormErrors.Refused();
        if (Holder == null)
            return;
        var order = Holder.Controls.Where(c => c != this && c.HasTabIndex).OrderBy(c => c.TabIndex).ToList();
        order.Insert(Math.Min(index, order.Count), this);
        for (var i = 0; i < order.Count; i++)
            order[i].TabIndex = i;
    }

    /// <summary>The control of a name in this one or in what it holds; capitals do not count.</summary>
    internal FormControl? Find(string name) => Named.FirstOrDefault(c => c.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    // ---------------------------------------------------------------- places

    internal static double Points(int measure) => FormProperties.Points(measure);

    /// <summary>Points as hundredths of a millimeter; error 380 for what is less than nothing where that cannot be.</summary>
    internal static int Measure(double points, bool isLength = false)
    {
        if (isLength && points < 0 || !double.IsFinite(points))
            throw FormErrors.Refused();
        return (int)Math.Round(Math.Clamp(points, -1e6, 1e6) * 2540 / 72, MidpointRounding.AwayFromZero);
    }

    internal static VbaValue Single(double points) => VbaValue.Single((float)points);

    /// <summary>Puts the control elsewhere or gives it another size; a dialog and a frame hear of it.</summary>
    internal async ValueTask PlaceAsync(int x, int y, int width, int height)
    {
        if ((x, y, width, height) == (X, Y, Width, Height))
            return;
        var isResized = (width, height) != (Width, Height);
        Before = (X, Y, Width, Height);
        (X, Y, Width, Height) = (x, y, width, height);
        if (isResized)
            Resized();
        if (Kind == VbaControlKind.Form)
        {
            Dialog!.Placed(isResized);
            if (isResized)
                await RaiseAsync("Resize");
            return;
        }
        Show();
    }

    /// <summary>
    /// It has another size: a list box of whole rows takes the height of those that fit in as soon as the dialog is shown. One that sizes itself stays as it was told until its
    /// text changes (measured).
    /// </summary>
    void Resized()
    {
        if (Rows != null && Edit == null ? !IsFitted || Dialog is not { IsVisible: false } : !AutoSize)
            (OwnWidth, OwnHeight) = (Width, Height);
        if (Rows is { IsIntegral: true } && Edit == null && Dialog is not { IsVisible: false })
            FormSizes.Fit(this);
    }

    /// <summary>The dialog of a list box is shown: from now on it is as large as it was told.</summary>
    internal void Seen()
    {
        // What it took itself is no size it was told.
        if (!IsFitted || FittedSize != (Width, Height))
            Resized();
    }

    /// <summary>Something of it changed that is seen.</summary>
    internal void Show()
    {
        if (IsMade)
            Site.Changed(this);
    }

    internal ValueTask RaiseAsync(string name, params VbaValue[] arguments) => IsMade ? Site.RaiseAsync(this, name, arguments) : default;

    public override string ToString() => $"{Kind} {Name}";
}
